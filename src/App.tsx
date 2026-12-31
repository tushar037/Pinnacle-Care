import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { Bar, BarChart, Cell, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts';
import { onAuthStateChanged, signInWithPopup, signOut, type User } from 'firebase/auth';
import { ArrowRight, CheckCircle2, Cloud, Lock, Shield } from 'lucide-react';
import type {
  AnomalyFix,
  AppView,
  ChartSpec,
  CleaningRuleConfig,
  CleaningRuleId,
  ExcelThemeId,
  ExportOptions,
  ParsedWorkbook,
} from './types/sheet';
import { ATTACHED_TRACKER_URL, type SampleDataset } from './data/samples';
import {
  DEFAULT_CLEANING_RULES,
  buildWorkbookFromRaw,
  computeChartData,
  computeKpis,
  generateDefaultCharts,
  recalcWorkbook,
  recomputeCleaningFromRaw,
  workbookToCsv,
  workbookToJson,
} from './utils/sheetEngine';
import { EXCEL_THEMES } from './utils/themes';
import { generateXlsxBytes, triggerDownload } from './utils/xlsxBuilder';
import { createLiveChannel, type LiveBroadcastMessage } from './utils/liveChannel';
import { auth, googleProvider } from './firebase';
import {
  createCloudRow,
  createCloudWorkbook,
  deleteCloudRow,
  deleteCloudWorkbook,
  deleteWorkbookAccess,
  getMyAccessGrant,
  getMyAccessRequest,
  grantOrUpdateWorkbookAccess,
  isPrimaryAdminUser,
  listAllCloudWorkbooksForAdmin,
  listMyCloudWorkbooks,
  replaceCloudRows,
  resolveAccessRequest,
  sanitizeFirestoreId,
  submitAccessRequest,
  subscribeAccessGrants,
  subscribeAccessRequests,
  subscribeToWorkbook,
  updateCloudRow,
  updateCloudWorkbookMeta,
  type AccessGrant,
  type AccessRequest,
  type AccessRole,
  type CloudRowDoc,
  type CloudWorkbookMeta,
  type CloudWorkbookSummary,
  type ShareMode,
} from './services/workbookSync';
import { TopNav } from './components/TopNav';
import { KpiStrip } from './components/KpiStrip';
import { SpreadsheetGrid } from './components/SpreadsheetGrid';
import { ChartsWorkspace } from './components/ChartsWorkspace';
import { DataHealthView } from './components/DataHealthView';
import { RawInputView } from './components/RawInputView';
import { AdminPanel } from './components/AdminPanel';
import { ExportModal } from './components/ExportModal';
import { LiveSyncModal } from './components/LiveSyncModal';

const STORAGE_KEY = 'sheetcraft_workspace_v1';

interface PersistedState {
  workbook: ParsedWorkbook;
  charts: ChartSpec[];
  rules: CleaningRuleConfig[];
  themeId: ExcelThemeId;
  pinnedRowIds?: string[];
}

function loadPersisted(): PersistedState | null {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as PersistedState;
    if (!parsed?.workbook?.columns?.length) return null;
    return parsed;
  } catch {
    return null;
  }
}

function getInitialWorkbookIdFromUrl(): string | null {
  try {
    const raw = new URLSearchParams(window.location.search).get('wb');
    if (!raw) return null;
    if (!/^[a-zA-Z0-9_-]{1,128}$/.test(raw)) return null;
    return raw;
  } catch {
    return null;
  }
}

function setUrlWorkbookParam(id: string | null) {
  try {
    const url = new URL(window.location.href);
    if (id) url.searchParams.set('wb', id);
    else url.searchParams.delete('wb');
    window.history.replaceState({}, '', url.toString());
  } catch {
    // Ignore history API issues
  }
}

export default function App() {
  const [activeView, setActiveView] = useState<AppView>('workbook');
  const [workbook, setWorkbook] = useState<ParsedWorkbook | null>(null);
  const [charts, setCharts] = useState<ChartSpec[]>([]);
  const [rules, setRules] = useState<CleaningRuleConfig[]>(DEFAULT_CLEANING_RULES);
  const [themeId, setThemeId] = useState<ExcelThemeId>('emerald');
  const [isExportOpen, setIsExportOpen] = useState(false);
  const [isLiveSyncOpen, setIsLiveSyncOpen] = useState(false);
  const [loadingError, setLoadingError] = useState<string | null>(null);
  const [toast, setToast] = useState<string | null>(null);
  const [highlightedCell, setHighlightedCell] = useState<{ rowId: string; colIndex: number } | null>(null);
  const [pinnedRowIds, setPinnedRowIds] = useState<string[]>([]);

  // Firebase Auth & Live Cloud Sync state
  const [authReady, setAuthReady] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const [authBusy, setAuthBusy] = useState(false);
  const [authError, setAuthError] = useState<string | null>(null);
  const [pendingCloudId, setPendingCloudId] = useState<string | null>(() => getInitialWorkbookIdFromUrl());
  const [cloudWorkbookId, setCloudWorkbookId] = useState<string | null>(null);
  const [cloudOwnerId, setCloudOwnerId] = useState<string | null>(null);
  const [shareMode, setShareMode] = useState<ShareMode>('private');
  const [isLocked, setIsLocked] = useState(false);
  const [isSavingCloud, setIsSavingCloud] = useState(false);
  const [cloudWorkbooks, setCloudWorkbooks] = useState<CloudWorkbookSummary[]>([]);
  const [lastEditorName, setLastEditorName] = useState<string>('');
  const [cloudLoadNotice, setCloudLoadNotice] = useState<string | null>(null);
  const [remotelyUpdatedRowIds, setRemotelyUpdatedRowIds] = useState<Set<string>>(new Set());

  // Admin Access Control & Request state
  const [accessGrants, setAccessGrants] = useState<AccessGrant[]>([]);
  const [accessRequests, setAccessRequests] = useState<AccessRequest[]>([]);
  const [myGrantRole, setMyGrantRole] = useState<AccessRole | null>(null);
  const [deniedWorkbookId, setDeniedWorkbookId] = useState<string | null>(null);
  const [myAccessRequest, setMyAccessRequest] = useState<AccessRequest | null>(null);
  const [requestNote, setRequestNote] = useState('');
  const [requestBusy, setRequestBusy] = useState(false);

  const flashTimersRef = useRef<Map<string, ReturnType<typeof setTimeout>>>(new Map());
  const cloudMetaRef = useRef<CloudWorkbookMeta | null>(null);
  const cloudRowsRef = useRef<CloudRowDoc[]>([]);
  const rulesRef = useRef<CleaningRuleConfig[]>(rules);
  rulesRef.current = rules;

  const workbookRef = useRef<ParsedWorkbook | null>(workbook);
  workbookRef.current = workbook;

  const liveChannelRef = useRef<ReturnType<typeof createLiveChannel> | null>(null);

  const isAdmin = useMemo(() => isPrimaryAdminUser(user), [user]);

  const showToast = useCallback((msg: string) => {
    setToast(msg);
  }, []);

  const flashRows = useCallback((rowIds: string[]) => {
    if (rowIds.length === 0) return;
    setRemotelyUpdatedRowIds((prev) => {
      const next = new Set(prev);
      for (const id of rowIds) next.add(id);
      return next;
    });
    for (const id of rowIds) {
      const existing = flashTimersRef.current.get(id);
      if (existing) clearTimeout(existing);
      const t = setTimeout(() => {
        flashTimersRef.current.delete(id);
        setRemotelyUpdatedRowIds((prev) => {
          if (!prev.has(id)) return prev;
          const next = new Set(prev);
          next.delete(id);
          return next;
        });
      }, 1500);
      flashTimersRef.current.set(id, t);
    }
  }, []);

  useEffect(() => {
    const timers = flashTimersRef.current;
    return () => {
      timers.forEach((t) => clearTimeout(t));
      timers.clear();
    };
  }, []);

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), 3200);
    return () => clearTimeout(t);
  }, [toast]);

  // Auth listener
  useEffect(() => {
    const unsub = onAuthStateChanged(auth, (nextUser) => {
      setUser(nextUser);
      setAuthReady(true);
      if (!isPrimaryAdminUser(nextUser)) {
        setActiveView((prev) => (prev === 'admin' ? 'workbook' : prev));
      }
    });
    return unsub;
  }, []);

  // Load cloud workbook summaries (Admin sees all; standard users see their own)
  const refreshCloudList = useCallback(async (currentUser: User) => {
    try {
      const list = isPrimaryAdminUser(currentUser)
        ? await listAllCloudWorkbooksForAdmin()
        : await listMyCloudWorkbooks(currentUser.uid);
      setCloudWorkbooks(list);
    } catch {
      // Logged by handleFirestoreError
    }
  }, []);

  useEffect(() => {
    if (!authReady || !user) {
      setCloudWorkbooks([]);
      return;
    }
    void refreshCloudList(user);
  }, [authReady, user, refreshCloudList]);

  // Initial local load: restore from localStorage or fetch attached Master Unit Tracker CSV
  useEffect(() => {
    const saved = loadPersisted();
    if (saved) {
      setWorkbook(saved.workbook);
      setCharts(saved.charts);
      setRules(saved.rules || DEFAULT_CLEANING_RULES);
      setThemeId(saved.themeId || 'emerald');
      setPinnedRowIds(Array.isArray(saved.pinnedRowIds) ? saved.pinnedRowIds : []);
      return;
    }

    let cancelled = false;
    fetch(ATTACHED_TRACKER_URL)
      .then((res) => {
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        return res.text();
      })
      .then((text) => {
        if (cancelled) return;
        const wb = buildWorkbookFromRaw(
          text,
          'Master_Unit_Tracker_-_Name_Transfer.csv',
          'unit-tracker-attached',
          DEFAULT_CLEANING_RULES,
          '₹'
        );
        setWorkbook(wb);
        setCharts(generateDefaultCharts(wb));
      })
      .catch(() => {
        if (cancelled) return;
        setLoadingError('Could not load the attached CSV file. Open Raw Input to paste or upload data.');
      });

    return () => {
      cancelled = true;
    };
  }, []);

  // Native BroadcastChannel for instant real-time updates across open tabs (local mode)
  useEffect(() => {
    const channel = createLiveChannel((msg: LiveBroadcastMessage) => {
      if (cloudWorkbookId) return;
      const current = workbookRef.current;
      if (!current || msg.datasetId !== current.datasetId) return;

      if (msg.type === 'cell_update') {
        setWorkbook((prev) => {
          if (!prev || prev.datasetId !== msg.datasetId) return prev;
          const nextRows = prev.rows.map((r) => {
            if (r.id !== msg.rowId) return r;
            const cells = [...r.cells];
            cells[msg.colIndex] = msg.value;
            return { ...r, cells };
          });
          return recalcWorkbook({ ...prev, rows: nextRows }, rulesRef.current);
        });
        flashRows([msg.rowId]);
      } else if (msg.type === 'row_add') {
        setWorkbook((prev) => {
          if (!prev || prev.datasetId !== msg.datasetId) return prev;
          if (prev.rows.some((r) => r.id === msg.row.id)) return prev;
          return recalcWorkbook({ ...prev, rows: [...prev.rows, msg.row] }, rulesRef.current);
        });
        flashRows([msg.row.id]);
      } else if (msg.type === 'row_delete') {
        setWorkbook((prev) => {
          if (!prev || prev.datasetId !== msg.datasetId) return prev;
          return recalcWorkbook(
            { ...prev, rows: prev.rows.filter((r) => r.id !== msg.rowId) },
            rulesRef.current
          );
        });
        setPinnedRowIds((prev) => prev.filter((id) => id !== msg.rowId));
      } else if (msg.type === 'row_replace') {
        setWorkbook((prev) => {
          if (!prev || prev.datasetId !== msg.datasetId) return prev;
          return recalcWorkbook(
            { ...prev, rows: prev.rows.map((r) => (r.id === msg.row.id ? msg.row : r)) },
            rulesRef.current
          );
        });
        flashRows([msg.row.id]);
      } else if (msg.type === 'meta_update') {
        setWorkbook((prev) =>
          prev && prev.datasetId === msg.datasetId
            ? { ...prev, title: msg.title, subtitle: msg.subtitle }
            : prev
        );
      } else if (msg.type === 'theme_update') {
        setThemeId(msg.themeId);
      } else if (msg.type === 'charts_update') {
        setCharts(msg.charts);
      } else if (msg.type === 'rules_update') {
        setRules(msg.rules);
        setWorkbook((prev) =>
          prev && prev.datasetId === msg.datasetId
            ? recalcWorkbook({ ...prev, rows: msg.rows }, msg.rules)
            : prev
        );
      }
    });
    liveChannelRef.current = channel;
    return () => {
      channel.close();
      liveChannelRef.current = null;
    };
  }, [cloudWorkbookId, flashRows]);

  // Persist local workspace when not attached to a live cloud workbook
  useEffect(() => {
    if (!workbook || cloudWorkbookId) return;
    try {
      const payload: PersistedState = { workbook, charts, rules, themeId, pinnedRowIds };
      localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
    } catch {
      // Ignore storage quota errors
    }
  }, [workbook, charts, rules, themeId, pinnedRowIds, cloudWorkbookId]);

  // Attach Firestore real-time listeners when user opens a cloud workbook (?wb=...)
  const activeUid = user?.uid ?? null;
  const activeEmail = user?.email ?? null;
  useEffect(() => {
    if (!authReady || !activeUid || !pendingCloudId) return;

    setCloudLoadNotice(null);
    setDeniedWorkbookId(null);
    setMyAccessRequest(null);

    if (activeEmail && !isAdmin) {
      void getMyAccessGrant(pendingCloudId, activeEmail).then((grant) => {
        setMyGrantRole(grant ? grant.role : null);
      });
    } else {
      setMyGrantRole(null);
    }

    const rebuildFromCloud = (
      meta: CloudWorkbookMeta,
      rows: CloudRowDoc[],
      changedIds: string[],
      isInitial: boolean
    ) => {
      const sheetRows = rows.map((r) => ({
        id: r.id,
        originalRowNumber: r.originalRowNumber,
        cells: r.cells,
      }));
      const base: ParsedWorkbook = {
        title: meta.title,
        subtitle: meta.subtitle,
        sourceName: meta.sourceName,
        docNotes: meta.docNotes || [],
        meta: meta.meta,
        groups: meta.groups || [],
        columns: meta.columns || [],
        rows: sheetRows,
        rawDataRows: sheetRows,
        changes: [],
        anomalies: [],
        currencySymbol: meta.currencySymbol || '$',
        rawText: '',
        datasetId: meta.datasetId || meta.id,
        updatedAt: new Date().toISOString(),
      };
      const recalc = recalcWorkbook(base, meta.rules || DEFAULT_CLEANING_RULES);
      setWorkbook(recalc);
      setCharts(meta.charts || []);
      setRules(meta.rules || DEFAULT_CLEANING_RULES);
      setThemeId(meta.themeId || 'emerald');
      setCloudWorkbookId(meta.id);
      setCloudOwnerId(meta.ownerId);
      setShareMode(meta.shareMode || 'private');
      setIsLocked(Boolean(meta.isLocked));
      if ((meta.ownerId === activeUid || isAdmin) && isInitial) {
        setPinnedRowIds(Array.isArray(meta.pinnedRowIds) ? meta.pinnedRowIds : []);
      }
      if (!isInitial && changedIds.length > 0) {
        const remoteIds = rows
          .filter((r) => changedIds.includes(r.id) && r.updatedByUid !== activeUid)
          .map((r) => r.id);
        if (remoteIds.length > 0) {
          flashRows(remoteIds);
          const actor = rows.find((r) => r.id === remoteIds[0])?.updatedByName;
          if (actor) setLastEditorName(actor);
        }
      }
    };

    const unsub = subscribeToWorkbook(
      pendingCloudId,
      (meta) => {
        if (!meta) {
          setCloudLoadNotice('That live workbook no longer exists or was removed.');
          setCloudWorkbookId(null);
          setCloudOwnerId(null);
          setIsLocked(false);
          setPendingCloudId(null);
          setUrlWorkbookParam(null);
          return;
        }
        cloudMetaRef.current = meta;
        setDeniedWorkbookId(null);
        setCloudWorkbookId(meta.id);
        setCloudOwnerId(meta.ownerId);
        setShareMode(meta.shareMode || 'private');
        setIsLocked(Boolean(meta.isLocked));
        setLastEditorName(meta.updatedByName || '');
        if (meta.ownerId === activeUid || isAdmin) {
          setPinnedRowIds(Array.isArray(meta.pinnedRowIds) ? meta.pinnedRowIds : []);
        }
        rebuildFromCloud(meta, cloudRowsRef.current, [], true);
      },
      (rows, changedIds, isInitial) => {
        cloudRowsRef.current = rows;
        const meta = cloudMetaRef.current;
        if (!meta) return;
        rebuildFromCloud(meta, rows, changedIds, isInitial);
      },
      () => {
        setCloudWorkbookId(null);
        setCloudOwnerId(null);
        setIsLocked(false);
        setDeniedWorkbookId(pendingCloudId);
        void getMyAccessRequest(pendingCloudId, activeUid).then((req) => {
          setMyAccessRequest(req);
        });
      }
    );

    return () => {
      unsub();
    };
  }, [authReady, activeUid, activeEmail, isAdmin, pendingCloudId, flashRows]);

  // Subscribe to access grants & requests when managing a cloud workbook as Admin or owner
  const isCloudManager = Boolean(
    user && cloudWorkbookId && (isAdmin || cloudOwnerId === user.uid)
  );
  useEffect(() => {
    if (!isCloudManager || !cloudWorkbookId) {
      setAccessGrants([]);
      setAccessRequests([]);
      return;
    }
    const unsubGrants = subscribeAccessGrants(cloudWorkbookId, setAccessGrants);
    const unsubReqs = subscribeAccessRequests(cloudWorkbookId, setAccessRequests);
    return () => {
      unsubGrants();
      unsubReqs();
    };
  }, [isCloudManager, cloudWorkbookId]);

  // Close modals on Escape
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (isExportOpen) setIsExportOpen(false);
        if (isLiveSyncOpen) setIsLiveSyncOpen(false);
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [isExportOpen, isLiveSyncOpen]);

  const isCloudMode = Boolean(cloudWorkbookId && user);
  const isCloudOwner = Boolean(isCloudMode && cloudOwnerId === user?.uid);
  const canEditRows =
    !isCloudMode ||
    isAdmin ||
    (!isLocked &&
      myGrantRole !== 'revoked' &&
      (isCloudOwner || shareMode === 'link_edit' || myGrantRole === 'editor'));
  const canEditMeta = !isCloudMode || isAdmin || (isCloudOwner && !isLocked);
  const readOnly = !canEditRows;
  const pendingRequestsCount = useMemo(
    () => accessRequests.filter((r) => r.status === 'pending').length,
    [accessRequests]
  );

  const theme = EXCEL_THEMES[themeId] || EXCEL_THEMES.emerald;
  const kpis = useMemo(() => (workbook ? computeKpis(workbook) : []), [workbook]);
  const previewCharts = useMemo(
    () => (workbook ? charts.slice(0, 2).map((spec) => computeChartData(workbook, spec)) : []),
    [workbook, charts]
  );

  // Auth handlers
  const handleSignIn = useCallback(async () => {
    setAuthBusy(true);
    setAuthError(null);
    try {
      await signInWithPopup(auth, googleProvider);
      showToast('Signed in with Google.');
    } catch (err) {
      const code = (err as { code?: string })?.code || '';
      if (code !== 'auth/popup-closed-by-user' && code !== 'auth/cancelled-popup-request') {
        setAuthError('Could not complete Google sign-in. Please allow popups and try again.');
      }
    } finally {
      setAuthBusy(false);
    }
  }, [showToast]);

  const handleSignOut = useCallback(async () => {
    await signOut(auth);
    setCloudWorkbookId(null);
    setCloudOwnerId(null);
    setIsLocked(false);
    setPendingCloudId(null);
    setDeniedWorkbookId(null);
    setMyGrantRole(null);
    setUrlWorkbookParam(null);
    setActiveView('workbook');
    showToast('Signed out. Working locally.');
  }, [showToast]);

  const handleGoLive = useCallback(async () => {
    if (!user || !workbook) return;
    setIsSavingCloud(true);
    try {
      const newId = await createCloudWorkbook(
        workbook,
        charts,
        rules,
        themeId,
        pinnedRowIds,
        user,
        'private',
        false
      );
      setUrlWorkbookParam(newId);
      setPendingCloudId(newId);
      await refreshCloudList(user);
      showToast('Main data published to the cloud. Access is restricted to approved people.');
    } catch {
      showToast('Could not save workbook to the cloud.');
    } finally {
      setIsSavingCloud(false);
    }
  }, [user, workbook, charts, rules, themeId, pinnedRowIds, refreshCloudList, showToast]);

  const handleChangeShareMode = useCallback(
    async (mode: ShareMode) => {
      if (!user || !cloudWorkbookId || !isCloudManager) return;
      setShareMode(mode);
      try {
        await updateCloudWorkbookMeta(cloudWorkbookId, { shareMode: mode }, user);
        await refreshCloudList(user);
        showToast(
          mode === 'private'
            ? 'Access set to approved people only.'
            : mode === 'link_edit'
              ? 'Signed-in visitors with the link can edit live.'
              : 'Signed-in visitors with the link can view live.'
        );
      } catch {
        showToast('Could not update access policy.');
      }
    },
    [user, cloudWorkbookId, isCloudManager, refreshCloudList, showToast]
  );

  const handleToggleLock = useCallback(async () => {
    if (!user || !cloudWorkbookId || !isAdmin) return;
    const nextLocked = !isLocked;
    setIsLocked(nextLocked);
    try {
      await updateCloudWorkbookMeta(cloudWorkbookId, { isLocked: nextLocked }, user);
      await refreshCloudList(user);
      showToast(
        nextLocked
          ? 'Main data locked. Only admin can edit.'
          : 'Main data unlocked for approved editors.'
      );
    } catch {
      setIsLocked(!nextLocked);
      showToast('Could not update lock setting.');
    }
  }, [user, cloudWorkbookId, isAdmin, isLocked, refreshCloudList, showToast]);

  const handleGrantAccess = useCallback(
    async (email: string, role: AccessRole, displayName: string) => {
      if (!user || !cloudWorkbookId || !isCloudManager) return;
      await grantOrUpdateWorkbookAccess(cloudWorkbookId, email, role, displayName, user);
      showToast(
        role === 'revoked'
          ? `Blocked ${email} from accessing this workbook.`
          : `Set ${email} as ${role}.`
      );
    },
    [user, cloudWorkbookId, isCloudManager, showToast]
  );

  const handleDeleteAccess = useCallback(
    async (email: string) => {
      if (!cloudWorkbookId || !isCloudManager) return;
      try {
        await deleteWorkbookAccess(cloudWorkbookId, email);
        showToast(`Removed ${email} from access list.`);
      } catch {
        showToast('Could not remove access entry.');
      }
    },
    [cloudWorkbookId, isCloudManager, showToast]
  );

  const handleResolveRequest = useCallback(
    async (req: AccessRequest, decision: 'viewer' | 'editor' | 'denied') => {
      if (!user || !cloudWorkbookId || !isCloudManager) return;
      try {
        await resolveAccessRequest(cloudWorkbookId, req, decision, user);
        showToast(
          decision === 'denied'
            ? `Denied request from ${req.requesterEmail}.`
            : `Approved ${req.requesterEmail} as ${decision}.`
        );
      } catch {
        showToast('Could not update access request.');
      }
    },
    [user, cloudWorkbookId, isCloudManager, showToast]
  );

  const handleSubmitAccessRequest = useCallback(async () => {
    if (!user || !deniedWorkbookId) return;
    setRequestBusy(true);
    try {
      await submitAccessRequest(deniedWorkbookId, requestNote, user);
      const updated = await getMyAccessRequest(deniedWorkbookId, user.uid);
      setMyAccessRequest(updated);
      setRequestNote('');
      showToast('Access request sent to the administrator.');
    } catch {
      showToast('Could not send access request.');
    } finally {
      setRequestBusy(false);
    }
  }, [user, deniedWorkbookId, requestNote, showToast]);

  const handleOpenCloudWorkbook = useCallback((id: string) => {
    cloudMetaRef.current = null;
    cloudRowsRef.current = [];
    setDeniedWorkbookId(null);
    setUrlWorkbookParam(id);
    setPendingCloudId(id);
    setIsLiveSyncOpen(false);
    setActiveView('workbook');
  }, []);

  const handleDeleteCloudWorkbook = useCallback(
    async (id: string) => {
      if (!user) return;
      try {
        const rowIds = id === cloudWorkbookId ? cloudRowsRef.current.map((r) => r.id) : [];
        await deleteCloudWorkbook(id, rowIds);
        if (id === cloudWorkbookId) {
          setCloudWorkbookId(null);
          setCloudOwnerId(null);
          setIsLocked(false);
          setPendingCloudId(null);
          setUrlWorkbookParam(null);
        }
        await refreshCloudList(user);
        showToast('Deleted cloud workbook.');
      } catch {
        showToast('Could not delete cloud workbook.');
      }
    },
    [user, cloudWorkbookId, refreshCloudList, showToast]
  );

  const handleLeaveCloudWorkbook = useCallback(() => {
    setCloudWorkbookId(null);
    setCloudOwnerId(null);
    setIsLocked(false);
    setPendingCloudId(null);
    setDeniedWorkbookId(null);
    setMyGrantRole(null);
    setUrlWorkbookParam(null);
    setIsLiveSyncOpen(false);
    showToast('Switched to a local copy of this workbook.');
  }, [showToast]);

  // Workbook mutators with optimistic updates + Firestore delta sync / BroadcastChannel
  const handleUpdateCell = useCallback(
    (rowId: string, colIndex: number, value: string) => {
      if (!canEditRows) return;
      const current = workbookRef.current;
      if (!current) return;
      const targetIdx = current.rows.findIndex((r) => r.id === rowId);
      if (targetIdx === -1) return;
      const targetRow = current.rows[targetIdx];
      if ((targetRow.cells[colIndex] ?? '') === value) return;

      const nextCells = [...targetRow.cells];
      nextCells[colIndex] = value;
      const nextRow = { ...targetRow, cells: nextCells };
      const updatedRows = current.rows.map((r) => (r.id === rowId ? nextRow : r));
      const nextWb = recalcWorkbook({ ...current, rows: updatedRows }, rules);
      setWorkbook(nextWb);

      if (isCloudMode && cloudWorkbookId && user) {
        const recalcRow = nextWb.rows.find((r) => r.id === rowId) || nextRow;
        void updateCloudRow(cloudWorkbookId, recalcRow, targetIdx, user);
      } else {
        liveChannelRef.current?.post({
          type: 'cell_update',
          datasetId: current.datasetId,
          rowId,
          colIndex,
          value,
        });
      }
    },
    [canEditRows, rules, isCloudMode, cloudWorkbookId, user]
  );

  const handleAddRow = useCallback(() => {
    if (!canEditRows) return;
    const current = workbookRef.current;
    if (!current) return;
    const newCells = current.columns.map((col) => (col.type === 'status' ? 'Pending' : ''));
    const newRow = {
      id: sanitizeFirestoreId(`row-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`),
      originalRowNumber: current.rows.length + 1,
      cells: newCells,
    };
    const nextWb = recalcWorkbook({ ...current, rows: [...current.rows, newRow] }, rules);
    setWorkbook(nextWb);

    if (isCloudMode && cloudWorkbookId && cloudOwnerId && user) {
      const recalcRow = nextWb.rows.find((r) => r.id === newRow.id) || newRow;
      void createCloudRow(cloudWorkbookId, cloudOwnerId, recalcRow, nextWb.rows.length - 1, user);
    } else {
      liveChannelRef.current?.post({
        type: 'row_add',
        datasetId: current.datasetId,
        row: newRow,
      });
    }
    showToast('Added a new row to the workbook.');
  }, [canEditRows, rules, isCloudMode, cloudWorkbookId, cloudOwnerId, user, showToast]);

  const handleDeleteRow = useCallback(
    (rowId: string) => {
      if (!canEditRows) return;
      const current = workbookRef.current;
      if (!current) return;
      const filtered = current.rows.filter((r) => r.id !== rowId);
      setWorkbook(recalcWorkbook({ ...current, rows: filtered }, rules));
      setPinnedRowIds((prev) => prev.filter((id) => id !== rowId));

      if (isCloudMode && cloudWorkbookId) {
        void deleteCloudRow(cloudWorkbookId, rowId);
      } else {
        liveChannelRef.current?.post({
          type: 'row_delete',
          datasetId: current.datasetId,
          rowId,
        });
      }
      showToast('Row removed and totals recalculated.');
    },
    [canEditRows, rules, isCloudMode, cloudWorkbookId, showToast]
  );

  const handleTogglePinRow = useCallback(
    (rowId: string) => {
      setPinnedRowIds((prev) => {
        const exists = prev.includes(rowId);
        const next = exists ? prev.filter((id) => id !== rowId) : [...prev, rowId];
        if (canEditMeta && isCloudMode && cloudWorkbookId && user) {
          void updateCloudWorkbookMeta(cloudWorkbookId, { pinnedRowIds: next }, user);
        }
        return next;
      });
    },
    [canEditMeta, isCloudMode, cloudWorkbookId, user]
  );

  const handleClearPinnedRows = useCallback(() => {
    setPinnedRowIds([]);
    if (canEditMeta && isCloudMode && cloudWorkbookId && user) {
      void updateCloudWorkbookMeta(cloudWorkbookId, { pinnedRowIds: [] }, user);
    }
  }, [canEditMeta, isCloudMode, cloudWorkbookId, user]);

  const handleChangeTheme = useCallback(
    (nextTheme: ExcelThemeId) => {
      setThemeId(nextTheme);
      const current = workbookRef.current;
      if (canEditMeta && isCloudMode && cloudWorkbookId && user) {
        void updateCloudWorkbookMeta(cloudWorkbookId, { themeId: nextTheme }, user);
      } else if (current && !isCloudMode) {
        liveChannelRef.current?.post({
          type: 'theme_update',
          datasetId: current.datasetId,
          themeId: nextTheme,
        });
      }
    },
    [canEditMeta, isCloudMode, cloudWorkbookId, user]
  );

  const handleUpdateMeta = useCallback(
    (title: string, subtitle: string) => {
      if (!canEditMeta) return;
      const current = workbookRef.current;
      if (!current) return;
      if (current.title === title && current.subtitle === subtitle) return;
      setWorkbook((prev) => (prev ? { ...prev, title, subtitle } : prev));
      if (isCloudMode && cloudWorkbookId && user) {
        void updateCloudWorkbookMeta(cloudWorkbookId, { title, subtitle }, user);
      } else {
        liveChannelRef.current?.post({
          type: 'meta_update',
          datasetId: current.datasetId,
          title,
          subtitle,
        });
      }
    },
    [canEditMeta, isCloudMode, cloudWorkbookId, user]
  );

  const handleToggleRule = useCallback(
    (id: CleaningRuleId) => {
      if (!canEditMeta) return;
      setRules((prevRules) => {
        const nextRules = prevRules.map((r) => (r.id === id ? { ...r, enabled: !r.enabled } : r));
        const current = workbookRef.current;
        if (current) {
          const nextWb = recomputeCleaningFromRaw(current, nextRules);
          setWorkbook(nextWb);
          if (isCloudMode && cloudWorkbookId && cloudOwnerId && user) {
            void updateCloudWorkbookMeta(cloudWorkbookId, { rules: nextRules }, user);
            void replaceCloudRows(
              cloudWorkbookId,
              cloudOwnerId,
              current.rows.map((r) => r.id),
              nextWb.rows,
              user
            );
          } else {
            liveChannelRef.current?.post({
              type: 'rules_update',
              datasetId: current.datasetId,
              rules: nextRules,
              rows: nextWb.rows,
            });
          }
        }
        return nextRules;
      });
    },
    [canEditMeta, isCloudMode, cloudWorkbookId, cloudOwnerId, user]
  );

  const handleApplyFix = useCallback(
    (fix: AnomalyFix) => {
      if (!canEditRows) return;
      const current = workbookRef.current;
      if (!current) return;
      const idx = current.rows.findIndex((r) => r.id === fix.targetRowId);
      if (idx === -1) return;
      const nextRows = current.rows.map((row) => {
        if (row.id !== fix.targetRowId) return row;
        const nextCells = [...row.cells];
        nextCells[fix.targetColIndex] = fix.newValue;
        if (fix.type === 'move_cell' && fix.secondaryColIndex !== undefined && fix.secondaryValue !== undefined) {
          nextCells[fix.secondaryColIndex] = fix.secondaryValue;
        }
        return { ...row, cells: nextCells };
      });
      const nextWb = recalcWorkbook({ ...current, rows: nextRows }, rules);
      setWorkbook(nextWb);
      const updatedRow = nextWb.rows[idx];

      if (isCloudMode && cloudWorkbookId && user && updatedRow) {
        void updateCloudRow(cloudWorkbookId, updatedRow, idx, user);
      } else if (updatedRow) {
        liveChannelRef.current?.post({
          type: 'row_replace',
          datasetId: current.datasetId,
          row: updatedRow,
        });
      }
      showToast(`Applied fix: ${fix.label}`);
    },
    [canEditRows, rules, isCloudMode, cloudWorkbookId, user, showToast]
  );

  const handleJumpToCell = useCallback((rowId: string, colIndex: number) => {
    setHighlightedCell({ rowId, colIndex });
    setActiveView('workbook');
  }, []);

  const handleGenerateFromRaw = useCallback(
    (rawText: string, sourceName: string, datasetId: string, currencyOverride?: string) => {
      const wb = buildWorkbookFromRaw(rawText, sourceName, datasetId, rules, currencyOverride);
      const defaultCharts = generateDefaultCharts(wb);
      if (cloudWorkbookId) {
        setCloudWorkbookId(null);
        setCloudOwnerId(null);
        setIsLocked(false);
        setPendingCloudId(null);
        setUrlWorkbookParam(null);
      }
      setWorkbook(wb);
      setCharts(defaultCharts);
      setPinnedRowIds([]);
      setActiveView('workbook');
      showToast(`Formatted ${wb.rows.length} rows and generated ${defaultCharts.length} charts.`);
    },
    [rules, cloudWorkbookId, showToast]
  );

  const handleLoadSample = useCallback(
    async (sample: SampleDataset) => {
      try {
        let text = sample.rawText || '';
        if (sample.assetUrl) {
          const res = await fetch(sample.assetUrl);
          if (!res.ok) throw new Error('Failed to load asset');
          text = await res.text();
        }
        handleGenerateFromRaw(text, sample.name, sample.id, sample.currencySymbol);
      } catch {
        showToast('Could not load that sample dataset.');
      }
    },
    [handleGenerateFromRaw, showToast]
  );

  const handleUpdateCharts = useCallback(
    (nextCharts: ChartSpec[]) => {
      setCharts(nextCharts);
      const current = workbookRef.current;
      if (canEditMeta && isCloudMode && cloudWorkbookId && user) {
        void updateCloudWorkbookMeta(cloudWorkbookId, { charts: nextCharts }, user);
      } else if (current && !isCloudMode) {
        liveChannelRef.current?.post({
          type: 'charts_update',
          datasetId: current.datasetId,
          charts: nextCharts,
        });
      }
    },
    [canEditMeta, isCloudMode, cloudWorkbookId, user]
  );

  const handleExportXlsx = useCallback(
    async (options: ExportOptions) => {
      if (!workbook) return;
      const bytes = await generateXlsxBytes(workbook, charts, options);
      triggerDownload(
        bytes,
        options.fileName,
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      handleChangeTheme(options.themeId);
      showToast(`Exported ${options.fileName} with live formulas and charts.`);
    },
    [workbook, charts, handleChangeTheme, showToast]
  );

  const handleExportCsv = useCallback(
    (fileName: string) => {
      if (!workbook) return;
      triggerDownload(workbookToCsv(workbook), fileName, 'text/csv;charset=utf-8;');
      showToast(`Exported clean CSV as ${fileName}.`);
    },
    [workbook, showToast]
  );

  const handleExportJson = useCallback(
    (fileName: string) => {
      if (!workbook) return;
      triggerDownload(workbookToJson(workbook), fileName, 'application/json;charset=utf-8;');
      showToast(`Exported JSON as ${fileName}.`);
    },
    [workbook, showToast]
  );

  const liveCaption = isCloudMode
    ? isLocked && !isAdmin
      ? 'Main data locked by admin — viewing in read-only mode.'
      : isLocked && isAdmin
        ? 'Locked for collaborators · Admin can still edit live.'
        : readOnly
          ? `Live view-only sync${lastEditorName ? ` · Last updated by ${lastEditorName}` : ''}`
          : `Live cloud sync active${lastEditorName ? ` · Last updated by ${lastEditorName}` : ''}`
    : 'Live across open browser tabs · Click Live Sync to publish and control access.';

  if (loadingError && !workbook) {
    return (
      <div className="min-h-screen bg-[#F4F6F8] flex items-center justify-center p-6">
        <div className="bg-white border border-slate-200 rounded-lg p-6 max-w-md text-center space-y-3">
          <h1 className="font-display text-lg font-bold text-slate-900">Unable to Load Data</h1>
          <p className="text-sm text-slate-600">{loadingError}</p>
        </div>
      </div>
    );
  }

  if (!workbook) {
    return (
      <div className="min-h-screen bg-[#F4F6F8] flex flex-col">
        <div className="h-14 bg-white border-b border-slate-200" />
        <main className="max-w-[1440px] w-full mx-auto px-4 sm:px-6 py-6 space-y-4">
          <div className="h-20 bg-white border border-slate-200 rounded-lg animate-pulse" />
          <div className="h-[460px] bg-white border border-slate-200 rounded-lg animate-pulse" />
        </main>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-[#F4F6F8] flex flex-col">
      <TopNav
        activeView={activeView}
        onSelectView={setActiveView}
        onOpenExport={() => setIsExportOpen(true)}
        onOpenLiveSync={() => setIsLiveSyncOpen(true)}
        isLiveCloud={isCloudMode}
        isSignedIn={Boolean(user)}
        isAdmin={isAdmin}
        pendingRequestsCount={pendingRequestsCount}
        anomalyCount={workbook.anomalies.length}
        accentColor={theme.accent}
      />

      <main className="flex-1 max-w-[1440px] w-full mx-auto px-4 sm:px-6 py-5 sm:py-6 space-y-5">
        {/* Prompt to sign in when opening a shared ?wb= link while signed out */}
        {authReady && pendingCloudId && !user && (
          <div className="bg-white border border-slate-200 rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3">
            <div className="flex items-center gap-2.5 text-sm text-slate-700">
              <Cloud className="w-4 h-4 text-slate-500 shrink-0" aria-hidden="true" />
              <span>Sign in with Google to open this shared live workbook.</span>
            </div>
            <button
              type="button"
              onClick={() => void handleSignIn()}
              disabled={authBusy}
              className="px-3.5 py-1.5 text-xs font-medium text-white rounded-md hover:opacity-90 disabled:opacity-60 cursor-pointer whitespace-nowrap shrink-0"
              style={{ backgroundColor: theme.accent }}
            >
              {authBusy ? 'Signing in...' : 'Sign in with Google'}
            </button>
          </div>
        )}

        {/* Access Restricted / Request Access screen for denied ?wb= links */}
        {deniedWorkbookId && user && (
          <div className="bg-white border border-slate-200 rounded-lg p-6 max-w-lg mx-auto my-8 space-y-4">
            <div className="flex items-center gap-2.5">
              <Shield className="w-5 h-5 text-slate-700 shrink-0" aria-hidden="true" />
              <div>
                <h1 className="font-display text-base font-bold text-slate-900">
                  Access Restricted
                </h1>
                <p className="text-xs text-slate-500">
                  Signed in as {user.email}
                </p>
              </div>
            </div>

            {myAccessRequest?.status === 'pending' ? (
              <div className="p-3.5 bg-amber-50 border border-amber-200 rounded-md text-xs text-amber-900 space-y-1">
                <div className="font-semibold">Request pending approval</div>
                <p>The administrator will review your request shortly.</p>
              </div>
            ) : myAccessRequest?.status === 'denied' ? (
              <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-md text-xs text-slate-700 space-y-1">
                <div className="font-semibold">Request was denied</div>
                <p>Contact the administrator if you still need access.</p>
              </div>
            ) : (
              <div className="space-y-3">
                <p className="text-xs text-slate-600 leading-relaxed">
                  You do not currently have permission to view this main data workbook. Request
                  access below and the administrator can approve you as a Viewer or Editor.
                </p>
                <textarea
                  rows={2}
                  value={requestNote}
                  onChange={(e) => setRequestNote(e.target.value)}
                  placeholder="Optional note for the administrator..."
                  maxLength={300}
                  className="w-full px-3 py-2 text-xs bg-slate-50 border border-slate-200 rounded-md text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600/30"
                />
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => void handleSubmitAccessRequest()}
                    disabled={requestBusy}
                    className="px-4 py-2 text-xs font-medium text-white rounded-md hover:opacity-90 disabled:opacity-60 cursor-pointer"
                    style={{ backgroundColor: theme.accent }}
                  >
                    {requestBusy ? 'Sending...' : 'Request Access'}
                  </button>
                  <button
                    type="button"
                    onClick={handleLeaveCloudWorkbook}
                    className="px-3 py-2 text-xs font-medium text-slate-600 hover:text-slate-900 cursor-pointer"
                  >
                    Back to local workspace
                  </button>
                </div>
              </div>
            )}
          </div>
        )}

        {cloudLoadNotice && (
          <div className="bg-amber-50 border border-amber-200 rounded-lg px-4 py-2.5 flex items-center justify-between gap-3 text-xs text-amber-900">
            <span>{cloudLoadNotice}</span>
            <button
              type="button"
              onClick={() => setCloudLoadNotice(null)}
              className="font-medium underline cursor-pointer shrink-0"
            >
              Dismiss
            </button>
          </div>
        )}

        {/* Quiet lock banner when main data is locked by admin */}
        {isCloudMode && isLocked && activeView === 'workbook' && (
          <div className="bg-amber-50 border border-amber-200 rounded-lg px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950">
            <div className="flex items-center gap-2">
              <Lock className="w-3.5 h-3.5 text-amber-700 shrink-0" aria-hidden="true" />
              <span>
                {isAdmin
                  ? 'Main data is locked for collaborators. You can still edit as administrator.'
                  : 'Main data is locked by the administrator. Viewing in read-only mode.'}
              </span>
            </div>
            {isAdmin && (
              <button
                type="button"
                onClick={() => void handleToggleLock()}
                className="font-semibold underline underline-offset-2 cursor-pointer"
              >
                Unlock
              </button>
            )}
          </div>
        )}

        {!deniedWorkbookId && activeView === 'workbook' && (
          <>
            <KpiStrip metrics={kpis} theme={theme} />
            <SpreadsheetGrid
              workbook={workbook}
              theme={theme}
              onChangeTheme={handleChangeTheme}
              onUpdateCell={handleUpdateCell}
              onAddRow={handleAddRow}
              onDeleteRow={handleDeleteRow}
              onUpdateMeta={handleUpdateMeta}
              onJumpToHealth={() => setActiveView('health')}
              highlightedCell={highlightedCell}
              onClearHighlight={() => setHighlightedCell(null)}
              pinnedRowIds={pinnedRowIds}
              onTogglePinRow={handleTogglePinRow}
              onClearPinnedRows={handleClearPinnedRows}
              readOnly={readOnly}
              canEditMeta={canEditMeta}
              remotelyUpdatedRowIds={remotelyUpdatedRowIds}
              liveCaption={liveCaption}
            />

            {/* Quick Dynamic Chart Preview beneath the workbook */}
            {previewCharts.length > 0 && (
              <section aria-label="Chart preview" className="space-y-3 pt-2">
                <div className="flex items-center justify-between gap-3">
                  <h2 className="font-display text-base font-semibold text-slate-900">
                    Dynamic Chart Preview
                  </h2>
                  <button
                    type="button"
                    onClick={() => setActiveView('charts')}
                    className="inline-flex items-center gap-1 text-xs font-medium hover:underline cursor-pointer"
                    style={{ color: theme.accent }}
                  >
                    <span>Open all {charts.length} charts</span>
                    <ArrowRight className="w-3.5 h-3.5" aria-hidden="true" />
                  </button>
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
                  {previewCharts.map((cc) => {
                    const isStacked = cc.spec.kind === 'stacked-bar';
                    const statusPalette: Record<string, string> = {
                      Done: '#16A34A',
                      'In Progress': '#D97706',
                      Pending: '#CBD5E1',
                      'Not Needed': '#64748B',
                    };
                    return (
                      <div
                        key={cc.spec.id}
                        className="bg-white border border-slate-200 rounded-lg p-4 min-w-0"
                      >
                        <div className="mb-3">
                          <h3 className="font-display text-sm font-semibold text-slate-900 truncate">
                            {cc.spec.title}
                          </h3>
                          {cc.spec.subtitle && (
                            <p className="text-xs text-slate-500 truncate">{cc.spec.subtitle}</p>
                          )}
                        </div>
                        <div className="h-[220px] w-full">
                          <ResponsiveContainer width="100%" height="100%">
                            <BarChart data={cc.data} margin={{ top: 4, right: 12, left: 0, bottom: 16 }}>
                              <XAxis dataKey="name" tick={{ fontSize: 10, fill: '#475569' }} />
                              <YAxis tick={{ fontSize: 10, fill: '#64748B' }} />
                              <Tooltip
                                contentStyle={{
                                  borderRadius: 6,
                                  border: '1px solid #E2E8F0',
                                  fontSize: 12,
                                }}
                              />
                              {cc.seriesKeys.map((key, idx) => (
                                <Bar
                                  key={key}
                                  dataKey={key}
                                  stackId={isStacked ? 'stack' : undefined}
                                  fill={
                                    cc.spec.metric === 'status-breakdown' && statusPalette[key]
                                      ? statusPalette[key]
                                      : theme.chartColors[idx % theme.chartColors.length]
                                  }
                                  radius={isStacked ? [0, 0, 0, 0] : [3, 3, 0, 0]}
                                  isAnimationActive={false}
                                >
                                  {cc.data.map((_, di) => (
                                    <Cell
                                      key={di}
                                      fill={
                                        cc.spec.metric === 'status-breakdown' && statusPalette[key]
                                          ? statusPalette[key]
                                          : theme.chartColors[idx % theme.chartColors.length]
                                      }
                                    />
                                  ))}
                                </Bar>
                              ))}
                            </BarChart>
                          </ResponsiveContainer>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </section>
            )}
          </>
        )}

        {!deniedWorkbookId && activeView === 'charts' && (
          <ChartsWorkspace
            workbook={workbook}
            charts={charts}
            theme={theme}
            onAddChart={(c) => {
              handleUpdateCharts([c, ...charts]);
              showToast(`Added chart "${c.title}".`);
            }}
            onDeleteChart={(id) => {
              handleUpdateCharts(charts.filter((c) => c.id !== id));
              showToast('Chart removed.');
            }}
            onToggleExport={(id) =>
              handleUpdateCharts(
                charts.map((c) => (c.id === id ? { ...c, includeInExport: !c.includeInExport } : c))
              )
            }
          />
        )}

        {!deniedWorkbookId && activeView === 'health' && (
          <DataHealthView
            workbook={workbook}
            rules={rules}
            theme={theme}
            onToggleRule={handleToggleRule}
            onApplyFix={handleApplyFix}
            onJumpToCell={handleJumpToCell}
          />
        )}

        {!deniedWorkbookId && activeView === 'input' && (
          <RawInputView
            currentWorkbook={workbook}
            theme={theme}
            onGenerateFromRaw={handleGenerateFromRaw}
            onLoadSample={(s) => void handleLoadSample(s)}
          />
        )}

        {isAdmin && activeView === 'admin' && (
          <AdminPanel
            user={user}
            theme={theme}
            cloudWorkbookId={cloudWorkbookId}
            activeWorkbookTitle={workbook.title}
            shareMode={shareMode}
            isLocked={isLocked}
            isSavingCloud={isSavingCloud}
            allWorkbooks={cloudWorkbooks}
            grants={accessGrants}
            requests={accessRequests}
            onGoLive={() => void handleGoLive()}
            onChangeShareMode={(m) => void handleChangeShareMode(m)}
            onToggleLock={() => void handleToggleLock()}
            onGrantAccess={handleGrantAccess}
            onDeleteAccess={handleDeleteAccess}
            onResolveRequest={handleResolveRequest}
            onOpenWorkbook={handleOpenCloudWorkbook}
            onDeleteWorkbook={(id) => void handleDeleteCloudWorkbook(id)}
          />
        )}
      </main>

      <ExportModal
        isOpen={isExportOpen}
        onClose={() => setIsExportOpen(false)}
        workbook={workbook}
        charts={charts}
        themeId={themeId}
        onExportXlsx={handleExportXlsx}
        onExportCsv={handleExportCsv}
        onExportJson={handleExportJson}
      />

      <LiveSyncModal
        isOpen={isLiveSyncOpen}
        onClose={() => setIsLiveSyncOpen(false)}
        user={user}
        authBusy={authBusy}
        authError={authError}
        onSignIn={() => void handleSignIn()}
        onSignOut={() => void handleSignOut()}
        cloudWorkbookId={cloudWorkbookId}
        cloudOwnerId={cloudOwnerId}
        shareMode={shareMode}
        isSavingCloud={isSavingCloud}
        isAdmin={isAdmin}
        cloudWorkbooks={cloudWorkbooks}
        onGoLive={() => void handleGoLive()}
        onChangeShareMode={(m) => void handleChangeShareMode(m)}
        onOpenCloudWorkbook={handleOpenCloudWorkbook}
        onDeleteCloudWorkbook={(id) => void handleDeleteCloudWorkbook(id)}
        onLeaveCloudWorkbook={handleLeaveCloudWorkbook}
        onOpenAdmin={() => setActiveView('admin')}
        accentColor={theme.accent}
      />

      {/* Quiet Toast Feedback */}
      {toast && (
        <div
          role="status"
          aria-live="polite"
          className="fixed bottom-5 right-5 z-50 flex items-center gap-2 px-4 py-2.5 bg-slate-900 text-white text-xs font-medium rounded-md shadow-lg"
        >
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" aria-hidden="true" />
          <span>{toast}</span>
        </div>
      )}
    </div>
  );
}
