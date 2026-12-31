import type { User } from 'firebase/auth';
import {
  Timestamp,
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  limit,
  onSnapshot,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
  writeBatch,
  type Unsubscribe,
} from 'firebase/firestore';
import type {
  ChartSpec,
  CleaningRuleConfig,
  ExcelThemeId,
  ParsedWorkbook,
  RawDetectionMeta,
  SheetColumn,
  SheetGroup,
  SheetRow,
} from '../types/sheet';
import { OperationType, db, handleFirestoreError } from '../firebase';

export const PRIMARY_ADMIN_EMAIL = 'nptpp0217@gmail.com';

export type ShareMode = 'private' | 'link_view' | 'link_edit';
export type AccessRole = 'viewer' | 'editor' | 'revoked';
export type AccessRequestStatus = 'pending' | 'approved' | 'denied';

const EMAIL_REGEX = /^[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$/;

export function isPrimaryAdminUser(user: User | null | undefined): boolean {
  if (!user || !user.email || !user.emailVerified) return false;
  return user.email.trim().toLowerCase() === PRIMARY_ADMIN_EMAIL;
}

export function normalizeEmail(raw: string): string {
  return String(raw ?? '').trim().toLowerCase();
}

export function isValidEmailAddress(raw: string): boolean {
  const email = normalizeEmail(raw);
  return email.length >= 3 && email.length <= 160 && EMAIL_REGEX.test(email);
}

export interface CloudWorkbookMeta {
  id: string;
  ownerId: string;
  title: string;
  subtitle: string;
  sourceName: string;
  datasetId: string;
  currencySymbol: string;
  themeId: ExcelThemeId;
  shareMode: ShareMode;
  isLocked?: boolean;
  docNotes: string[];
  pinnedRowIds: string[];
  groups: SheetGroup[];
  columns: SheetColumn[];
  charts: ChartSpec[];
  rules: CleaningRuleConfig[];
  meta: RawDetectionMeta;
  createdAt?: Timestamp | null;
  updatedAt?: Timestamp | null;
  updatedByUid: string;
  updatedByName: string;
}

export interface CloudWorkbookSummary {
  id: string;
  ownerId: string;
  title: string;
  sourceName: string;
  shareMode: ShareMode;
  isLocked: boolean;
  columnCount: number;
  updatedAtMs: number;
  updatedByName: string;
}

export interface CloudRowDoc {
  id: string;
  ownerId: string;
  order: number;
  originalRowNumber: number;
  cells: string[];
  updatedByUid: string;
  updatedByName: string;
  updatedAtMs: number;
}

export interface AccessGrant {
  email: string;
  role: AccessRole;
  displayName: string;
  grantedByUid: string;
  updatedAtMs: number;
}

export interface AccessRequest {
  requesterUid: string;
  requesterEmail: string;
  requesterName: string;
  note: string;
  status: AccessRequestStatus;
  updatedAtMs: number;
}

export function sanitizeFirestoreId(raw: string): string {
  const cleaned = raw.replace(/[^a-zA-Z0-9_-]/g, '-').slice(0, 128);
  return cleaned || `id-${Date.now()}`;
}

export function generateWorkbookId(): string {
  const rand =
    typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
      ? crypto.randomUUID().replace(/-/g, '')
      : `${Date.now()}-${Math.random().toString(36).slice(2, 12)}`;
  return `wb-${rand.slice(0, 24)}`;
}

function clampString(value: string, maxLen: number): string {
  return String(value ?? '').slice(0, maxLen);
}

function stripUndefined<T>(input: T): T {
  if (Array.isArray(input)) {
    return input.map((item) => stripUndefined(item)) as unknown as T;
  }
  if (input && typeof input === 'object') {
    if (input instanceof Timestamp) return input;
    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(input as Record<string, unknown>)) {
      if (v !== undefined) {
        out[k] = stripUndefined(v);
      }
    }
    return out as T;
  }
  return input;
}

function getActorName(user: User): string {
  return clampString(user.displayName || user.email?.split('@')[0] || 'Collaborator', 120);
}

function sanitizeMeta(meta: RawDetectionMeta): Record<string, unknown> {
  return stripUndefined({
    sourceName: clampString(meta.sourceName, 200),
    delimiter: clampString(meta.delimiter || ',', 8),
    totalRawRows: Math.max(0, Math.min(100000, Number(meta.totalRawRows) || 0)),
    titleRowsSkipped: (meta.titleRowsSkipped || []).slice(0, 10).map((s) => clampString(s, 300)),
    docNoteRowIndex: meta.docNoteRowIndex ?? null,
    groupHeaderRowIndex: meta.groupHeaderRowIndex ?? null,
    headerRowIndex: Math.max(0, Math.min(1000, Number(meta.headerRowIndex) || 0)),
    summaryFooterExtracted: meta.summaryFooterExtracted
      ? meta.summaryFooterExtracted.slice(0, 80).map((s) => clampString(s, 300))
      : null,
    isServiceChecklist: Boolean(meta.isServiceChecklist),
    detectedCurrency: clampString(meta.detectedCurrency || '$', 10),
  });
}

function buildWorkbookPayload(
  workbook: ParsedWorkbook,
  charts: ChartSpec[],
  rules: CleaningRuleConfig[],
  themeId: ExcelThemeId,
  pinnedRowIds: string[],
  shareMode: ShareMode,
  isLocked: boolean,
  ownerId: string,
  user: User,
  includeCreatedAt: boolean
) {
  const base: Record<string, unknown> = {
    ownerId: sanitizeFirestoreId(ownerId),
    title: clampString(workbook.title || 'Untitled Workbook', 200),
    subtitle: clampString(workbook.subtitle || '', 500),
    sourceName: clampString(workbook.sourceName || '', 200),
    datasetId: sanitizeFirestoreId(workbook.datasetId || 'dataset'),
    currencySymbol: clampString(workbook.currencySymbol || '$', 10),
    themeId,
    shareMode,
    isLocked: Boolean(isLocked),
    docNotes: (workbook.docNotes || []).slice(0, 20).map((s) => clampString(s, 500)),
    pinnedRowIds: (pinnedRowIds || []).slice(0, 50).map((s) => sanitizeFirestoreId(s)),
    groups: stripUndefined((workbook.groups || []).slice(0, 30)),
    columns: stripUndefined((workbook.columns || []).slice(0, 80)),
    charts: stripUndefined((charts || []).slice(0, 30)),
    rules: stripUndefined((rules || []).slice(0, 20)),
    meta: sanitizeMeta(workbook.meta),
    updatedAt: serverTimestamp(),
    updatedByUid: sanitizeFirestoreId(user.uid),
    updatedByName: getActorName(user),
  };
  if (includeCreatedAt) {
    base.createdAt = serverTimestamp();
  }
  return base;
}

function buildRowPayload(
  ownerId: string,
  row: SheetRow,
  order: number,
  user: User,
  includeCreatedAt: boolean
) {
  const base: Record<string, unknown> = {
    ownerId: sanitizeFirestoreId(ownerId),
    order: Math.max(0, Math.min(100000, Math.round(order))),
    originalRowNumber: Math.max(0, Math.min(100000, Math.round(row.originalRowNumber || order + 1))),
    cells: (row.cells || []).slice(0, 80).map((c) => clampString(c ?? '', 2000)),
    updatedAt: serverTimestamp(),
    updatedByUid: sanitizeFirestoreId(user.uid),
    updatedByName: getActorName(user),
  };
  if (includeCreatedAt) {
    base.createdAt = serverTimestamp();
  }
  return base;
}

function mapSummary(id: string, data: Partial<CloudWorkbookMeta>): CloudWorkbookSummary {
  return {
    id,
    ownerId: String(data.ownerId || ''),
    title: data.title || 'Untitled Workbook',
    sourceName: data.sourceName || '',
    shareMode: (data.shareMode as ShareMode) || 'private',
    isLocked: Boolean(data.isLocked),
    columnCount: Array.isArray(data.columns) ? data.columns.length : 0,
    updatedAtMs: data.updatedAt instanceof Timestamp ? data.updatedAt.toMillis() : 0,
    updatedByName: data.updatedByName || '',
  };
}

export async function createCloudWorkbook(
  workbook: ParsedWorkbook,
  charts: ChartSpec[],
  rules: CleaningRuleConfig[],
  themeId: ExcelThemeId,
  pinnedRowIds: string[],
  user: User,
  shareMode: ShareMode = 'private',
  isLocked = false
): Promise<string> {
  const workbookId = generateWorkbookId();
  const wbPath = `workbooks/${workbookId}`;

  // Step 1: Create parent workbook doc first so Master Gate exists() passes for child rows
  try {
    await setDoc(
      doc(db, 'workbooks', workbookId),
      buildWorkbookPayload(
        workbook,
        charts,
        rules,
        themeId,
        pinnedRowIds,
        shareMode,
        isLocked,
        user.uid,
        user,
        true
      )
    );
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, wbPath);
  }

  // Step 2: Write rows in bounded batches
  const rowsPath = `workbooks/${workbookId}/rows`;
  try {
    const chunkSize = 400;
    for (let i = 0; i < workbook.rows.length; i += chunkSize) {
      const batch = writeBatch(db);
      const slice = workbook.rows.slice(i, i + chunkSize);
      slice.forEach((row, offset) => {
        const rowId = sanitizeFirestoreId(row.id);
        batch.set(
          doc(db, 'workbooks', workbookId, 'rows', rowId),
          buildRowPayload(user.uid, row, i + offset, user, true)
        );
      });
      await batch.commit();
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, rowsPath);
  }

  return workbookId;
}

export async function listMyCloudWorkbooks(uid: string): Promise<CloudWorkbookSummary[]> {
  const path = 'workbooks';
  try {
    const q = query(collection(db, path), where('ownerId', '==', uid), limit(20));
    const snap = await getDocs(q);
    return snap.docs
      .map((d) => mapSummary(d.id, d.data() as Partial<CloudWorkbookMeta>))
      .sort((a, b) => b.updatedAtMs - a.updatedAtMs);
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export async function listAllCloudWorkbooksForAdmin(): Promise<CloudWorkbookSummary[]> {
  const path = 'workbooks';
  try {
    const q = query(collection(db, path), limit(50));
    const snap = await getDocs(q);
    return snap.docs
      .map((d) => mapSummary(d.id, d.data() as Partial<CloudWorkbookMeta>))
      .sort((a, b) => b.updatedAtMs - a.updatedAtMs);
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export function subscribeToWorkbook(
  workbookId: string,
  onMeta: (meta: CloudWorkbookMeta | null) => void,
  onRows: (rows: CloudRowDoc[], changedIds: string[], isInitial: boolean) => void,
  onPermissionError: (err: Error) => void
): Unsubscribe {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const wbPath = `workbooks/${safeWbId}`;
  const rowsPath = `workbooks/${safeWbId}/rows`;
  let initialRows = true;

  const unsubMeta = onSnapshot(
    doc(db, 'workbooks', safeWbId),
    (snap) => {
      if (!snap.exists()) {
        onMeta(null);
        return;
      }
      const data = snap.data() as Omit<CloudWorkbookMeta, 'id'>;
      onMeta({ id: snap.id, ...data });
    },
    (error) => {
      try {
        handleFirestoreError(error, OperationType.GET, wbPath);
      } catch (wrapped) {
        onPermissionError(wrapped as Error);
      }
    }
  );

  const rowsQuery = query(
    collection(db, 'workbooks', safeWbId, 'rows'),
    orderBy('order', 'asc'),
    limit(500)
  );

  const unsubRows = onSnapshot(
    rowsQuery,
    (snap) => {
      const changedIds: string[] = [];
      if (!initialRows) {
        for (const change of snap.docChanges()) {
          if (change.type === 'added' || change.type === 'modified') {
            changedIds.push(change.doc.id);
          }
        }
      }
      const docs: CloudRowDoc[] = snap.docs.map((d) => {
        const data = d.data() as Record<string, unknown>;
        return {
          id: d.id,
          ownerId: String(data.ownerId || ''),
          order: Number(data.order) || 0,
          originalRowNumber: Number(data.originalRowNumber) || 1,
          cells: Array.isArray(data.cells) ? (data.cells as string[]) : [],
          updatedByUid: String(data.updatedByUid || ''),
          updatedByName: String(data.updatedByName || ''),
          updatedAtMs: data.updatedAt instanceof Timestamp ? data.updatedAt.toMillis() : 0,
        };
      });
      onRows(docs, changedIds, initialRows);
      initialRows = false;
    },
    (error) => {
      try {
        handleFirestoreError(error, OperationType.LIST, rowsPath);
      } catch (wrapped) {
        onPermissionError(wrapped as Error);
      }
    }
  );

  return () => {
    unsubMeta();
    unsubRows();
  };
}

export async function updateCloudWorkbookMeta(
  workbookId: string,
  patch: Partial<{
    title: string;
    subtitle: string;
    sourceName: string;
    datasetId: string;
    currencySymbol: string;
    themeId: ExcelThemeId;
    shareMode: ShareMode;
    isLocked: boolean;
    docNotes: string[];
    pinnedRowIds: string[];
    groups: SheetGroup[];
    columns: SheetColumn[];
    charts: ChartSpec[];
    rules: CleaningRuleConfig[];
    meta: RawDetectionMeta;
  }>,
  user: User
): Promise<void> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const wbPath = `workbooks/${safeWbId}`;
  const cleanPatch: Record<string, unknown> = {
    updatedAt: serverTimestamp(),
    updatedByUid: sanitizeFirestoreId(user.uid),
    updatedByName: getActorName(user),
  };
  if (patch.title !== undefined) cleanPatch.title = clampString(patch.title || 'Untitled Workbook', 200);
  if (patch.subtitle !== undefined) cleanPatch.subtitle = clampString(patch.subtitle, 500);
  if (patch.sourceName !== undefined) cleanPatch.sourceName = clampString(patch.sourceName, 200);
  if (patch.datasetId !== undefined) cleanPatch.datasetId = sanitizeFirestoreId(patch.datasetId);
  if (patch.currencySymbol !== undefined) cleanPatch.currencySymbol = clampString(patch.currencySymbol, 10);
  if (patch.themeId !== undefined) cleanPatch.themeId = patch.themeId;
  if (patch.shareMode !== undefined) cleanPatch.shareMode = patch.shareMode;
  if (patch.isLocked !== undefined) cleanPatch.isLocked = Boolean(patch.isLocked);
  if (patch.docNotes !== undefined) cleanPatch.docNotes = patch.docNotes.slice(0, 20).map((s) => clampString(s, 500));
  if (patch.pinnedRowIds !== undefined) cleanPatch.pinnedRowIds = patch.pinnedRowIds.slice(0, 50).map(sanitizeFirestoreId);
  if (patch.groups !== undefined) cleanPatch.groups = stripUndefined(patch.groups.slice(0, 30));
  if (patch.columns !== undefined) cleanPatch.columns = stripUndefined(patch.columns.slice(0, 80));
  if (patch.charts !== undefined) cleanPatch.charts = stripUndefined(patch.charts.slice(0, 30));
  if (patch.rules !== undefined) cleanPatch.rules = stripUndefined(patch.rules.slice(0, 20));
  if (patch.meta !== undefined) cleanPatch.meta = sanitizeMeta(patch.meta);

  try {
    await updateDoc(doc(db, 'workbooks', safeWbId), cleanPatch);
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, wbPath);
  }
}

export async function updateCloudRow(
  workbookId: string,
  row: SheetRow,
  order: number,
  user: User
): Promise<void> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const safeRowId = sanitizeFirestoreId(row.id);
  const rowPath = `workbooks/${safeWbId}/rows/${safeRowId}`;
  try {
    await updateDoc(doc(db, 'workbooks', safeWbId, 'rows', safeRowId), {
      cells: (row.cells || []).slice(0, 80).map((c) => clampString(c ?? '', 2000)),
      order: Math.max(0, Math.min(100000, Math.round(order))),
      originalRowNumber: Math.max(0, Math.min(100000, Math.round(row.originalRowNumber || order + 1))),
      updatedAt: serverTimestamp(),
      updatedByUid: sanitizeFirestoreId(user.uid),
      updatedByName: getActorName(user),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, rowPath);
  }
}

export async function createCloudRow(
  workbookId: string,
  ownerId: string,
  row: SheetRow,
  order: number,
  user: User
): Promise<void> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const safeRowId = sanitizeFirestoreId(row.id);
  const rowPath = `workbooks/${safeWbId}/rows/${safeRowId}`;
  try {
    await setDoc(
      doc(db, 'workbooks', safeWbId, 'rows', safeRowId),
      buildRowPayload(ownerId, row, order, user, true)
    );
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, rowPath);
  }
}

export async function deleteCloudRow(workbookId: string, rowId: string): Promise<void> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const safeRowId = sanitizeFirestoreId(rowId);
  const rowPath = `workbooks/${safeWbId}/rows/${safeRowId}`;
  try {
    await deleteDoc(doc(db, 'workbooks', safeWbId, 'rows', safeRowId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, rowPath);
  }
}

export async function replaceCloudRows(
  workbookId: string,
  ownerId: string,
  oldRowIds: string[],
  newRows: SheetRow[],
  user: User
): Promise<void> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const rowsPath = `workbooks/${safeWbId}/rows`;
  try {
    const chunkSize = 350;
    let batch = writeBatch(db);
    let count = 0;

    const flush = async () => {
      if (count > 0) {
        await batch.commit();
        batch = writeBatch(db);
        count = 0;
      }
    };

    const newIds = new Set(newRows.map((r) => sanitizeFirestoreId(r.id)));
    for (const oldId of oldRowIds) {
      const safeOld = sanitizeFirestoreId(oldId);
      if (!newIds.has(safeOld)) {
        batch.delete(doc(db, 'workbooks', safeWbId, 'rows', safeOld));
        count++;
        if (count >= chunkSize) await flush();
      }
    }

    for (let i = 0; i < newRows.length; i++) {
      const r = newRows[i];
      const safeRowId = sanitizeFirestoreId(r.id);
      const ref = doc(db, 'workbooks', safeWbId, 'rows', safeRowId);
      batch.set(ref, buildRowPayload(ownerId, r, i, user, true));
      count++;
      if (count >= chunkSize) await flush();
    }
    await flush();
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, rowsPath);
  }
}

export async function deleteCloudWorkbook(workbookId: string, rowIds: string[]): Promise<void> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const wbPath = `workbooks/${safeWbId}`;
  try {
    const chunkSize = 400;
    for (let i = 0; i < rowIds.length; i += chunkSize) {
      const batch = writeBatch(db);
      for (const rId of rowIds.slice(i, i + chunkSize)) {
        batch.delete(doc(db, 'workbooks', safeWbId, 'rows', sanitizeFirestoreId(rId)));
      }
      await batch.commit();
    }
    await deleteDoc(doc(db, 'workbooks', safeWbId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, wbPath);
  }
}

// ------------------------------------------------------------------
// Admin Access Grants & Access Requests
// ------------------------------------------------------------------

export function subscribeAccessGrants(
  workbookId: string,
  onGrants: (grants: AccessGrant[]) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const path = `workbooks/${safeWbId}/access`;
  const q = query(collection(db, 'workbooks', safeWbId, 'access'), limit(100));
  return onSnapshot(
    q,
    (snap) => {
      const list: AccessGrant[] = snap.docs.map((d) => {
        const data = d.data() as Record<string, unknown>;
        return {
          email: String(data.email || d.id),
          role: (data.role as AccessRole) || 'viewer',
          displayName: String(data.displayName || ''),
          grantedByUid: String(data.grantedByUid || ''),
          updatedAtMs: data.updatedAt instanceof Timestamp ? data.updatedAt.toMillis() : 0,
        };
      });
      onGrants(list.sort((a, b) => a.email.localeCompare(b.email)));
    },
    (error) => {
      try {
        handleFirestoreError(error, OperationType.LIST, path);
      } catch (wrapped) {
        onError?.(wrapped as Error);
      }
    }
  );
}

export async function grantOrUpdateWorkbookAccess(
  workbookId: string,
  rawEmail: string,
  role: AccessRole,
  displayName: string,
  actorUser: User
): Promise<void> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const email = normalizeEmail(rawEmail);
  if (!isValidEmailAddress(email)) {
    throw new Error('Please enter a valid email address.');
  }
  const ref = doc(db, 'workbooks', safeWbId, 'access', email);
  const path = `workbooks/${safeWbId}/access/${email}`;
  try {
    const existing = await getDoc(ref);
    if (existing.exists()) {
      await updateDoc(ref, {
        role,
        displayName: clampString(displayName, 120),
        grantedByUid: sanitizeFirestoreId(actorUser.uid),
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(ref, {
        email,
        role,
        displayName: clampString(displayName, 120),
        grantedByUid: sanitizeFirestoreId(actorUser.uid),
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function deleteWorkbookAccess(workbookId: string, rawEmail: string): Promise<void> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const email = normalizeEmail(rawEmail);
  const path = `workbooks/${safeWbId}/access/${email}`;
  try {
    await deleteDoc(doc(db, 'workbooks', safeWbId, 'access', email));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export function subscribeAccessRequests(
  workbookId: string,
  onRequests: (requests: AccessRequest[]) => void,
  onError?: (err: Error) => void
): Unsubscribe {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const path = `workbooks/${safeWbId}/accessRequests`;
  const q = query(collection(db, 'workbooks', safeWbId, 'accessRequests'), limit(100));
  return onSnapshot(
    q,
    (snap) => {
      const list: AccessRequest[] = snap.docs.map((d) => {
        const data = d.data() as Record<string, unknown>;
        return {
          requesterUid: String(data.requesterUid || d.id),
          requesterEmail: String(data.requesterEmail || ''),
          requesterName: String(data.requesterName || ''),
          note: String(data.note || ''),
          status: (data.status as AccessRequestStatus) || 'pending',
          updatedAtMs: data.updatedAt instanceof Timestamp ? data.updatedAt.toMillis() : 0,
        };
      });
      onRequests(
        list.sort((a, b) => {
          if (a.status === 'pending' && b.status !== 'pending') return -1;
          if (b.status === 'pending' && a.status !== 'pending') return 1;
          return b.updatedAtMs - a.updatedAtMs;
        })
      );
    },
    (error) => {
      try {
        handleFirestoreError(error, OperationType.LIST, path);
      } catch (wrapped) {
        onError?.(wrapped as Error);
      }
    }
  );
}

export async function submitAccessRequest(
  workbookId: string,
  note: string,
  user: User
): Promise<void> {
  if (!user.email) throw new Error('A verified email account is required.');
  const safeWbId = sanitizeFirestoreId(workbookId);
  const safeUid = sanitizeFirestoreId(user.uid);
  const email = normalizeEmail(user.email);
  const ref = doc(db, 'workbooks', safeWbId, 'accessRequests', safeUid);
  const path = `workbooks/${safeWbId}/accessRequests/${safeUid}`;
  try {
    const existing = await getDoc(ref);
    if (existing.exists() && existing.data()?.status === 'pending') {
      await updateDoc(ref, {
        note: clampString(note.trim(), 300),
        requesterName: getActorName(user),
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(ref, {
        requesterUid: safeUid,
        requesterEmail: email,
        requesterName: getActorName(user),
        note: clampString(note.trim(), 300),
        status: 'pending',
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function getMyAccessRequest(
  workbookId: string,
  uid: string
): Promise<AccessRequest | null> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const safeUid = sanitizeFirestoreId(uid);
  const path = `workbooks/${safeWbId}/accessRequests/${safeUid}`;
  try {
    const snap = await getDoc(doc(db, 'workbooks', safeWbId, 'accessRequests', safeUid));
    if (!snap.exists()) return null;
    const data = snap.data() as Record<string, unknown>;
    return {
      requesterUid: String(data.requesterUid || snap.id),
      requesterEmail: String(data.requesterEmail || ''),
      requesterName: String(data.requesterName || ''),
      note: String(data.note || ''),
      status: (data.status as AccessRequestStatus) || 'pending',
      updatedAtMs: data.updatedAt instanceof Timestamp ? data.updatedAt.toMillis() : 0,
    };
  } catch {
    return null;
  }
}

export async function resolveAccessRequest(
  workbookId: string,
  request: AccessRequest,
  decision: 'viewer' | 'editor' | 'denied',
  actorUser: User
): Promise<void> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const safeUid = sanitizeFirestoreId(request.requesterUid);
  const reqRef = doc(db, 'workbooks', safeWbId, 'accessRequests', safeUid);
  const path = `workbooks/${safeWbId}/accessRequests/${safeUid}`;

  try {
    if (decision === 'denied') {
      await updateDoc(reqRef, {
        status: 'denied',
        updatedAt: serverTimestamp(),
      });
      return;
    }

    const email = normalizeEmail(request.requesterEmail);
    const grantRef = doc(db, 'workbooks', safeWbId, 'access', email);
    const existingGrant = await getDoc(grantRef);

    const batch = writeBatch(db);
    if (existingGrant.exists()) {
      batch.update(grantRef, {
        role: decision,
        displayName: clampString(request.requesterName, 120),
        grantedByUid: sanitizeFirestoreId(actorUser.uid),
        updatedAt: serverTimestamp(),
      });
    } else {
      batch.set(grantRef, {
        email,
        role: decision,
        displayName: clampString(request.requesterName, 120),
        grantedByUid: sanitizeFirestoreId(actorUser.uid),
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
    batch.update(reqRef, {
      status: 'approved',
      updatedAt: serverTimestamp(),
    });
    await batch.commit();
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function getMyAccessGrant(
  workbookId: string,
  rawEmail: string
): Promise<AccessGrant | null> {
  const safeWbId = sanitizeFirestoreId(workbookId);
  const email = normalizeEmail(rawEmail);
  if (!isValidEmailAddress(email)) return null;
  try {
    const snap = await getDoc(doc(db, 'workbooks', safeWbId, 'access', email));
    if (!snap.exists()) return null;
    const data = snap.data() as Record<string, unknown>;
    return {
      email: String(data.email || snap.id),
      role: (data.role as AccessRole) || 'viewer',
      displayName: String(data.displayName || ''),
      grantedByUid: String(data.grantedByUid || ''),
      updatedAtMs: data.updatedAt instanceof Timestamp ? data.updatedAt.toMillis() : 0,
    };
  } catch {
    return null;
  }
}
