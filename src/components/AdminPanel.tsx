import { useState } from 'react';
import type { User } from 'firebase/auth';
import {
  Check,
  Cloud,
  Globe,
  Lock,
  Pencil,
  Shield,
  Trash2,
  Unlock,
  UserPlus,
  X,
} from 'lucide-react';
import type { ExcelTheme } from '../types/sheet';
import {
  PRIMARY_ADMIN_EMAIL,
  isValidEmailAddress,
  normalizeEmail,
  type AccessGrant,
  type AccessRequest,
  type AccessRole,
  type CloudWorkbookSummary,
  type ShareMode,
} from '../services/workbookSync';

interface AdminPanelProps {
  user: User | null;
  theme: ExcelTheme;
  cloudWorkbookId: string | null;
  activeWorkbookTitle: string;
  shareMode: ShareMode;
  isLocked: boolean;
  isSavingCloud: boolean;
  allWorkbooks: CloudWorkbookSummary[];
  grants: AccessGrant[];
  requests: AccessRequest[];
  onGoLive: () => void;
  onChangeShareMode: (mode: ShareMode) => void;
  onToggleLock: () => void;
  onGrantAccess: (email: string, role: AccessRole, displayName: string) => Promise<void>;
  onDeleteAccess: (email: string) => Promise<void>;
  onResolveRequest: (req: AccessRequest, decision: 'viewer' | 'editor' | 'denied') => Promise<void>;
  onOpenWorkbook: (id: string) => void;
  onDeleteWorkbook: (id: string) => void;
}

const POLICY_OPTIONS: Array<{ mode: ShareMode; label: string; desc: string; icon: typeof Lock }> = [
  {
    mode: 'private',
    label: 'Approved only',
    desc: 'Only admin, owner, and emails approved below can view or edit.',
    icon: Lock,
  },
  {
    mode: 'link_view',
    label: 'Link can view',
    desc: 'Signed-in visitors view live; only admin, owner, and approved editors edit.',
    icon: Globe,
  },
  {
    mode: 'link_edit',
    label: 'Link can edit',
    desc: 'Signed-in visitors edit rows live unless revoked or data is locked.',
    icon: Pencil,
  },
];

export function AdminPanel({
  user,
  theme,
  cloudWorkbookId,
  activeWorkbookTitle,
  shareMode,
  isLocked,
  isSavingCloud,
  allWorkbooks,
  grants,
  requests,
  onGoLive,
  onChangeShareMode,
  onToggleLock,
  onGrantAccess,
  onDeleteAccess,
  onResolveRequest,
  onOpenWorkbook,
  onDeleteWorkbook,
}: AdminPanelProps) {
  const [emailInput, setEmailInput] = useState('');
  const [nameInput, setNameInput] = useState('');
  const [roleInput, setRoleInput] = useState<AccessRole>('editor');
  const [formError, setFormError] = useState<string | null>(null);
  const [submitting, setSubmitting] = useState(false);

  const pendingRequests = requests.filter((r) => r.status === 'pending');

  const handleGrantSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleaned = normalizeEmail(emailInput);
    if (!isValidEmailAddress(cleaned)) {
      setFormError('Enter a valid email address (for example, name@example.com).');
      return;
    }
    if (cleaned === PRIMARY_ADMIN_EMAIL) {
      setFormError('The primary admin already has full access.');
      return;
    }
    setFormError(null);
    setSubmitting(true);
    try {
      await onGrantAccess(cleaned, roleInput, nameInput.trim());
      setEmailInput('');
      setNameInput('');
      setRoleInput('editor');
    } catch (err) {
      setFormError(err instanceof Error ? err.message : 'Could not grant access.');
    } finally {
      setSubmitting(false);
    }
  };

  if (!user) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-8 text-center space-y-2">
        <Shield className="w-6 h-6 text-slate-400 mx-auto" aria-hidden="true" />
        <h1 className="font-display text-lg font-bold text-slate-900">Admin Access Control</h1>
        <p className="text-sm text-slate-600">Sign in as the admin account to manage access.</p>
      </div>
    );
  }

  return (
    <div className="space-y-5">
      {/* Header card */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div
          className="px-5 py-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3"
          style={{ backgroundColor: theme.bannerBg, color: theme.bannerText }}
        >
          <div className="min-w-0">
            <h1 className="font-display text-lg sm:text-xl font-bold tracking-tight text-white flex items-center gap-2">
              <Shield className="w-5 h-5 shrink-0" aria-hidden="true" />
              <span>Admin Access Control</span>
            </h1>
            <p className="mt-0.5 text-xs sm:text-sm opacity-85" style={{ color: theme.subtitleText }}>
              Control who can view, edit, or request access to the main live spreadsheet data
            </p>
          </div>
          <div className="text-xs shrink-0 opacity-90" style={{ color: theme.subtitleText }}>
            Admin: {PRIMARY_ADMIN_EMAIL}
          </div>
        </div>

        {/* If active workbook isn't in cloud yet, prompt one-click publish */}
        {!cloudWorkbookId ? (
          <div className="p-6 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
            <div className="space-y-1">
              <h2 className="font-display text-sm font-semibold text-slate-900">
                Publish main data to enforce admin access
              </h2>
              <p className="text-xs text-slate-600 max-w-xl leading-relaxed">
                Your current workbook ({activeWorkbookTitle}) is stored locally in this browser.
                Save it to the live cloud database to lock edits, approve collaborators by email,
                and control read/write access in real time.
              </p>
            </div>
            <button
              type="button"
              onClick={onGoLive}
              disabled={isSavingCloud}
              className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-white rounded-md hover:opacity-90 disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
              style={{ backgroundColor: theme.accent }}
            >
              <Cloud className="w-4 h-4" aria-hidden="true" />
              <span>{isSavingCloud ? 'Publishing...' : 'Publish Main Data'}</span>
            </button>
          </div>
        ) : (
          <div className="p-5 space-y-5">
            {/* Active workbook + Data Lock toggle */}
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-4 border-b border-slate-200">
              <div className="min-w-0">
                <div className="text-xs text-slate-500">Active main workbook</div>
                <div className="font-display text-base font-bold text-slate-900 truncate">
                  {activeWorkbookTitle}
                </div>
              </div>
              <button
                type="button"
                onClick={onToggleLock}
                className={`inline-flex items-center gap-2 px-3.5 py-2 text-xs font-medium rounded-md border whitespace-nowrap shrink-0 transition-colors cursor-pointer ${
                  isLocked
                    ? 'bg-amber-50 text-amber-950 border-amber-300 hover:bg-amber-100'
                    : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-50'
                }`}
              >
                {isLocked ? (
                  <>
                    <Unlock className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>Locked — Unlock for Editors</span>
                  </>
                ) : (
                  <>
                    <Lock className="w-3.5 h-3.5" aria-hidden="true" />
                    <span>Lock Main Data (Admin Only)</span>
                  </>
                )}
              </button>
            </div>

            {/* Access Policy */}
            <div className="space-y-2">
              <h2 className="text-xs font-semibold text-slate-700">Access policy</h2>
              <div className="grid grid-cols-1 md:grid-cols-3 gap-2.5">
                {POLICY_OPTIONS.map((opt) => {
                  const Icon = opt.icon;
                  const active = shareMode === opt.mode;
                  return (
                    <button
                      key={opt.mode}
                      type="button"
                      onClick={() => onChangeShareMode(opt.mode)}
                      className={`p-3 text-left rounded-md border transition-colors cursor-pointer ${
                        active
                          ? 'border-slate-900 bg-slate-50'
                          : 'border-slate-200 bg-white hover:bg-slate-50'
                      }`}
                    >
                      <div className="flex items-center gap-2">
                        <Icon
                          className={`w-4 h-4 shrink-0 ${
                            active ? 'text-slate-900' : 'text-slate-400'
                          }`}
                          aria-hidden="true"
                        />
                        <span className="text-xs font-semibold text-slate-900">{opt.label}</span>
                      </div>
                      <p className="mt-1 text-[11px] text-slate-500 leading-snug">{opt.desc}</p>
                    </button>
                  );
                })}
              </div>
            </div>
          </div>
        )}
      </div>

      {cloudWorkbookId && (
        <div className="grid grid-cols-1 lg:grid-cols-5 gap-5">
          {/* Left: People with Access + Grant Form */}
          <div className="lg:col-span-3 bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-2">
              <h2 className="font-display text-sm font-bold text-slate-900">
                People with Access ({grants.length + 1})
              </h2>
            </div>

            <form
              onSubmit={(e) => void handleGrantSubmit(e)}
              className="p-4 bg-slate-50 border-b border-slate-200 space-y-2.5"
            >
              <div className="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <input
                  type="email"
                  value={emailInput}
                  onChange={(e) => setEmailInput(e.target.value)}
                  placeholder="teammate@example.com"
                  aria-label="Collaborator email address"
                  className="sm:col-span-5 px-3 py-1.5 text-xs bg-white border border-slate-300 rounded-md text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600/30"
                  required
                />
                <input
                  type="text"
                  value={nameInput}
                  onChange={(e) => setNameInput(e.target.value)}
                  placeholder="Name (optional)"
                  aria-label="Collaborator display name"
                  className="sm:col-span-3 px-3 py-1.5 text-xs bg-white border border-slate-300 rounded-md text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600/30"
                />
                <select
                  value={roleInput}
                  onChange={(e) => setRoleInput(e.target.value as AccessRole)}
                  aria-label="Collaborator role"
                  className="sm:col-span-2 px-2 py-1.5 text-xs bg-white border border-slate-300 rounded-md text-slate-900 focus:outline-none"
                >
                  <option value="editor">Editor</option>
                  <option value="viewer">Viewer</option>
                </select>
                <button
                  type="submit"
                  disabled={submitting}
                  className="sm:col-span-2 inline-flex items-center justify-center gap-1 px-3 py-1.5 text-xs font-medium text-white rounded-md hover:opacity-90 disabled:opacity-60 whitespace-nowrap cursor-pointer"
                  style={{ backgroundColor: theme.accent }}
                >
                  <UserPlus className="w-3.5 h-3.5 shrink-0" aria-hidden="true" />
                  <span>Add</span>
                </button>
              </div>
              {formError && <p className="text-xs text-rose-700">{formError}</p>}
            </form>

            <div className="divide-y divide-slate-100">
              {/* Primary Admin row */}
              <div className="px-5 py-3 flex items-center justify-between gap-3">
                <div className="min-w-0">
                  <div className="text-xs font-semibold text-slate-900 truncate">
                    {PRIMARY_ADMIN_EMAIL}
                  </div>
                  <div className="text-[11px] text-slate-500">Primary Administrator</div>
                </div>
                <span className="text-xs font-mono text-slate-600 shrink-0">Admin</span>
              </div>

              {grants.length === 0 ? (
                <div className="px-5 py-6 text-center text-xs text-slate-500">
                  No additional emails added yet. Only the admin can access this workbook when set to
                  Approved only.
                </div>
              ) : (
                grants.map((g) => (
                  <div
                    key={g.email}
                    className="px-5 py-3 flex flex-wrap sm:flex-nowrap items-center justify-between gap-3"
                  >
                    <div className="min-w-0 flex-1">
                      <div className="text-xs font-medium text-slate-900 truncate">{g.email}</div>
                      {g.displayName && (
                        <div className="text-[11px] text-slate-500 truncate">{g.displayName}</div>
                      )}
                    </div>
                    <div className="flex items-center gap-2 shrink-0">
                      <select
                        value={g.role}
                        onChange={(e) =>
                          void onGrantAccess(g.email, e.target.value as AccessRole, g.displayName)
                        }
                        aria-label={`Change role for ${g.email}`}
                        className="px-2 py-1 text-xs bg-white border border-slate-300 rounded text-slate-800 focus:outline-none cursor-pointer"
                      >
                        <option value="editor">Editor</option>
                        <option value="viewer">Viewer</option>
                        <option value="revoked">Blocked</option>
                      </select>
                      <button
                        type="button"
                        onClick={() => void onDeleteAccess(g.email)}
                        aria-label={`Remove access for ${g.email}`}
                        title="Remove entry"
                        className="p-1.5 text-slate-400 hover:text-rose-600 rounded cursor-pointer"
                      >
                        <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                      </button>
                    </div>
                  </div>
                ))
              )}
            </div>
          </div>

          {/* Right: Access Requests Queue */}
          <div className="lg:col-span-2 bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-2">
              <h2 className="font-display text-sm font-bold text-slate-900">
                Access Requests ({pendingRequests.length} pending)
              </h2>
            </div>

            <div className="divide-y divide-slate-100 max-h-[380px] overflow-y-auto">
              {requests.length === 0 ? (
                <div className="px-5 py-8 text-center text-xs text-slate-500">
                  No access requests yet. Users opening a restricted link can request access here.
                </div>
              ) : (
                requests.map((req) => (
                  <div key={req.requesterUid} className="p-4 space-y-2">
                    <div className="flex items-start justify-between gap-2">
                      <div className="min-w-0">
                        <div className="text-xs font-semibold text-slate-900 truncate">
                          {req.requesterName || req.requesterEmail}
                        </div>
                        <div className="text-[11px] text-slate-500 truncate">
                          {req.requesterEmail}
                        </div>
                      </div>
                      <span
                        className={`text-[11px] font-medium shrink-0 ${
                          req.status === 'pending'
                            ? 'text-amber-700'
                            : req.status === 'approved'
                              ? 'text-emerald-700'
                              : 'text-slate-500'
                        }`}
                      >
                        {req.status === 'pending'
                          ? 'Pending'
                          : req.status === 'approved'
                            ? 'Approved'
                            : 'Denied'}
                      </span>
                    </div>
                    {req.note && (
                      <p className="text-[11px] text-slate-600 bg-slate-50 border border-slate-100 rounded px-2.5 py-1.5">
                        {req.note}
                      </p>
                    )}
                    {req.status === 'pending' && (
                      <div className="flex flex-wrap items-center gap-1.5 pt-1">
                        <button
                          type="button"
                          onClick={() => void onResolveRequest(req, 'editor')}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-white rounded hover:opacity-90 cursor-pointer"
                          style={{ backgroundColor: theme.accent }}
                        >
                          <Check className="w-3 h-3" aria-hidden="true" />
                          <span>Allow Edit</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => void onResolveRequest(req, 'viewer')}
                          className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 cursor-pointer"
                        >
                          <span>View Only</span>
                        </button>
                        <button
                          type="button"
                          onClick={() => void onResolveRequest(req, 'denied')}
                          className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium text-rose-700 hover:bg-rose-50 rounded cursor-pointer"
                        >
                          <X className="w-3 h-3" aria-hidden="true" />
                          <span>Deny</span>
                        </button>
                      </div>
                    )}
                  </div>
                ))
              )}
            </div>
          </div>
        </div>
      )}

      {/* All Cloud Workbooks Directory */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-2">
          <h2 className="font-display text-sm font-bold text-slate-900">
            All Cloud Workbooks ({allWorkbooks.length})
          </h2>
        </div>

        {allWorkbooks.length === 0 ? (
          <div className="px-5 py-8 text-center text-xs text-slate-500">
            No cloud workbooks saved yet. Publish your main data above to begin controlling access.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left text-xs">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="px-5 py-2.5 font-semibold">Workbook</th>
                  <th className="px-4 py-2.5 font-semibold">Columns</th>
                  <th className="px-4 py-2.5 font-semibold">Access Policy</th>
                  <th className="px-4 py-2.5 font-semibold">Lock</th>
                  <th className="px-5 py-2.5 font-semibold text-right">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {allWorkbooks.map((wb) => {
                  const isActive = wb.id === cloudWorkbookId;
                  return (
                    <tr key={wb.id} className={isActive ? 'bg-slate-50/80' : ''}>
                      <td className="px-5 py-3">
                        <div className="font-medium text-slate-900">{wb.title}</div>
                        <div className="text-[11px] text-slate-500 font-mono">{wb.id}</div>
                      </td>
                      <td className="px-4 py-3 font-mono tabular-nums text-slate-600">
                        {wb.columnCount}
                      </td>
                      <td className="px-4 py-3 text-slate-700">
                        {wb.shareMode === 'private'
                          ? 'Approved only'
                          : wb.shareMode === 'link_edit'
                            ? 'Link can edit'
                            : 'Link can view'}
                      </td>
                      <td className="px-4 py-3">
                        {wb.isLocked ? (
                          <span className="text-amber-800 font-medium">Locked</span>
                        ) : (
                          <span className="text-slate-500">Unlocked</span>
                        )}
                      </td>
                      <td className="px-5 py-3 text-right">
                        <div className="inline-flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => onOpenWorkbook(wb.id)}
                            className="px-2.5 py-1 text-xs font-medium text-slate-800 bg-white border border-slate-300 rounded hover:bg-slate-50 cursor-pointer"
                          >
                            {isActive ? 'Managing' : 'Manage'}
                          </button>
                          <button
                            type="button"
                            onClick={() => onDeleteWorkbook(wb.id)}
                            aria-label={`Delete workbook ${wb.title}`}
                            className="p-1.5 text-slate-400 hover:text-rose-600 rounded cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
