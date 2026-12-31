import { useState } from 'react';
import type { User } from 'firebase/auth';
import {
  Check,
  Cloud,
  Copy,
  Globe,
  Lock,
  LogOut,
  Pencil,
  Trash2,
  X,
} from 'lucide-react';
import type { CloudWorkbookSummary, ShareMode } from '../services/workbookSync';

interface LiveSyncModalProps {
  isOpen: boolean;
  onClose: () => void;
  user: User | null;
  authBusy: boolean;
  authError: string | null;
  onSignIn: () => void;
  onSignOut: () => void;
  cloudWorkbookId: string | null;
  cloudOwnerId: string | null;
  shareMode: ShareMode;
  isSavingCloud: boolean;
  isAdmin: boolean;
  cloudWorkbooks: CloudWorkbookSummary[];
  onGoLive: () => void;
  onChangeShareMode: (mode: ShareMode) => void;
  onOpenCloudWorkbook: (id: string) => void;
  onDeleteCloudWorkbook: (id: string) => void;
  onLeaveCloudWorkbook: () => void;
  onOpenAdmin: () => void;
  accentColor: string;
}

const SHARE_OPTIONS: Array<{
  mode: ShareMode;
  label: string;
  desc: string;
  icon: typeof Lock;
}> = [
  {
    mode: 'private',
    label: 'Approved only',
    desc: 'Only admin, owner, and approved emails can access this live workbook.',
    icon: Lock,
  },
  {
    mode: 'link_view',
    label: 'Link can view',
    desc: 'Signed-in people with the link see updates live (read-only).',
    icon: Globe,
  },
  {
    mode: 'link_edit',
    label: 'Link can edit',
    desc: 'Signed-in people with the link can edit rows live together.',
    icon: Pencil,
  },
];

export function LiveSyncModal({
  isOpen,
  onClose,
  user,
  authBusy,
  authError,
  onSignIn,
  onSignOut,
  cloudWorkbookId,
  cloudOwnerId,
  shareMode,
  isSavingCloud,
  isAdmin,
  cloudWorkbooks,
  onGoLive,
  onChangeShareMode,
  onOpenCloudWorkbook,
  onDeleteCloudWorkbook,
  onLeaveCloudWorkbook,
  onOpenAdmin,
  accentColor,
}: LiveSyncModalProps) {
  const [copied, setCopied] = useState(false);

  if (!isOpen) return null;

  const isOwner = Boolean(user && cloudWorkbookId && cloudOwnerId === user.uid);
  const shareUrl = cloudWorkbookId
    ? `${window.location.origin}${window.location.pathname}?wb=${cloudWorkbookId}`
    : '';

  const handleCopy = async () => {
    if (!shareUrl) return;
    try {
      await navigator.clipboard.writeText(shareUrl);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } catch {
      // Fallback ignored
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="live-sync-title"
      onClick={onClose}
    >
      <div
        className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-lg w-full overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-3">
          <div className="flex items-center gap-2.5">
            <Cloud className="w-5 h-5 text-slate-700" aria-hidden="true" />
            <div>
              <h2 id="live-sync-title" className="font-display text-base font-bold text-slate-900">
                Live Updates &amp; Sharing
              </h2>
              <p className="text-xs text-slate-500">
                Real-time edits across open tabs, devices, and teammates
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close live sync dialog"
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded cursor-pointer"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <div className="p-5 space-y-5 max-h-[75vh] overflow-y-auto">
          {!user ? (
            <div className="space-y-4">
              <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-md text-xs text-slate-700 leading-relaxed">
                Edits already update live across tabs in this browser. Sign in with Google to sync
                this spreadsheet in real time across devices and share a live link with teammates.
              </div>

              {authError && (
                <p className="text-xs text-rose-700 bg-rose-50 border border-rose-200 rounded px-3 py-2">
                  {authError}
                </p>
              )}

              <button
                type="button"
                onClick={onSignIn}
                disabled={authBusy}
                className="w-full py-2.5 px-4 text-sm font-medium text-white rounded-md transition-opacity hover:opacity-90 disabled:opacity-60 cursor-pointer"
                style={{ backgroundColor: accentColor }}
              >
                {authBusy ? 'Signing in...' : 'Sign in with Google'}
              </button>
            </div>
          ) : (
            <div className="space-y-5">
              {/* Signed-in account bar */}
              <div className="flex items-center justify-between gap-3 pb-4 border-b border-slate-100">
                <div className="flex items-center gap-2.5 min-w-0">
                  <div
                    className="w-8 h-8 rounded-full flex items-center justify-center text-xs font-bold text-white shrink-0"
                    style={{ backgroundColor: accentColor }}
                    aria-hidden="true"
                  >
                    {(user.displayName || user.email || 'U').slice(0, 1).toUpperCase()}
                  </div>
                  <div className="min-w-0">
                    <div className="text-sm font-medium text-slate-900 truncate">
                      {user.displayName || 'Signed in'}
                    </div>
                    <div className="text-xs text-slate-500 truncate">{user.email}</div>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={onSignOut}
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 border border-slate-200 rounded-md hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <LogOut className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>Sign out</span>
                </button>
              </div>

              {/* Active workbook cloud state */}
              {!cloudWorkbookId ? (
                <div className="space-y-3">
                  <div className="text-xs text-slate-600 leading-relaxed">
                    This workbook is currently saved in this browser only. Save it to the cloud to
                    sync every cell change live and generate a shareable link.
                  </div>
                  <button
                    type="button"
                    onClick={onGoLive}
                    disabled={isSavingCloud}
                    className="w-full inline-flex items-center justify-center gap-2 py-2.5 px-4 text-sm font-medium text-white rounded-md hover:opacity-90 disabled:opacity-60 cursor-pointer"
                    style={{ backgroundColor: accentColor }}
                  >
                    <Cloud className="w-4 h-4" aria-hidden="true" />
                    <span>{isSavingCloud ? 'Saving workbook...' : 'Save & Enable Live Sync'}</span>
                  </button>
                </div>
              ) : (
                <div className="space-y-4">
                  {/* Share link copy */}
                  <div className="space-y-1.5">
                    <label
                      htmlFor="live-share-url"
                      className="block text-xs font-semibold text-slate-700"
                    >
                      Live workbook link
                    </label>
                    <div className="flex items-center gap-2">
                      <input
                        id="live-share-url"
                        type="text"
                        readOnly
                        value={shareUrl}
                        className="flex-1 min-w-0 px-3 py-2 text-xs font-mono bg-slate-50 border border-slate-200 rounded-md text-slate-700 focus:outline-none"
                      />
                      <button
                        type="button"
                        onClick={() => void handleCopy()}
                        className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-800 bg-white border border-slate-300 rounded-md hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
                      >
                        {copied ? (
                          <>
                            <Check className="w-3.5 h-3.5 text-emerald-600" aria-hidden="true" />
                            <span>Copied</span>
                          </>
                        ) : (
                          <>
                            <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                            <span>Copy link</span>
                          </>
                        )}
                      </button>
                    </div>
                  </div>

                  {/* Access level picker for owner or admin */}
                  {isOwner || isAdmin ? (
                    <div className="space-y-2">
                      <div className="flex items-center justify-between gap-2">
                        <div className="text-xs font-semibold text-slate-700">Access control</div>
                        {isAdmin && (
                          <button
                            type="button"
                            onClick={() => {
                              onClose();
                              onOpenAdmin();
                            }}
                            className="text-xs font-medium underline underline-offset-2 cursor-pointer"
                            style={{ color: accentColor }}
                          >
                            Manage people &amp; requests
                          </button>
                        )}
                      </div>
                      <div className="grid grid-cols-1 gap-2">
                        {SHARE_OPTIONS.map((opt) => {
                          const Icon = opt.icon;
                          const active = shareMode === opt.mode;
                          return (
                            <button
                              key={opt.mode}
                              type="button"
                              onClick={() => onChangeShareMode(opt.mode)}
                              className={`flex items-start gap-3 p-2.5 text-left rounded-md border transition-colors cursor-pointer ${
                                active
                                  ? 'border-slate-900 bg-slate-50'
                                  : 'border-slate-200 hover:bg-slate-50'
                              }`}
                            >
                              <Icon
                                className={`w-4 h-4 mt-0.5 shrink-0 ${
                                  active ? 'text-slate-900' : 'text-slate-400'
                                }`}
                                aria-hidden="true"
                              />
                              <div className="min-w-0">
                                <div className="text-xs font-semibold text-slate-900">
                                  {opt.label}
                                </div>
                                <div className="text-[11px] text-slate-500">{opt.desc}</div>
                              </div>
                            </button>
                          );
                        })}
                      </div>
                    </div>
                  ) : (
                    <div className="p-3 bg-slate-50 border border-slate-200 rounded-md text-xs text-slate-700">
                      {shareMode === 'link_edit'
                        ? 'You are editing this shared live workbook. Cell and row changes sync instantly to everyone viewing it.'
                        : 'You have view-only live access to this workbook. Updates appear here automatically.'}
                    </div>
                  )}

                  <div className="flex justify-end">
                    <button
                      type="button"
                      onClick={onLeaveCloudWorkbook}
                      className="text-xs font-medium text-slate-500 hover:text-slate-800 underline underline-offset-2 cursor-pointer"
                    >
                      Work on a local copy instead
                    </button>
                  </div>
                </div>
              )}

              {/* Saved cloud workbooks */}
              {cloudWorkbooks.length > 0 && (
                <div className="pt-4 border-t border-slate-200 space-y-2.5">
                  <div className="text-xs font-semibold text-slate-700">
                    Your live workbooks ({cloudWorkbooks.length})
                  </div>
                  <div className="space-y-1.5 max-h-44 overflow-y-auto">
                    {cloudWorkbooks.map((wb) => {
                      const active = wb.id === cloudWorkbookId;
                      return (
                        <div
                          key={wb.id}
                          className={`flex items-center justify-between gap-2 px-3 py-2 rounded-md border ${
                            active
                              ? 'border-slate-900 bg-slate-50'
                              : 'border-slate-200 hover:bg-slate-50'
                          }`}
                        >
                          <button
                            type="button"
                            onClick={() => onOpenCloudWorkbook(wb.id)}
                            className="flex-1 min-w-0 text-left cursor-pointer"
                          >
                            <div className="text-xs font-medium text-slate-900 truncate">
                              {wb.title}
                            </div>
                            <div className="text-[11px] text-slate-500 truncate">
                              {wb.columnCount} columns ·{' '}
                              {wb.shareMode === 'private'
                                ? 'Private'
                                : wb.shareMode === 'link_edit'
                                  ? 'Link can edit'
                                  : 'Link can view'}
                            </div>
                          </button>
                          <button
                            type="button"
                            onClick={() => onDeleteCloudWorkbook(wb.id)}
                            aria-label={`Delete live workbook ${wb.title}`}
                            title="Delete cloud workbook"
                            className="p-1 text-slate-400 hover:text-rose-600 rounded cursor-pointer shrink-0"
                          >
                            <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                          </button>
                        </div>
                      );
                    })}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
