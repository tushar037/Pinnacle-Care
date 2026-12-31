import { Cloud, Download } from 'lucide-react';
import type { AppView } from '../types/sheet';

interface TopNavProps {
  activeView: AppView;
  onSelectView: (view: AppView) => void;
  onOpenExport: () => void;
  onOpenLiveSync: () => void;
  isLiveCloud: boolean;
  isSignedIn: boolean;
  isAdmin: boolean;
  pendingRequestsCount: number;
  anomalyCount: number;
  accentColor: string;
}

const BASE_NAV_ITEMS: Array<{ id: AppView; label: string }> = [
  { id: 'workbook', label: 'Workbook' },
  { id: 'charts', label: 'Charts' },
  { id: 'health', label: 'Data Health' },
  { id: 'input', label: 'Raw Input' },
];

export function TopNav({
  activeView,
  onSelectView,
  onOpenExport,
  onOpenLiveSync,
  isLiveCloud,
  isSignedIn,
  isAdmin,
  pendingRequestsCount,
  anomalyCount,
  accentColor,
}: TopNavProps) {
  const navItems = isAdmin
    ? [...BASE_NAV_ITEMS, { id: 'admin' as AppView, label: 'Admin' }]
    : BASE_NAV_ITEMS;

  return (
    <header className="sticky top-0 z-30 bg-white border-b border-slate-200">
      <div className="max-w-[1440px] mx-auto px-4 sm:px-6 h-14 flex items-center justify-between gap-4 sm:gap-8">
        {/* Zone 1: Single-element brand wordmark */}
        <button
          type="button"
          onClick={() => onSelectView('workbook')}
          className="font-display text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0 cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-4 focus-visible:outline-teal-700 rounded-sm"
        >
          SheetCraft
        </button>

        {/* Zone 2: Clean single-line navigation links */}
        <nav aria-label="Workspace views" className="hidden md:flex items-center gap-6">
          {navItems.map((item) => {
            const isActive = activeView === item.id;
            const showHealthCount = item.id === 'health' && anomalyCount > 0;
            const showReqCount = item.id === 'admin' && pendingRequestsCount > 0;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => onSelectView(item.id)}
                aria-current={isActive ? 'page' : undefined}
                className={`relative py-4 text-sm font-medium whitespace-nowrap shrink-0 transition-colors cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 ${
                  isActive ? 'text-slate-900' : 'text-slate-500 hover:text-slate-900'
                }`}
              >
                {item.label}
                {showHealthCount ? (
                  <span className="text-xs font-mono tabular-nums text-amber-700">
                    {' '}({anomalyCount})
                  </span>
                ) : null}
                {showReqCount ? (
                  <span className="text-xs font-mono tabular-nums text-teal-700">
                    {' '}({pendingRequestsCount})
                  </span>
                ) : null}
                {isActive && (
                  <span
                    className="absolute bottom-0 left-0 right-0 h-[2px]"
                    style={{ backgroundColor: accentColor }}
                    aria-hidden="true"
                  />
                )}
              </button>
            );
          })}
        </nav>

        {/* Zone 3: Live Sync secondary action + Export primary action */}
        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={onOpenLiveSync}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs sm:text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 whitespace-nowrap shrink-0 transition-colors cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700"
          >
            <Cloud className="w-4 h-4 shrink-0" aria-hidden="true" />
            <span>{isLiveCloud ? 'Share' : isSignedIn ? 'Go Live' : 'Live Sync'}</span>
          </button>
          <button
            type="button"
            onClick={onOpenExport}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs sm:text-sm font-medium text-white border border-transparent rounded-md whitespace-nowrap shrink-0 transition-opacity hover:opacity-90 cursor-pointer focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700"
            style={{ backgroundColor: accentColor }}
          >
            <Download className="w-4 h-4" aria-hidden="true" />
            <span>Export .xlsx</span>
          </button>
        </div>
      </div>

      {/* Mobile compact view switcher */}
      <nav
        aria-label="Mobile workspace views"
        className="flex md:hidden items-center justify-around border-t border-slate-100 bg-white px-2 overflow-x-auto"
      >
        {navItems.map((item) => {
          const isActive = activeView === item.id;
          return (
            <button
              key={item.id}
              type="button"
              onClick={() => onSelectView(item.id)}
              aria-current={isActive ? 'page' : undefined}
              className={`relative py-2.5 px-2 text-xs font-medium whitespace-nowrap shrink-0 transition-colors cursor-pointer ${
                isActive ? 'text-slate-900' : 'text-slate-500'
              }`}
            >
              {item.label}
              {item.id === 'health' && anomalyCount > 0 ? ` (${anomalyCount})` : ''}
              {item.id === 'admin' && pendingRequestsCount > 0 ? ` (${pendingRequestsCount})` : ''}
              {isActive && (
                <span
                  className="absolute bottom-0 left-1 right-1 h-[2px]"
                  style={{ backgroundColor: accentColor }}
                  aria-hidden="true"
                />
              )}
            </button>
          );
        })}
      </nav>
    </header>
  );
}
