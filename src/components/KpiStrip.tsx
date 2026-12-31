import type { ExcelTheme, KpiMetric } from '../types/sheet';

interface KpiStripProps {
  metrics: KpiMetric[];
  theme: ExcelTheme;
}

export function KpiStrip({ metrics, theme }: KpiStripProps) {
  if (metrics.length === 0) return null;

  return (
    <section aria-label="Summary metrics" className="bg-white border border-slate-200 rounded-lg overflow-hidden">
      <div
        className={`grid grid-cols-2 sm:grid-cols-3 ${
          metrics.length >= 6 ? 'lg:grid-cols-6' : metrics.length === 5 ? 'lg:grid-cols-5' : 'lg:grid-cols-4'
        } gap-px bg-slate-200`}
      >
        {metrics.map((m) => (
          <div key={m.id} className="bg-white px-4 py-3.5 min-w-0">
            <div className="text-xs font-medium text-slate-500 truncate">{m.label}</div>
            <div
              className="mt-1 font-mono text-lg sm:text-xl font-semibold tracking-tight tabular-nums truncate"
              style={{
                color:
                  m.tone === 'accent'
                    ? theme.accent
                    : m.tone === 'positive'
                      ? '#15803D'
                      : m.tone === 'warning'
                        ? '#B45309'
                        : '#0F172A',
              }}
            >
              {m.value}
            </div>
            <div className="mt-0.5 text-xs text-slate-500 tabular-nums truncate">{m.sublabel}</div>
          </div>
        ))}
      </div>
    </section>
  );
}
