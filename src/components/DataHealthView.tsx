import { useState } from 'react';
import { ArrowRight, CheckCircle2, Wrench } from 'lucide-react';
import type {
  AnomalyFix,
  CleaningRuleConfig,
  CleaningRuleId,
  ExcelTheme,
  ParsedWorkbook,
} from '../types/sheet';

interface DataHealthViewProps {
  workbook: ParsedWorkbook;
  rules: CleaningRuleConfig[];
  theme: ExcelTheme;
  onToggleRule: (id: CleaningRuleId) => void;
  onApplyFix: (fix: AnomalyFix) => void;
  onJumpToCell: (rowId: string, colIndex: number) => void;
}

const SEVERITY_STYLE = {
  high: { bg: 'bg-rose-50', text: 'text-rose-800', label: 'High' },
  medium: { bg: 'bg-amber-50', text: 'text-amber-800', label: 'Medium' },
  low: { bg: 'bg-slate-100', text: 'text-slate-700', label: 'Low' },
};

export function DataHealthView({
  workbook,
  rules,
  theme,
  onToggleRule,
  onApplyFix,
  onJumpToCell,
}: DataHealthViewProps) {
  const [showAllChanges, setShowAllChanges] = useState(false);

  const ruleCounts = new Map<CleaningRuleId, number>();
  for (const ch of workbook.changes) {
    ruleCounts.set(ch.ruleId, (ruleCounts.get(ch.ruleId) || 0) + 1);
  }

  const displayedChanges = showAllChanges ? workbook.changes : workbook.changes.slice(0, 20);

  return (
    <div className="space-y-6">
      <div>
        <h1 className="font-display text-2xl font-bold tracking-tight text-slate-900">
          Data Health &amp; Hygiene
        </h1>
        <p className="mt-1 text-sm text-slate-500">
          {workbook.changes.length} automated fixes applied · {workbook.anomalies.length} items flagged for review
          {workbook.meta.summaryFooterExtracted ? ' · Summary footer row separated to prevent double counting' : ''}
        </p>
      </div>

      {/* Cleaning Rules Panel */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3">
          <h2 className="font-display text-base font-semibold text-slate-900">
            Automatic Formatting Rules
          </h2>
          <span className="text-xs text-slate-500">Toggle rules to recalculate sheet live</span>
        </div>
        <div className="grid grid-cols-1 md:grid-cols-2 divide-y md:divide-y-0 md:gap-px bg-slate-100">
          {rules.map((rule) => {
            const count = ruleCounts.get(rule.id) || 0;
            return (
              <div
                key={rule.id}
                className="bg-white px-5 py-3.5 flex items-start justify-between gap-4"
              >
                <div className="min-w-0">
                  <div className="flex items-center gap-2">
                    <span className="text-sm font-medium text-slate-900">{rule.label}</span>
                    {count > 0 && (
                      <span className="font-mono text-xs tabular-nums text-teal-700">
                        {count} fixed
                      </span>
                    )}
                  </div>
                  <p className="mt-0.5 text-xs text-slate-500 leading-relaxed">
                    {rule.description}
                  </p>
                </div>

                <button
                  type="button"
                  role="switch"
                  aria-checked={rule.enabled}
                  aria-label={`Toggle ${rule.label}`}
                  onClick={() => onToggleRule(rule.id)}
                  className={`relative mt-0.5 inline-flex h-5 w-9 shrink-0 rounded-full transition-colors cursor-pointer ${
                    rule.enabled ? '' : 'bg-slate-300'
                  }`}
                  style={rule.enabled ? { backgroundColor: theme.accent } : undefined}
                >
                  <span
                    className={`inline-block h-4 w-4 rounded-full bg-white shadow-xs transform transition-transform mt-0.5 ${
                      rule.enabled ? 'translate-x-4.5' : 'translate-x-0.5'
                    }`}
                  />
                </button>
              </div>
            );
          })}
        </div>
      </section>

      {/* Flagged Anomalies Table */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3">
          <h2 className="font-display text-base font-semibold text-slate-900">
            Flagged Anomalies ({workbook.anomalies.length})
          </h2>
          <span className="text-xs text-slate-500">
            One-click repairs update the workbook, KPIs, and charts immediately
          </span>
        </div>

        {workbook.anomalies.length === 0 ? (
          <div className="px-6 py-10 text-center flex flex-col items-center">
            <CheckCircle2 className="w-8 h-8 text-emerald-600 mb-2" aria-hidden="true" />
            <p className="text-sm font-medium text-slate-900">Zero anomalies remaining</p>
            <p className="mt-0.5 text-xs text-slate-500">
              Your spreadsheet looks clean and ready to export.
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left text-xs border-collapse">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="px-4 py-2.5 font-semibold whitespace-nowrap">Severity</th>
                  <th className="px-4 py-2.5 font-semibold whitespace-nowrap">Row</th>
                  <th className="px-4 py-2.5 font-semibold whitespace-nowrap">Column</th>
                  <th className="px-4 py-2.5 font-semibold whitespace-nowrap">Value</th>
                  <th className="px-4 py-2.5 font-semibold">Finding</th>
                  <th className="px-4 py-2.5 font-semibold text-right whitespace-nowrap">Action</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {workbook.anomalies.map((item) => {
                  const sev = SEVERITY_STYLE[item.severity];
                  return (
                    <tr key={item.id} className="hover:bg-slate-50/70">
                      <td className={`px-4 py-2.5 font-medium whitespace-nowrap ${sev.bg} ${sev.text}`}>
                        {sev.label}
                      </td>
                      <td className="px-4 py-2.5 font-medium text-slate-900 whitespace-nowrap">
                        {item.rowLabel}
                      </td>
                      <td className="px-4 py-2.5 text-slate-700 whitespace-nowrap">
                        {item.colLabel}
                      </td>
                      <td className="px-4 py-2.5 font-mono text-slate-800 whitespace-nowrap">
                        {item.value}
                      </td>
                      <td className="px-4 py-2.5 text-slate-600 max-w-md">{item.message}</td>
                      <td className="px-4 py-2.5 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-2">
                          {item.fix && (
                            <button
                              type="button"
                              onClick={() => onApplyFix(item.fix!)}
                              className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-white rounded cursor-pointer hover:opacity-90"
                              style={{ backgroundColor: theme.accent }}
                            >
                              <Wrench className="w-3 h-3" aria-hidden="true" />
                              <span>{item.fix.label}</span>
                            </button>
                          )}
                          <button
                            type="button"
                            onClick={() => onJumpToCell(item.rowId, item.colIndex)}
                            className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-50 cursor-pointer"
                          >
                            <span>Inspect</span>
                            <ArrowRight className="w-3 h-3" aria-hidden="true" />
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
      </section>

      {/* Automated Change Audit Log */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-3">
          <h2 className="font-display text-base font-semibold text-slate-900">
            Cleanup Audit Trail ({workbook.changes.length})
          </h2>
          {workbook.changes.length > 20 && (
            <button
              type="button"
              onClick={() => setShowAllChanges((v) => !v)}
              className="text-xs font-medium text-teal-700 hover:underline cursor-pointer"
            >
              {showAllChanges ? 'Show first 20' : `Show all ${workbook.changes.length}`}
            </button>
          )}
        </div>
        {workbook.changes.length === 0 ? (
          <div className="p-6 text-center text-xs text-slate-500">
            No automatic changes are currently applied. Enable rules above to clean raw data.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left text-xs border-collapse">
              <thead className="bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="px-4 py-2 font-semibold">Row</th>
                  <th className="px-4 py-2 font-semibold">Column</th>
                  <th className="px-4 py-2 font-semibold">Before</th>
                  <th className="px-4 py-2 font-semibold">After</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {displayedChanges.map((ch) => (
                  <tr key={ch.id} className="hover:bg-slate-50/70">
                    <td className="px-4 py-2 font-medium text-slate-900 whitespace-nowrap">
                      {ch.rowLabel}
                    </td>
                    <td className="px-4 py-2 text-slate-600 whitespace-nowrap">{ch.colLabel}</td>
                    <td className="px-4 py-2 font-mono text-rose-700 bg-rose-50/40 max-w-[260px] truncate">
                      {JSON.stringify(ch.before)}
                    </td>
                    <td className="px-4 py-2 font-mono text-emerald-700 bg-emerald-50/40 max-w-[260px] truncate">
                      {JSON.stringify(ch.after)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}
