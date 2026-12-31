import { useMemo, useState } from 'react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  Legend,
  Line,
  LineChart,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import { Check, Plus, Trash2, X } from 'lucide-react';
import type {
  ChartKind,
  ChartMetric,
  ChartSpec,
  ComputedChart,
  ExcelTheme,
  ParsedWorkbook,
} from '../types/sheet';
import { computeChartData, formatCurrency } from '../utils/sheetEngine';

interface ChartsWorkspaceProps {
  workbook: ParsedWorkbook;
  charts: ChartSpec[];
  theme: ExcelTheme;
  onAddChart: (chart: ChartSpec) => void;
  onDeleteChart: (id: string) => void;
  onToggleExport: (id: string) => void;
}

const STATUS_COLORS: Record<string, string> = {
  Done: '#16A34A',
  'In Progress': '#D97706',
  Pending: '#CBD5E1',
  'Not Needed': '#64748B',
};

const CHART_KIND_OPTIONS: Array<{ value: ChartKind; label: string }> = [
  { value: 'bar', label: 'Column Bar' },
  { value: 'hbar', label: 'Horizontal Bar' },
  { value: 'stacked-bar', label: 'Stacked Bar' },
  { value: 'line', label: 'Line Trend' },
  { value: 'doughnut', label: 'Doughnut' },
];

export function ChartsWorkspace({
  workbook,
  charts,
  theme,
  onAddChart,
  onDeleteChart,
  onToggleExport,
}: ChartsWorkspaceProps) {
  const [composerOpen, setComposerOpen] = useState(false);
  const [title, setTitle] = useState('');
  const [kind, setKind] = useState<ChartKind>('bar');
  const [dimensionColIndex, setDimensionColIndex] = useState<number>(() => {
    const cat = workbook.columns.find((c) => c.isCategoryColumn || c.type === 'status');
    return cat ? cat.index : 0;
  });
  const [metric, setMetric] = useState<ChartMetric>('count');
  const [valueColIndex, setValueColIndex] = useState<number>(() => {
    const num = workbook.columns.find((c) => c.type === 'currency' || c.type === 'number');
    return num ? num.index : 0;
  });

  const numericCols = useMemo(
    () => workbook.columns.filter((c) => c.type === 'currency' || c.type === 'number'),
    [workbook.columns]
  );

  const computedCharts = useMemo(
    () => charts.map((spec) => computeChartData(workbook, spec)),
    [workbook, charts]
  );

  const exportCount = charts.filter((c) => c.includeInExport).length;

  const handleCreate = (e: React.FormEvent) => {
    e.preventDefault();
    const dimCol = workbook.columns[dimensionColIndex];
    const valCol = workbook.columns[valueColIndex];
    const fallbackTitle =
      metric === 'count'
        ? `Records by ${dimCol?.displayLabel || 'Category'}`
        : `${metric === 'average' ? 'Average' : 'Total'} ${valCol?.displayLabel || 'Value'} by ${dimCol?.displayLabel || 'Category'}`;

    onAddChart({
      id: `chart-custom-${Date.now()}`,
      title: title.trim() || fallbackTitle,
      subtitle:
        metric === 'count'
          ? `Count grouped by ${dimCol?.displayLabel || 'column'}`
          : `${metric === 'average' ? 'Average' : 'Sum'} of ${valCol?.displayLabel || 'metric'} by ${dimCol?.displayLabel || 'column'}`,
      kind,
      dimensionColIndex,
      metric,
      valueColIndex: metric === 'count' ? undefined : valueColIndex,
      includeInExport: true,
    });
    setTitle('');
    setComposerOpen(false);
  };

  const formatTooltipValue = (value: number, computed: ComputedChart) => {
    if (computed.valueFormat === 'currency') {
      return formatCurrency(value, workbook.currencySymbol);
    }
    return value.toLocaleString();
  };

  return (
    <div className="space-y-5">
      {/* Header Row */}
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl font-bold tracking-tight text-slate-900">
            Dynamic Charts
          </h1>
          <p className="mt-1 text-sm text-slate-500">
            Auto-generated visuals linked to your workbook rows ·{' '}
            <span className="tabular-nums font-medium text-slate-700">
              {exportCount} of {charts.length} included in .xlsx dashboard
            </span>
          </p>
        </div>

        <button
          type="button"
          onClick={() => setComposerOpen((v) => !v)}
          className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-white rounded-md whitespace-nowrap shrink-0 cursor-pointer hover:opacity-90 transition-opacity"
          style={{ backgroundColor: theme.accent }}
        >
          {composerOpen ? <X className="w-4 h-4" aria-hidden="true" /> : <Plus className="w-4 h-4" aria-hidden="true" />}
          <span>{composerOpen ? 'Close Builder' : 'Add Chart'}</span>
        </button>
      </div>

      {/* Inline Chart Composer */}
      {composerOpen && (
        <form
          onSubmit={handleCreate}
          className="bg-white border border-slate-200 rounded-lg p-5 grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4 items-end"
        >
          <div className="lg:col-span-2">
            <label htmlFor="chart-title-input" className="block text-xs font-medium text-slate-700 mb-1">
              Chart Title
            </label>
            <input
              id="chart-title-input"
              type="text"
              value={title}
              onChange={(e) => setTitle(e.target.value)}
              placeholder="e.g. Fees Collected by Project"
              className="w-full px-3 py-2 text-sm border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/30 focus:border-teal-600"
            />
          </div>

          <div>
            <label htmlFor="chart-kind-select" className="block text-xs font-medium text-slate-700 mb-1">
              Chart Type
            </label>
            <select
              id="chart-kind-select"
              value={kind}
              onChange={(e) => setKind(e.target.value as ChartKind)}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/30 focus:border-teal-600"
            >
              {CHART_KIND_OPTIONS.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor="chart-dim-select" className="block text-xs font-medium text-slate-700 mb-1">
              Category / Axis
            </label>
            <select
              id="chart-dim-select"
              value={dimensionColIndex}
              onChange={(e) => setDimensionColIndex(Number(e.target.value))}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/30 focus:border-teal-600"
            >
              {workbook.columns.map((col) => (
                <option key={col.key} value={col.index}>
                  {col.displayLabel}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor="chart-metric-select" className="block text-xs font-medium text-slate-700 mb-1">
              Aggregation
            </label>
            <select
              id="chart-metric-select"
              value={metric}
              onChange={(e) => setMetric(e.target.value as ChartMetric)}
              className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/30 focus:border-teal-600"
            >
              <option value="count">Row Count</option>
              {numericCols.length > 0 && <option value="sum">Sum Numeric</option>}
              {numericCols.length > 0 && <option value="average">Average Numeric</option>}
            </select>
          </div>

          {metric !== 'count' && numericCols.length > 0 && (
            <div className="sm:col-span-2 lg:col-span-2">
              <label htmlFor="chart-val-select" className="block text-xs font-medium text-slate-700 mb-1">
                Value Column
              </label>
              <select
                id="chart-val-select"
                value={valueColIndex}
                onChange={(e) => setValueColIndex(Number(e.target.value))}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/30 focus:border-teal-600"
              >
                {numericCols.map((col) => (
                  <option key={col.key} value={col.index}>
                    {col.displayLabel}
                  </option>
                ))}
              </select>
            </div>
          )}

          <div className="flex items-center justify-end gap-2 lg:col-span-5 pt-1 border-t border-slate-100">
            <button
              type="button"
              onClick={() => setComposerOpen(false)}
              className="px-3.5 py-1.5 text-sm font-medium text-slate-600 hover:text-slate-900 cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="submit"
              className="px-4 py-1.5 text-sm font-medium text-white rounded-md cursor-pointer hover:opacity-90"
              style={{ backgroundColor: theme.accent }}
            >
              Create Chart
            </button>
          </div>
        </form>
      )}

      {/* Charts Grid */}
      {computedCharts.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-lg p-12 text-center">
          <p className="text-sm font-medium text-slate-800">No charts configured yet.</p>
          <p className="mt-1 text-xs text-slate-500">
            Click Add Chart above to visualize any category and numeric column from your workbook.
          </p>
        </div>
      ) : (
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-5">
          {computedCharts.map((cc) => {
            const { spec, data, seriesKeys } = cc;
            const isStacked = spec.kind === 'stacked-bar';
            const getSeriesColor = (key: string, idx: number) =>
              spec.metric === 'status-breakdown' && STATUS_COLORS[key]
                ? STATUS_COLORS[key]
                : theme.chartColors[idx % theme.chartColors.length];

            return (
              <article
                key={spec.id}
                className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col min-w-0"
              >
                <div className="flex items-start justify-between gap-3 mb-4">
                  <div className="min-w-0">
                    <h2 className="font-display text-base font-semibold text-slate-900 truncate">
                      {spec.title}
                    </h2>
                    {spec.subtitle && (
                      <p className="mt-0.5 text-xs text-slate-500 truncate">{spec.subtitle}</p>
                    )}
                  </div>
                  <div className="flex items-center gap-2 shrink-0">
                    <button
                      type="button"
                      onClick={() => onToggleExport(spec.id)}
                      aria-pressed={spec.includeInExport}
                      title="Include this native chart inside the exported .xlsx file"
                      className={`inline-flex items-center gap-1 px-2 py-1 text-xs font-medium rounded border transition-colors cursor-pointer whitespace-nowrap ${
                        spec.includeInExport
                          ? 'bg-teal-50 border-teal-200 text-teal-800'
                          : 'bg-white border-slate-200 text-slate-500 hover:text-slate-800'
                      }`}
                    >
                      {spec.includeInExport && <Check className="w-3 h-3" aria-hidden="true" />}
                      <span>In .xlsx</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => onDeleteChart(spec.id)}
                      aria-label={`Remove chart ${spec.title}`}
                      className="p-1.5 text-slate-400 hover:text-rose-600 rounded transition-colors cursor-pointer"
                    >
                      <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
                    </button>
                  </div>
                </div>

                <div className={spec.kind === 'hbar' && data.length > 8 ? 'h-[320px] w-full min-w-0' : 'h-[290px] w-full min-w-0'}>
                  {data.length === 0 ? (
                    <div className="h-full flex items-center justify-center text-xs text-slate-400">
                      Not enough data to plot this chart yet.
                    </div>
                  ) : spec.kind === 'doughnut' ? (
                    <ResponsiveContainer width="100%" height="100%">
                      <PieChart margin={{ top: 4, right: 8, bottom: 20, left: 8 }}>
                        <Pie
                          data={data}
                          dataKey={seriesKeys[0]}
                          nameKey="name"
                          cx="50%"
                          cy="45%"
                          innerRadius={56}
                          outerRadius={88}
                          paddingAngle={2}
                          isAnimationActive={false}
                        >
                          {data.map((entry, idx) => (
                            <Cell
                              key={`slice-${entry.name}`}
                              fill={theme.chartColors[idx % theme.chartColors.length]}
                            />
                          ))}
                        </Pie>
                        <Tooltip
                          formatter={(val: unknown) => formatTooltipValue(Number(val ?? 0), cc)}
                          contentStyle={{
                            borderRadius: 6,
                            border: '1px solid #E2E8F0',
                            fontSize: 12,
                          }}
                        />
                        <Legend verticalAlign="bottom" height={28} wrapperStyle={{ fontSize: 12 }} />
                      </PieChart>
                    </ResponsiveContainer>
                  ) : spec.kind === 'line' ? (
                    <ResponsiveContainer width="100%" height="100%">
                      <LineChart data={data} margin={{ top: 8, right: 16, left: 0, bottom: 24 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" />
                        <XAxis
                          dataKey="name"
                          tick={{ fontSize: 11, fill: '#475569' }}
                          angle={data.length > 6 ? -20 : 0}
                          textAnchor={data.length > 6 ? 'end' : 'middle'}
                        />
                        <YAxis tick={{ fontSize: 11, fill: '#64748B' }} allowDecimals={false} />
                        <Tooltip
                          formatter={(val: unknown) => formatTooltipValue(Number(val ?? 0), cc)}
                          contentStyle={{
                            borderRadius: 6,
                            border: '1px solid #E2E8F0',
                            fontSize: 12,
                          }}
                        />
                        {seriesKeys.map((key, idx) => (
                          <Line
                            key={key}
                            type="monotone"
                            dataKey={key}
                            stroke={getSeriesColor(key, idx)}
                            strokeWidth={2.5}
                            dot={{ r: 4, fill: getSeriesColor(key, idx) }}
                            isAnimationActive={false}
                          />
                        ))}
                      </LineChart>
                    </ResponsiveContainer>
                  ) : spec.kind === 'hbar' ? (
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart
                        data={data}
                        layout="vertical"
                        margin={{ top: 4, right: 20, left: 8, bottom: 4 }}
                      >
                        <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" horizontal={false} />
                        <XAxis type="number" tick={{ fontSize: 11, fill: '#64748B' }} allowDecimals={false} />
                        <YAxis
                          type="category"
                          dataKey="name"
                          width={126}
                          interval={0}
                          tick={{ fontSize: 11, fill: '#334155' }}
                        />
                        <Tooltip
                          formatter={(val: unknown) => formatTooltipValue(Number(val ?? 0), cc)}
                          contentStyle={{
                            borderRadius: 6,
                            border: '1px solid #E2E8F0',
                            fontSize: 12,
                          }}
                        />
                        {seriesKeys.map((key, idx) => (
                          <Bar
                            key={key}
                            dataKey={key}
                            fill={getSeriesColor(key, idx)}
                            radius={[0, 4, 4, 0]}
                            isAnimationActive={false}
                          />
                        ))}
                      </BarChart>
                    </ResponsiveContainer>
                  ) : (
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={data} margin={{ top: 8, right: 16, left: 4, bottom: 38 }}>
                        <CartesianGrid strokeDasharray="3 3" stroke="#E2E8F0" vertical={false} />
                        <XAxis
                          dataKey="name"
                          tick={{ fontSize: 11, fill: '#475569' }}
                          interval={0}
                          height={44}
                          angle={data.length > 6 ? -26 : 0}
                          textAnchor={data.length > 6 ? 'end' : 'middle'}
                        />
                        <YAxis
                          tick={{ fontSize: 11, fill: '#64748B' }}
                          tickFormatter={(v) =>
                            cc.valueFormat === 'currency'
                              ? v >= 1000
                                ? `${workbook.currencySymbol}${Math.round(v / 1000)}k`
                                : `${workbook.currencySymbol}${v}`
                              : String(v)
                          }
                        />
                        <Tooltip
                          formatter={(val: unknown) => formatTooltipValue(Number(val ?? 0), cc)}
                          contentStyle={{
                            borderRadius: 6,
                            border: '1px solid #E2E8F0',
                            fontSize: 12,
                          }}
                        />
                        {seriesKeys.length > 1 && <Legend verticalAlign="bottom" wrapperStyle={{ fontSize: 12, paddingTop: 10 }} />}
                        {seriesKeys.map((key, idx) => (
                          <Bar
                            key={key}
                            dataKey={key}
                            stackId={isStacked ? 'stack' : undefined}
                            fill={getSeriesColor(key, idx)}
                            radius={isStacked ? [0, 0, 0, 0] : [4, 4, 0, 0]}
                            isAnimationActive={false}
                          />
                        ))}
                      </BarChart>
                    </ResponsiveContainer>
                  )}
                </div>
              </article>
            );
          })}
        </div>
      )}
    </div>
  );
}
