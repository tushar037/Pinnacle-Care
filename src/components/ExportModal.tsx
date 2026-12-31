import { useState } from 'react';
import { Download, FileSpreadsheet, FileText, X } from 'lucide-react';
import type { ChartSpec, ExcelThemeId, ExportOptions, ParsedWorkbook } from '../types/sheet';
import { THEME_LIST } from '../utils/themes';

interface ExportModalProps {
  isOpen: boolean;
  onClose: () => void;
  workbook: ParsedWorkbook;
  charts: ChartSpec[];
  themeId: ExcelThemeId;
  onExportXlsx: (options: ExportOptions) => Promise<void>;
  onExportCsv: (fileName: string) => void;
  onExportJson: (fileName: string) => void;
}

const CURRENCY_OPTIONS = [
  { symbol: '₹', label: 'INR (₹)' },
  { symbol: '$', label: 'USD ($)' },
  { symbol: '€', label: 'EUR (€)' },
  { symbol: '£', label: 'GBP (£)' },
];

export function ExportModal({
  isOpen,
  onClose,
  workbook,
  charts,
  themeId,
  onExportXlsx,
  onExportCsv,
  onExportJson,
}: ExportModalProps) {
  const defaultBase = workbook.title
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_|_$/g, '') || 'formatted_workbook';

  const [fileName, setFileName] = useState(defaultBase);
  const [selectedTheme, setSelectedTheme] = useState<ExcelThemeId>(themeId);
  const [currencySymbol, setCurrencySymbol] = useState(workbook.currencySymbol || '₹');
  const [includeDashboard, setIncludeDashboard] = useState(true);
  const [includeSummaryData, setIncludeSummaryData] = useState(true);
  const [includeQualityLog, setIncludeQualityLog] = useState(true);
  const [includeDocsRow, setIncludeDocsRow] = useState(true);
  const [isExporting, setIsExporting] = useState(false);

  if (!isOpen) return null;

  const activeChartsCount = charts.filter((c) => c.includeInExport).length;

  const handleXlsx = async () => {
    setIsExporting(true);
    try {
      await onExportXlsx({
        fileName: `${fileName.trim() || defaultBase}.xlsx`,
        themeId: selectedTheme,
        currencySymbol,
        includeDashboard,
        includeSummaryData,
        includeQualityLog,
        includeDocsRow,
      });
      onClose();
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="export-modal-title"
    >
      <div className="bg-white border border-slate-200 rounded-xl shadow-xl w-full max-w-lg overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
          <div>
            <h2 id="export-modal-title" className="font-display text-lg font-bold text-slate-900">
              Export Styled Workbook
            </h2>
            <p className="text-xs text-slate-500">
              Generates a live .xlsx file with formulas, styling, and native Excel charts
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close export dialog"
            className="p-1.5 text-slate-400 hover:text-slate-700 rounded-md cursor-pointer"
          >
            <X className="w-4 h-4" aria-hidden="true" />
          </button>
        </div>

        <div className="p-5 space-y-5">
          {/* File Name & Currency */}
          <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
            <div className="sm:col-span-2">
              <label htmlFor="export-filename" className="block text-xs font-medium text-slate-700 mb-1">
                File Name
              </label>
              <div className="flex items-center border border-slate-300 rounded-md overflow-hidden focus-within:ring-2 focus-within:ring-teal-600/30 focus-within:border-teal-600">
                <input
                  id="export-filename"
                  type="text"
                  value={fileName}
                  onChange={(e) => setFileName(e.target.value)}
                  className="flex-1 px-3 py-2 text-sm text-slate-900 focus:outline-none min-w-0"
                />
                <span className="px-2.5 py-2 text-xs font-mono text-slate-500 bg-slate-50 border-l border-slate-200">
                  .xlsx
                </span>
              </div>
            </div>
            <div>
              <label htmlFor="export-currency" className="block text-xs font-medium text-slate-700 mb-1">
                Currency
              </label>
              <select
                id="export-currency"
                value={currencySymbol}
                onChange={(e) => setCurrencySymbol(e.target.value)}
                className="w-full px-3 py-2 text-sm bg-white border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-teal-600/30 focus:border-teal-600"
              >
                {CURRENCY_OPTIONS.map((c) => (
                  <option key={c.symbol} value={c.symbol}>
                    {c.label}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {/* Excel Theme Picker */}
          <div>
            <span className="block text-xs font-medium text-slate-700 mb-2">Workbook Color Theme</span>
            <div className="grid grid-cols-2 gap-2.5">
              {THEME_LIST.map((t) => {
                const active = selectedTheme === t.id;
                return (
                  <button
                    key={t.id}
                    type="button"
                    onClick={() => setSelectedTheme(t.id)}
                    aria-pressed={active}
                    className={`p-2.5 rounded-lg border text-left transition-colors cursor-pointer ${
                      active ? 'border-slate-900 bg-slate-50' : 'border-slate-200 hover:border-slate-300'
                    }`}
                  >
                    <div className="flex items-center gap-2">
                      <span
                        className="w-4 h-4 rounded-sm shrink-0"
                        style={{ backgroundColor: t.bannerBg }}
                        aria-hidden="true"
                      />
                      <span className="text-xs font-semibold text-slate-900 truncate">{t.name}</span>
                    </div>
                    <p className="mt-1 text-[11px] text-slate-500 truncate">{t.description}</p>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Included Tabs */}
          <div className="space-y-2">
            <span className="block text-xs font-medium text-slate-700">Included Sheets</span>
            <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={includeDashboard}
                onChange={(e) => setIncludeDashboard(e.target.checked)}
                className="mt-0.5 rounded accent-teal-700"
              />
              <span>
                <strong className="font-medium text-slate-900">Executive Dashboard</strong> — Formula-backed KPI cards &amp; {activeChartsCount} embedded native Excel charts
              </span>
            </label>
            <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={includeSummaryData}
                onChange={(e) => setIncludeSummaryData(e.target.checked)}
                className="mt-0.5 rounded accent-teal-700"
              />
              <span>
                <strong className="font-medium text-slate-900">Summary Data</strong> — Aggregated source tables linked directly to charts
              </span>
            </label>
            <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={includeQualityLog}
                onChange={(e) => setIncludeQualityLog(e.target.checked)}
                className="mt-0.5 rounded accent-teal-700"
              />
              <span>
                <strong className="font-medium text-slate-900">Data Quality Log</strong> — {workbook.changes.length} fixes &amp; {workbook.anomalies.length} anomalies audit sheet
              </span>
            </label>
            {workbook.docNotes.length > 0 && (
              <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={includeDocsRow}
                  onChange={(e) => setIncludeDocsRow(e.target.checked)}
                  className="mt-0.5 rounded accent-teal-700"
                />
                <span>
                  <strong className="font-medium text-slate-900">Required Docs Note Row</strong> — Preserves document checklist notes above headers
                </span>
              </label>
            )}
          </div>
        </div>

        {/* Footer Buttons */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => onExportCsv(`${fileName.trim() || defaultBase}.csv`)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 cursor-pointer"
            >
              <FileText className="w-3.5 h-3.5" aria-hidden="true" />
              <span>CSV</span>
            </button>
            <button
              type="button"
              onClick={() => onExportJson(`${fileName.trim() || defaultBase}.json`)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 cursor-pointer"
            >
              <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
              <span>JSON</span>
            </button>
          </div>

          <button
            type="button"
            disabled={isExporting}
            onClick={() => void handleXlsx()}
            className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-white rounded-md cursor-pointer hover:opacity-90 disabled:opacity-60"
            style={{ backgroundColor: '#0F766E' }}
          >
            <Download className="w-4 h-4" aria-hidden="true" />
            <span>{isExporting ? 'Building .xlsx...' : 'Download .xlsx Workbook'}</span>
          </button>
        </div>
      </div>
    </div>
  );
}
