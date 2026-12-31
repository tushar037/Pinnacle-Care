import { useRef, useState } from 'react';
import { FileSpreadsheet, Table2, Upload } from 'lucide-react';
import * as XLSX from 'xlsx';
import type { ExcelTheme, ParsedWorkbook } from '../types/sheet';
import { SAMPLE_DATASETS, type SampleDataset } from '../data/samples';
import { parseRawToMatrix } from '../utils/sheetEngine';

interface RawInputViewProps {
  currentWorkbook: ParsedWorkbook;
  theme: ExcelTheme;
  onGenerateFromRaw: (rawText: string, sourceName: string, datasetId: string, currencyOverride?: string) => void;
  onLoadSample: (sample: SampleDataset) => void;
}

export function RawInputView({
  currentWorkbook,
  theme,
  onGenerateFromRaw,
  onLoadSample,
}: RawInputViewProps) {
  const [draft, setDraft] = useState(currentWorkbook.rawText);
  const [sourceName, setSourceName] = useState(currentWorkbook.sourceName);
  const [isDragging, setIsDragging] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const previewInfo = (() => {
    const { matrix, delimiter } = parseRawToMatrix(draft);
    const maxCols = matrix.reduce((m, r) => Math.max(m, r.length), 0);
    return { rows: matrix.length, cols: maxCols, delimiter };
  })();

  const handleFile = async (file: File) => {
    setErrorMsg(null);
    const ext = file.name.split('.').pop()?.toLowerCase() || '';
    try {
      if (ext === 'xlsx' || ext === 'xls' || ext === 'ods') {
        const buffer = await file.arrayBuffer();
        const wb = XLSX.read(buffer, { type: 'array' });
        const firstSheet = wb.SheetNames[0];
        if (!firstSheet) {
          setErrorMsg('The uploaded spreadsheet file contains no sheets.');
          return;
        }
        const csv = XLSX.utils.sheet_to_csv(wb.Sheets[firstSheet], { blankrows: true });
        setDraft(csv);
        setSourceName(file.name);
        onGenerateFromRaw(csv, file.name, `upload-${Date.now()}`);
      } else {
        const text = await file.text();
        setDraft(text);
        setSourceName(file.name);
        onGenerateFromRaw(text, file.name, `upload-${Date.now()}`);
      }
    } catch {
      setErrorMsg('Could not read that file. Please upload a valid CSV, TSV, Excel (.xlsx/.xls), or JSON file.');
    }
  };

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!draft.trim()) {
      setErrorMsg('Paste CSV, TSV, JSON data or upload a file first.');
      return;
    }
    setErrorMsg(null);
    onGenerateFromRaw(draft, sourceName || 'Pasted Data', `custom-${Date.now()}`);
  };

  return (
    <div className="space-y-6">
      <div>
        <h1 className="font-display text-2xl font-bold tracking-tight text-slate-900">
          Raw Data Input
        </h1>
        <p className="mt-1 text-sm text-slate-500">
          Upload a CSV, TSV, Excel, or JSON file — or paste messy spreadsheet text directly to auto-format and chart it.
        </p>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 items-start">
        {/* Left: Upload & Paste Form */}
        <div className="lg:col-span-2 space-y-4">
          {/* Drag and Drop File Zone */}
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDragging(false);
              const file = e.dataTransfer.files?.[0];
              if (file) void handleFile(file);
            }}
            className={`bg-white border-2 border-dashed rounded-lg px-6 py-7 text-center transition-colors ${
              isDragging ? 'border-teal-600 bg-teal-50/40' : 'border-slate-300'
            }`}
          >
            <Upload className="w-6 h-6 text-slate-400 mx-auto mb-2" aria-hidden="true" />
            <p className="text-sm font-medium text-slate-800">
              Drop your spreadsheet file here, or{' '}
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="underline underline-offset-2 cursor-pointer"
                style={{ color: theme.accent }}
              >
                browse files
              </button>
            </p>
            <p className="mt-1 text-xs text-slate-500">Supports .csv, .tsv, .xlsx, .xls, and .json</p>
            <input
              ref={fileInputRef}
              type="file"
              accept=".csv,.tsv,.xlsx,.xls,.ods,.json,.txt"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                if (file) void handleFile(file);
                e.target.value = '';
              }}
            />
          </div>

          {/* Paste Box */}
          <form onSubmit={handleSubmit} className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-4 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
              <label htmlFor="raw-data-textarea" className="text-sm font-semibold text-slate-900">
                Paste Raw CSV, TSV, or JSON
              </label>
              <div className="text-xs font-mono tabular-nums text-slate-500">
                {previewInfo.rows} rows · {previewInfo.cols} columns ·{' '}
                {previewInfo.delimiter === '\t' ? 'TSV' : previewInfo.delimiter === 'JSON' ? 'JSON' : previewInfo.delimiter === ';' ? 'Semicolon' : 'CSV'}
              </div>
            </div>
            <textarea
              id="raw-data-textarea"
              value={draft}
              onChange={(e) => {
                setDraft(e.target.value);
                setErrorMsg(null);
              }}
              rows={12}
              placeholder="Paste rows directly from Excel, Google Sheets, or a CSV export..."
              className="w-full p-4 font-mono text-xs text-slate-800 bg-slate-50/40 focus:outline-none focus:bg-white resize-y"
            />
            {errorMsg && (
              <div className="px-4 py-2 bg-rose-50 border-t border-rose-200 text-xs text-rose-700">
                {errorMsg}
              </div>
            )}
            <div className="px-4 py-3 border-t border-slate-200 bg-slate-50 flex flex-wrap items-center justify-between gap-3">
              <input
                type="text"
                value={sourceName}
                onChange={(e) => setSourceName(e.target.value)}
                aria-label="Dataset name"
                placeholder="Dataset name"
                className="px-3 py-1.5 text-xs bg-white border border-slate-300 rounded-md text-slate-700 w-56 focus:outline-none focus:border-teal-600"
              />
              <button
                type="submit"
                className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-white rounded-md cursor-pointer hover:opacity-90"
                style={{ backgroundColor: theme.accent }}
              >
                <Table2 className="w-4 h-4" aria-hidden="true" />
                <span>Format &amp; Generate Sheet</span>
              </button>
            </div>
          </form>
        </div>

        {/* Right: Sample Presets & Structure Detection Summary */}
        <aside className="space-y-4">
          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-3">
            <h2 className="font-display text-sm font-semibold text-slate-900">
              Load Sample Datasets
            </h2>
            <div className="divide-y divide-slate-100">
              {SAMPLE_DATASETS.map((sample) => (
                <div key={sample.id} className="py-3 first:pt-1 last:pb-1">
                  <div className="flex items-start gap-2.5">
                    <FileSpreadsheet className="w-4 h-4 text-slate-400 mt-0.5 shrink-0" aria-hidden="true" />
                    <div className="min-w-0 flex-1">
                      <p className="text-sm font-medium text-slate-900">{sample.name}</p>
                      <p className="mt-0.5 text-xs text-slate-500 leading-relaxed">
                        {sample.description}
                      </p>
                      <button
                        type="button"
                        onClick={() => onLoadSample(sample)}
                        className="mt-2 text-xs font-medium underline underline-offset-2 cursor-pointer"
                        style={{ color: theme.accent }}
                      >
                        Load dataset
                      </button>
                    </div>
                  </div>
                </div>
              ))}
            </div>
          </div>

          <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-2.5">
            <h2 className="font-display text-sm font-semibold text-slate-900">
              Current Parse Summary
            </h2>
            <dl className="text-xs space-y-2">
              <div className="flex justify-between gap-2">
                <dt className="text-slate-500">Header row detected</dt>
                <dd className="font-mono tabular-nums text-slate-900">
                  Row {currentWorkbook.meta.headerRowIndex + 1}
                </dd>
              </div>
              <div className="flex justify-between gap-2">
                <dt className="text-slate-500">Group header banner</dt>
                <dd className="font-mono tabular-nums text-slate-900">
                  {currentWorkbook.meta.groupHeaderRowIndex !== null
                    ? `Row ${currentWorkbook.meta.groupHeaderRowIndex + 1}`
                    : 'None'}
                </dd>
              </div>
              <div className="flex justify-between gap-2">
                <dt className="text-slate-500">Banner rows cleaned</dt>
                <dd className="font-mono tabular-nums text-slate-900">
                  {currentWorkbook.meta.titleRowsSkipped.length}
                </dd>
              </div>
              <div className="flex justify-between gap-2">
                <dt className="text-slate-500">Summary footer separated</dt>
                <dd className="font-mono text-slate-900">
                  {currentWorkbook.meta.summaryFooterExtracted ? 'Yes' : 'No'}
                </dd>
              </div>
              <div className="flex justify-between gap-2">
                <dt className="text-slate-500">Detected currency</dt>
                <dd className="font-mono text-slate-900">{currentWorkbook.currencySymbol}</dd>
              </div>
            </dl>
          </div>
        </aside>
      </div>
    </div>
  );
}
