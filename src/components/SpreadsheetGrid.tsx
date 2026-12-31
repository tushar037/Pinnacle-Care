import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  ArrowUpDown,
  ExternalLink,
  Pin,
  PinOff,
  Plus,
  Search,
  Trash2,
} from 'lucide-react';
import type {
  DataAnomaly,
  ExcelTheme,
  ExcelThemeId,
  ParsedWorkbook,
  SheetColumn,
} from '../types/sheet';
import {
  computeRowProgress,
  computeSummaryRow,
  formatCurrency,
  formatDateShort,
  parseNumber,
  shortGroupName,
} from '../utils/sheetEngine';
import { THEME_LIST } from '../utils/themes';

interface SpreadsheetGridProps {
  workbook: ParsedWorkbook;
  theme: ExcelTheme;
  onChangeTheme: (id: ExcelThemeId) => void;
  onUpdateCell: (rowId: string, colIndex: number, value: string) => void;
  onAddRow: () => void;
  onDeleteRow: (rowId: string) => void;
  onUpdateMeta: (title: string, subtitle: string) => void;
  onJumpToHealth: () => void;
  highlightedCell: { rowId: string; colIndex: number } | null;
  onClearHighlight: () => void;
  pinnedRowIds: string[];
  onTogglePinRow: (rowId: string) => void;
  onClearPinnedRows: () => void;
  readOnly?: boolean;
  canEditMeta?: boolean;
  remotelyUpdatedRowIds?: Set<string>;
  liveCaption?: string;
}

const SERVICE_STATUS_OPTIONS = ['Done', 'In Progress', 'Pending', 'Not Needed'];
const PAYMENT_STATUS_OPTIONS = ['Received', 'Paid', 'Pending', 'Overdue'];
const GENERIC_STATUS_OPTIONS = ['Done', 'Completed', 'In Progress', 'Pending', 'Not Needed', 'Paid'];

function getStatusCellStyle(value: string): { bg: string; color: string } {
  const v = value.trim().toLowerCase();
  if (v === 'done' || v === 'complete' || v === 'completed' || v === 'received' || v === 'paid' || v === 'approved') {
    return { bg: '#ECFDF5', color: '#166534' };
  }
  if (v === 'in progress') {
    return { bg: '#FFFBEB', color: '#92400E' };
  }
  if (v === 'not needed' || v === 'n/a') {
    return { bg: '#F1F5F9', color: '#64748B' };
  }
  if (v === 'overdue' || v === 'error') {
    return { bg: '#FEF2F2', color: '#991B1B' };
  }
  if (v === 'pending') {
    return { bg: '#F8FAFC', color: '#475569' };
  }
  return { bg: 'transparent', color: '#0F172A' };
}

export function SpreadsheetGrid({
  workbook,
  theme,
  onChangeTheme,
  onUpdateCell,
  onAddRow,
  onDeleteRow,
  onUpdateMeta,
  onJumpToHealth,
  highlightedCell,
  onClearHighlight,
  pinnedRowIds,
  onTogglePinRow,
  onClearPinnedRows,
  readOnly = false,
  canEditMeta = true,
  remotelyUpdatedRowIds,
  liveCaption,
}: SpreadsheetGridProps) {
  const [search, setSearch] = useState('');
  const [activeGroupId, setActiveGroupId] = useState<string>('all');
  const [rowFilter, setRowFilter] = useState<'all' | 'issues' | 'completed' | 'pending'>('all');
  const [sortCol, setSortCol] = useState<number | null>(null);
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('asc');
  const [editingCell, setEditingCell] = useState<{ rowId: string; colIndex: number } | null>(null);
  const [editDraft, setEditDraft] = useState('');
  const [editingTitle, setEditingTitle] = useState(false);
  const [titleDraft, setTitleDraft] = useState('');
  const [subtitleDraft, setSubtitleDraft] = useState('');
  const [activeRowId, setActiveRowId] = useState<string | null>(null);

  const anomalyMap = useMemo(() => {
    const map = new Map<string, DataAnomaly>();
    for (const a of workbook.anomalies) {
      map.set(`${a.rowId}:${a.colIndex}`, a);
    }
    return map;
  }, [workbook.anomalies]);

  const rowsWithIssues = useMemo(() => new Set(workbook.anomalies.map((a) => a.rowId)), [workbook.anomalies]);

  const visibleColumns = useMemo(() => {
    if (activeGroupId === 'all') return workbook.columns;
    return workbook.columns.filter((c) => c.groupId === activeGroupId || c.isPrimaryId && c.index <= 2);
  }, [workbook.columns, activeGroupId]);

  const visibleGroups = useMemo(() => {
    if (activeGroupId !== 'all') {
      const result: Array<{ id: string; label: string; colSpan: number; paletteIndex: number }> = [];
      for (const col of visibleColumns) {
        const last = result[result.length - 1];
        if (last && last.id === col.groupId) {
          last.colSpan++;
        } else {
          const orig = workbook.groups.find((g) => g.id === col.groupId);
          result.push({
            id: col.groupId,
            label: orig?.label || col.groupLabel,
            colSpan: 1,
            paletteIndex: orig?.paletteIndex ?? 0,
          });
        }
      }
      return result;
    }
    return workbook.groups.map((g) => ({
      id: g.id,
      label: g.label,
      colSpan: g.endCol - g.startCol + 1,
      paletteIndex: g.paletteIndex,
    }));
  }, [workbook.groups, activeGroupId, visibleColumns]);

  const filteredRows = useMemo(() => {
    const q = search.trim().toLowerCase();
    let list = workbook.rows.filter((row) => {
      if (rowFilter === 'issues' && !rowsWithIssues.has(row.id)) return false;
      if (rowFilter === 'completed') {
        if (workbook.meta.isServiceChecklist) {
          const prog = computeRowProgress(row.cells, workbook.columns);
          if (prog.done === 0) return false;
        } else {
          const statusCol = workbook.columns.find((c) => c.type === 'status');
          if (!statusCol || !/^(done|completed|complete|paid|received)$/i.test((row.cells[statusCol.index] || '').trim())) {
            return false;
          }
        }
      }
      if (rowFilter === 'pending') {
        if (workbook.meta.isServiceChecklist) {
          const prog = computeRowProgress(row.cells, workbook.columns);
          if (prog.ratio >= 1) return false;
        } else {
          const statusCol = workbook.columns.find((c) => c.type === 'status');
          if (!statusCol || !/pending|progress/i.test((row.cells[statusCol.index] || '').trim())) {
            return false;
          }
        }
      }
      if (!q) return true;
      return row.cells.some((c) => c.toLowerCase().includes(q));
    });

    if (sortCol !== null) {
      const col = workbook.columns[sortCol];
      list = [...list].sort((a, b) => {
        const av = (a.cells[sortCol] || '').trim();
        const bv = (b.cells[sortCol] || '').trim();
        if (col && (col.type === 'currency' || col.type === 'number')) {
          const an = parseNumber(av) ?? -Infinity;
          const bn = parseNumber(bv) ?? -Infinity;
          return sortDir === 'asc' ? an - bn : bn - an;
        }
        return sortDir === 'asc' ? av.localeCompare(bv) : bv.localeCompare(av);
      });
    }
    return list;
  }, [workbook, search, rowFilter, rowsWithIssues, sortCol, sortDir]);

  const pinnedSet = useMemo(() => new Set(pinnedRowIds), [pinnedRowIds]);

  const originalIndexMap = useMemo(() => {
    const map = new Map<string, number>();
    filteredRows.forEach((row, idx) => map.set(row.id, idx + 1));
    return map;
  }, [filteredRows]);

  const pinnedRows = useMemo(
    () =>
      pinnedRowIds
        .map((id) => workbook.rows.find((r) => r.id === id))
        .filter((r): r is NonNullable<typeof r> => Boolean(r)),
    [pinnedRowIds, workbook.rows]
  );

  const regularRows = useMemo(
    () => filteredRows.filter((r) => !pinnedSet.has(r.id)),
    [filteredRows, pinnedSet]
  );

  const getRowShortLabel = (rowId: string): string => {
    const row = workbook.rows.find((r) => r.id === rowId);
    if (!row) return 'Row';
    const primaryCol =
      workbook.columns.find((c) => /wing & unit|unit no|deal id|vendor|account/i.test(c.label)) ||
      workbook.columns[0];
    const val = primaryCol ? (row.cells[primaryCol.index] || '').trim() : '';
    const idx = workbook.rows.findIndex((r) => r.id === rowId) + 1;
    return val || `Row ${idx}`;
  };

  const summaryRow = useMemo(() => computeSummaryRow(workbook), [workbook]);

  const handleSort = (colIndex: number) => {
    if (sortCol === colIndex) {
      if (sortDir === 'asc') setSortDir('desc');
      else {
        setSortCol(null);
        setSortDir('asc');
      }
    } else {
      setSortCol(colIndex);
      setSortDir('asc');
    }
  };

  const startEdit = (rowId: string, col: SheetColumn, currentValue: string) => {
    setActiveRowId(rowId);
    if (readOnly || col.isProgressColumn || col.isProgressBarColumn) return;
    onClearHighlight();
    setEditingCell({ rowId, colIndex: col.index });
    setEditDraft(currentValue);
  };

  const commitEdit = () => {
    if (!editingCell) return;
    onUpdateCell(editingCell.rowId, editingCell.colIndex, editDraft);
    setEditingCell(null);
  };

  const getStatusOptions = (col: SheetColumn): string[] => {
    if (col.isPaymentStatus) return PAYMENT_STATUS_OPTIONS;
    if (col.isServiceStatus) return SERVICE_STATUS_OPTIONS;
    return GENERIC_STATUS_OPTIONS;
  };

  const renderDataRow = (row: (typeof workbook.rows)[number], isPinned: boolean, renderIdx: number) => {
    const isActiveRow = activeRowId === row.id;
    const isRemoteUpdated = Boolean(remotelyUpdatedRowIds?.has(row.id));
    const displayRowNum =
      originalIndexMap.get(row.id) ??
      workbook.rows.findIndex((r) => r.id === row.id) + 1;
    const isZebra = !isPinned && renderIdx % 2 === 1;
    const baseRowBg = isRemoteUpdated
      ? '#DCFCE7'
      : isPinned
        ? '#FEF9C3'
        : isActiveRow
          ? '#F0FDFA'
          : isZebra
            ? theme.zebraBg
            : '#FFFFFF';
    const pinnedCellShadow = isPinned
      ? 'inset 0 1px 0 #F59E0B, inset 0 -1px 0 #D97706'
      : undefined;
    const rowBorderClass = isPinned ? 'border-b border-amber-500' : 'border-b border-slate-200/80';
    const prog = workbook.meta.isServiceChecklist
      ? computeRowProgress(row.cells, workbook.columns)
      : null;
    const rowLabel = getRowShortLabel(row.id);

    return (
      <tr
        key={row.id}
        data-pinned={isPinned ? 'true' : undefined}
        data-row-label={rowLabel}
        className="group"
        style={{ backgroundColor: baseRowBg }}
      >
        <td
          className={`sticky left-0 ${isPinned ? 'z-30' : 'z-10'} w-14 min-w-[56px] max-w-[56px] px-1.5 py-1.5 ${rowBorderClass} border-r ${isPinned ? 'border-r-amber-400' : 'border-r-slate-200'} text-center font-mono font-normal text-[11px] tabular-nums`}
          style={{
            backgroundColor: isPinned ? '#FDE68A' : baseRowBg,
            boxShadow: pinnedCellShadow,
          }}
        >
          <button
            type="button"
            onClick={() => onTogglePinRow(row.id)}
            aria-pressed={isPinned}
            aria-label={
              isPinned
                ? `Unfreeze row ${displayRowNum} (${rowLabel})`
                : `Highlight and freeze row ${displayRowNum} (${rowLabel})`
            }
            title={isPinned ? 'Click to unfreeze row' : 'Click to highlight & freeze row'}
            className={`w-full inline-flex items-center justify-center gap-0.5 px-1 py-0.5 rounded transition-colors cursor-pointer ${
              isPinned
                ? 'text-amber-950 font-semibold'
                : 'text-slate-500 hover:text-amber-800 hover:bg-amber-100/70'
            }`}
          >
            <Pin
              className={`w-3 h-3 shrink-0 transition-opacity ${
                isPinned ? 'opacity-100 fill-amber-700 text-amber-800' : 'opacity-0 group-hover:opacity-75'
              }`}
              aria-hidden="true"
            />
            <span>{displayRowNum}</span>
          </button>
        </td>

        {visibleColumns.map((col) => {
          const val = row.cells[col.index] || '';
          const isEditing =
            editingCell?.rowId === row.id && editingCell.colIndex === col.index;
          const anomaly = anomalyMap.get(`${row.id}:${col.index}`);
          const isHighlighted =
            highlightedCell?.rowId === row.id && highlightedCell.colIndex === col.index;
          const isStickyPrimary = col.index === 1 && workbook.meta.isServiceChecklist;
          const stickyBg = isPinned
            ? '#FEF08A'
            : isStickyPrimary
              ? baseRowBg
              : undefined;
          const statusStyle =
            col.type === 'status' && val ? getStatusCellStyle(val) : null;
          const cellBg = isHighlighted
            ? '#FDE68A'
            : isPinned
              ? statusStyle && statusStyle.color !== '#475569'
                ? statusStyle.bg
                : isStickyPrimary
                  ? '#FEF08A'
                  : '#FEF9C3'
              : statusStyle?.bg || stickyBg || baseRowBg;
          const cellColor = statusStyle?.color;
          const tdStickyClass = isPinned
            ? isStickyPrimary
              ? 'sticky left-14 z-30 font-semibold text-slate-900'
              : ''
            : isStickyPrimary
              ? 'sticky left-14 z-10 font-medium text-slate-900'
              : '';
          const tdStyle: React.CSSProperties = {
            backgroundColor: cellBg,
            color: cellColor,
            boxShadow: isPinned
              ? isStickyPrimary
                ? 'inset 0 1px 0 #F59E0B, inset 0 -1px 0 #D97706, 1px 0 0 #D97706'
                : pinnedCellShadow
              : isStickyPrimary
                ? '1px 0 0 #E2E8F0'
                : undefined,
          };

          // Inline editor
          if (isEditing) {
            if (col.type === 'status') {
              return (
                <td
                  key={col.key}
                  className={`p-0.5 ${rowBorderClass} border-r border-slate-200 font-normal ${tdStickyClass}`}
                  style={tdStyle}
                >
                  <select
                    autoFocus
                    value={editDraft}
                    onChange={(e) => {
                      onUpdateCell(row.id, col.index, e.target.value);
                      setEditingCell(null);
                    }}
                    onBlur={() => setEditingCell(null)}
                    aria-label={`Edit ${col.displayLabel} for row ${displayRowNum}`}
                    className="w-full px-2 py-1.5 text-xs bg-white border border-teal-600 rounded focus:outline-none"
                  >
                    <option value="">(Blank)</option>
                    {getStatusOptions(col).map((opt) => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>
                </td>
              );
            }
            return (
              <td
                key={col.key}
                className={`p-0.5 ${rowBorderClass} border-r border-slate-200 font-normal ${tdStickyClass}`}
                style={tdStyle}
              >
                <input
                  autoFocus
                  type="text"
                  value={editDraft}
                  onChange={(e) => setEditDraft(e.target.value)}
                  onBlur={commitEdit}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') commitEdit();
                    if (e.key === 'Escape') setEditingCell(null);
                  }}
                  aria-label={`Edit ${col.displayLabel} for row ${displayRowNum}`}
                  className="w-full px-2 py-1.5 text-xs bg-white border border-teal-600 rounded focus:outline-none font-mono"
                />
              </td>
            );
          }

          // Progress Bar column
          if (col.isProgressBarColumn && prog) {
            const pct = Math.round(prog.ratio * 100);
            return (
              <td
                key={col.key}
                onClick={() => setActiveRowId(row.id)}
                className={`px-3 py-2 ${rowBorderClass} border-r border-slate-200/80 whitespace-nowrap font-normal ${tdStickyClass}`}
                style={tdStyle}
              >
                <div className="flex items-center gap-2">
                  <div className="w-20 h-2 bg-slate-200 rounded-full overflow-hidden">
                    <div
                      className="h-full rounded-full transition-all duration-200"
                      style={{
                        width: `${pct}%`,
                        backgroundColor:
                          pct >= 100
                            ? '#16A34A'
                            : pct > 0
                              ? theme.accent
                              : '#CBD5E1',
                      }}
                    />
                  </div>
                  <span className="font-mono text-[11px] tabular-nums text-slate-600 w-8 text-right">
                    {pct}%
                  </span>
                </div>
              </td>
            );
          }

          // Overall Progress computed text
          if (col.isProgressColumn && prog) {
            return (
              <td
                key={col.key}
                onClick={() => setActiveRowId(row.id)}
                className={`px-3 py-2 ${rowBorderClass} border-r border-slate-200/80 text-center font-mono text-[11px] font-medium tabular-nums text-slate-700 whitespace-nowrap ${tdStickyClass}`}
                style={tdStyle}
              >
                {prog.label}
              </td>
            );
          }

          // Display text formatting
          let displayContent: React.ReactNode = val || (
            <span className="text-slate-300">—</span>
          );
          if (col.type === 'currency' && val) {
            const num = parseNumber(val);
            displayContent = num !== null ? formatCurrency(num, workbook.currencySymbol) : val;
          } else if (col.type === 'number' && val) {
            const num = parseNumber(val);
            displayContent = num !== null ? num.toLocaleString() : val;
          } else if (col.type === 'date' && val) {
            displayContent = formatDateShort(val);
          } else if (col.type === 'url' && val && /^https?:\/\//i.test(val)) {
            displayContent = (
              <a
                href={val}
                target="_blank"
                rel="noopener noreferrer"
                onClick={(e) => e.stopPropagation()}
                className="inline-flex items-center gap-1 text-blue-700 hover:underline max-w-[180px] truncate"
              >
                <span className="truncate">Open portal</span>
                <ExternalLink className="w-3 h-3 shrink-0" aria-hidden="true" />
              </a>
            );
          }

          const isNumeric = col.type === 'currency' || col.type === 'number' || col.type === 'integer-id' || col.type === 'phone';
          const alignClass =
            col.type === 'currency' || col.type === 'number'
              ? 'text-right'
              : col.type === 'status' || col.type === 'date'
                ? 'text-center'
                : 'text-left';

          return (
            <td
              key={col.key}
              onClick={() => startEdit(row.id, col, val)}
              title={
                anomaly
                  ? `${anomaly.category}: ${anomaly.message} (Click to edit)`
                  : 'Click to edit cell'
              }
              className={`px-3 py-2 ${rowBorderClass} border-r border-slate-200/80 cursor-text transition-colors ${alignClass} ${
                isNumeric ? 'font-mono tabular-nums' : ''
              } ${col.type === 'status' ? 'font-medium' : 'font-normal'} ${tdStickyClass} ${
                isHighlighted
                  ? 'ring-2 ring-inset ring-amber-500'
                  : anomaly
                    ? 'underline decoration-wavy decoration-amber-500 underline-offset-4'
                    : ''
              } ${col.type === 'text' ? 'max-w-[260px] truncate' : 'whitespace-nowrap'}`}
              style={tdStyle}
            >
              {displayContent}
            </td>
          );
        })}

        <td
          className={`px-2 py-2 ${rowBorderClass} text-center font-normal`}
          style={{
            backgroundColor: baseRowBg,
            boxShadow: pinnedCellShadow,
          }}
        >
          {!readOnly && (
            <button
              type="button"
              onClick={() => onDeleteRow(row.id)}
              aria-label={`Delete row ${displayRowNum}`}
              title="Delete row"
              className="p-1 text-slate-300 hover:text-rose-600 rounded transition-colors cursor-pointer opacity-70 group-hover:opacity-100"
            >
              <Trash2 className="w-3.5 h-3.5" aria-hidden="true" />
            </button>
          )}
        </td>
      </tr>
    );
  };

  return (
    <div className="space-y-4">
      {/* Toolbar: Search, Filters, Theme Picker, Add Row */}
      <div className="bg-white border border-slate-200 rounded-lg p-3 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2.5">
          <div className="relative">
            <Search className="w-4 h-4 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" aria-hidden="true" />
            <input
              type="search"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search units, owners, IDs..."
              aria-label="Search spreadsheet rows"
              className="pl-8 pr-3 py-1.5 w-56 sm:w-64 text-sm bg-slate-50 border border-slate-200 rounded-md text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-teal-600/30 focus:border-teal-600"
            />
          </div>

          <div className="flex items-center bg-slate-100 p-0.5 rounded-md" role="group" aria-label="Filter rows">
            {(
              [
                ['all', `All (${workbook.rows.length})`],
                ['issues', `Issues (${rowsWithIssues.size})`],
                ['completed', workbook.meta.isServiceChecklist ? 'Active Progress' : 'Done'],
                ['pending', 'Pending'],
              ] as const
            ).map(([id, label]) => (
              <button
                key={id}
                type="button"
                onClick={() => setRowFilter(id)}
                className={`px-2.5 py-1 text-xs font-medium rounded whitespace-nowrap shrink-0 transition-colors cursor-pointer ${
                  rowFilter === id
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {label}
              </button>
            ))}
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          {/* Theme swatch selector */}
          <div className="flex items-center gap-2.5" role="group" aria-label="Workbook theme">
            <span className="text-xs text-slate-500 whitespace-nowrap">Theme:</span>
            <div className="flex items-center gap-2">
              {THEME_LIST.map((t) => (
                <button
                  key={t.id}
                  type="button"
                  onClick={() => onChangeTheme(t.id)}
                  title={t.name}
                  aria-label={`Apply ${t.name} theme`}
                  aria-pressed={theme.id === t.id}
                  className={`w-5 h-5 rounded-full border transition-transform cursor-pointer ${
                    theme.id === t.id ? 'scale-110 ring-2 ring-offset-1 ring-slate-800 border-white' : 'border-slate-300 opacity-80 hover:opacity-100'
                  }`}
                  style={{ backgroundColor: t.bannerBg }}
                />
              ))}
            </div>
          </div>

          {!readOnly && (
            <>
              <span className="h-4 w-px bg-slate-200 hidden sm:inline-block" aria-hidden="true" />
              <button
                type="button"
                onClick={onAddRow}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 rounded-md hover:bg-slate-50 whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                <span>Add Row</span>
              </button>
            </>
          )}
        </div>
      </div>

      {/* Group filter tabs when workbook has multiple column groups */}
      {workbook.groups.length > 1 && (
        <div className="flex items-center gap-4 overflow-x-auto pb-1 border-b border-slate-200" role="tablist" aria-label="Column groups">
          <button
            type="button"
            role="tab"
            aria-selected={activeGroupId === 'all'}
            onClick={() => setActiveGroupId('all')}
            className={`pb-2 text-xs font-medium whitespace-nowrap shrink-0 border-b-2 transition-colors cursor-pointer ${
              activeGroupId === 'all'
                ? 'text-slate-900'
                : 'text-slate-500 border-transparent hover:text-slate-800'
            }`}
            style={activeGroupId === 'all' ? { borderColor: theme.accent } : undefined}
          >
            All Columns ({workbook.columns.length})
          </button>
          {workbook.groups.map((grp) => {
            const active = activeGroupId === grp.id;
            const span = grp.endCol - grp.startCol + 1;
            return (
              <button
                key={grp.id}
                type="button"
                role="tab"
                aria-selected={active}
                onClick={() => setActiveGroupId(grp.id)}
                className={`pb-2 text-xs font-medium whitespace-nowrap shrink-0 border-b-2 transition-colors cursor-pointer ${
                  active ? 'text-slate-900' : 'text-slate-500 border-transparent hover:text-slate-800'
                }`}
                style={active ? { borderColor: theme.accent } : undefined}
              >
                {shortGroupName(grp.label)} ({span})
              </button>
            );
          })}
        </div>
      )}

      {/* Main Workbook Frame */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        {/* Editable Banner Header inside the sheet */}
        <div
          className="px-5 py-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3"
          style={{ backgroundColor: theme.bannerBg, color: theme.bannerText }}
        >
          <div className="min-w-0 flex-1">
            {editingTitle && canEditMeta && !readOnly ? (
              <div className="space-y-1.5 max-w-2xl">
                <input
                  type="text"
                  autoFocus
                  value={titleDraft}
                  onChange={(e) => setTitleDraft(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      onUpdateMeta(titleDraft.trim() || workbook.title, subtitleDraft);
                      setEditingTitle(false);
                    }
                    if (e.key === 'Escape') setEditingTitle(false);
                  }}
                  aria-label="Workbook title"
                  className="w-full px-2 py-1 text-base font-display font-bold bg-white/15 border border-white/30 rounded text-white focus:outline-none"
                />
                <input
                  type="text"
                  value={subtitleDraft}
                  onChange={(e) => setSubtitleDraft(e.target.value)}
                  onBlur={() => {
                    onUpdateMeta(titleDraft.trim() || workbook.title, subtitleDraft);
                    setEditingTitle(false);
                  }}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter') {
                      onUpdateMeta(titleDraft.trim() || workbook.title, subtitleDraft);
                      setEditingTitle(false);
                    }
                    if (e.key === 'Escape') setEditingTitle(false);
                  }}
                  aria-label="Workbook subtitle"
                  className="w-full px-2 py-0.5 text-xs bg-white/10 border border-white/25 rounded text-white focus:outline-none"
                />
              </div>
            ) : canEditMeta && !readOnly ? (
              <button
                type="button"
                onClick={() => {
                  setTitleDraft(workbook.title);
                  setSubtitleDraft(workbook.subtitle);
                  setEditingTitle(true);
                }}
                className="text-left group cursor-pointer focus-visible:outline-2 focus-visible:outline-white/70 rounded-sm"
                title="Click to rename workbook"
              >
                <h1 className="font-display text-lg sm:text-xl font-bold tracking-tight text-white">
                  {workbook.title}
                </h1>
                <p className="mt-0.5 text-xs sm:text-sm opacity-85" style={{ color: theme.subtitleText }}>
                  {workbook.subtitle}
                </p>
              </button>
            ) : (
              <div>
                <h1 className="font-display text-lg sm:text-xl font-bold tracking-tight text-white">
                  {workbook.title}
                </h1>
                <p className="mt-0.5 text-xs sm:text-sm opacity-85" style={{ color: theme.subtitleText }}>
                  {workbook.subtitle}
                </p>
              </div>
            )}
          </div>

          <div className="flex items-center gap-3 text-xs shrink-0" style={{ color: theme.subtitleText }}>
            <span className="tabular-nums">{filteredRows.length} rows</span>
            <span aria-hidden="true">·</span>
            <span className="tabular-nums">{workbook.changes.length} auto-cleaned</span>
            {workbook.anomalies.length > 0 && (
              <>
                <span aria-hidden="true">·</span>
                <button
                  type="button"
                  onClick={onJumpToHealth}
                  className="inline-flex items-center gap-1 underline underline-offset-2 text-amber-200 hover:text-white cursor-pointer"
                >
                  <AlertTriangle className="w-3.5 h-3.5" aria-hidden="true" />
                  <span>{workbook.anomalies.length} review items</span>
                </button>
              </>
            )}
          </div>
        </div>

        {/* Optional Required Docs note bar */}
        {workbook.docNotes.length > 0 && (
          <div className="px-5 py-2 bg-amber-50/70 border-b border-amber-200/70 text-xs text-amber-900 flex flex-wrap items-center gap-x-4 gap-y-1">
            <span className="font-semibold">Required docs:</span>
            {workbook.docNotes.map((note, idx) => (
              <span key={idx} className="text-amber-800">
                {note}
              </span>
            ))}
          </div>
        )}

        {/* Active frozen working row strip */}
        {pinnedRows.length > 0 && (
          <div className="px-5 py-2 bg-amber-100/80 border-b border-amber-300/80 flex flex-wrap items-center justify-between gap-2 text-xs text-amber-950">
            <div className="flex items-center gap-2 min-w-0">
              <Pin className="w-3.5 h-3.5 text-amber-700 shrink-0" aria-hidden="true" />
              <span className="font-medium truncate">
                {pinnedRows.length === 1
                  ? `Highlighted & frozen: ${getRowShortLabel(pinnedRows[0].id)}`
                  : `${pinnedRows.length} rows highlighted & frozen: ${pinnedRows.map((r) => getRowShortLabel(r.id)).join(', ')}`}
              </span>
            </div>
            <button
              type="button"
              onClick={onClearPinnedRows}
              className="inline-flex items-center gap-1 px-2.5 py-1 text-xs font-medium text-amber-950 bg-white border border-amber-300 rounded hover:bg-amber-50 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <PinOff className="w-3 h-3" aria-hidden="true" />
              <span>Unfreeze{pinnedRows.length > 1 ? ' All' : ''}</span>
            </button>
          </div>
        )}

        {/* Horizontally Scrollable Table Grid */}
        <div className="sheet-scroll overflow-x-auto max-h-[620px] overflow-y-auto">
          <table className="w-full border-separate border-spacing-0 text-left text-xs">
            <thead className="sticky top-0 z-30">
              {/* Group header tier */}
              {visibleGroups.length > 1 || (visibleGroups[0] && visibleGroups[0].label !== 'DATA TABLE') ? (
                <tr>
                  <th
                    className="sticky left-0 z-40 w-14 min-w-[56px] max-w-[56px] px-2 py-1.5 bg-slate-200 border-b border-r border-slate-300 text-center text-[10px] font-mono text-slate-600"
                    aria-label="Pin row"
                  >
                    #
                  </th>
                  {visibleGroups.map((grp) => {
                    const pal = theme.groupPalette[grp.paletteIndex % theme.groupPalette.length];
                    return (
                      <th
                        key={grp.id}
                        colSpan={grp.colSpan}
                        className="px-3 py-1.5 border-b border-r text-[10px] font-display font-bold tracking-wide text-center whitespace-nowrap"
                        style={{
                          backgroundColor: pal.bg,
                          color: pal.text,
                          borderColor: pal.border,
                        }}
                      >
                        {grp.label}
                      </th>
                    );
                  })}
                  <th className="w-10 px-2 py-1.5 bg-slate-200 border-b border-slate-300" aria-label="Actions" />
                </tr>
              ) : null}

              {/* Column header tier */}
              <tr>
                <th
                  className="sticky left-0 z-40 w-14 min-w-[56px] max-w-[56px] px-2 py-2.5 border-b border-r border-slate-600/40 text-center font-mono text-[11px]"
                  style={{ backgroundColor: theme.headerBg, color: theme.headerText }}
                >
                  Row
                </th>
                {visibleColumns.map((col) => {
                  const isSorted = sortCol === col.index;
                  const alignRight = col.type === 'currency' || col.type === 'number';
                  const alignCenter = col.type === 'status' || col.type === 'progress' || col.type === 'date';
                  const isStickyPrimary = col.index === 1 && workbook.meta.isServiceChecklist;
                  return (
                    <th
                      key={col.key}
                      className={`px-3 py-2.5 border-b border-r border-slate-600/30 font-semibold whitespace-nowrap select-none ${
                        isStickyPrimary ? 'sticky left-14 z-40' : ''
                      }`}
                      style={{
                        backgroundColor: theme.headerBg,
                        color: theme.headerText,
                        minWidth: `${Math.max(col.width * 7, 108)}px`,
                        boxShadow: isStickyPrimary ? '1px 0 0 rgba(148,163,184,0.35)' : undefined,
                      }}
                    >
                      <button
                        type="button"
                        onClick={() => handleSort(col.index)}
                        className={`w-full flex items-center gap-1 cursor-pointer hover:opacity-85 ${
                          alignRight ? 'justify-end' : alignCenter ? 'justify-center' : 'justify-between'
                        }`}
                        title={`Sort by ${col.displayLabel}`}
                      >
                        <span>{col.label}</span>
                        {isSorted ? (
                          sortDir === 'asc' ? (
                            <ArrowUp className="w-3 h-3 shrink-0" aria-hidden="true" />
                          ) : (
                            <ArrowDown className="w-3 h-3 shrink-0" aria-hidden="true" />
                          )
                        ) : (
                          <ArrowUpDown className="w-3 h-3 opacity-35 shrink-0" aria-hidden="true" />
                        )}
                      </button>
                    </th>
                  );
                })}
                <th
                  className="w-10 px-2 py-2.5 border-b border-slate-600/30 text-center"
                  style={{ backgroundColor: theme.headerBg, color: theme.headerText }}
                >
                  <span className="sr-only">Delete</span>
                </th>
              </tr>

              {/* Highlighted & frozen working rows live inside sticky thead for zero scroll seam */}
              {pinnedRows.map((row, idx) => renderDataRow(row, true, idx))}
            </thead>

            <tbody>
              {pinnedRows.length === 0 && regularRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={visibleColumns.length + 2}
                    className="py-12 px-6 text-center text-sm text-slate-500"
                  >
                    No rows match your current filter. Try clearing the search query or selecting All rows.
                  </td>
                </tr>
              ) : (
                regularRows.map((row, renderIdx) => renderDataRow(row, false, renderIdx))
              )}
            </tbody>

            {/* Totals Summary Footer Row */}
            {workbook.rows.length > 0 && (
              <tfoot className="sticky bottom-0 z-20">
                <tr className="font-semibold text-slate-900">
                  <td
                    className="sticky left-0 z-30 w-14 min-w-[56px] max-w-[56px] px-2 py-2.5 border-r border-slate-200 text-center text-[10px] font-mono text-slate-500"
                    style={{
                      backgroundColor: theme.totalBg,
                      boxShadow: `inset 0 2px 0 ${theme.totalBorder}`,
                    }}
                  >
                    Σ
                  </td>
                  {visibleColumns.map((col) => {
                    const summaryVal = summaryRow[col.index] || '';
                    const isStickyPrimary = col.index === 1 && workbook.meta.isServiceChecklist;
                    const alignClass =
                      col.type === 'currency' || col.type === 'number'
                        ? 'text-right font-mono tabular-nums'
                        : col.type === 'status' || col.type === 'progress'
                          ? 'text-center font-mono tabular-nums'
                          : 'text-left';
                    return (
                      <td
                        key={col.key}
                        className={`px-3 py-2.5 border-r border-slate-200/80 whitespace-nowrap ${alignClass} ${
                          isStickyPrimary ? 'sticky left-14 z-30' : ''
                        }`}
                        style={{
                          backgroundColor: theme.totalBg,
                          boxShadow: isStickyPrimary
                            ? `inset 0 2px 0 ${theme.totalBorder}, 1px 0 0 #E2E8F0`
                            : `inset 0 2px 0 ${theme.totalBorder}`,
                        }}
                      >
                        {summaryVal}
                      </td>
                    );
                  })}
                  <td
                    className="px-2 py-2.5"
                    style={{
                      backgroundColor: theme.totalBg,
                      boxShadow: `inset 0 2px 0 ${theme.totalBorder}`,
                    }}
                  />
                </tr>
              </tfoot>
            )}
          </table>
        </div>

        {/* Quiet inline caption below sheet */}
        <div className="px-4 py-2.5 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
          <span>
            {liveCaption ||
              'Click a row number to highlight & freeze it at the top. Click any cell to edit values live.'}
          </span>
          <span className="tabular-nums">
            Showing {filteredRows.length} of {workbook.rows.length} rows
          </span>
        </div>
      </div>
    </div>
  );
}
