import Papa from 'papaparse';
import type {
  ChartDataPoint,
  ChartSpec,
  CleaningChange,
  CleaningRuleConfig,
  CleaningRuleId,
  ColumnType,
  ComputedChart,
  DataAnomaly,
  KpiMetric,
  ParsedWorkbook,
  RawDetectionMeta,
  SheetColumn,
  SheetGroup,
  SheetRow,
} from '../types/sheet';

export const DEFAULT_CLEANING_RULES: CleaningRuleConfig[] = [
  {
    id: 'trimWhitespace',
    label: 'Trim Leading & Trailing Spaces',
    description: 'Removes hidden spaces such as "Pending ", "Pinnacle ", and "Titanium ".',
    enabled: true,
  },
  {
    id: 'collapseSpaces',
    label: 'Collapse Double Spaces & Honorifics',
    description: 'Cleans double spaces inside names and duplicate titles like "Mr MR".',
    enabled: true,
  },
  {
    id: 'normalizeStatus',
    label: 'Standardize Status Labels',
    description: 'Unifies status terms ("Complete" → "Done", consistent title casing).',
    enabled: true,
  },
  {
    id: 'fixFormulaErrors',
    label: 'Repair Broken Formula Errors',
    description: 'Replaces #REF!, #DIV/0!, #VALUE!, and #N/A with clean blank or recalculated values.',
    enabled: true,
  },
  {
    id: 'stripIdDecimals',
    label: 'Strip Stray .00 From IDs',
    description: 'Turns float-formatted IDs like "1040107714.00" into clean integers.',
    enabled: true,
  },
  {
    id: 'normalizeUrls',
    label: 'Normalize Payment & Receipt URLs',
    description: 'Adds "https://" to bare links so they export as clickable Excel hyperlinks.',
    enabled: true,
  },
  {
    id: 'normalizeDates',
    label: 'Unify Date Formats',
    description: 'Converts mixed D/M/YYYY and M/D/YYYY dates into ISO YYYY-MM-DD.',
    enabled: true,
  },
  {
    id: 'fixCategoryTypos',
    label: 'Normalize Project & Category Typos',
    description: 'Fixes known misspellings like "Dimond" → "Diamond" and unifies casing.',
    enabled: true,
  },
];

const FORMULA_ERROR_REGEX = /^#(REF|DIV\/0|VALUE|NAME\?|N\/A|NUM|NULL)!?$/i;
const EMAIL_REGEX = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const DATE_LIKE_REGEX = /^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})$/;
const ISO_DATE_REGEX = /^(\d{4})-(\d{1,2})-(\d{1,2})$/;
const URL_LIKE_REGEX = /^(https?:\/\/)?([a-z0-9-]+\.)+[a-z]{2,}(:\d+)?(\/\S*)?$/i;
const PHONE_REGEX = /^[+]?[\d\s\-()]{8,15}$/;

const KNOWN_CATEGORY_TYPOS: Record<string, string> = {
  dimond: 'Diamond',
  pinnacle: 'Pinnacle',
  titanium: 'Titanium',
  happinest: 'Happinest',
};

export function parseNumber(raw: string): number | null {
  if (!raw) return null;
  const cleaned = raw.replace(/[₹$€£,\s%]/g, '').trim();
  if (!cleaned || FORMULA_ERROR_REGEX.test(cleaned)) return null;
  if (!/^-?\d+(\.\d+)?$/.test(cleaned)) return null;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

export function detectCurrencySymbol(matrix: string[][]): string {
  const flat = matrix.slice(0, 12).flat().join(' ');
  if (flat.includes('₹') || /\b(INR|Rs\.?|Adhar|Aadhaar|MNGL|PCMC)\b/i.test(flat)) return '₹';
  if (flat.includes('€') || /\bEUR\b/i.test(flat)) return '€';
  if (flat.includes('£') || /\bGBP\b/i.test(flat)) return '£';
  return '$';
}

export function parseRawToMatrix(rawText: string): { matrix: string[][]; delimiter: string } {
  const trimmed = rawText.trim();
  if (!trimmed) return { matrix: [], delimiter: ',' };

  // JSON array support
  if (trimmed.startsWith('[') || trimmed.startsWith('{')) {
    try {
      const parsed = JSON.parse(trimmed);
      const arr = Array.isArray(parsed) ? parsed : [parsed];
      if (arr.length > 0 && typeof arr[0] === 'object' && arr[0] !== null) {
        const headers = Array.from(
          new Set(arr.flatMap((item) => Object.keys(item as Record<string, unknown>)))
        );
        const rows = arr.map((item) =>
          headers.map((h) => {
            const val = (item as Record<string, unknown>)[h];
            return val === null || val === undefined ? '' : String(val);
          })
        );
        return { matrix: [headers, ...rows], delimiter: 'JSON' };
      }
    } catch {
      // Fall through to CSV parser
    }
  }

  // Pick delimiter using first few non-empty lines
  const sampleLines = trimmed.split(/\r?\n/).slice(0, 10);
  const countChar = (ch: string) => sampleLines.reduce((acc, l) => acc + l.split(ch).length - 1, 0);
  const tabCount = countChar('\t');
  const commaCount = countChar(',');
  const semiCount = countChar(';');

  let delimiter = ',';
  if (tabCount > commaCount && tabCount > semiCount) delimiter = '\t';
  else if (semiCount > commaCount * 1.2 && semiCount > tabCount) delimiter = ';';

  const result = Papa.parse<string[]>(trimmed, {
    delimiter,
    skipEmptyLines: false,
  });

  const matrix = (result.data || []).map((row) =>
    Array.isArray(row) ? row.map((c) => (c === null || c === undefined ? '' : String(c))) : []
  );

  // Normalize row width to maximum column count
  const maxCols = matrix.reduce((m, r) => Math.max(m, r.length), 0);
  const normalized = matrix.map((r) => {
    const copy = [...r];
    while (copy.length < maxCols) copy.push('');
    return copy;
  });

  // Remove completely trailing empty rows
  while (
    normalized.length > 0 &&
    normalized[normalized.length - 1].every((c) => c.trim() === '')
  ) {
    normalized.pop();
  }

  return { matrix: normalized, delimiter };
}

function nonEmptyCount(row: string[]): number {
  return row.reduce((acc, c) => acc + (c.trim() !== '' ? 1 : 0), 0);
}

function isSummaryFooterRow(row: string[]): boolean {
  const firstFilled = row.find((c) => c.trim() !== '')?.trim() || '';
  return /^(total|total summary|grand total|summary|subtotal|overall total)\b/i.test(firstFilled);
}

function inferDateOrder(matrix: string[][], startRow: number): 'DMY' | 'MDY' {
  let dmyEvidence = 0;
  let mdyEvidence = 0;
  for (let r = startRow; r < matrix.length; r++) {
    for (const cell of matrix[r]) {
      const m = cell.trim().match(DATE_LIKE_REGEX);
      if (!m) continue;
      const a = Number(m[1]);
      const b = Number(m[2]);
      if (a > 12 && b <= 12) dmyEvidence++;
      else if (b > 12 && a <= 12) mdyEvidence++;
    }
  }
  if (dmyEvidence >= mdyEvidence) return 'DMY';
  return 'MDY';
}

function normalizeDateString(raw: string, order: 'DMY' | 'MDY'): string | null {
  const t = raw.trim();
  const isoMatch = t.match(ISO_DATE_REGEX);
  if (isoMatch) {
    const y = isoMatch[1];
    const m = isoMatch[2].padStart(2, '0');
    const d = isoMatch[3].padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  const m = t.match(DATE_LIKE_REGEX);
  if (!m) return null;
  let a = Number(m[1]);
  let b = Number(m[2]);
  let y = Number(m[3]);
  if (y < 100) y += 2000;

  let day: number;
  let month: number;
  if (a > 12 && b <= 12) {
    day = a;
    month = b;
  } else if (b > 12 && a <= 12) {
    month = a;
    day = b;
  } else if (order === 'DMY') {
    day = a;
    month = b;
  } else {
    month = a;
    day = b;
  }

  if (month < 1 || month > 12 || day < 1 || day > 31) return null;
  return `${y}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

export function formatDateShort(iso: string): string {
  const m = iso.match(ISO_DATE_REGEX);
  if (!m) return iso;
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const monthIdx = Number(m[2]) - 1;
  if (monthIdx < 0 || monthIdx > 11) return iso;
  return `${m[3].padStart(2, '0')} ${months[monthIdx]} ${m[1]}`;
}

export function formatCurrency(value: number, symbol = '₹'): string {
  const locale = symbol === '₹' ? 'en-IN' : 'en-US';
  const rounded = Math.round(value * 100) / 100;
  const hasDecimals = Math.abs(rounded % 1) > 0.001;
  return `${symbol}${rounded.toLocaleString(locale, {
    minimumFractionDigits: hasDecimals ? 2 : 0,
    maximumFractionDigits: hasDecimals ? 2 : 0,
  })}`;
}

function toTitleCaseWord(word: string): string {
  if (!word) return word;
  return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
}

function inferColumnType(header: string, samples: string[]): ColumnType {
  const h = header.toLowerCase();
  const nonEmpty = samples.map((s) => s.trim()).filter((s) => s !== '' && !FORMULA_ERROR_REGEX.test(s));

  if (h.includes('progress bar')) return 'progress';
  if (h.includes('overall progress') || h.includes('completion')) return 'progress';
  if (h.includes('email')) return 'email';
  if (h.includes('mobile') || h.includes('phone') || h.includes('contact no')) return 'phone';
  if (h.includes('link') || h.includes('url') || h.includes('receipt')) return 'url';
  if (h.includes('date')) return 'date';
  if (h.includes('status') || h === 'all status check') return 'status';
  if (h.includes('fee') || h.includes('payment received') || h.includes('amount') || h.includes('revenue') || h.includes('budget') || h.includes('spend') || h.includes('value') || h.includes('price') || h.includes('salary') || h.includes('cost')) {
    return 'currency';
  }
  if (
    h.includes('consumer no') ||
    h.includes('bp no') ||
    h.includes('tax id') ||
    h.includes('property / tax') ||
    h.includes('application id') ||
    h.includes('adhar') ||
    h.includes('aadhaar') ||
    h.includes('meter no') ||
    h.includes('pan id')
  ) {
    return 'integer-id';
  }
  if (h.includes('%') || h.includes('percent') || h.includes('rate')) return 'percent';

  if (nonEmpty.length === 0) return 'text';

  const statusWords = new Set(['done', 'pending', 'in progress', 'not needed', 'complete', 'completed', 'paid', 'received', 'overdue', 'approved', 'open', 'closed']);
  const statusMatches = nonEmpty.filter((s) => statusWords.has(s.toLowerCase())).length;
  if (statusMatches / nonEmpty.length >= 0.5) return 'status';

  const emailMatches = nonEmpty.filter((s) => EMAIL_REGEX.test(s)).length;
  if (emailMatches / nonEmpty.length >= 0.5) return 'email';

  const urlMatches = nonEmpty.filter((s) => URL_LIKE_REGEX.test(s)).length;
  if (urlMatches / nonEmpty.length >= 0.5) return 'url';

  const numMatches = nonEmpty.filter((s) => parseNumber(s) !== null).length;
  if (numMatches / nonEmpty.length >= 0.7) {
    const hasCurrencySymbol = nonEmpty.some((s) => /[₹$€£]/.test(s));
    return hasCurrencySymbol ? 'currency' : 'number';
  }

  return 'text';
}

function estimateColumnWidth(label: string, samples: string[], type: ColumnType): number {
  const maxContentLen = samples.reduce((m, s) => Math.max(m, s.length), label.length);
  if (type === 'url') return Math.min(Math.max(maxContentLen * 0.85, 22), 34);
  if (type === 'email') return Math.min(Math.max(maxContentLen + 2, 20), 30);
  if (type === 'progress') return 18;
  if (type === 'status') return Math.max(15, label.length + 3);
  if (type === 'currency') return Math.max(16, label.length + 3);
  return Math.min(Math.max(maxContentLen + 3, 12), 36);
}

function detectStructure(matrix: string[][], sourceName: string): {
  title: string;
  subtitle: string;
  meta: RawDetectionMeta;
  groupHeaderRow: string[] | null;
  docNoteRow: string[] | null;
  headerRow: string[];
  dataRows: string[][];
} {
  const maxInspect = Math.min(matrix.length, 15);
  let headerRowIndex = 0;
  let bestScore = -1;

  for (let i = 0; i < maxInspect; i++) {
    const row = matrix[i];
    const count = nonEmptyCount(row);
    const hasHeaderKeywords = row.some((c) =>
      /\b(date|unit|name|owner|email|mobile|status|id|fee|payment|project|region|stage|vendor|department|amount|category|product|revenue)\b/i.test(c)
    );
    const looksLikeKpiValues = row.some((c) => /^\d+\s*\/\s*\d+$/.test(c.trim()) || /\bunits\b/i.test(c) && count < 10);
    const score = count * 2 + (hasHeaderKeywords ? 6 : 0) - (looksLikeKpiValues ? 12 : 0);
    if (score > bestScore) {
      bestScore = score;
      headerRowIndex = i;
    }
  }

  // Check if there is a group header row immediately above headerRowIndex
  let groupHeaderRowIndex: number | null = null;
  let groupHeaderRow: string[] | null = null;
  if (headerRowIndex >= 1) {
    const candidate = matrix[headerRowIndex - 1];
    const count = nonEmptyCount(candidate);
    if (count >= 2 && count <= Math.max(8, Math.floor(nonEmptyCount(matrix[headerRowIndex]) * 0.6))) {
      groupHeaderRowIndex = headerRowIndex - 1;
      groupHeaderRow = candidate;
    }
  }

  // Check for REQUIRED DOCS / note row above header
  let docNoteRowIndex: number | null = null;
  let docNoteRow: string[] | null = null;
  for (let i = 0; i < headerRowIndex; i++) {
    if (matrix[i].some((c) => /required docs|documents required|checklist notes/i.test(c))) {
      docNoteRowIndex = i;
      docNoteRow = matrix[i];
      break;
    }
  }

  // Extract main title and subtitle from rows above table
  const titleRowsSkipped: string[] = [];
  let title = '';
  let subtitle = '';
  const topLimit = groupHeaderRowIndex !== null ? groupHeaderRowIndex : headerRowIndex;
  for (let i = 0; i < topLimit; i++) {
    const filled = matrix[i].map((c) => c.trim()).filter(Boolean);
    if (filled.length === 0) continue;
    // Skip KPI summary strip rows
    const joined = filled.join(' · ');
    if (
      i === docNoteRowIndex ||
      /total units|mngl gas done|property tax done|share cert done|fees collected|overall completion/i.test(joined) ||
      filled.some((v) => /^\d+\s*\/\s*\d+$/.test(v) || /%\s*completed/i.test(v))
    ) {
      titleRowsSkipped.push(joined);
      continue;
    }
    if (filled.length === 1) {
      const val = filled[0];
      if (!title && val.length >= 14) {
        title = val;
      } else if (title && !subtitle && val.length >= 18) {
        subtitle = val;
      } else {
        titleRowsSkipped.push(val);
      }
    } else {
      titleRowsSkipped.push(joined);
    }
  }

  if (!title) {
    title = sourceName.replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ').trim() || 'Formatted Spreadsheet';
  }
  if (!subtitle) {
    subtitle = 'Automatically cleaned, structured, and enriched with dynamic formulas and charts';
  }

  // Separate trailing TOTAL/SUMMARY footer row if present
  const rawBody = matrix.slice(headerRowIndex + 1).filter((r) => nonEmptyCount(r) > 0);
  let summaryFooterExtracted: string[] | null = null;
  const dataRows: string[][] = [];
  for (let i = 0; i < rawBody.length; i++) {
    if (i >= rawBody.length - 2 && isSummaryFooterRow(rawBody[i])) {
      summaryFooterExtracted = rawBody[i];
    } else {
      dataRows.push(rawBody[i]);
    }
  }

  const headerRow = matrix[headerRowIndex].map((h, i) => h.trim() || `Column ${i + 1}`);
  const serviceStatusCount = headerRow.filter((h) =>
    /(light status|mngl status|tax status|share status)/i.test(h)
  ).length;

  const detectedCurrency = detectCurrencySymbol(matrix);

  return {
    title,
    subtitle,
    groupHeaderRow,
    docNoteRow,
    headerRow,
    dataRows,
    meta: {
      sourceName,
      delimiter: ',',
      totalRawRows: matrix.length,
      titleRowsSkipped,
      docNoteRowIndex,
      groupHeaderRowIndex,
      headerRowIndex,
      summaryFooterExtracted,
      isServiceChecklist: serviceStatusCount >= 2,
      detectedCurrency,
    },
  };
}

function buildGroupsAndColumns(
  headerRow: string[],
  groupHeaderRow: string[] | null,
  docNoteRow: string[] | null,
  dataRows: string[][],
  isServiceChecklist: boolean
): { groups: SheetGroup[]; columns: SheetColumn[]; docNotes: string[] } {
  const colCount = headerRow.length;
  const groups: SheetGroup[] = [];

  if (groupHeaderRow) {
    let currentLabel = 'GENERAL';
    let start = 0;
    for (let i = 0; i < colCount; i++) {
      const cell = (groupHeaderRow[i] || '').trim();
      if (cell !== '') {
        if (i > start) {
          groups.push({
            id: `grp-${groups.length}`,
            label: currentLabel,
            startCol: start,
            endCol: i - 1,
            paletteIndex: groups.length % 6,
          });
        }
        currentLabel = cell;
        start = i;
      }
    }
    groups.push({
      id: `grp-${groups.length}`,
      label: currentLabel,
      startCol: start,
      endCol: colCount - 1,
      paletteIndex: groups.length % 6,
    });
  } else {
    groups.push({
      id: 'grp-0',
      label: 'DATA TABLE',
      startCol: 0,
      endCol: colCount - 1,
      paletteIndex: 0,
    });
  }

  // Count duplicate header names so we can disambiguate them cleanly
  const headerCounts = new Map<string, number>();
  for (const h of headerRow) {
    const key = h.toLowerCase();
    headerCounts.set(key, (headerCounts.get(key) || 0) + 1);
  }

  const docNotes: string[] = [];
  if (docNoteRow) {
    for (let i = 0; i < docNoteRow.length; i++) {
      const txt = docNoteRow[i].trim();
      if (txt && !/^required docs$/i.test(txt)) {
        const g = groups.find((gr) => i >= gr.startCol && i <= gr.endCol);
        docNotes.push(g ? `${shortGroupName(g.label)}: ${txt}` : txt);
      }
    }
  }

  const columns: SheetColumn[] = headerRow.map((label, index) => {
    const grp = groups.find((g) => index >= g.startCol && index <= g.endCol) || groups[0];
    const samples = dataRows.map((r) => (r[index] || '').trim()).filter(Boolean);
    const lower = label.toLowerCase();
    const isDup = (headerCounts.get(lower) || 0) > 1;
    const displayLabel = isDup && grp.label !== 'DATA TABLE' ? `${shortGroupName(grp.label)} · ${label}` : label;
    const type = inferColumnType(label, samples);

    const isServiceStatus =
      isServiceChecklist &&
      /(light status|mngl status|tax status|share status)/i.test(label);
    const isPaymentStatus = /payment status/i.test(label);
    const isFeeColumn = /(total service fee|budget amount|deal value)/i.test(label);
    const isReceivedColumn = /(payment received|actual spend|weighted value)/i.test(label);
    const isProgressColumn = /^overall progress$/i.test(label);
    const isProgressBarColumn = /^progress bar$/i.test(label);
    const isPrimaryId =
      index === 0 ||
      /(wing & unit|unit no|deal id|invoice|account name)/i.test(label);
    const isCategoryColumn =
      /(project name|region|department|stage|category)/i.test(label);

    const requiredDocNote = docNoteRow && docNoteRow[index]?.trim() && !/^required docs$/i.test(docNoteRow[index].trim())
      ? docNoteRow[index].trim()
      : undefined;

    return {
      index,
      key: `col_${index}_${label.toLowerCase().replace(/[^a-z0-9]+/g, '_')}`,
      label,
      displayLabel,
      groupId: grp.id,
      groupLabel: grp.label,
      type,
      width: estimateColumnWidth(label, samples, type),
      isServiceStatus,
      isPaymentStatus,
      isFeeColumn,
      isReceivedColumn,
      isProgressColumn,
      isProgressBarColumn,
      isPrimaryId,
      isCategoryColumn,
      requiredDocNote,
    };
  });

  return { groups, columns, docNotes };
}

const PRESERVE_ACRONYMS = new Set(['MNGL', 'PAN', 'ID', 'GST', 'KYC', 'TDS', 'EMI', 'PDF', 'URL', 'PO', 'SO']);

export function shortGroupName(label: string): string {
  return label
    .replace(/\b(TRANSFER|INFORMATION|SUMMARY|BILLING &)\b/gi, '')
    .replace(/\s+/g, ' ')
    .trim()
    .split(' ')
    .map((w) => (PRESERVE_ACRONYMS.has(w.toUpperCase()) ? w.toUpperCase() : toTitleCaseWord(w)))
    .join(' ') || label;
}

export function isServiceComplete(value: string): boolean {
  const v = value.trim().toLowerCase();
  return v === 'done' || v === 'complete' || v === 'completed';
}

export function isServiceNotNeeded(value: string): boolean {
  const v = value.trim().toLowerCase();
  return v === 'not needed' || v === 'n/a' || v === 'na' || v === 'exempt';
}

export function computeRowProgress(cells: string[], columns: SheetColumn[]): { done: number; total: number; ratio: number; label: string } {
  const serviceCols = columns.filter((c) => c.isServiceStatus);
  if (serviceCols.length === 0) {
    return { done: 0, total: 0, ratio: 0, label: '' };
  }
  let done = 0;
  let applicable = 0;
  for (const col of serviceCols) {
    const val = (cells[col.index] || '').trim();
    if (isServiceNotNeeded(val)) {
      continue;
    }
    applicable++;
    if (isServiceComplete(val)) {
      done++;
    }
  }
  const denom = serviceCols.length;
  // Standardize out of applicable if some are Not Needed, or out of 4 for clarity
  const ratio = applicable > 0 ? done / applicable : 1;
  return {
    done,
    total: applicable > 0 ? applicable : denom,
    ratio,
    label: `${done}/${applicable > 0 ? applicable : denom} Done`,
  };
}

function getRowPrimaryLabel(row: SheetRow, columns: SheetColumn[]): string {
  const unitCol = columns.find((c) => /wing & unit|unit no|deal id|vendor|account/i.test(c.label));
  if (unitCol && row.cells[unitCol.index]?.trim()) return row.cells[unitCol.index].trim();
  const firstFilled = row.cells.find((c) => c.trim() !== '');
  return firstFilled?.trim() || `Row ${row.originalRowNumber}`;
}

export function applyCleaningRules(
  rawDataRows: SheetRow[],
  columns: SheetColumn[],
  rules: CleaningRuleConfig[],
  dateOrder: 'DMY' | 'MDY',
  isServiceChecklist: boolean
): { rows: SheetRow[]; changes: CleaningChange[] } {
  const enabled = new Set<CleaningRuleId>(rules.filter((r) => r.enabled).map((r) => r.id));
  const changes: CleaningChange[] = [];

  const cleanedRows: SheetRow[] = rawDataRows.map((row) => {
    const rowLabel = getRowPrimaryLabel(row, columns);
    const nextCells = row.cells.map((original, colIndex) => {
      const col = columns[colIndex];
      if (!col) return original;
      let val = original;

      const record = (ruleId: CleaningRuleId, before: string, after: string) => {
        if (before !== after) {
          changes.push({
            id: `chg-${row.id}-${colIndex}-${ruleId}`,
            ruleId,
            rowId: row.id,
            rowLabel,
            colIndex,
            colLabel: col.displayLabel,
            before,
            after,
          });
        }
      };

      // 1. Trim whitespace
      if (enabled.has('trimWhitespace')) {
        const trimmed = val.trim();
        if (trimmed !== val) {
          record('trimWhitespace', val, trimmed);
          val = trimmed;
        }
      }

      // 2. Fix formula errors
      if (enabled.has('fixFormulaErrors') && FORMULA_ERROR_REGEX.test(val.trim())) {
        record('fixFormulaErrors', val, '');
        val = '';
      }

      // 3. Collapse double spaces & duplicate honorifics
      if (enabled.has('collapseSpaces') && val) {
        let next = val.replace(/\s{2,}/g, ' ');
        next = next.replace(/\b(Mr|Mrs|Ms|Dr)\.?\s+(MR|MRS|MS|DR)\.?\s+/gi, (_, _a, b) => `${toTitleCaseWord(b)} `);
        if (next !== val) {
          record('collapseSpaces', val, next);
          val = next;
        }
      }

      // 4. Strip .00 on integer IDs and integer-like numeric values
      if (enabled.has('stripIdDecimals') && val) {
        if ((col.type === 'integer-id' || col.type === 'currency') && /^\d+\.00$/.test(val.trim())) {
          const next = val.trim().replace(/\.00$/, '');
          record('stripIdDecimals', val, next);
          val = next;
        }
      }

      // 5. Normalize URLs
      if (enabled.has('normalizeUrls') && col.type === 'url' && val) {
        const trimmed = val.trim();
        if (!/^https?:\/\//i.test(trimmed) && URL_LIKE_REGEX.test(trimmed)) {
          const next = `https://${trimmed}`;
          record('normalizeUrls', val, next);
          val = next;
        }
      }

      // 6. Normalize dates
      if (enabled.has('normalizeDates') && col.type === 'date' && val) {
        const iso = normalizeDateString(val, dateOrder);
        if (iso && iso !== val) {
          record('normalizeDates', val, iso);
          val = iso;
        }
      }

      // 7. Normalize status labels
      if (enabled.has('normalizeStatus') && col.type === 'status' && val) {
        const low = val.trim().toLowerCase();
        let next = val;
        if (col.isServiceStatus) {
          if (low === 'complete' || low === 'completed' || low === 'done') next = 'Done';
          else if (low === 'in progress' || low === 'inprogress' || low === 'wip') next = 'In Progress';
          else if (low === 'not needed' || low === 'n/a' || low === 'na') next = 'Not Needed';
          else if (low === 'pending') next = 'Pending';
        } else {
          if (low === 'complete') next = 'Completed';
          else if (low === 'completed') next = 'Completed';
          else if (low === 'done') next = 'Done';
          else if (low === 'pending') next = 'Pending';
          else if (low === 'in progress' || low === 'inprogress') next = 'In Progress';
          else if (low === 'not needed') next = 'Not Needed';
          else if (low === 'received') next = 'Received';
          else if (low === 'paid') next = 'Paid';
        }
        if (next !== val) {
          record('normalizeStatus', val, next);
          val = next;
        }
      }

      // 8. Category typo normalization
      if (enabled.has('fixCategoryTypos') && col.isCategoryColumn && val) {
        const low = val.trim().toLowerCase();
        if (KNOWN_CATEGORY_TYPOS[low] && KNOWN_CATEGORY_TYPOS[low] !== val) {
          const next = KNOWN_CATEGORY_TYPOS[low];
          record('fixCategoryTypos', val, next);
          val = next;
        }
      }

      return val;
    });

    // Dynamic recalculation for service checklist progress columns
    if (isServiceChecklist) {
      const prog = computeRowProgress(nextCells, columns);
      const progCol = columns.find((c) => c.isProgressColumn);
      const barCol = columns.find((c) => c.isProgressBarColumn);
      if (progCol) {
        const prev = nextCells[progCol.index];
        if (prev !== prog.label) {
          changes.push({
            id: `chg-${row.id}-${progCol.index}-recalc`,
            ruleId: 'fixFormulaErrors',
            rowId: row.id,
            rowLabel,
            colIndex: progCol.index,
            colLabel: progCol.displayLabel,
            before: prev || '(blank)',
            after: prog.label,
          });
          nextCells[progCol.index] = prog.label;
        }
      }
      if (barCol) {
        const pct = `${Math.round(prog.ratio * 100)}%`;
        nextCells[barCol.index] = pct;
      }
    }

    return { ...row, cells: nextCells };
  });

  return { rows: cleanedRows, changes };
}

export function detectAnomalies(
  rows: SheetRow[],
  columns: SheetColumn[],
  currencySymbol: string
): DataAnomaly[] {
  const anomalies: DataAnomaly[] = [];
  const consumerCol = columns.find((c) => /consumer no/i.test(c.label));
  const feeCol = columns.find((c) => c.isFeeColumn);
  const recCol = columns.find((c) => c.isReceivedColumn);
  const payStatusCol = columns.find((c) => c.isPaymentStatus);

  for (const row of rows) {
    const rowLabel = getRowPrimaryLabel(row, columns);

    for (const col of columns) {
      const val = (row.cells[col.index] || '').trim();
      if (!val) continue;

      // Raw formula error left over (e.g. if rule disabled)
      if (FORMULA_ERROR_REGEX.test(val)) {
        anomalies.push({
          id: `anm-err-${row.id}-${col.index}`,
          rowId: row.id,
          rowLabel,
          colIndex: col.index,
          colLabel: col.displayLabel,
          value: val,
          severity: 'high',
          category: 'Formula Error',
          message: `Broken spreadsheet formula error "${val}" detected.`,
          fix: {
            label: 'Clear error',
            type: 'clear_cell',
            targetRowId: row.id,
            targetColIndex: col.index,
            newValue: '',
          },
        });
      }

      // Invalid email
      if (col.type === 'email' && !EMAIL_REGEX.test(val)) {
        anomalies.push({
          id: `anm-email-${row.id}-${col.index}`,
          rowId: row.id,
          rowLabel,
          colIndex: col.index,
          colLabel: col.displayLabel,
          value: val,
          severity: 'medium',
          category: 'Invalid Email',
          message: `"${val}" does not look like a valid email address (possibly a name or note).`,
          fix: {
            label: 'Clear invalid email',
            type: 'clear_cell',
            targetRowId: row.id,
            targetColIndex: col.index,
            newValue: '',
          },
        });
      }

      // Date stored in Aadhaar / ID column
      if (/adhar|aadhaar/i.test(col.label) && (DATE_LIKE_REGEX.test(val) || ISO_DATE_REGEX.test(val))) {
        anomalies.push({
          id: `anm-iddate-${row.id}-${col.index}`,
          rowId: row.id,
          rowLabel,
          colIndex: col.index,
          colLabel: col.displayLabel,
          value: val,
          severity: 'medium',
          category: 'Wrong Data Type',
          message: `Value "${val}" appears to be a date stored inside the ${col.label} column.`,
        });
      }

      // Long number accidentally placed in status column (e.g., Duplex 6 consumer no inside MNGL Status)
      if (col.type === 'status' && /^\d{8,}$/.test(val)) {
        const canMoveToConsumer = consumerCol && !row.cells[consumerCol.index]?.trim();
        anomalies.push({
          id: `anm-shifted-${row.id}-${col.index}`,
          rowId: row.id,
          rowLabel,
          colIndex: col.index,
          colLabel: col.displayLabel,
          value: val,
          severity: 'high',
          category: 'Misplaced ID',
          message: canMoveToConsumer
            ? `Numeric ID "${val}" looks like a Light Bill Consumer No. placed in ${col.displayLabel}.`
            : `Unexpected numeric value "${val}" inside status column ${col.displayLabel}.`,
          fix: canMoveToConsumer
            ? {
                label: 'Move to Consumer No.',
                type: 'move_cell',
                targetRowId: row.id,
                targetColIndex: col.index,
                newValue: 'Pending',
                secondaryColIndex: consumerCol.index,
                secondaryValue: val,
              }
            : {
                label: 'Reset to Pending',
                type: 'set_cell',
                targetRowId: row.id,
                targetColIndex: col.index,
                newValue: 'Pending',
              },
        });
      }
    }

    // Fee vs Payment Received checks
    if (feeCol && recCol) {
      const fee = parseNumber(row.cells[feeCol.index] || '') ?? 0;
      const rec = parseNumber(row.cells[recCol.index] || '') ?? 0;
      const status = payStatusCol ? (row.cells[payStatusCol.index] || '').trim().toLowerCase() : '';

      if (fee > 0 && rec > fee) {
        anomalies.push({
          id: `anm-overpay-${row.id}`,
          rowId: row.id,
          rowLabel,
          colIndex: recCol.index,
          colLabel: recCol.displayLabel,
          value: formatCurrency(rec, currencySymbol),
          severity: 'medium',
          category: 'Fee Mismatch',
          message: `Payment received (${formatCurrency(rec, currencySymbol)}) exceeds total fee (${formatCurrency(fee, currencySymbol)}). Verify fee or refund balance.`,
          fix: {
            label: `Match fee to ${formatCurrency(rec, currencySymbol)}`,
            type: 'set_cell',
            targetRowId: row.id,
            targetColIndex: feeCol.index,
            newValue: String(rec),
          },
        });
      } else if (fee > 0 && rec >= fee && status === 'pending' && payStatusCol) {
        anomalies.push({
          id: `anm-paystatus-${row.id}`,
          rowId: row.id,
          rowLabel,
          colIndex: payStatusCol.index,
          colLabel: payStatusCol.displayLabel,
          value: row.cells[payStatusCol.index],
          severity: 'high',
          category: 'Status Conflict',
          message: `Full fee paid (${formatCurrency(rec, currencySymbol)} of ${formatCurrency(fee, currencySymbol)}) yet status is still "${row.cells[payStatusCol.index]}".`,
          fix: {
            label: 'Mark Received',
            type: 'set_cell',
            targetRowId: row.id,
            targetColIndex: payStatusCol.index,
            newValue: 'Received',
          },
        });
      }
    }
  }

  return anomalies;
}

export function buildWorkbookFromRaw(
  rawText: string,
  sourceName: string,
  datasetId: string,
  rules: CleaningRuleConfig[] = DEFAULT_CLEANING_RULES,
  currencyOverride?: string
): ParsedWorkbook {
  const { matrix, delimiter } = parseRawToMatrix(rawText);
  if (matrix.length === 0) {
    return {
      title: 'Empty Workbook',
      subtitle: 'Paste CSV/TSV data or upload a file to generate a formatted sheet.',
      sourceName,
      docNotes: [],
      meta: {
        sourceName,
        delimiter,
        totalRawRows: 0,
        titleRowsSkipped: [],
        docNoteRowIndex: null,
        groupHeaderRowIndex: null,
        headerRowIndex: 0,
        summaryFooterExtracted: null,
        isServiceChecklist: false,
        detectedCurrency: '$',
      },
      groups: [],
      columns: [],
      rows: [],
      rawDataRows: [],
      changes: [],
      anomalies: [],
      currencySymbol: currencyOverride || '$',
      rawText,
      datasetId,
      updatedAt: new Date().toISOString(),
    };
  }

  const detected = detectStructure(matrix, sourceName);
  detected.meta.delimiter = delimiter;

  const { groups, columns, docNotes } = buildGroupsAndColumns(
    detected.headerRow,
    detected.groupHeaderRow,
    detected.docNoteRow,
    detected.dataRows,
    detected.meta.isServiceChecklist
  );

  const rawDataRows: SheetRow[] = detected.dataRows.map((cells, i) => ({
    id: `row-${i + 1}`,
    originalRowNumber: detected.meta.headerRowIndex + 2 + i,
    cells: cells.slice(0, columns.length),
  }));

  const dateOrder = inferDateOrder(detected.dataRows, 0);
  const currencySymbol = currencyOverride || detected.meta.detectedCurrency;

  const { rows, changes } = applyCleaningRules(
    rawDataRows,
    columns,
    rules,
    dateOrder,
    detected.meta.isServiceChecklist
  );
  const anomalies = detectAnomalies(rows, columns, currencySymbol);

  return {
    title: detected.title,
    subtitle: detected.subtitle,
    sourceName,
    docNotes,
    meta: detected.meta,
    groups,
    columns,
    rows,
    rawDataRows,
    changes,
    anomalies,
    currencySymbol,
    rawText,
    datasetId,
    updatedAt: new Date().toISOString(),
  };
}

export function recalcWorkbook(workbook: ParsedWorkbook, rules: CleaningRuleConfig[]): ParsedWorkbook {
  const isChecklist = workbook.meta.isServiceChecklist;
  const rows = workbook.rows.map((row) => {
    if (!isChecklist) return row;
    const prog = computeRowProgress(row.cells, workbook.columns);
    const progCol = workbook.columns.find((c) => c.isProgressColumn);
    const barCol = workbook.columns.find((c) => c.isProgressBarColumn);
    const nextCells = [...row.cells];
    if (progCol) nextCells[progCol.index] = prog.label;
    if (barCol) nextCells[barCol.index] = `${Math.round(prog.ratio * 100)}%`;
    return { ...row, cells: nextCells };
  });
  const anomalies = detectAnomalies(rows, workbook.columns, workbook.currencySymbol);
  void rules;
  return { ...workbook, rows, anomalies, updatedAt: new Date().toISOString() };
}

export function recomputeCleaningFromRaw(workbook: ParsedWorkbook, rules: CleaningRuleConfig[]): ParsedWorkbook {
  const dateOrder = inferDateOrder(workbook.rawDataRows.map((r) => r.cells), 0);
  const { rows, changes } = applyCleaningRules(
    workbook.rawDataRows,
    workbook.columns,
    rules,
    dateOrder,
    workbook.meta.isServiceChecklist
  );
  const anomalies = detectAnomalies(rows, workbook.columns, workbook.currencySymbol);
  return { ...workbook, rows, changes, anomalies, updatedAt: new Date().toISOString() };
}

export function computeKpis(workbook: ParsedWorkbook): KpiMetric[] {
  const { rows, columns, currencySymbol, meta } = workbook;
  const total = rows.length;
  if (total === 0) return [];

  if (meta.isServiceChecklist) {
    const lightCol = columns.find((c) => /light status/i.test(c.label));
    const mnglCol = columns.find((c) => /mngl status/i.test(c.label));
    const taxCol = columns.find((c) => /tax status/i.test(c.label));
    const shareCol = columns.find((c) => /share status/i.test(c.label));
    const feeCol = columns.find((c) => c.isFeeColumn);
    const recCol = columns.find((c) => c.isReceivedColumn);
    const payCol = columns.find((c) => c.isPaymentStatus);

    const countDone = (col?: SheetColumn) =>
      col ? rows.filter((r) => isServiceComplete(r.cells[col.index] || '')).length : 0;
    const countNotNeeded = (col?: SheetColumn) =>
      col ? rows.filter((r) => isServiceNotNeeded(r.cells[col.index] || '')).length : 0;

    const totalFee = feeCol ? rows.reduce((s, r) => s + (parseNumber(r.cells[feeCol.index] || '') ?? 0), 0) : 0;
    const totalRec = recCol ? rows.reduce((s, r) => s + (parseNumber(r.cells[recCol.index] || '') ?? 0), 0) : 0;
    const paidCount = payCol
      ? rows.filter((r) => /^(received|paid)$/i.test((r.cells[payCol.index] || '').trim())).length
      : 0;

    const avgRatio =
      rows.reduce((sum, r) => sum + computeRowProgress(r.cells, columns).ratio, 0) / total;

    return [
      {
        id: 'total-units',
        label: 'Total Units',
        value: String(total),
        sublabel: `${(avgRatio * 100).toFixed(1)}% overall done`,
        tone: 'neutral',
      },
      {
        id: 'light-done',
        label: 'Light Bill Done',
        value: `${countDone(lightCol)} / ${total}`,
        sublabel: `${rows.filter((r) => /progress/i.test(r.cells[lightCol?.index ?? -1] || '')).length} in progress`,
        tone: countDone(lightCol) > 0 ? 'positive' : 'neutral',
      },
      {
        id: 'mngl-done',
        label: 'MNGL Gas Done',
        value: `${countDone(mnglCol)} / ${total - countNotNeeded(mnglCol)}`,
        sublabel: `${countNotNeeded(mnglCol)} not needed`,
        tone: countDone(mnglCol) > 0 ? 'positive' : 'neutral',
      },
      {
        id: 'tax-done',
        label: 'Property Tax Done',
        value: `${countDone(taxCol)} / ${total}`,
        sublabel: `${rows.filter((r) => /progress/i.test(r.cells[taxCol?.index ?? -1] || '')).length} in progress`,
        tone: countDone(taxCol) > 0 ? 'positive' : 'neutral',
      },
      {
        id: 'share-done',
        label: 'Share Cert Done',
        value: `${countDone(shareCol)} / ${total}`,
        sublabel: `${total - countDone(shareCol)} remaining`,
        tone: countDone(shareCol) > 0 ? 'positive' : 'neutral',
      },
      {
        id: 'fees-collected',
        label: 'Fees Collected',
        value: formatCurrency(totalRec, currencySymbol),
        sublabel: `${paidCount} paid · of ${formatCurrency(totalFee, currencySymbol)}`,
        tone: 'accent',
      },
    ];
  }

  // Generic dataset KPIs
  const metrics: KpiMetric[] = [
    {
      id: 'row-count',
      label: 'Total Records',
      value: String(total),
      sublabel: `${columns.length} columns formatted`,
      tone: 'neutral',
    },
  ];

  const numericCols = columns.filter((c) => c.type === 'currency' || c.type === 'number').slice(0, 2);
  for (const col of numericCols) {
    const sum = rows.reduce((s, r) => s + (parseNumber(r.cells[col.index] || '') ?? 0), 0);
    const avg = sum / total;
    metrics.push({
      id: `sum-${col.index}`,
      label: col.displayLabel,
      value: col.type === 'currency' ? formatCurrency(sum, currencySymbol) : sum.toLocaleString(),
      sublabel: `Avg ${col.type === 'currency' ? formatCurrency(avg, currencySymbol) : avg.toFixed(1)}`,
      tone: 'accent',
    });
  }

  const statusCol = columns.find((c) => c.type === 'status');
  if (statusCol) {
    const done = rows.filter((r) => /^(done|completed|complete|paid|received|approved|closed)$/i.test((r.cells[statusCol.index] || '').trim())).length;
    metrics.push({
      id: 'status-complete',
      label: 'Completed',
      value: `${done} / ${total}`,
      sublabel: `${Math.round((done / total) * 100)}% of records`,
      tone: 'positive',
    });
  }

  metrics.push({
    id: 'issues',
    label: 'Data Health',
    value: `${workbook.changes.length} cleaned`,
    sublabel: workbook.anomalies.length === 0 ? '0 anomalies flagged' : `${workbook.anomalies.length} need review`,
    tone: workbook.anomalies.length > 0 ? 'warning' : 'positive',
  });

  return metrics.slice(0, 6);
}

export function computeSummaryRow(workbook: ParsedWorkbook): string[] {
  const { rows, columns, currencySymbol } = workbook;
  const total = rows.length;
  return columns.map((col, i) => {
    if (i === 0) return 'TOTAL SUMMARY';
    if (col.isPrimaryId && i > 0) return `${total} ${workbook.meta.isServiceChecklist ? 'Units' : 'Rows'}`;
    if (col.isServiceStatus) {
      const done = rows.filter((r) => isServiceComplete(r.cells[i] || '')).length;
      return `${done}/${total} Done`;
    }
    if (col.isPaymentStatus) {
      const paid = rows.filter((r) => /^(received|paid)$/i.test((r.cells[i] || '').trim())).length;
      return `${paid}/${total} Paid`;
    }
    if (col.isFeeColumn || col.isReceivedColumn || col.type === 'currency') {
      const sum = rows.reduce((s, r) => s + (parseNumber(r.cells[i] || '') ?? 0), 0);
      return formatCurrency(sum, currencySymbol);
    }
    if (col.type === 'number') {
      const sum = rows.reduce((s, r) => s + (parseNumber(r.cells[i] || '') ?? 0), 0);
      return sum.toLocaleString();
    }
    if (col.isProgressColumn && total > 0) {
      const avg = rows.reduce((s, r) => s + computeRowProgress(r.cells, columns).ratio, 0) / total;
      return `${(avg * 100).toFixed(1)}% Avg`;
    }
    if (/owner/i.test(col.label)) {
      const filled = rows.filter((r) => (r.cells[i] || '').trim() !== '').length;
      return `${filled} Identified`;
    }
    return '';
  });
}

export function generateDefaultCharts(workbook: ParsedWorkbook): ChartSpec[] {
  const { columns, meta } = workbook;
  const charts: ChartSpec[] = [];

  if (meta.isServiceChecklist) {
    const serviceCols = columns.filter((c) => c.isServiceStatus).map((c) => c.index);
    const projectCol = columns.find((c) => /project name/i.test(c.label));
    const feeCol = columns.find((c) => c.isFeeColumn);
    const recCol = columns.find((c) => c.isReceivedColumn);
    const payCol = columns.find((c) => c.isPaymentStatus);
    const entryCol = columns.find((c) => /date of entry/i.test(c.label));

    if (serviceCols.length > 0) {
      charts.push({
        id: 'chart-service-breakdown',
        title: 'Service Transfer Progress',
        subtitle: 'Status distribution across Light Bill, MNGL Gas, Property Tax, and Share Cert',
        kind: 'stacked-bar',
        dimensionColIndex: serviceCols[0],
        metric: 'status-breakdown',
        seriesColIndices: serviceCols,
        includeInExport: true,
        isAutoGenerated: true,
      });
    }

    if (projectCol && feeCol && recCol) {
      charts.push({
        id: 'chart-fees-by-project',
        title: 'Service Fees Billed vs Collected by Project',
        subtitle: 'Comparison of total invoiced fees against payments received',
        kind: 'bar',
        dimensionColIndex: projectCol.index,
        metric: 'fee-vs-received',
        valueColIndex: feeCol.index,
        secondaryValueColIndex: recCol.index,
        includeInExport: true,
        isAutoGenerated: true,
      });
    }

    if (payCol) {
      charts.push({
        id: 'chart-payment-status',
        title: 'Payment Status Breakdown',
        subtitle: 'Share of property units paid vs pending collection',
        kind: 'doughnut',
        dimensionColIndex: payCol.index,
        metric: 'count',
        includeInExport: true,
        isAutoGenerated: true,
      });
    }

    if (projectCol) {
      charts.push({
        id: 'chart-units-by-project',
        title: 'Unit Count by Project',
        subtitle: 'Distribution of tracked units across residential projects',
        kind: 'hbar',
        dimensionColIndex: projectCol.index,
        metric: 'count',
        includeInExport: true,
        isAutoGenerated: true,
      });
    }

    if (entryCol) {
      charts.push({
        id: 'chart-entries-by-date',
        title: 'Unit Intake Volume by Date',
        subtitle: 'Number of unit transfer records logged per entry date',
        kind: 'line',
        dimensionColIndex: entryCol.index,
        metric: 'count',
        includeInExport: false,
        isAutoGenerated: true,
      });
    }

    return charts;
  }

  // Generic dataset auto-charts
  const catCols = columns.filter((c) => c.isCategoryColumn || c.type === 'status' || c.type === 'text').slice(0, 3);
  const numCols = columns.filter((c) => c.type === 'currency' || c.type === 'number');
  const statusCol = columns.find((c) => c.type === 'status');
  const dateCol = columns.find((c) => c.type === 'date');
  const primaryCat = columns.find((c) => c.isCategoryColumn) || catCols[0];

  if (primaryCat && numCols.length >= 2) {
    charts.push({
      id: 'chart-compare-primary',
      title: `${numCols[0].displayLabel} vs ${numCols[1].displayLabel} by ${primaryCat.displayLabel}`,
      subtitle: 'Grouped totals across primary categories',
      kind: 'bar',
      dimensionColIndex: primaryCat.index,
      metric: 'fee-vs-received',
      valueColIndex: numCols[0].index,
      secondaryValueColIndex: numCols[1].index,
      includeInExport: true,
      isAutoGenerated: true,
    });
  } else if (primaryCat && numCols.length === 1) {
    charts.push({
      id: 'chart-sum-primary',
      title: `${numCols[0].displayLabel} by ${primaryCat.displayLabel}`,
      subtitle: 'Summed metric grouped by category',
      kind: 'bar',
      dimensionColIndex: primaryCat.index,
      metric: 'sum',
      valueColIndex: numCols[0].index,
      includeInExport: true,
      isAutoGenerated: true,
    });
  }

  if (statusCol) {
    charts.push({
      id: 'chart-status-dist',
      title: `${statusCol.displayLabel} Distribution`,
      subtitle: 'Breakdown of records by current status',
      kind: 'doughnut',
      dimensionColIndex: statusCol.index,
      metric: 'count',
      includeInExport: true,
      isAutoGenerated: true,
    });
  }

  if (primaryCat) {
    charts.push({
      id: 'chart-count-cat',
      title: `Records by ${primaryCat.displayLabel}`,
      subtitle: 'Frequency count across groups',
      kind: 'hbar',
      dimensionColIndex: primaryCat.index,
      metric: 'count',
      includeInExport: true,
      isAutoGenerated: true,
    });
  }

  if (dateCol && numCols.length >= 1) {
    charts.push({
      id: 'chart-trend-date',
      title: `${numCols[0].displayLabel} Over Time`,
      subtitle: `Trend grouped by ${dateCol.displayLabel}`,
      kind: 'line',
      dimensionColIndex: dateCol.index,
      metric: 'sum',
      valueColIndex: numCols[0].index,
      includeInExport: true,
      isAutoGenerated: true,
    });
  }

  return charts;
}

export function computeChartData(workbook: ParsedWorkbook, spec: ChartSpec): ComputedChart {
  const { rows, columns } = workbook;

  if (spec.metric === 'status-breakdown' && spec.seriesColIndices?.length) {
    const data: ChartDataPoint[] = spec.seriesColIndices.map((ci) => {
      const col = columns[ci];
      const counts = { Done: 0, 'In Progress': 0, Pending: 0, 'Not Needed': 0 };
      for (const r of rows) {
        const raw = (r.cells[ci] || '').trim().toLowerCase();
        if (raw === 'done' || raw === 'complete' || raw === 'completed') counts.Done++;
        else if (raw === 'in progress') counts['In Progress']++;
        else if (raw === 'not needed' || raw === 'n/a') counts['Not Needed']++;
        else counts.Pending++;
      }
      const shortName = col ? col.label.replace(/\s+status$/i, '').trim() : `Col ${ci}`;
      return { name: shortName, ...counts };
    });
    return {
      spec,
      seriesKeys: ['Done', 'In Progress', 'Pending', 'Not Needed'],
      data,
      valueFormat: 'count',
    };
  }

  const dimCol = columns[spec.dimensionColIndex];
  const valCol = spec.valueColIndex !== undefined ? columns[spec.valueColIndex] : undefined;
  const valCol2 = spec.secondaryValueColIndex !== undefined ? columns[spec.secondaryValueColIndex] : undefined;

  if (spec.metric === 'fee-vs-received' && valCol && valCol2) {
    const bucket = new Map<string, { a: number; b: number }>();
    for (const r of rows) {
      const key = (r.cells[spec.dimensionColIndex] || '').trim() || 'Unspecified';
      const entry = bucket.get(key) || { a: 0, b: 0 };
      entry.a += parseNumber(r.cells[valCol.index] || '') ?? 0;
      entry.b += parseNumber(r.cells[valCol2.index] || '') ?? 0;
      bucket.set(key, entry);
    }
    const labelA = valCol.label;
    const labelB = valCol2.label;
    const data = Array.from(bucket.entries())
      .map(([name, v]) => ({ name, [labelA]: v.a, [labelB]: v.b }))
      .sort((x, y) => Number(y[labelA]) - Number(x[labelA]))
      .slice(0, 12);
    return {
      spec,
      seriesKeys: [labelA, labelB],
      data,
      valueFormat: valCol.type === 'currency' ? 'currency' : 'number',
    };
  }

  const bucket = new Map<string, { sum: number; count: number }>();
  for (const r of rows) {
    const rawKey = (r.cells[spec.dimensionColIndex] || '').trim();
    const key = rawKey || 'Unspecified';
    if (spec.metric === 'count' && dimCol?.type === 'date' && !rawKey) continue;
    const entry = bucket.get(key) || { sum: 0, count: 0 };
    entry.count += 1;
    if (valCol) {
      entry.sum += parseNumber(r.cells[valCol.index] || '') ?? 0;
    }
    bucket.set(key, entry);
  }

  const seriesName =
    spec.metric === 'count'
      ? 'Count'
      : spec.metric === 'average'
        ? `Avg ${valCol?.label || 'Value'}`
        : valCol?.label || 'Total';

  let entries = Array.from(bucket.entries()).map(([name, v]) => ({
    name,
    [seriesName]:
      spec.metric === 'count'
        ? v.count
        : spec.metric === 'average'
          ? Math.round((v.sum / Math.max(v.count, 1)) * 100) / 100
          : Math.round(v.sum * 100) / 100,
  }));

  if (dimCol?.type === 'date') {
    entries.sort((a, b) => String(a.name).localeCompare(String(b.name)));
  } else {
    entries.sort((a, b) => Number(b[seriesName]) - Number(a[seriesName]));
  }
  entries = entries.slice(0, 14);

  return {
    spec,
    seriesKeys: [seriesName],
    data: entries,
    valueFormat:
      spec.metric === 'count'
        ? 'count'
        : valCol?.type === 'currency'
          ? 'currency'
          : 'number',
  };
}

export function workbookToCsv(workbook: ParsedWorkbook): string {
  const headers = workbook.columns.map((c) => c.displayLabel);
  const rows = workbook.rows.map((r) => r.cells);
  const summary = computeSummaryRow(workbook);
  return Papa.unparse([headers, ...rows, summary], { quotes: true });
}

export function workbookToJson(workbook: ParsedWorkbook): string {
  const records = workbook.rows.map((r) => {
    const obj: Record<string, string | number> = {};
    workbook.columns.forEach((col, i) => {
      const raw = r.cells[i] || '';
      if (col.type === 'currency' || col.type === 'number') {
        const num = parseNumber(raw);
        obj[col.displayLabel] = num !== null ? num : raw;
      } else {
        obj[col.displayLabel] = raw;
      }
    });
    return obj;
  });
  return JSON.stringify(
    {
      title: workbook.title,
      subtitle: workbook.subtitle,
      exportedAt: new Date().toISOString(),
      rowCount: records.length,
      records,
    },
    null,
    2
  );
}
