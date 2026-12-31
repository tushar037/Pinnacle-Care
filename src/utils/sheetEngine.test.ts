import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {
  DEFAULT_CLEANING_RULES,
  buildWorkbookFromRaw,
  computeChartData,
  computeKpis,
  computeRowProgress,
  generateDefaultCharts,
  workbookToCsv,
} from './sheetEngine';

const attachedCsv = fs.readFileSync(
  'public/assets/aistudio/Master_Unit_Tracker_-_Name_Transfer_8e36e6c2',
  'utf8'
);

test('parses attached Master Unit Tracker with 23 units and separates summary footer', () => {
  const wb = buildWorkbookFromRaw(
    attachedCsv,
    'Master_Unit_Tracker_-_Name_Transfer.csv',
    'unit-tracker',
    DEFAULT_CLEANING_RULES
  );

  assert.equal(wb.rows.length, 23);
  assert.equal(wb.columns.length, 28);
  assert.equal(wb.meta.isServiceChecklist, true);
  assert.equal(wb.currencySymbol, '₹');
  assert.ok(wb.title.includes('MASTER UNIT TRACKER'));
  assert.ok(wb.meta.summaryFooterExtracted !== null);
  assert.ok(wb.groups.length >= 6);
  assert.ok(wb.docNotes.length >= 2);
});

test('disambiguates duplicate Application ID headers using group headers', () => {
  const wb = buildWorkbookFromRaw(
    attachedCsv,
    'tracker.csv',
    'unit-tracker',
    DEFAULT_CLEANING_RULES
  );
  const appIdCols = wb.columns.filter((c) => c.label === 'Application ID');
  assert.equal(appIdCols.length, 3);
  const uniqueDisplay = new Set(appIdCols.map((c) => c.displayLabel));
  assert.equal(uniqueDisplay.size, 3);
});

test('cleans #REF!, trailing whitespace, .00 IDs, bare URLs, and category typos', () => {
  const wb = buildWorkbookFromRaw(
    attachedCsv,
    'tracker.csv',
    'unit-tracker',
    DEFAULT_CLEANING_RULES
  );

  // Zero #REF! anywhere in cleaned rows
  for (const row of wb.rows) {
    for (const cell of row.cells) {
      assert.equal(cell.includes('#REF!'), false);
    }
  }

  // F 1003 URL normalized with https://
  const f1003 = wb.rows.find((r) => r.cells[1] === 'F 1003');
  assert.ok(f1003);
  assert.ok(f1003.cells[18].startsWith('https://'));
  assert.equal(f1003.cells[16], '1040107714'); // .00 stripped
  assert.equal(f1003.cells[19], 'Done'); // "Complete " normalized to "Done"

  // C 31 typo normalized Dimond -> Diamond
  const c31 = wb.rows.find((r) => r.cells[1] === 'C 31');
  assert.ok(c31);
  assert.equal(c31.cells[2], 'Diamond');

  // Duplex 6 progress recalculated from broken #REF!
  const dup6 = wb.rows.find((r) => r.cells[1] === 'Duplex 6');
  assert.ok(dup6);
  const prog = computeRowProgress(dup6.cells, wb.columns);
  assert.equal(prog.label, '0/4 Done');
});

test('flags real-world anomalies in attached unit tracker', () => {
  const wb = buildWorkbookFromRaw(
    attachedCsv,
    'tracker.csv',
    'unit-tracker',
    DEFAULT_CLEANING_RULES
  );

  // Duplex 6 has consumer ID placed in MNGL Status
  assert.ok(wb.anomalies.some((a) => a.rowLabel === 'Duplex 6' && a.category === 'Misplaced ID'));
  // E 1402 has invalid email + fee overpayment mismatch
  assert.ok(wb.anomalies.some((a) => a.rowLabel === 'E 1402' && a.category === 'Invalid Email'));
  assert.ok(wb.anomalies.some((a) => a.rowLabel === 'E 1402' && a.category === 'Fee Mismatch'));
  // I 101 Crescent paid full fee but status Pending
  assert.ok(wb.anomalies.some((a) => a.rowLabel === 'I 101 Crescent' && a.category === 'Status Conflict'));
});

test('computes KPIs, default charts, and clean CSV output accurately', () => {
  const wb = buildWorkbookFromRaw(
    attachedCsv,
    'tracker.csv',
    'unit-tracker',
    DEFAULT_CLEANING_RULES
  );
  const kpis = computeKpis(wb);
  assert.equal(kpis.find((k) => k.id === 'total-units')?.value, '23');
  assert.equal(kpis.find((k) => k.id === 'light-done')?.value, '7 / 23');
  assert.equal(kpis.find((k) => k.id === 'fees-collected')?.value, '₹23,750');

  const charts = generateDefaultCharts(wb);
  assert.ok(charts.length >= 4);
  const breakdown = computeChartData(wb, charts[0]);
  assert.equal(breakdown.data.length, 4);
  assert.equal(breakdown.data[0].Done, 7);

  const csv = workbookToCsv(wb);
  assert.ok(csv.includes('TOTAL SUMMARY'));
});

test('parses generic CSV data cleanly', () => {
  const generic = `Product,Region,Revenue,Status\nWidget A,North,1200,Paid\nWidget B,South,800,Pending`;
  const wb = buildWorkbookFromRaw(generic, 'sales.csv', 'sales');
  assert.equal(wb.rows.length, 2);
  assert.equal(wb.columns.length, 4);
  assert.equal(wb.meta.isServiceChecklist, false);
  const charts = generateDefaultCharts(wb);
  assert.ok(charts.length >= 2);
});
