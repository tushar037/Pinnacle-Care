import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import JSZip from 'jszip';
import {
  DEFAULT_CLEANING_RULES,
  buildWorkbookFromRaw,
  generateDefaultCharts,
} from './sheetEngine';
import { colLetter, generateXlsxBytes } from './xlsxBuilder';

const attachedCsv = fs.readFileSync(
  'public/assets/aistudio/Master_Unit_Tracker_-_Name_Transfer_8e36e6c2',
  'utf8'
);

test('colLetter converts column indices accurately', () => {
  assert.equal(colLetter(0), 'A');
  assert.equal(colLetter(25), 'Z');
  assert.equal(colLetter(26), 'AA');
  assert.equal(colLetter(27), 'AB');
});

test('generates valid OOXML .xlsx zip with styled sheets, formulas, and native charts', async () => {
  const wb = buildWorkbookFromRaw(
    attachedCsv,
    'Master_Unit_Tracker_-_Name_Transfer.csv',
    'unit-tracker',
    DEFAULT_CLEANING_RULES
  );
  const charts = generateDefaultCharts(wb);

  const bytes = await generateXlsxBytes(wb, charts, {
    fileName: 'clean_tracker.xlsx',
    themeId: 'emerald',
    currencySymbol: '₹',
    includeDashboard: true,
    includeSummaryData: true,
    includeQualityLog: true,
    includeDocsRow: true,
  });

  assert.ok(bytes.byteLength > 8000, 'xlsx archive should be non-trivial size');

  const zip = await JSZip.loadAsync(bytes);
  const paths = Object.keys(zip.files);

  assert.ok(paths.includes('[Content_Types].xml'));
  assert.ok(paths.includes('xl/workbook.xml'));
  assert.ok(paths.includes('xl/styles.xml'));
  assert.ok(paths.includes('xl/worksheets/sheet1.xml'));
  assert.ok(paths.includes('xl/worksheets/sheet2.xml'));
  assert.ok(paths.includes('xl/drawings/drawing1.xml'));
  assert.ok(paths.includes('xl/charts/chart1.xml'));

  // Verify live Excel formulas exist in Clean Master Sheet
  const masterSheetXml = await zip.file('xl/worksheets/sheet2.xml')!.async('string');
  assert.ok(masterSheetXml.includes('<f>SUM('), 'should include live SUM formula');
  assert.ok(masterSheetXml.includes('COUNTIF('), 'should include live COUNTIF formula');
  assert.ok(masterSheetXml.includes('autoFilter'), 'should include Excel AutoFilter');
  assert.ok(masterSheetXml.includes('state="frozen"'), 'should include freeze panes');

  // Verify native OOXML chart XML references Summary Data dynamically
  const chart1Xml = await zip.file('xl/charts/chart1.xml')!.async('string');
  assert.ok(chart1Xml.includes('<c:chartSpace'), 'chart must be valid DrawingML chartSpace');
  assert.ok(chart1Xml.includes('Summary Data'), 'chart must reference Summary Data sheet');
  assert.equal(chart1Xml.includes(':#REF!'), false);

  // Verify Dashboard KPI references Clean Master Sheet via formula
  const dashXml = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
  assert.ok(dashXml.includes('COUNTA('), 'dashboard KPI should use live COUNTA formula');
  assert.ok(dashXml.includes('drawing r:id="rId1"'), 'dashboard must attach drawing with charts');
});
