import JSZip from 'jszip';
import type {
  ChartSpec,
  ComputedChart,
  ExcelTheme,
  ExportOptions,
  ParsedWorkbook,
} from '../types/sheet';
import {
  computeChartData,
  computeKpis,
  computeRowProgress,
  isServiceComplete,
  parseNumber,
} from './sheetEngine';
import { EXCEL_THEMES, hexToArgb, hexToRgbNoHash } from './themes';

function escXml(val: string): string {
  return String(val)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export function colLetter(index0: number): string {
  let n = index0 + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function ref(col0: number, row1: number): string {
  return `${colLetter(col0)}${row1}`;
}

function sanitizeSheetName(name: string): string {
  return name.replace(/[\\/*?:[\]]/g, ' ').trim().slice(0, 31) || 'Sheet';
}

interface StyleRegistry {
  fonts: string[];
  fills: string[];
  borders: string[];
  numFmts: Array<{ id: number; code: string }>;
  xfs: string[];
  idxMap: Map<string, number>;
}

function createStyleRegistry(theme: ExcelTheme, currencySymbol: string): {
  reg: StyleRegistry;
  styles: Record<string, number>;
} {
  const safeCurrency = currencySymbol === '₹' ? '[$₹-4009]#,##0' : `"${currencySymbol.replace(/"/g, '')}"#,##0`;
  const numFmts = [
    { id: 164, code: safeCurrency },
    { id: 165, code: '0.0%' },
    { id: 166, code: '#,##0' },
    { id: 167, code: 'yyyy-mm-dd' },
  ];

  // Fonts
  const fonts = [
    // 0: default body
    `<font><sz val="10"/><color rgb="FF1E293B"/><name val="Calibri"/></font>`,
    // 1: banner title (white bold 16)
    `<font><b/><sz val="16"/><color rgb="${hexToArgb(theme.bannerText)}"/><name val="Calibri"/></font>`,
    // 2: banner subtitle
    `<font><i/><sz val="10"/><color rgb="${hexToArgb(theme.subtitleText)}"/><name val="Calibri"/></font>`,
    // 3: table column header
    `<font><b/><sz val="10"/><color rgb="${hexToArgb(theme.headerText)}"/><name val="Calibri"/></font>`,
    // 4: bold dark
    `<font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>`,
    // 5: KPI value (large bold)
    `<font><b/><sz val="18"/><color rgb="${hexToArgb(theme.bannerBg)}"/><name val="Calibri"/></font>`,
    // 6: KPI label (small muted bold)
    `<font><b/><sz val="9"/><color rgb="FF64748B"/><name val="Calibri"/></font>`,
    // 7: muted small
    `<font><sz val="9"/><color rgb="FF64748B"/><name val="Calibri"/></font>`,
    // 8: status Done (green)
    `<font><b/><sz val="9"/><color rgb="FF166534"/><name val="Calibri"/></font>`,
    // 9: status In Progress (amber)
    `<font><b/><sz val="9"/><color rgb="FF92400E"/><name val="Calibri"/></font>`,
    // 10: status Pending (slate)
    `<font><sz val="9"/><color rgb="FF475569"/><name val="Calibri"/></font>`,
    // 11: status Error/High (crimson)
    `<font><b/><sz val="9"/><color rgb="FF991B1B"/><name val="Calibri"/></font>`,
    // 12: link blue underline
    `<font><u/><sz val="9"/><color rgb="FF1D4ED8"/><name val="Calibri"/></font>`,
    // 13: section heading
    `<font><b/><sz val="12"/><color rgb="${hexToArgb(theme.bannerBg)}"/><name val="Calibri"/></font>`,
    // 14: bold white small
    `<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>`,
  ];

  // Add per-group header fonts starting at index 15
  const groupFontIndices: number[] = [];
  for (const gp of theme.groupPalette) {
    groupFontIndices.push(fonts.length);
    fonts.push(`<font><b/><sz val="9"/><color rgb="${hexToArgb(gp.text)}"/><name val="Calibri"/></font>`);
  }

  // Fills (0 = none, 1 = gray125 required by OOXML!)
  const fills = [
    `<fill><patternFill patternType="none"/></fill>`,
    `<fill><patternFill patternType="gray125"/></fill>`,
    // 2: banner
    `<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(theme.bannerBg)}"/></patternFill></fill>`,
    // 3: column header
    `<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(theme.headerBg)}"/></patternFill></fill>`,
    // 4: zebra row
    `<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(theme.zebraBg)}"/></patternFill></fill>`,
    // 5: white
    `<fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill>`,
    // 6: total row
    `<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(theme.totalBg)}"/></patternFill></fill>`,
    // 7: soft accent (KPI card / doc notes)
    `<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(theme.accentSoft)}"/></patternFill></fill>`,
    // 8: status Done
    `<fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/></patternFill></fill>`,
    // 9: status In Progress
    `<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/></patternFill></fill>`,
    // 10: status Pending
    `<fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>`,
    // 11: status Error/High
    `<fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/></patternFill></fill>`,
    // 12: docs note warm cream
    `<fill><patternFill patternType="solid"><fgColor rgb="FFFFFBEB"/></patternFill></fill>`,
    // 13: accent bar
    `<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(theme.accent)}"/></patternFill></fill>`,
  ];

  const groupFillIndices: number[] = [];
  for (const gp of theme.groupPalette) {
    groupFillIndices.push(fills.length);
    fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="${hexToArgb(gp.bg)}"/></patternFill></fill>`);
  }

  // Borders
  const borders = [
    // 0: none
    `<border><left/><right/><top/><bottom/><diagonal/></border>`,
    // 1: thin light grid
    `<border><left style="thin"><color rgb="FFE2E8F0"/></left><right style="thin"><color rgb="FFE2E8F0"/></right><top style="thin"><color rgb="FFE2E8F0"/></top><bottom style="thin"><color rgb="FFE2E8F0"/></bottom><diagonal/></border>`,
    // 2: KPI / card border
    `<border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="medium"><color rgb="${hexToArgb(theme.accent)}"/></top><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>`,
    // 3: Total row top medium accent
    `<border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="medium"><color rgb="${hexToArgb(theme.totalBorder)}"/></top><bottom style="double"><color rgb="${hexToArgb(theme.totalBorder)}"/></bottom><diagonal/></border>`,
    // 4: bottom thin divider
    `<border><left/><right/><top/><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>`,
    // 5: group header border
    `<border><left style="thin"><color rgb="FFCBD5E1"/></left><right style="thin"><color rgb="FFCBD5E1"/></right><top style="thin"><color rgb="FFCBD5E1"/></top><bottom style="medium"><color rgb="FF94A3B8"/></bottom><diagonal/></border>`,
  ];

  const xfs: string[] = [];
  const idxMap = new Map<string, number>();

  const addXf = (
    name: string,
    fontId: number,
    fillId: number,
    borderId: number,
    numFmtId = 0,
    hAlign = 'left',
    wrap = false
  ): number => {
    const xf = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="${hAlign}" vertical="center"${wrap ? ' wrapText="1"' : ''}/></xf>`;
    const id = xfs.length;
    xfs.push(xf);
    idxMap.set(name, id);
    return id;
  };

  const styles: Record<string, number> = {
    default: addXf('default', 0, 0, 0, 0, 'left', false),
    bannerTitle: addXf('bannerTitle', 1, 2, 0, 0, 'left', false),
    bannerSub: addXf('bannerSub', 2, 2, 0, 0, 'left', false),
    colHeader: addXf('colHeader', 3, 3, 1, 0, 'left', true),
    colHeaderCenter: addXf('colHeaderCenter', 3, 3, 1, 0, 'center', true),
    colHeaderRight: addXf('colHeaderRight', 3, 3, 1, 0, 'right', true),
    cellWhite: addXf('cellWhite', 0, 5, 1, 0, 'left', false),
    cellZebra: addXf('cellZebra', 0, 4, 1, 0, 'left', false),
    cellWhiteCenter: addXf('cellWhiteCenter', 0, 5, 1, 0, 'center', false),
    cellZebraCenter: addXf('cellZebraCenter', 0, 4, 1, 0, 'center', false),
    cellWhiteRight: addXf('cellWhiteRight', 0, 5, 1, 166, 'right', false),
    cellZebraRight: addXf('cellZebraRight', 0, 4, 1, 166, 'right', false),
    currWhite: addXf('currWhite', 0, 5, 1, 164, 'right', false),
    currZebra: addXf('currZebra', 0, 4, 1, 164, 'right', false),
    pctWhite: addXf('pctWhite', 4, 5, 1, 165, 'center', false),
    pctZebra: addXf('pctZebra', 4, 4, 1, 165, 'center', false),
    linkWhite: addXf('linkWhite', 12, 5, 1, 0, 'left', false),
    linkZebra: addXf('linkZebra', 12, 4, 1, 0, 'left', false),
    statusDone: addXf('statusDone', 8, 8, 1, 0, 'center', false),
    statusProgress: addXf('statusProgress', 9, 9, 1, 0, 'center', false),
    statusPending: addXf('statusPending', 10, 10, 1, 0, 'center', false),
    statusNotNeeded: addXf('statusNotNeeded', 7, 10, 1, 0, 'center', false),
    statusHigh: addXf('statusHigh', 11, 11, 1, 0, 'center', false),
    totalLabel: addXf('totalLabel', 4, 6, 3, 0, 'left', false),
    totalCenter: addXf('totalCenter', 4, 6, 3, 0, 'center', false),
    totalCurr: addXf('totalCurr', 4, 6, 3, 164, 'right', false),
    totalNum: addXf('totalNum', 4, 6, 3, 166, 'right', false),
    totalPct: addXf('totalPct', 4, 6, 3, 165, 'center', false),
    docsNote: addXf('docsNote', 9, 12, 1, 0, 'left', true),
    kpiLabel: addXf('kpiLabel', 6, 7, 2, 0, 'left', false),
    kpiValue: addXf('kpiValue', 5, 5, 1, 0, 'left', false),
    kpiValueCurr: addXf('kpiValueCurr', 5, 5, 1, 164, 'left', false),
    kpiSub: addXf('kpiSub', 7, 5, 4, 0, 'left', false),
    sectionTitle: addXf('sectionTitle', 13, 0, 4, 0, 'left', false),
    boldWhite: addXf('boldWhite', 14, 13, 1, 0, 'left', false),
    boldWhiteCenter: addXf('boldWhiteCenter', 14, 13, 1, 0, 'center', false),
    muted: addXf('muted', 7, 0, 0, 0, 'left', false),
    boldLeft: addXf('boldLeft', 4, 5, 1, 0, 'left', false),
  };

  for (let i = 0; i < theme.groupPalette.length; i++) {
    styles[`group_${i}`] = addXf(`group_${i}`, groupFontIndices[i], groupFillIndices[i], 5, 0, 'center', false);
  }

  return { reg: { fonts, fills, borders, numFmts, xfs, idxMap }, styles };
}

function buildStylesXml(reg: StyleRegistry): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="${reg.numFmts.length}">
    ${reg.numFmts.map((nf) => `<numFmt numFmtId="${nf.id}" formatCode="${escXml(nf.code)}"/>`).join('\n    ')}
  </numFmts>
  <fonts count="${reg.fonts.length}">
    ${reg.fonts.join('\n    ')}
  </fonts>
  <fills count="${reg.fills.length}">
    ${reg.fills.join('\n    ')}
  </fills>
  <borders count="${reg.borders.length}">
    ${reg.borders.join('\n    ')}
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="${reg.xfs.length}">
    ${reg.xfs.join('\n    ')}
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>`;
}

function cellStr(address: string, text: string, style: number): string {
  return `<c r="${address}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${escXml(text)}</t></is></c>`;
}

function cellNum(address: string, value: number, style: number): string {
  const safe = Number.isFinite(value) ? value : 0;
  return `<c r="${address}" s="${style}"><v>${safe}</v></c>`;
}

function cellFormula(address: string, formula: string, style: number, cachedValue?: string | number): string {
  if (typeof cachedValue === 'number' && Number.isFinite(cachedValue)) {
    return `<c r="${address}" s="${style}"><f>${escXml(formula)}</f><v>${cachedValue}</v></c>`;
  }
  if (typeof cachedValue === 'string') {
    return `<c r="${address}" s="${style}" t="str"><f>${escXml(formula)}</f><v>${escXml(cachedValue)}</v></c>`;
  }
  return `<c r="${address}" s="${style}"><f>${escXml(formula)}</f></c>`;
}

function statusStyle(value: string, styles: Record<string, number>, fallback: number): number {
  const v = value.trim().toLowerCase();
  if (v === 'done' || v === 'complete' || v === 'completed' || v === 'received' || v === 'paid' || v === 'approved' || v === 'low') {
    return styles.statusDone;
  }
  if (v === 'in progress' || v === 'medium' || v === 'warning') {
    return styles.statusProgress;
  }
  if (v === 'not needed' || v === 'n/a') {
    return styles.statusNotNeeded;
  }
  if (v === 'high' || v === 'overdue' || v === 'error') {
    return styles.statusHigh;
  }
  if (v === 'pending') {
    return styles.statusPending;
  }
  return fallback;
}

function buildChartXml(
  chart: ComputedChart,
  theme: ExcelTheme,
  summarySheetName: string,
  startRow1: number,
  rowCount: number,
  seriesCount: number
): string {
  const sName = `'${summarySheetName.replace(/'/g, "''")}'`;
  const catRange = `${sName}!$A$${startRow1 + 1}:$A$${startRow1 + rowCount}`;
  const kind = chart.spec.kind;
  const palette = theme.chartColors.map(hexToRgbNoHash);
  const titleText = escXml(chart.spec.title);

  const seriesXml = chart.seriesKeys
    .map((key, idx) => {
      const colL = colLetter(1 + idx);
      const valRange = `${sName}!$${colL}$${startRow1 + 1}:$${colL}$${startRow1 + rowCount}`;
      const headerCell = `${sName}!$${colL}$${startRow1}`;
      let colorHex = palette[idx % palette.length];
      if (chart.spec.metric === 'status-breakdown') {
        const statusColorMap: Record<string, string> = {
          Done: '16A34A',
          'In Progress': 'D97706',
          Pending: 'CBD5E1',
          'Not Needed': '64748B',
        };
        colorHex = statusColorMap[key] || colorHex;
      }

      if (kind === 'doughnut') {
        const ptColors = chart.data
          .map(
            (_, ptIdx) =>
              `<c:dPt><c:idx val="${ptIdx}"/><c:spPr><a:solidFill><a:srgbClr val="${palette[ptIdx % palette.length]}"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>`
          )
          .join('');
        return `<c:ser>
          <c:idx val="${idx}"/><c:order val="${idx}"/>
          <c:tx><c:strRef><c:f>${escXml(headerCell)}</c:f></c:strRef></c:tx>
          ${ptColors}
          <c:dLbls><c:showPercent val="1"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showLegendKey val="0"/></c:dLbls>
          <c:cat><c:strRef><c:f>${escXml(catRange)}</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>${escXml(valRange)}</c:f></c:numRef></c:val>
        </c:ser>`;
      }

      if (kind === 'line') {
        return `<c:ser>
          <c:idx val="${idx}"/><c:order val="${idx}"/>
          <c:tx><c:strRef><c:f>${escXml(headerCell)}</c:f></c:strRef></c:tx>
          <c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill></a:ln></c:spPr>
          <c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:marker>
          <c:cat><c:strRef><c:f>${escXml(catRange)}</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>${escXml(valRange)}</c:f></c:numRef></c:val>
        </c:ser>`;
      }

      return `<c:ser>
        <c:idx val="${idx}"/><c:order val="${idx}"/>
        <c:tx><c:strRef><c:f>${escXml(headerCell)}</c:f></c:strRef></c:tx>
        <c:spPr><a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>
        <c:invertIfNegative val="0"/>
        <c:cat><c:strRef><c:f>${escXml(catRange)}</c:f></c:strRef></c:cat>
        <c:val><c:numRef><c:f>${escXml(valRange)}</c:f></c:numRef></c:val>
      </c:ser>`;
    })
    .join('\n');

  let plotAreaInner = '';
  const axesXml = `<c:catAx>
      <c:axId val="1001"/>
      <c:scaling><c:orientation val="minMax"/></c:scaling>
      <c:delete val="0"/>
      <c:axPos val="${kind === 'hbar' ? 'l' : 'b'}"/>
      <c:tickLblPos val="nextTo"/>
      <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="475569"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>
      <c:crossAx val="1002"/>
      <c:crosses val="autoZero"/>
      <c:auto val="1"/>
      <c:lblAlgn val="ctr"/>
      <c:lblOffset val="100"/>
    </c:catAx>
    <c:valAx>
      <c:axId val="1002"/>
      <c:scaling><c:orientation val="minMax"/></c:scaling>
      <c:delete val="0"/>
      <c:axPos val="${kind === 'hbar' ? 'b' : 'l'}"/>
      <c:majorGridlines><c:spPr><a:ln><a:solidFill><a:srgbClr val="E2E8F0"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>
      <c:numFmt formatCode="${chart.valueFormat === 'currency' ? '#,##0' : '0'}" sourceLinked="0"/>
      <c:tickLblPos val="nextTo"/>
      <c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="64748B"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>
      <c:crossAx val="1001"/>
      <c:crosses val="autoZero"/>
      <c:crossBetween val="between"/>
    </c:valAx>`;

  if (kind === 'doughnut') {
    plotAreaInner = `<c:doughnutChart>
      <c:varyColors val="1"/>
      ${seriesXml}
      <c:firstSliceAng val="0"/>
      <c:holeSize val="52"/>
    </c:doughnutChart>`;
  } else if (kind === 'line') {
    plotAreaInner = `<c:lineChart>
      <c:grouping val="standard"/>
      <c:varyColors val="0"/>
      ${seriesXml}
      <c:marker val="1"/>
      <c:axId val="1001"/><c:axId val="1002"/>
    </c:lineChart>
    ${axesXml}`;
  } else {
    const barDir = kind === 'hbar' ? 'bar' : 'col';
    const grouping = kind === 'stacked-bar' ? 'stacked' : 'clustered';
    const overlap = kind === 'stacked-bar' ? '100' : '-15';
    plotAreaInner = `<c:barChart>
      <c:barDir val="${barDir}"/>
      <c:grouping val="${grouping}"/>
      <c:varyColors val="0"/>
      ${seriesXml}
      <c:gapWidth val="120"/>
      <c:overlap val="${overlap}"/>
      <c:axId val="1001"/><c:axId val="1002"/>
    </c:barChart>
    ${axesXml}`;
  }

  const showLegend = kind === 'doughnut' || seriesCount > 1;
  const legendXml = showLegend
    ? `<c:legend><c:legendPos val="b"/><c:overlay val="0"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="334155"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr></c:legend>`
    : '';

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:roundedCorners val="0"/>
  <c:chart>
    <c:title>
      <c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1150" b="1"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:defRPr></a:pPr><a:r><a:rPr lang="en-US" sz="1150" b="1"/><a:t>${titleText}</a:t></a:r></a:p></c:rich></c:tx>
      <c:overlay val="0"/>
    </c:title>
    <c:autoTitleDeleted val="0"/>
    <c:plotArea>
      <c:layout/>
      ${plotAreaInner}
    </c:plotArea>
    ${legendXml}
    <c:plotVisOnly val="1"/>
    <c:dispBlanksAs val="gap"/>
  </c:chart>
  <c:spPr>
    <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>
    <a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln>
  </c:spPr>
</c:chartSpace>`;
}

function buildDrawingXml(chartCount: number): string {
  const anchors: string[] = [];
  for (let i = 0; i < chartCount; i++) {
    const colSlot = i % 2;
    const rowSlot = Math.floor(i / 2);
    const fromCol = colSlot === 0 ? 0 : 7;
    const toCol = colSlot === 0 ? 6 : 13;
    const fromRow = 8 + rowSlot * 16;
    const toRow = fromRow + 15;
    anchors.push(`<xdr:twoCellAnchor>
      <xdr:from><xdr:col>${fromCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${fromRow}</xdr:row><xdr:rowOff>63500</xdr:rowOff></xdr:from>
      <xdr:to><xdr:col>${toCol}</xdr:col><xdr:colOff>381000</xdr:colOff><xdr:row>${toRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
      <xdr:graphicFrame macro="">
        <xdr:nvGraphicFramePr>
          <xdr:cNvPr id="${i + 2}" name="Chart ${i + 1}"/>
          <xdr:cNvGraphicFramePr/>
        </xdr:nvGraphicFramePr>
        <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
            <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId${i + 1}"/>
          </a:graphicData>
        </a:graphic>
      </xdr:graphicFrame>
      <xdr:clientData/>
    </xdr:twoCellAnchor>`);
  }

  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  ${anchors.join('\n  ')}
</xdr:wsDr>`;
}

export async function generateXlsxBytes(
  workbook: ParsedWorkbook,
  charts: ChartSpec[],
  options: ExportOptions
): Promise<Uint8Array> {
  const theme = EXCEL_THEMES[options.themeId] || EXCEL_THEMES.emerald;
  const currencySymbol = options.currencySymbol || workbook.currencySymbol || '₹';
  const { reg, styles } = createStyleRegistry(theme, currencySymbol);
  const zip = new JSZip();

  const dataSheetName = sanitizeSheetName('Clean Master Sheet');
  const dashSheetName = sanitizeSheetName('Executive Dashboard');
  const summarySheetName = sanitizeSheetName('Summary Data');
  const logSheetName = sanitizeSheetName('Data Quality Log');

  const exportCharts = charts.filter((c) => c.includeInExport);
  const computedCharts = exportCharts
    .map((spec) => computeChartData(workbook, spec))
    .filter((cc) => cc.data.length > 0);

  // Track sheets dynamically
  const sheetDefs: Array<{ name: string; path: string; xml: string; rels?: string }> = [];

  // ----- BUILD CLEAN MASTER SHEET -----
  const colCount = Math.max(workbook.columns.length, 1);
  const lastCol = colLetter(colCount - 1);
  const hasGroupRow = workbook.groups.length > 1 || (workbook.groups[0] && workbook.groups[0].label !== 'DATA TABLE');
  const hasDocsRow = options.includeDocsRow && workbook.docNotes.length > 0;

  let curRow = 1;
  const masterRows: string[] = [];
  const masterMerges: string[] = [];
  const hyperlinks: Array<{ ref: string; url: string; rId: string }> = [];

  // Banner title
  masterRows.push(
    `<row r="${curRow}" ht="32" customHeight="1">${cellStr(ref(0, curRow), workbook.title.toUpperCase(), styles.bannerTitle)}${Array.from({ length: colCount - 1 }, (_, i) => `<c r="${ref(i + 1, curRow)}" s="${styles.bannerTitle}"/>`).join('')}</row>`
  );
  if (colCount > 1) masterMerges.push(`A${curRow}:${lastCol}${curRow}`);
  curRow++;

  // Subtitle
  masterRows.push(
    `<row r="${curRow}" ht="20" customHeight="1">${cellStr(ref(0, curRow), workbook.subtitle, styles.bannerSub)}${Array.from({ length: colCount - 1 }, (_, i) => `<c r="${ref(i + 1, curRow)}" s="${styles.bannerSub}"/>`).join('')}</row>`
  );
  if (colCount > 1) masterMerges.push(`A${curRow}:${lastCol}${curRow}`);
  curRow++;

  // Optional docs row
  if (hasDocsRow) {
    masterRows.push(
      `<row r="${curRow}" ht="24" customHeight="1">${cellStr(ref(0, curRow), `REQUIRED DOCS — ${workbook.docNotes.join('  |  ')}`, styles.docsNote)}${Array.from({ length: colCount - 1 }, (_, i) => `<c r="${ref(i + 1, curRow)}" s="${styles.docsNote}"/>`).join('')}</row>`
    );
    if (colCount > 1) masterMerges.push(`A${curRow}:${lastCol}${curRow}`);
    curRow++;
  }

  // Group header row
  if (hasGroupRow) {
    const groupCells: string[] = [];
    for (const grp of workbook.groups) {
      const gs = styles[`group_${grp.paletteIndex % 6}`];
      groupCells.push(cellStr(ref(grp.startCol, curRow), grp.label, gs));
      for (let c = grp.startCol + 1; c <= grp.endCol; c++) {
        groupCells.push(`<c r="${ref(c, curRow)}" s="${gs}"/>`);
      }
      if (grp.endCol > grp.startCol) {
        masterMerges.push(`${ref(grp.startCol, curRow)}:${ref(grp.endCol, curRow)}`);
      }
    }
    masterRows.push(`<row r="${curRow}" ht="21" customHeight="1">${groupCells.join('')}</row>`);
    curRow++;
  }

  const headerRow1 = curRow;
  const headerCells = workbook.columns.map((col, idx) => {
    const st =
      col.type === 'currency' || col.type === 'number'
        ? styles.colHeaderRight
        : col.type === 'status' || col.type === 'progress'
          ? styles.colHeaderCenter
          : styles.colHeader;
    return cellStr(ref(idx, headerRow1), col.label, st);
  });
  masterRows.push(`<row r="${headerRow1}" ht="28" customHeight="1">${headerCells.join('')}</row>`);
  curRow++;

  const dataStartRow1 = curRow;
  const serviceCols = workbook.columns.filter((c) => c.isServiceStatus);

  workbook.rows.forEach((row, rIdx) => {
    const row1 = dataStartRow1 + rIdx;
    const isZebra = rIdx % 2 === 1;
    const cellsXml: string[] = [];

    workbook.columns.forEach((col, cIdx) => {
      const addr = ref(cIdx, row1);
      const raw = row.cells[cIdx] || '';

      if (col.isProgressColumn && workbook.meta.isServiceChecklist && serviceCols.length > 0) {
        const prog = computeRowProgress(row.cells, workbook.columns);
        const doneParts = serviceCols.map((sc) => `IF(OR(${ref(sc.index, row1)}="Done",${ref(sc.index, row1)}="Complete",${ref(sc.index, row1)}="Completed"),1,0)`).join('+');
        const appParts = serviceCols.map((sc) => `IF(OR(${ref(sc.index, row1)}="Not Needed",${ref(sc.index, row1)}="N/A"),0,1)`).join('+');
        const formula = `(${doneParts})&"/"&MAX(1,(${appParts}))&" Done"`;
        cellsXml.push(cellFormula(addr, formula, isZebra ? styles.cellZebraCenter : styles.cellWhiteCenter, prog.label));
        return;
      }

      if (col.isProgressBarColumn && workbook.meta.isServiceChecklist && serviceCols.length > 0) {
        const prog = computeRowProgress(row.cells, workbook.columns);
        const doneParts = serviceCols.map((sc) => `IF(OR(${ref(sc.index, row1)}="Done",${ref(sc.index, row1)}="Complete",${ref(sc.index, row1)}="Completed"),1,0)`).join('+');
        const appParts = serviceCols.map((sc) => `IF(OR(${ref(sc.index, row1)}="Not Needed",${ref(sc.index, row1)}="N/A"),0,1)`).join('+');
        const formula = `IFERROR((${doneParts})/MAX(1,(${appParts})),0)`;
        cellsXml.push(cellFormula(addr, formula, isZebra ? styles.pctZebra : styles.pctWhite, prog.ratio));
        return;
      }

      if (col.type === 'currency' || col.type === 'number') {
        const num = parseNumber(raw);
        if (num !== null) {
          const st = col.type === 'currency' ? (isZebra ? styles.currZebra : styles.currWhite) : isZebra ? styles.cellZebraRight : styles.cellWhiteRight;
          cellsXml.push(cellNum(addr, num, st));
          return;
        }
      }

      if (col.type === 'status') {
        const st = statusStyle(raw, styles, isZebra ? styles.cellZebraCenter : styles.cellWhiteCenter);
        cellsXml.push(cellStr(addr, raw, st));
        return;
      }

      if (col.type === 'url' && /^https?:\/\//i.test(raw)) {
        const rId = `rId${hyperlinks.length + 1}`;
        hyperlinks.push({ ref: addr, url: raw, rId });
        cellsXml.push(cellStr(addr, 'View Status Link', isZebra ? styles.linkZebra : styles.linkWhite));
        return;
      }

      const st = col.type === 'date' ? (isZebra ? styles.cellZebraCenter : styles.cellWhiteCenter) : isZebra ? styles.cellZebra : styles.cellWhite;
      cellsXml.push(cellStr(addr, raw, st));
    });

    masterRows.push(`<row r="${row1}" ht="20" customHeight="1">${cellsXml.join('')}</row>`);
  });

  const dataEndRow1 = dataStartRow1 + Math.max(workbook.rows.length - 1, 0);
  const totalRow1 = dataStartRow1 + workbook.rows.length;

  // Dynamic Totals Row with REAL Excel formulas
  if (workbook.rows.length > 0) {
    const totalCells = workbook.columns.map((col, idx) => {
      const addr = ref(idx, totalRow1);
      const colRange = `${colLetter(idx)}${dataStartRow1}:${colLetter(idx)}${dataEndRow1}`;
      if (idx === 0) return cellStr(addr, 'TOTAL SUMMARY', styles.totalLabel);
      if (col.isPrimaryId && idx > 0) {
        return cellFormula(addr, `COUNTA(${colRange})`, styles.totalCenter, workbook.rows.length);
      }
      if (col.isServiceStatus) {
        const doneCount = workbook.rows.filter((r) => isServiceComplete(r.cells[idx] || '')).length;
        return cellFormula(
          addr,
          `(COUNTIF(${colRange},"Done")+COUNTIF(${colRange},"Completed"))&"/${workbook.rows.length} Done"`,
          styles.totalCenter,
          `${doneCount}/${workbook.rows.length} Done`
        );
      }
      if (col.isPaymentStatus) {
        const paidCount = workbook.rows.filter((r) => /^(received|paid)$/i.test((r.cells[idx] || '').trim())).length;
        return cellFormula(
          addr,
          `(COUNTIF(${colRange},"Received")+COUNTIF(${colRange},"Paid"))&"/${workbook.rows.length} Paid"`,
          styles.totalCenter,
          `${paidCount}/${workbook.rows.length} Paid`
        );
      }
      if (col.type === 'currency') {
        const sum = workbook.rows.reduce((s, r) => s + (parseNumber(r.cells[idx] || '') ?? 0), 0);
        return cellFormula(addr, `SUM(${colRange})`, styles.totalCurr, sum);
      }
      if (col.type === 'number') {
        const sum = workbook.rows.reduce((s, r) => s + (parseNumber(r.cells[idx] || '') ?? 0), 0);
        return cellFormula(addr, `SUM(${colRange})`, styles.totalNum, sum);
      }
      if (col.isProgressBarColumn) {
        const avg = workbook.rows.reduce((s, r) => s + computeRowProgress(r.cells, workbook.columns).ratio, 0) / workbook.rows.length;
        return cellFormula(addr, `IFERROR(AVERAGE(${colRange}),0)`, styles.totalPct, avg);
      }
      if (/owner/i.test(col.label)) {
        const filled = workbook.rows.filter((r) => (r.cells[idx] || '').trim() !== '').length;
        return cellFormula(addr, `COUNTA(${colRange})&" Owners"`, styles.totalCenter, `${filled} Owners`);
      }
      return `<c r="${addr}" s="${styles.totalCenter}"/>`;
    });
    masterRows.push(`<row r="${totalRow1}" ht="24" customHeight="1">${totalCells.join('')}</row>`);
  }

  const colWidthsXml = workbook.columns
    .map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${Math.min(Math.max(c.width, 12), 40).toFixed(1)}" customWidth="1"/>`)
    .join('');

  const masterHyperlinksXml = hyperlinks.length
    ? `<hyperlinks>${hyperlinks.map((h) => `<hyperlink ref="${h.ref}" r:id="${h.rId}"/>`).join('')}</hyperlinks>`
    : '';

  const masterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <sheetViews>
    <sheetView tabSelected="${options.includeDashboard ? 0 : 1}" workbookViewId="0">
      <pane ySplit="${headerRow1}" topLeftCell="A${dataStartRow1}" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <cols>${colWidthsXml}</cols>
  <sheetData>
    ${masterRows.join('\n    ')}
  </sheetData>
  <autoFilter ref="A${headerRow1}:${lastCol}${Math.max(dataEndRow1, headerRow1)}"/>
  ${masterMerges.length ? `<mergeCells count="${masterMerges.length}">${masterMerges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : ''}
  ${masterHyperlinksXml}
  <pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>
  <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/>
</worksheet>`;

  const masterRels = hyperlinks.length
    ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${hyperlinks.map((h) => `<Relationship Id="${h.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="${escXml(h.url)}" TargetMode="External"/>`).join('\n  ')}
</Relationships>`
    : undefined;

  // ----- BUILD SUMMARY DATA SHEET (Feeds native charts!) -----
  const summaryRows: string[] = [];
  const summaryMerges: string[] = [];
  let sumRow = 1;
  summaryRows.push(
    `<row r="${sumRow}" ht="26" customHeight="1">${cellStr(ref(0, sumRow), 'SUMMARY DATA — CHART SOURCE TABLES', styles.bannerTitle)}${Array.from({ length: 5 }, (_, i) => `<c r="${ref(i + 1, sumRow)}" s="${styles.bannerTitle}"/>`).join('')}</row>`
  );
  summaryMerges.push(`A${sumRow}:F${sumRow}`);
  sumRow += 2;

  const chartAnchors: Array<{ chart: ComputedChart; startRow1: number; rowCount: number; seriesCount: number }> = [];
  for (const cc of computedCharts) {
    summaryRows.push(`<row r="${sumRow}" ht="20" customHeight="1">${cellStr(ref(0, sumRow), cc.spec.title, styles.sectionTitle)}${Array.from({ length: Math.max(cc.seriesKeys.length, 1) }, (_, i) => `<c r="${ref(i + 1, sumRow)}" s="${styles.sectionTitle}"/>`).join('')}</row>`);
    summaryMerges.push(`A${sumRow}:${colLetter(Math.max(cc.seriesKeys.length, 1))}${sumRow}`);
    sumRow++;

    const tblHeaderRow1 = sumRow;
    summaryRows.push(
      `<row r="${tblHeaderRow1}" ht="20" customHeight="1">${cellStr(ref(0, tblHeaderRow1), 'Category', styles.boldWhite)}${cc.seriesKeys.map((k, idx) => cellStr(ref(idx + 1, tblHeaderRow1), k, styles.boldWhiteCenter)).join('')}</row>`
    );
    sumRow++;

    cc.data.forEach((pt, pIdx) => {
      const isZebra = pIdx % 2 === 1;
      const numStyle = cc.valueFormat === 'currency' ? (isZebra ? styles.currZebra : styles.currWhite) : isZebra ? styles.cellZebraRight : styles.cellWhiteRight;
      summaryRows.push(
        `<row r="${sumRow}" ht="18" customHeight="1">${cellStr(ref(0, sumRow), String(pt.name), isZebra ? styles.cellZebra : styles.cellWhite)}${cc.seriesKeys.map((k, idx) => cellNum(ref(idx + 1, sumRow), Number(pt[k] ?? 0), numStyle)).join('')}</row>`
      );
      sumRow++;
    });

    chartAnchors.push({
      chart: cc,
      startRow1: tblHeaderRow1,
      rowCount: cc.data.length,
      seriesCount: cc.seriesKeys.length,
    });
    sumRow += 2;
  }

  const summaryXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="28" customWidth="1"/>
    <col min="2" max="6" width="18" customWidth="1"/>
  </cols>
  <sheetData>${summaryRows.join('\n')}</sheetData>
  ${summaryMerges.length ? `<mergeCells count="${summaryMerges.length}">${summaryMerges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : ''}
</worksheet>`;

  // ----- BUILD EXECUTIVE DASHBOARD SHEET -----
  const kpis = computeKpis(workbook);
  const dashRows: string[] = [];
  const dashMerges: string[] = [];

  dashRows.push(
    `<row r="1" ht="34" customHeight="1">${cellStr('A1', workbook.title.toUpperCase(), styles.bannerTitle)}${Array.from({ length: 12 }, (_, i) => `<c r="${ref(i + 1, 1)}" s="${styles.bannerTitle}"/>`).join('')}</row>`
  );
  dashMerges.push('A1:M1');
  dashRows.push(
    `<row r="2" ht="20" customHeight="1">${cellStr('A2', workbook.subtitle, styles.bannerSub)}${Array.from({ length: 12 }, (_, i) => `<c r="${ref(i + 1, 2)}" s="${styles.bannerSub}"/>`).join('')}</row>`
  );
  dashMerges.push('A2:M2');

  // KPI cards row (up to 6 cards, each 2 cols wide starting col A)
  const kpiCards = kpis.slice(0, 6);
  const labelCells: string[] = [];
  const valCells: string[] = [];
  const subCells: string[] = [];
  const masterRef = `'${dataSheetName.replace(/'/g, "''")}'`;

  kpiCards.forEach((kpi, idx) => {
    const cStart = idx * 2;
    const cEnd = cStart + 1;
    labelCells.push(cellStr(ref(cStart, 4), kpi.label.toUpperCase(), styles.kpiLabel));
    labelCells.push(`<c r="${ref(cEnd, 4)}" s="${styles.kpiLabel}"/>`);
    dashMerges.push(`${ref(cStart, 4)}:${ref(cEnd, 4)}`);

    // Wire live Excel formula on key KPIs where possible
    const feeCol = workbook.columns.find((c) => c.isFeeColumn);
    const recCol = workbook.columns.find((c) => c.isReceivedColumn);
    if (kpi.id === 'total-units' || kpi.id === 'row-count') {
      valCells.push(cellFormula(ref(cStart, 5), `COUNTA(${masterRef}!A${dataStartRow1}:A${dataEndRow1})`, styles.kpiValue, workbook.rows.length));
    } else if (kpi.id === 'fees-collected' && recCol) {
      const sum = workbook.rows.reduce((s, r) => s + (parseNumber(r.cells[recCol.index] || '') ?? 0), 0);
      valCells.push(cellFormula(ref(cStart, 5), `SUM(${masterRef}!${colLetter(recCol.index)}${dataStartRow1}:${colLetter(recCol.index)}${dataEndRow1})`, styles.kpiValueCurr, sum));
    } else if (feeCol && kpi.id === `sum-${feeCol.index}`) {
      const sum = workbook.rows.reduce((s, r) => s + (parseNumber(r.cells[feeCol.index] || '') ?? 0), 0);
      valCells.push(cellFormula(ref(cStart, 5), `SUM(${masterRef}!${colLetter(feeCol.index)}${dataStartRow1}:${colLetter(feeCol.index)}${dataEndRow1})`, styles.kpiValueCurr, sum));
    } else {
      valCells.push(cellStr(ref(cStart, 5), kpi.value, styles.kpiValue));
    }
    valCells.push(`<c r="${ref(cEnd, 5)}" s="${styles.kpiValue}"/>`);
    dashMerges.push(`${ref(cStart, 5)}:${ref(cEnd, 5)}`);

    subCells.push(cellStr(ref(cStart, 6), kpi.sublabel, styles.kpiSub));
    subCells.push(`<c r="${ref(cEnd, 6)}" s="${styles.kpiSub}"/>`);
    dashMerges.push(`${ref(cStart, 6)}:${ref(cEnd, 6)}`);
  });

  dashRows.push(`<row r="3" ht="10" customHeight="1"/>`);
  dashRows.push(`<row r="4" ht="18" customHeight="1">${labelCells.join('')}</row>`);
  dashRows.push(`<row r="5" ht="28" customHeight="1">${valCells.join('')}</row>`);
  dashRows.push(`<row r="6" ht="16" customHeight="1">${subCells.join('')}</row>`);
  dashRows.push(`<row r="7" ht="12" customHeight="1"/>`);
  dashRows.push(`<row r="8" ht="22" customHeight="1">${cellStr('A8', 'Dynamic Visual Analytics (Linked to Summary Data)', styles.sectionTitle)}${Array.from({ length: 12 }, (_, i) => `<c r="${ref(i + 1, 8)}" s="${styles.sectionTitle}"/>`).join('')}</row>`);
  dashMerges.push('A8:M8');

  const dashXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <sheetViews><sheetView tabSelected="1" showGridLines="0" workbookViewId="0"/></sheetViews>
  <cols>
    ${Array.from({ length: 14 }, (_, i) => `<col min="${i + 1}" max="${i + 1}" width="12.5" customWidth="1"/>`).join('')}
  </cols>
  <sheetData>${dashRows.join('\n')}</sheetData>
  <mergeCells count="${dashMerges.length}">${dashMerges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>
  ${chartAnchors.length > 0 ? `<drawing r:id="rId1"/>` : ''}
  <pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>
  <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1"/>
</worksheet>`;

  // ----- BUILD DATA QUALITY LOG SHEET -----
  const logRows: string[] = [];
  const logMerges: string[] = [];
  logRows.push(
    `<row r="1" ht="28" customHeight="1">${cellStr('A1', 'DATA QUALITY & AUTOMATED CLEANING LOG', styles.bannerTitle)}${['B1', 'C1', 'D1', 'E1', 'F1'].map((c) => `<c r="${c}" s="${styles.bannerTitle}"/>`).join('')}</row>`
  );
  logMerges.push('A1:F1');

  logRows.push(
    `<row r="3" ht="20" customHeight="1">${cellStr('A3', `Flagged Anomalies (${workbook.anomalies.length})`, styles.sectionTitle)}${['B3', 'C3', 'D3', 'E3', 'F3'].map((c) => `<c r="${c}" s="${styles.sectionTitle}"/>`).join('')}</row>`
  );
  logMerges.push('A3:F3');
  logRows.push(
    `<row r="4" ht="20" customHeight="1">${['Severity', 'Row', 'Column', 'Value', 'Category', 'Details'].map((h, i) => cellStr(ref(i, 4), h, styles.boldWhite)).join('')}</row>`
  );
  let lr = 5;
  if (workbook.anomalies.length === 0) {
    logRows.push(`<row r="${lr}">${cellStr(`A${lr}`, 'No anomalies flagged. All checks passed.', styles.statusDone)}</row>`);
    logMerges.push(`A${lr}:F${lr}`);
    lr += 2;
  } else {
    workbook.anomalies.forEach((a, idx) => {
      const z = idx % 2 === 1;
      logRows.push(
        `<row r="${lr}" ht="19" customHeight="1">${cellStr(`A${lr}`, a.severity.toUpperCase(), statusStyle(a.severity, styles, styles.statusPending))}${cellStr(`B${lr}`, a.rowLabel, z ? styles.cellZebra : styles.cellWhite)}${cellStr(`C${lr}`, a.colLabel, z ? styles.cellZebra : styles.cellWhite)}${cellStr(`D${lr}`, a.value, z ? styles.cellZebra : styles.cellWhite)}${cellStr(`E${lr}`, a.category, z ? styles.cellZebra : styles.cellWhite)}${cellStr(`F${lr}`, a.message, z ? styles.cellZebra : styles.cellWhite)}</row>`
      );
      lr++;
    });
    lr += 1;
  }

  logRows.push(
    `<row r="${lr}" ht="20" customHeight="1">${cellStr(`A${lr}`, `Automated Fixes Applied (${workbook.changes.length})`, styles.sectionTitle)}${['B', 'C', 'D', 'E', 'F'].map((c) => `<c r="${c}${lr}" s="${styles.sectionTitle}"/>`).join('')}</row>`
  );
  logMerges.push(`A${lr}:F${lr}`);
  lr++;
  logRows.push(
    `<row r="${lr}" ht="20" customHeight="1">${['Rule', 'Row', 'Column', 'Before', 'After', 'Status'].map((h, i) => cellStr(ref(i, lr), h, styles.boldWhite)).join('')}</row>`
  );
  lr++;
  workbook.changes.slice(0, 250).forEach((ch, idx) => {
    const z = idx % 2 === 1;
    logRows.push(
      `<row r="${lr}" ht="18" customHeight="1">${cellStr(`A${lr}`, ch.ruleId, z ? styles.cellZebra : styles.cellWhite)}${cellStr(`B${lr}`, ch.rowLabel, z ? styles.cellZebra : styles.cellWhite)}${cellStr(`C${lr}`, ch.colLabel, z ? styles.cellZebra : styles.cellWhite)}${cellStr(`D${lr}`, ch.before, z ? styles.cellZebra : styles.cellWhite)}${cellStr(`E${lr}`, ch.after, z ? styles.cellZebra : styles.cellWhite)}${cellStr(`F${lr}`, 'Cleaned', styles.statusDone)}</row>`
    );
    lr++;
  });

  const logXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="16" customWidth="1"/>
    <col min="2" max="2" width="18" customWidth="1"/>
    <col min="3" max="3" width="24" customWidth="1"/>
    <col min="4" max="4" width="24" customWidth="1"/>
    <col min="5" max="5" width="22" customWidth="1"/>
    <col min="6" max="6" width="46" customWidth="1"/>
  </cols>
  <sheetData>${logRows.join('\n')}</sheetData>
  <mergeCells count="${logMerges.length}">${logMerges.map((m) => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>
</worksheet>`;

  // Assemble ordered sheets
  const includeDash = options.includeDashboard && chartAnchors.length > 0;
  if (includeDash) {
    sheetDefs.push({
      name: dashSheetName,
      path: `worksheets/sheet${sheetDefs.length + 1}.xml`,
      xml: dashXml,
      rels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>`,
    });
  }

  sheetDefs.push({
    name: dataSheetName,
    path: `worksheets/sheet${sheetDefs.length + 1}.xml`,
    xml: masterXml,
    rels: masterRels,
  });

  if ((options.includeSummaryData || includeDash) && chartAnchors.length > 0) {
    sheetDefs.push({
      name: summarySheetName,
      path: `worksheets/sheet${sheetDefs.length + 1}.xml`,
      xml: summaryXml,
    });
  }

  if (options.includeQualityLog) {
    sheetDefs.push({
      name: logSheetName,
      path: `worksheets/sheet${sheetDefs.length + 1}.xml`,
      xml: logXml,
    });
  }

  // Write worksheets & rels into zip
  sheetDefs.forEach((s) => {
    zip.file(`xl/${s.path}`, s.xml);
    if (s.rels) {
      const fileName = s.path.split('/').pop()!;
      zip.file(`xl/worksheets/_rels/${fileName}.rels`, s.rels);
    }
  });

  // Write charts & drawing if dashboard included
  const chartOverrideTags: string[] = [];
  if (includeDash && chartAnchors.length > 0) {
    zip.file('xl/drawings/drawing1.xml', buildDrawingXml(chartAnchors.length));
    const drawingRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${chartAnchors.map((_, idx) => `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${idx + 1}.xml"/>`).join('\n  ')}
</Relationships>`;
    zip.file('xl/drawings/_rels/drawing1.xml.rels', drawingRels);

    chartAnchors.forEach((ca, idx) => {
      const cXml = buildChartXml(ca.chart, theme, summarySheetName, ca.startRow1, ca.rowCount, ca.seriesCount);
      zip.file(`xl/charts/chart${idx + 1}.xml`, cXml);
      chartOverrideTags.push(
        `<Override PartName="/xl/charts/chart${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`
      );
    });
    chartOverrideTags.push(
      `<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`
    );
  }

  // Workbook XML + rels
  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheetDefs.map((s, idx) => `<sheet name="${escXml(s.name)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`).join('\n    ')}
  </sheets>
</workbook>`;
  zip.file('xl/workbook.xml', workbookXml);

  const stylesRelId = `rId${sheetDefs.length + 1}`;
  const workbookRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheetDefs.map((s, idx) => `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${s.path}"/>`).join('\n  ')}
  <Relationship Id="${stylesRelId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;
  zip.file('xl/_rels/workbook.xml.rels', workbookRels);
  zip.file('xl/styles.xml', buildStylesXml(reg));

  // Root rels
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  );

  // Content types
  const sheetOverrides = sheetDefs
    .map(
      (s) =>
        `<Override PartName="/xl/${s.path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
    )
    .join('\n  ');

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${sheetOverrides}
  ${chartOverrideTags.join('\n  ')}
</Types>`
  );

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

export function triggerDownload(bytes: Uint8Array | string, fileName: string, mimeType: string): void {
  const blobPart: BlobPart = typeof bytes === 'string' ? bytes : new Uint8Array(bytes).buffer;
  const blob = new Blob([blobPart], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
