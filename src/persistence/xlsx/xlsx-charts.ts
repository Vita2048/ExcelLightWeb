import { formatAbsoluteAreaRef, resolveFormulaExtent } from '../../charts/chart-data';
import { computeNiceAxisScale } from '../../charts/layout/scales';
import { displayCellValue } from '../../core/formats/cell-format';
import {
  chartCategoryOf,
  defaultChartElements,
  is3DChartType,
  nextChartName,
  type Chart3DView,
  type ChartAxesConfig,
  type ChartAxisConfig,
  type ChartDataLabelPosition,
  type ChartDataLabelsConfig,
  type ChartDocument,
  type ChartErrorBarDirection,
  type ChartErrorBars,
  type ChartErrorBarType,
  type ChartGridlinesConfig,
  type ChartHiddenEmptyMode,
  type ChartLegendPosition,
  type ChartPlacement,
  type ChartPlacementMode,
  type ChartSeries,
  type ChartTitleConfig,
  type ChartTrendline,
  type ChartTrendlineType,
  type ChartType,
} from '../../core/chart';
import {
  documentLimits,
  findCell,
  type AxisDimension,
  type DocumentId,
  type IdFactory,
  type SheetDocument,
  type WorkbookDocument,
} from '../../core/workbook';
import {
  attr,
  childElements,
  descendantElements,
  escapeAttribute,
  escapeText,
  firstChild,
  parseXmlPart,
  relationshipNamespace,
  textOf,
  type Element,
} from './xlsx-xml';

export const chartRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
export const chartContentType = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
export const chartExRelType = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
export const chartExContentType = 'application/vnd.ms-office.chartex+xml';
export const chartStyleRelType = 'http://schemas.microsoft.com/office/2011/relationships/chartStyle';
export const chartStyleContentType = 'application/vnd.ms-office.chartstyle+xml';
export const chartColorStyleRelType = 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle';
export const chartColorStyleContentType = 'application/vnd.ms-office.chartcolorstyle+xml';

export function buildChartColorStyleXml(): string {
  return (
    '<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle" id="10">' +
    '<a:schemeClr val="accent1"/><a:schemeClr val="accent2"/><a:schemeClr val="accent3"/>' +
    '<a:schemeClr val="accent4"/><a:schemeClr val="accent5"/><a:schemeClr val="accent6"/>' +
    '<cs:variation/><cs:variation><a:lumMod val="60000"/></cs:variation>' +
    '<cs:variation><a:lumMod val="80000"/><a:lumOff val="20000"/></cs:variation>' +
    '<cs:variation><a:lumMod val="80000"/></cs:variation>' +
    '<cs:variation><a:lumMod val="60000"/><a:lumOff val="40000"/></cs:variation>' +
    '<cs:variation><a:lumMod val="50000"/></cs:variation>' +
    '<cs:variation><a:lumMod val="70000"/><a:lumOff val="30000"/></cs:variation>' +
    '<cs:variation><a:lumMod val="70000"/></cs:variation>' +
    '<cs:variation><a:lumMod val="50000"/><a:lumOff val="50000"/></cs:variation>' +
    '</cs:colorStyle>'
  );
}

export function buildChartStyleXml(): string {
  const entry = (tag: string, extra = '') =>
    `<cs:${tag}><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/>` +
    `<cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></cs:fontRef>${extra}</cs:${tag}>`;
  return (
    '<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" id="381">' +
    entry('axisTitle', '<cs:defRPr sz="900"/>') +
    entry('categoryAxis') +
    '<cs:chartArea mods="allowNoFillOverride allowNoLineOverride"><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/>' +
    '<cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef>' +
    '<cs:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill></a:ln></cs:spPr></cs:chartArea>' +
    '<cs:dataLabel><cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="lt1"/></cs:fontRef><cs:defRPr sz="900"/></cs:dataLabel>' +
    entry('dataLabelCallout', '<cs:defRPr sz="900"/>') +
    '<cs:dataPoint><cs:lnRef idx="0"/><cs:fillRef idx="0"><cs:styleClr val="auto"/></cs:fillRef><cs:effectRef idx="0"/>' +
    '<cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef>' +
    '<cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:ln w="19050"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></cs:spPr></cs:dataPoint>' +
    entry('dataPoint3D') +
    entry('dataPointLine') +
    entry('dataPointMarker') +
    entry('dataPointWireframe') +
    entry('dataTable') +
    entry('downBar') +
    entry('dropLine') +
    entry('errorBar') +
    entry('floor') +
    entry('gridlineMajor') +
    entry('gridlineMinor') +
    entry('hiLoLine') +
    entry('leaderLine') +
    entry('legend', '<cs:defRPr sz="900"/>') +
    entry('plotArea', '<cs:spPr><a:noFill/><a:ln><a:noFill/></a:ln></cs:spPr>') +
    entry('plotArea3D') +
    entry('seriesAxis') +
    entry('seriesLine') +
    entry('title', '<cs:defRPr sz="1400"/>') +
    entry('trendline') +
    entry('trendlineLabel') +
    entry('upBar') +
    entry('valueAxis') +
    entry('wall') +
    '</cs:chartStyle>'
  );
}
const chartNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const chartExNamespace = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
const drawingMainNamespace = 'http://schemas.openxmlformats.org/drawingml/2006/main';

const chartExTypes = new Set<ChartType>([
  'pareto',
  'histogram',
  'boxWhisker',
  'waterfall',
  'funnel',
  'treemap',
  'sunburst',
]);

export function isChartExType(type: ChartType): boolean {
  return chartExTypes.has(type);
}

export interface ChartOoxmlRel {
  readonly id: string;
  readonly type: string;
  readonly target: string;
}

export interface ChartSheetMeta {
  readonly id: DocumentId;
  readonly name: string;
  readonly targetPath: string;
  readonly root: Element;
  readonly rels: readonly ChartOoxmlRel[];
}

export interface ImportChartsResult {
  readonly document: WorkbookDocument;
  readonly importedChartParts: ReadonlySet<string>;
  readonly importedDrawingParts: ReadonlySet<string>;
  readonly hasUnsupportedCharts: boolean;
  readonly hasUnimportedDrawings: boolean;
}

const defaultColWidthPx = 96;
const defaultRowHeightPx = 26;
const emuPerPx = 9525;

const unsupportedPlotTags = new Set([
  'surfaceChart',
  'doughnut3DChart',
]);

const supportedPlotTags = new Set([
  'barChart',
  'bar3DChart',
  'lineChart',
  'line3DChart',
  'areaChart',
  'area3DChart',
  'pieChart',
  'pie3DChart',
  'surface3DChart',
  'doughnutChart',
  'ofPieChart',
  'scatterChart',
  'bubbleChart',
  'radarChart',
  'stockChart',
]);

const nonChartDrawingTags = new Set(['sp', 'pic', 'cxnSp', 'grpSp']);

function relsPathFor(partPath: string): string {
  const slash = partPath.lastIndexOf('/');
  const dir = slash >= 0 ? partPath.slice(0, slash) : '';
  const file = slash >= 0 ? partPath.slice(slash + 1) : partPath;
  return `${dir ? `${dir}/` : ''}_rels/${file}.rels`;
}

function resolveRelativeTarget(basePartPath: string, target: string): string | undefined {
  const text = target.replaceAll('\\', '/').trim();
  if (!text || text.includes(':')) return undefined;
  const segments = text.startsWith('/') ? [] : basePartPath.split('/').slice(0, -1);
  for (const part of text.replace(/^\/+/u, '').split('/')) {
    if (!part || part === '.') continue;
    if (part === '..') {
      if (segments.length === 0) return undefined;
      segments.pop();
      continue;
    }
    segments.push(part);
  }
  return segments.join('/');
}

function readRels(parts: ReadonlyMap<string, Uint8Array>, partPath: string): readonly ChartOoxmlRel[] {
  const bytes = parts.get(relsPathFor(partPath).toLowerCase());
  if (!bytes) return [];
  const doc = parseXmlPart(bytes, `Relationships for ${partPath}`);
  const rels: ChartOoxmlRel[] = [];
  for (const rel of childElements(doc.root, 'Relationship')) {
    if (attr(rel, 'TargetMode') === 'External') continue;
    const id = attr(rel, 'Id');
    const type = attr(rel, 'Type') ?? '';
    const rawTarget = attr(rel, 'Target');
    if (!id || !rawTarget) continue;
    const target = resolveRelativeTarget(partPath, rawTarget);
    if (target) rels.push({ id, type, target });
  }
  return rels;
}

function relId(el: Element): string | undefined {
  const qualified = el.getAttributeNS(relationshipNamespace, 'id');
  return qualified === null || qualified === '' ? attr(el, 'r:id') : qualified;
}

function valAttr(parent: Element | undefined, childName: string): string | undefined {
  const el = firstChild(parent, childName);
  return el ? attr(el, 'val') : undefined;
}

function numVal(parent: Element | undefined, childName: string): number | undefined {
  const raw = valAttr(parent, childName);
  if (raw === undefined) return undefined;
  const n = Number(raw);
  return Number.isFinite(n) ? n : undefined;
}

function normalizeOoxmlFormula(raw: string | undefined): string | undefined {
  const trimmed = raw?.trim();
  if (!trimmed) return undefined;
  return trimmed.startsWith('=') ? trimmed : `=${trimmed}`;
}

function clampInt(n: number, min: number, max: number): number {
  return Math.max(min, Math.min(max, Math.round(n)));
}

function clampOffset(n: number): number {
  return Math.max(-4096, Math.min(4096, Math.round(n)));
}

function readAnchorMarker(marker: Element | undefined): {
  readonly row: number;
  readonly column: number;
  readonly offsetX: number;
  readonly offsetY: number;
} {
  const colRaw = Number(textOf(firstChild(marker, 'col')) ?? '0');
  const rowRaw = Number(textOf(firstChild(marker, 'row')) ?? '0');
  const colOffRaw = Number(textOf(firstChild(marker, 'colOff')) ?? '0');
  const rowOffRaw = Number(textOf(firstChild(marker, 'rowOff')) ?? '0');
  return {
    row: Number.isFinite(rowRaw) ? clampInt(rowRaw + 1, 1, documentLimits.rows) : 1,
    column: Number.isFinite(colRaw) ? clampInt(colRaw + 1, 1, documentLimits.columns) : 1,
    offsetX: Number.isFinite(colOffRaw) ? clampOffset(colOffRaw / emuPerPx) : 0,
    offsetY: Number.isFinite(rowOffRaw) ? clampOffset(rowOffRaw / emuPerPx) : 0,
  };
}

function axisSpanPx(
  dimensions: readonly AxisDimension[],
  defaultSize: number,
  from1: number,
  to1: number,
): number {
  if (from1 === to1) return 0;
  const overrides = new Map(dimensions.map(d => [d.index, d]));
  const start = Math.min(from1, to1);
  const end = Math.max(from1, to1);
  let total = 0;
  for (let i = start; i < end; i++) {
    const dim = overrides.get(i);
    if (dim?.hidden) continue;
    total += dim?.size ?? defaultSize;
  }
  return to1 >= from1 ? total : -total;
}

function readAnchorPlacement(anchorEl: Element, sheetId: DocumentId, sheet?: SheetDocument): ChartPlacement {
  const editAs = attr(anchorEl, 'editAs');
  const tag = anchorEl.localName;
  const mode: ChartPlacementMode = tag === 'absoluteAnchor' || editAs === 'absolute'
    ? 'freeFloating'
    : tag === 'oneCellAnchor' || editAs === 'oneCell'
      ? 'moveOnly'
      : 'moveAndSize';

  const fromEl = firstChild(anchorEl, 'from');
  const toEl = firstChild(anchorEl, 'to');
  const extEl = firstChild(anchorEl, 'ext');

  const from = fromEl ? readAnchorMarker(fromEl) : { row: 1, column: 1, offsetX: 0, offsetY: 0 };
  let width = 480;
  let height = 300;
  if (toEl) {
    const to = readAnchorMarker(toEl);
    const defaultCol = sheet?.defaultColumnWidth ?? defaultColWidthPx;
    const defaultRow = sheet?.defaultRowHeight ?? defaultRowHeightPx;
    const w = axisSpanPx(sheet?.columns ?? [], defaultCol, from.column, to.column) + (to.offsetX - from.offsetX);
    const h = axisSpanPx(sheet?.rows ?? [], defaultRow, from.row, to.row) + (to.offsetY - from.offsetY);
    if (w >= 40) width = w;
    if (h >= 40) height = h;
  } else if (extEl) {
    const cx = Number(attr(extEl, 'cx') ?? '');
    const cy = Number(attr(extEl, 'cy') ?? '');
    if (Number.isFinite(cx) && cx > 0) width = cx / emuPerPx;
    if (Number.isFinite(cy) && cy > 0) height = cy / emuPerPx;
  }

  return {
    sheetId,
    row: from.row,
    column: from.column,
    offsetX: from.offsetX,
    offsetY: from.offsetY,
    width: Math.max(120, Math.min(4096, Math.round(width))),
    height: Math.max(90, Math.min(4096, Math.round(height))),
    mode,
  };
}

function readRichText(parent: Element | undefined): string | undefined {
  if (!parent) return undefined;
  const parts = descendantElements(parent, 't')
    .map(el => textOf(el) ?? '')
    .filter(t => t.length > 0);
  return parts.length > 0 ? parts.join('') : undefined;
}

function readTitleConfig(titleEl: Element | undefined, autoDeleted: boolean): ChartTitleConfig | undefined {
  if (autoDeleted) return { show: false };
  if (!titleEl) return undefined;
  const tx = firstChild(titleEl, 'tx');
  const formulaRef = normalizeOoxmlFormula(textOf(firstChild(firstChild(tx, 'strRef'), 'f')));
  const richText = readRichText(firstChild(tx, 'rich'));
  const overlay = valAttr(titleEl, 'overlay') === '1';
  if (formulaRef) {
    return { show: true, formulaRef, ...(overlay && { overlay: true }) };
  }
  return {
    show: true,
    ...(richText && { text: richText }),
    ...(overlay && { overlay: true }),
  };
}

function readFillHex(spPr: Element | undefined): string | undefined {
  const srgb = firstChild(firstChild(spPr, 'solidFill'), 'srgbClr');
  const hex = attr(srgb, 'val')?.trim();
  return hex && /^[0-9A-Fa-f]{6}$/u.test(hex) ? `#${hex.toUpperCase()}` : undefined;
}

function mapLabelPos(val: string | undefined): ChartDataLabelPosition | undefined {
  switch (val) {
    case 'ctr': return 'center';
    case 'inEnd': return 'insideEnd';
    case 'inBase': return 'insideBase';
    case 'outEnd': return 'outsideEnd';
    case 'bestFit': return 'bestFit';
    case 'l': return 'left';
    case 'r': return 'right';
    case 't': return 'above';
    case 'b': return 'below';
    default: return undefined;
  }
}

function readDataLabels(el: Element | undefined): ChartDataLabelsConfig | undefined {
  if (!el) return undefined;
  const showVal = valAttr(el, 'showVal') === '1';
  const showCategoryName = valAttr(el, 'showCatName') === '1';
  const showSeriesName = valAttr(el, 'showSerName') === '1';
  const showPercentage = valAttr(el, 'showPercent') === '1';
  const position = mapLabelPos(valAttr(el, 'dLblPos'));
  const show = showVal || showCategoryName || showSeriesName || showPercentage;
  if (!show) return undefined;
  return {
    show: true,
    ...(position && { position }),
    ...(showVal && { showValue: true }),
    ...(showCategoryName && { showCategoryName: true }),
    ...(showSeriesName && { showSeriesName: true }),
    ...(showPercentage && { showPercentage: true }),
  };
}

function readTrendlines(serEl: Element, makeId: IdFactory): readonly ChartTrendline[] | undefined {
  const els = childElements(serEl, 'trendline');
  if (els.length === 0) return undefined;
  const result: ChartTrendline[] = [];
  for (const tl of els) {
    const rawType = valAttr(tl, 'trendlineType');
    const type: ChartTrendlineType = rawType === 'exp'
      ? 'exponential'
      : rawType === 'log'
        ? 'logarithmic'
        : rawType === 'poly'
          ? 'polynomial'
          : rawType === 'power'
            ? 'power'
            : rawType === 'movingAvg'
              ? 'movingAverage'
              : 'linear';
    const order = numVal(tl, 'order');
    const period = numVal(tl, 'period');
    const forward = numVal(tl, 'forward');
    const backward = numVal(tl, 'backward');
    const intercept = numVal(tl, 'intercept');
    const name = textOf(firstChild(tl, 'name'))?.trim();
    const displayEquation = valAttr(tl, 'dispEq') === '1';
    const displayRSquared = valAttr(tl, 'dispRSqr') === '1';
    result.push({
      id: makeId(),
      type,
      ...(order !== undefined && order >= 2 && order <= 6 && { polynomialOrder: Math.round(order) }),
      ...(period !== undefined && period >= 2 && { period: Math.round(period) }),
      ...(forward !== undefined && { forward }),
      ...(backward !== undefined && { backward }),
      ...(intercept !== undefined && { intercept }),
      ...(displayEquation && { displayEquation: true }),
      ...(displayRSquared && { displayRSquared: true }),
      ...(name && { name }),
    });
  }
  return result.length > 0 ? result : undefined;
}

function readErrorBars(serEl: Element): ChartErrorBars | undefined {
  const eb = firstChild(serEl, 'errBars');
  if (!eb) return undefined;
  const dirRaw = valAttr(eb, 'errBarType');
  const direction: ChartErrorBarDirection = dirRaw === 'plus' || dirRaw === 'minus' ? dirRaw : 'both';
  const typeRaw = valAttr(eb, 'errValType');
  const type: ChartErrorBarType = typeRaw === 'fixedVal'
    ? 'fixed'
    : typeRaw === 'percentage'
      ? 'percentage'
      : typeRaw === 'stdDev'
        ? 'stdDev'
        : typeRaw === 'stdErr'
          ? 'stdErr'
          : typeRaw === 'cust'
            ? 'custom'
            : 'percentage';
  const val = numVal(eb, 'val');
  const plusRef = normalizeOoxmlFormula(textOf(firstChild(firstChild(firstChild(eb, 'plus'), 'numRef'), 'f')));
  const minusRef = normalizeOoxmlFormula(textOf(firstChild(firstChild(firstChild(eb, 'minus'), 'numRef'), 'f')));
  const cap = valAttr(eb, 'noEndCap') !== '1';
  return {
    direction,
    type,
    ...(val !== undefined && { value: val }),
    ...(plusRef && { plusRef }),
    ...(minusRef && { minusRef }),
    cap,
  };
}

function mapPlotType(plotEl: Element): ChartType {
  const tag = plotEl.localName;
  const grouping = valAttr(plotEl, 'grouping');
  if (tag === 'bar3DChart') {
    const isBar = valAttr(plotEl, 'barDir') === 'bar';
    if (grouping === 'stacked') return isBar ? 'stackedBar3D' : 'stackedColumn3D';
    if (grouping === 'percentStacked') return isBar ? 'stackedBar100_3D' : 'stackedColumn100_3D';
    if (grouping === 'standard') return isBar ? 'bar3DStandard' : 'column3DStandard';
    return isBar ? 'bar3D' : 'column3D';
  }
  if (tag === 'surface3DChart') {
    const wire = valAttr(plotEl, 'wireframe');
    return wire === '1' || wire === 'true' ? 'wireframeSurface3D' : 'surface3D';
  }
  if (tag === 'line3DChart') return 'line3D';
  if (tag === 'area3DChart') {
    if (grouping === 'stacked') return 'stackedArea3D';
    if (grouping === 'percentStacked') return 'stackedArea100_3D';
    return 'area3D';
  }
  if (tag === 'pie3DChart') return 'pie3D';
  if (tag === 'barChart') {
    const isBar = valAttr(plotEl, 'barDir') === 'bar';
    if (grouping === 'stacked') return isBar ? 'stackedBar' : 'stackedColumn';
    if (grouping === 'percentStacked') return isBar ? 'stackedBar100' : 'stackedColumn100';
    return isBar ? 'clusteredBar' : 'clusteredColumn';
  }
  if (tag === 'lineChart') {
    const hasMarkers = childElements(plotEl, 'ser').some(ser => {
      const symbol = valAttr(firstChild(ser, 'marker'), 'symbol');
      return symbol !== undefined && symbol !== 'none';
    }) || valAttr(plotEl, 'marker') === '1';
    if (grouping === 'stacked') return hasMarkers ? 'stackedLineMarkers' : 'stackedLine';
    if (grouping === 'percentStacked') return hasMarkers ? 'stackedLine100Markers' : 'stackedLine100';
    return hasMarkers ? 'lineMarkers' : 'line';
  }
  if (tag === 'areaChart') {
    if (grouping === 'stacked') return 'stackedArea';
    if (grouping === 'percentStacked') return 'stackedArea100';
    return 'area';
  }
  if (tag === 'pieChart') return 'pie';
  if (tag === 'doughnutChart') return 'doughnut';
  if (tag === 'ofPieChart') return valAttr(plotEl, 'ofPieType') === 'bar' ? 'barOfPie' : 'pieOfPie';
  if (tag === 'scatterChart') {
    const style = valAttr(plotEl, 'scatterStyle');
    if (style === 'smoothMarker' || style === 'lineMarker') {
      const sers = childElements(plotEl, 'ser');
      const allLinesHidden = sers.length > 0 && sers.every(ser => {
        const ln = firstChild(firstChild(ser, 'spPr'), 'ln');
        return ln !== undefined && firstChild(ln, 'noFill') !== undefined;
      });
      if (allLinesHidden) return 'scatter';
      return style === 'smoothMarker' ? 'scatterSmoothLinesMarkers' : 'scatterStraightLinesMarkers';
    }
    if (style === 'smooth') return 'scatterSmoothLines';
    if (style === 'line') return 'scatterStraightLines';
    return 'scatter';
  }
  if (tag === 'bubbleChart') return 'bubble';
  if (tag === 'radarChart') {
    const style = valAttr(plotEl, 'radarStyle');
    if (style === 'filled') return 'filledRadar';
    if (style === 'marker') return 'radarMarkers';
    return 'radar';
  }
  const serCount = childElements(plotEl, 'ser').length;
  return serCount >= 4 ? 'stockOhlc' : 'stockHlc';
}

function readAxisConfig(axEl: Element | undefined): ChartAxisConfig | undefined {
  if (!axEl) return undefined;
  const show = valAttr(axEl, 'delete') !== '1';
  const scaling = firstChild(axEl, 'scaling');
  const min = numVal(scaling, 'min');
  const max = numVal(scaling, 'max');
  const logBase = numVal(scaling, 'logBase');
  const reverseOrder = valAttr(scaling, 'orientation') === 'maxMin';
  const majorUnit = numVal(axEl, 'majorUnit');
  const minorUnit = numVal(axEl, 'minorUnit');
  const title = readTitleConfig(firstChild(axEl, 'title'), false);
  return {
    show,
    sourceLinked: true,
    ...(min !== undefined && { min }),
    ...(max !== undefined && { max }),
    ...(logBase !== undefined && { logarithmic: true, logBase }),
    ...(reverseOrder && { reverseOrder: true }),
    ...(majorUnit !== undefined && { majorUnit }),
    ...(minorUnit !== undefined && { minorUnit }),
    ...(title && { title }),
  };
}

function resolvePivotSourceId(
  document: WorkbookDocument,
  sheetId: DocumentId,
  pivotSourceName: string,
): DocumentId | undefined {
  const pivots = document.pivots;
  if (!pivots?.length) return undefined;
  let ref = pivotSourceName.trim();
  if (!ref) return undefined;
  // Strip optional leading [workbook.xlsx] prefix.
  if (ref.startsWith('[')) {
    const closeIdx = ref.indexOf(']');
    if (closeIdx >= 0) ref = ref.slice(closeIdx + 1);
  }
  const bangIdx = ref.lastIndexOf('!');
  let sheetName: string | undefined;
  let pivotName = ref;
  if (bangIdx >= 0) {
    let rawSheet = ref.slice(0, bangIdx).trim();
    if (rawSheet.startsWith("'") && rawSheet.endsWith("'") && rawSheet.length >= 2) {
      rawSheet = rawSheet.slice(1, -1).replace(/''/gu, "'");
    }
    sheetName = rawSheet || undefined;
    pivotName = ref.slice(bangIdx + 1).trim();
  }
  const targetPivotLower = pivotName.toLowerCase();
  if (!targetPivotLower) return undefined;
  if (sheetName) {
    const targetSheetLower = sheetName.toLowerCase();
    const matchedSheet = document.sheets.find(s => s.name.toLowerCase() === targetSheetLower);
    if (matchedSheet) {
      const bySheetAndName = pivots.find(
        p => p.target.sheetId === matchedSheet.id && p.name.toLowerCase() === targetPivotLower,
      );
      if (bySheetAndName) return bySheetAndName.id;
    }
  }
  const onSameSheet = pivots.find(
    p => p.target.sheetId === sheetId && p.name.toLowerCase() === targetPivotLower,
  );
  if (onSameSheet) return onSameSheet.id;
  return pivots.find(p => p.name.toLowerCase() === targetPivotLower)?.id;
}

function resolveChartExFormula(
  raw: string | undefined,
  chartDefinedNames: ReadonlyMap<string, string> | undefined,
): string | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  const resolved = chartDefinedNames?.get(trimmed.toLowerCase()) ?? trimmed;
  return resolved.startsWith('=') ? resolved : `=${resolved}`;
}

function parseChartExXml(
  document: WorkbookDocument,
  root: Element,
  placement: ChartPlacement,
  makeId: IdFactory,
  chartDefinedNames?: ReadonlyMap<string, string>,
): ChartDocument | undefined {
  const chartDataEl = firstChild(root, 'chartData');
  const dataById = new Map<string, { catFormula?: string; valFormula?: string }>();
  if (chartDataEl) {
    for (const dataEl of childElements(chartDataEl, 'data')) {
      const id = attr(dataEl, 'id') ?? '';
      let catFormula: string | undefined;
      let valFormula: string | undefined;
      for (const dimEl of childElements(dataEl)) {
        const dimType = attr(dimEl, 'type');
        const fEl = firstChild(dimEl, 'f');
        const resolved = resolveChartExFormula(fEl ? textOf(fEl) : undefined, chartDefinedNames);
        if (!resolved) continue;
        if (dimType === 'cat' && !catFormula) catFormula = resolved;
        else if ((dimType === 'val' || dimType === 'size') && !valFormula) valFormula = resolved;
      }
      dataById.set(id, {
        ...(catFormula && { catFormula }),
        ...(valFormula && { valFormula }),
      });
    }
  }

  const chartEl = firstChild(root, 'chart');
  if (!chartEl) return undefined;
  const plotArea = firstChild(chartEl, 'plotArea');
  const region = plotArea ? firstChild(plotArea, 'plotAreaRegion') : undefined;
  const seriesEls = region ? childElements(region, 'series') : [];
  if (seriesEls.length === 0) return undefined;

  const hasParetoLine = seriesEls.some(el => (attr(el, 'layoutId') ?? '').toLowerCase() === 'paretoline');
  const firstLayout = (attr(seriesEls[0]!, 'layoutId') ?? '');
  let chartType: ChartType | undefined;
  if (hasParetoLine) chartType = 'pareto';
  else if (firstLayout === 'clusteredColumn') chartType = 'histogram';
  else if (firstLayout === 'boxWhisker') chartType = 'boxWhisker';
  else if (firstLayout === 'waterfall') chartType = 'waterfall';
  else if (firstLayout === 'funnel') chartType = 'funnel';
  else if (firstLayout === 'treemap') chartType = 'treemap';
  else if (firstLayout === 'sunburst') chartType = 'sunburst';
  if (!chartType) return undefined;

  const resolvedSeries: ChartSeries[] = [];
  let parsedDataLabels: ChartDataLabelsConfig | undefined;
  for (const sEl of seriesEls) {
    const layoutId = (attr(sEl, 'layoutId') ?? '').toLowerCase();
    if (chartType === 'pareto' && layoutId === 'paretoline') continue;
    const dataIdEl = firstChild(sEl, 'dataId');
    const dataId = dataIdEl ? (attr(dataIdEl, 'val') ?? '0') : '0';
    const dataInfo = dataById.get(dataId);
    if (!dataInfo?.valFormula) continue;
    const txEl = firstChild(sEl, 'tx');
    const vEl = txEl ? descendantElements(txEl, 'v')[0] : undefined;
    const tEl = txEl ? descendantElements(txEl, 't')[0] : undefined;
    const name = (vEl ? textOf(vEl)?.trim() : undefined) || (tEl ? textOf(tEl)?.trim() : undefined);
    if (!parsedDataLabels) {
      const dlEl = firstChild(sEl, 'dataLabels');
      const visEl = dlEl ? firstChild(dlEl, 'visibility') : undefined;
      if (visEl) {
        const visSeries = attr(visEl, 'seriesName') === '1' || attr(visEl, 'seriesName') === 'true';
        const visCategory = attr(visEl, 'categoryName') === '1' || attr(visEl, 'categoryName') === 'true';
        const visValue = attr(visEl, 'value') === '1' || attr(visEl, 'value') === 'true';
        if (visSeries || visCategory || visValue) {
          parsedDataLabels = {
            show: true,
            position: 'center',
            showSeriesName: visSeries,
            showCategoryName: visCategory,
            showValue: visValue,
          };
        }
      }
    }
    resolvedSeries.push({
      id: makeId(),
      ...(name && { name }),
      valuesRef: dataInfo.valFormula,
      ...(dataInfo.catFormula && { categoriesRef: dataInfo.catFormula }),
    });
  }
  if (resolvedSeries.length === 0) return undefined;

  const titleEl = firstChild(chartEl, 'title');
  let titleText: string | undefined;
  if (titleEl) {
    const txEl = firstChild(titleEl, 'tx');
    const vEl = txEl ? descendantElements(txEl, 'v')[0] : undefined;
    const tEls = txEl ? descendantElements(txEl, 't') : [];
    const richText = tEls.map(el => textOf(el) ?? '').join('').trim();
    const fallbackText = descendantElements(titleEl, 't').map(el => textOf(el) ?? '').join('').trim();
    titleText = (vEl ? textOf(vEl)?.trim() : undefined) || richText || fallbackText || undefined;
  }

  const legendEl = firstChild(chartEl, 'legend');
  const legendPosAttr = legendEl ? (attr(legendEl, 'pos') ?? 'b') : 'b';
  const legendPosition: ChartLegendPosition = legendPosAttr === 't'
    ? 'top'
    : legendPosAttr === 'l'
      ? 'left'
      : legendPosAttr === 'r'
        ? 'right'
        : 'bottom';

  const baseElements = defaultChartElements(chartType);
  const sourceFormula = resolvedSeries[0]!.categoriesRef ?? resolvedSeries[0]!.valuesRef;

  return {
    id: makeId(),
    name: nextChartName(document),
    chartType,
    placement,
    source: { kind: 'range', formula: sourceFormula },
    seriesBy: 'columns',
    series: resolvedSeries,
    elements: {
      ...baseElements,
      ...(titleText && { title: { show: true, text: titleText } }),
      legend: legendEl ? { show: true, position: legendPosition } : { show: false, position: 'bottom' },
      ...(parsedDataLabels && { dataLabels: parsedDataLabels }),
    },
    hiddenEmptyMode: 'gaps',
    showHiddenCells: false,
    styleId: 1,
    paletteId: 'colorful-1',
  };
}

function parseChartXml(
  document: WorkbookDocument,
  chartBytes: Uint8Array,
  placement: ChartPlacement,
  makeId: IdFactory,
  chartDefinedNames?: ReadonlyMap<string, string>,
): ChartDocument | undefined {
  let root: Element;
  try {
    root = parseXmlPart(chartBytes, 'Chart').root;
  } catch {
    return undefined;
  }
  if (root.localName !== 'chartSpace') return undefined;
  if (root.namespaceURI?.toLowerCase().includes('chartex') || firstChild(root, 'chartData')) {
    return parseChartExXml(document, root, placement, makeId, chartDefinedNames);
  }
  const chartEl = firstChild(root, 'chart');
  const plotArea = firstChild(chartEl, 'plotArea');
  if (!chartEl || !plotArea) return undefined;

  const plots: Element[] = [];
  for (const child of childElements(plotArea)) {
    if (child.localName && unsupportedPlotTags.has(child.localName)) return undefined;
    if (child.localName && supportedPlotTags.has(child.localName)) plots.push(child);
  }
  if (plots.length === 0) return undefined;

  const isCombo = plots.length > 1;
  const chartType: ChartType = isCombo ? 'combo' : mapPlotType(plots[0]!);

  const valAxEls = childElements(plotArea, 'valAx');
  const primaryValAxId = valAxEls[0] ? valAttr(valAxEls[0], 'axId') : undefined;
  const catAxEl = firstChild(plotArea, 'catAx') ?? firstChild(plotArea, 'dateAx');
  const serAxEl = firstChild(plotArea, 'serAx');
  const primaryValAxEl = valAxEls[0];
  const secondaryValAxEl = valAxEls.length > 1 ? valAxEls[1] : undefined;

  const series: ChartSeries[] = [];
  const seriesPtCounts: { val?: number; cat?: number }[] = [];
  let plotDataLabels: ChartDataLabelsConfig | undefined;

  for (const plot of plots) {
    const plotType = mapPlotType(plot);
    const plotAxIds = childElements(plot, 'axId').map(el => attr(el, 'val')).filter((v): v is string => Boolean(v));
    const usesSecondaryValAx = isCombo &&
      secondaryValAxEl !== undefined &&
      primaryValAxId !== undefined &&
      plotAxIds.some(id => id !== primaryValAxId && id === valAttr(secondaryValAxEl, 'axId'));

    const pLabels = readDataLabels(firstChild(plot, 'dLbls'));
    if (!plotDataLabels && pLabels) plotDataLabels = pLabels;

    for (const ser of childElements(plot, 'ser')) {
      const tx = firstChild(ser, 'tx');
      const nameRef = normalizeOoxmlFormula(textOf(firstChild(firstChild(tx, 'strRef'), 'f')));
      const nameCache = textOf(firstChild(firstChild(firstChild(firstChild(tx, 'strRef'), 'strCache'), 'pt'), 'v'))?.trim();
      const nameLit = textOf(firstChild(tx, 'v'))?.trim() || nameCache;

      const catEl = firstChild(ser, 'cat');
      const categoriesRef = normalizeOoxmlFormula(
        textOf(firstChild(firstChild(catEl, 'strRef'), 'f')) ??
        textOf(firstChild(firstChild(catEl, 'numRef'), 'f')) ??
        textOf(firstChild(firstChild(catEl, 'multiLvlStrRef'), 'f')),
      );

      const xValEl = firstChild(ser, 'xVal');
      const xValuesRef = normalizeOoxmlFormula(
        textOf(firstChild(firstChild(xValEl, 'numRef'), 'f')) ??
        textOf(firstChild(firstChild(xValEl, 'strRef'), 'f')),
      );

      const valContainer = firstChild(ser, 'val') ?? firstChild(ser, 'yVal');
      const valuesRef = normalizeOoxmlFormula(textOf(firstChild(firstChild(valContainer, 'numRef'), 'f')));
      if (!valuesRef) continue;

      const bubbleSizeEl = firstChild(ser, 'bubbleSize');
      const bubbleSizesRef = normalizeOoxmlFormula(textOf(firstChild(firstChild(bubbleSizeEl, 'numRef'), 'f')));
      const rawIdx = valAttr(ser, 'idx');
      const parsedIdx = rawIdx !== undefined ? Number(rawIdx) : Number.NaN;
      const colorIndex = Number.isInteger(parsedIdx) && parsedIdx >= 0 && parsedIdx <= 1024 && parsedIdx !== series.length
        ? parsedIdx
        : undefined;
      const fillRgb = readFillHex(firstChild(ser, 'spPr'));
      const serLabels = readDataLabels(firstChild(ser, 'dLbls'));
      const trendlines = readTrendlines(ser, makeId);
      const errorBars = readErrorBars(ser);
      const smooth = valAttr(firstChild(ser, 'smooth'), 'val') === '1';

      const catRefContainer = firstChild(catEl, 'multiLvlStrRef') ?? firstChild(catEl, 'strRef') ?? firstChild(catEl, 'numRef');
      const catCacheEl = firstChild(catRefContainer, 'multiLvlStrCache') ?? firstChild(catRefContainer, 'strCache') ?? firstChild(catRefContainer, 'numCache');
      const rawCatCount = valAttr(catCacheEl, 'ptCount');
      const catPtCount = rawCatCount !== undefined && Number.isInteger(Number(rawCatCount)) && Number(rawCatCount) > 0
        ? Number(rawCatCount)
        : undefined;
      const valNumRef = firstChild(valContainer, 'numRef');
      const rawValCount = valAttr(firstChild(valNumRef, 'numCache'), 'ptCount');
      const valPtCount = rawValCount !== undefined && Number.isInteger(Number(rawValCount)) && Number(rawValCount) > 0
        ? Number(rawValCount)
        : undefined;
      seriesPtCounts.push({
        ...(valPtCount !== undefined ? { val: valPtCount } : {}),
        ...(catPtCount !== undefined ? { cat: catPtCount } : {}),
      });

      series.push({
        id: makeId(),
        ...(nameRef ? { nameRef } : {}),
        ...(nameLit ? { name: nameLit } : {}),
        ...(categoriesRef && { categoriesRef }),
        valuesRef,
        ...(xValuesRef && { xValuesRef }),
        ...(bubbleSizesRef && { bubbleSizesRef }),
        ...(isCombo && { chartType: plotType }),
        ...(usesSecondaryValAx && { secondaryAxis: true }),
        ...(colorIndex !== undefined && { colorIndex }),
        ...(fillRgb && { fillRgb }),
        ...(smooth && { smooth: true }),
        ...(serLabels && { dataLabels: serLabels }),
        ...(trendlines && { trendlines }),
        ...(errorBars && { errorBars }),
      });
    }
  }

  if (series.length === 0) return undefined;

  // Derive overarching ChartSource formula from series bounds (falling back to first valuesRef)
  let sourceFormula: string = series[0]!.valuesRef;
  let minRow = Number.POSITIVE_INFINITY;
  let minCol = Number.POSITIVE_INFINITY;
  let maxRow = 0;
  let maxCol = 0;
  let commonSheetId: DocumentId | undefined;
  let bounded = true;
  for (const s of series) {
    for (const ref of [s.nameRef, s.categoriesRef, s.valuesRef, s.xValuesRef, s.bubbleSizesRef]) {
      if (!ref) continue;
      const area = resolveFormulaExtent(document, placement.sheetId, ref);
      if (!area) { bounded = false; break; }
      if (commonSheetId === undefined) commonSheetId = area.sheetId;
      else if (commonSheetId !== area.sheetId) { bounded = false; break; }
      minRow = Math.min(minRow, area.row);
      minCol = Math.min(minCol, area.column);
      maxRow = Math.max(maxRow, area.row + area.rows - 1);
      maxCol = Math.max(maxCol, area.column + area.columns - 1);
    }
  }
  if (bounded && commonSheetId !== undefined && maxRow >= minRow && maxCol >= minCol) {
    const srcSheet = document.sheets.find(s => s.id === commonSheetId);
    if (srcSheet) {
      sourceFormula = formatAbsoluteAreaRef(srcSheet.name, minRow, minCol, maxRow - minRow + 1, maxCol - minCol + 1);
    }
  }

  let seriesBy: 'columns' | 'rows' = 'columns';
  const firstValArea = resolveFormulaExtent(document, placement.sheetId, series[0]!.valuesRef);
  if (firstValArea && firstValArea.columns > firstValArea.rows) {
    seriesBy = 'rows';
  } else if (firstValArea && firstValArea.rows > firstValArea.columns) {
    seriesBy = 'columns';
  } else if (series[0]!.categoriesRef) {
    const firstCatArea = resolveFormulaExtent(document, placement.sheetId, series[0]!.categoriesRef);
    if (firstCatArea && firstCatArea.columns > firstCatArea.rows) {
      seriesBy = 'rows';
    }
  }

  const pivotSourceName = textOf(firstChild(firstChild(root, 'pivotSource'), 'name'));
  const matchedPivotId = pivotSourceName
    ? resolvePivotSourceId(document, placement.sheetId, pivotSourceName)
    : undefined;

  const clampPivotRef = (ref: string | undefined, maxCount: number | undefined): string | undefined => {
    if (!ref || !maxCount || maxCount <= 0) return ref;
    const area = resolveFormulaExtent(document, placement.sheetId, ref);
    if (!area) return ref;
    const srcSheet = document.sheets.find(s => s.id === area.sheetId);
    if (!srcSheet) return ref;
    if (seriesBy === 'rows' && area.columns > maxCount) {
      return formatAbsoluteAreaRef(srcSheet.name, area.row, area.column, area.rows, maxCount);
    }
    if (seriesBy === 'columns' && area.rows > maxCount) {
      return formatAbsoluteAreaRef(srcSheet.name, area.row, area.column, maxCount, area.columns);
    }
    return ref;
  };
  const resolvedSeries: readonly ChartSeries[] = matchedPivotId
    ? series.map((s, idx) => {
      const counts = seriesPtCounts[idx];
      const nextVal = clampPivotRef(s.valuesRef, counts?.val) ?? s.valuesRef;
      const nextCat = clampPivotRef(s.categoriesRef, counts?.cat ?? counts?.val);
      return {
        ...s,
        valuesRef: nextVal,
        ...(nextCat !== undefined ? { categoriesRef: nextCat } : {}),
      };
    })
    : series;

  const baseElements = defaultChartElements(chartType);
  const autoTitleDeleted = valAttr(chartEl, 'autoTitleDeleted') === '1';
  const titleEl = firstChild(chartEl, 'title');
  const parsedTitle = readTitleConfig(titleEl, autoTitleDeleted);
  const singleSeries = series.length === 1 ? series[0]! : undefined;
  const parsedTitleHasContent = Boolean(parsedTitle?.text || parsedTitle?.formulaRef);
  const effectiveTitle: ChartTitleConfig | undefined =
    parsedTitleHasContent
      ? parsedTitle
      : !autoTitleDeleted && titleEl && singleSeries && (singleSeries.nameRef || singleSeries.name)
        ? {
          show: true,
          ...(singleSeries.name !== undefined ? { text: singleSeries.name } : {}),
          ...(singleSeries.nameRef ? { formulaRef: singleSeries.nameRef } : {}),
        }
        : !autoTitleDeleted && titleEl && !parsedTitleHasContent
          ? { show: true, text: 'Chart Title' }
          : parsedTitle ?? (
            (matchedPivotId || series.length > 1)
              ? { show: false }
              : undefined
          );

  const legendEl = firstChild(chartEl, 'legend');
  const legendPosRaw = valAttr(legendEl, 'legendPos');
  const legendPosition: ChartLegendPosition = legendPosRaw === 't'
    ? 'top'
    : legendPosRaw === 'l'
      ? 'left'
      : legendPosRaw === 'r'
        ? 'right'
        : 'bottom';

  const catAxCfg = readAxisConfig(catAxEl);
  const valAxCfg = readAxisConfig(primaryValAxEl);
  const serAxCfg = readAxisConfig(serAxEl);
  const secValAxCfg = readAxisConfig(secondaryValAxEl);
  const axes: ChartAxesConfig | undefined = catAxCfg || valAxCfg || serAxCfg || secValAxCfg
    ? {
      ...(catAxCfg ? { category: catAxCfg } : baseElements.axes?.category ? { category: baseElements.axes.category } : {}),
      ...(valAxCfg ? { value: valAxCfg } : baseElements.axes?.value ? { value: baseElements.axes.value } : {}),
      ...(serAxCfg ? { series: serAxCfg } : baseElements.axes?.series ? { series: baseElements.axes.series } : {}),
      ...(secValAxCfg && { secondaryValue: secValAxCfg }),
    }
    : baseElements.axes;

  const view3DEl = firstChild(chartEl, 'view3D');
  let view3D: Chart3DView | undefined;
  if (view3DEl) {
    const rotX = numVal(view3DEl, 'rotX');
    const rotY = numVal(view3DEl, 'rotY');
    const perspective = numVal(view3DEl, 'perspective');
    const depthPercent = numVal(view3DEl, 'depthPercent');
    const hPercent = numVal(view3DEl, 'hPercent');
    const rAngAxRaw = valAttr(view3DEl, 'rAngAx');
    const rAngAx = rAngAxRaw !== undefined ? rAngAxRaw === '1' || rAngAxRaw === 'true' : undefined;
    const clampedRotX = rotX !== undefined ? Math.max(-90, Math.min(90, rotX)) : undefined;
    const clampedRotY = rotY !== undefined ? ((rotY % 360) + 360) % 360 : undefined;
    const clampedPerspective = perspective !== undefined ? Math.max(0, Math.min(240, perspective)) : undefined;
    const clampedDepth = depthPercent !== undefined ? Math.max(20, Math.min(2000, depthPercent)) : undefined;
    const clampedH = hPercent !== undefined ? Math.max(5, Math.min(500, hPercent)) : undefined;
    if (
      clampedRotX !== undefined || clampedRotY !== undefined || clampedPerspective !== undefined ||
      clampedDepth !== undefined || clampedH !== undefined || rAngAx !== undefined
    ) {
      view3D = {
        ...(clampedRotX !== undefined && { rotX: clampedRotX }),
        ...(clampedRotY !== undefined && { rotY: clampedRotY }),
        ...(clampedPerspective !== undefined && { perspective: clampedPerspective }),
        ...(clampedDepth !== undefined && { depthPercent: clampedDepth }),
        ...(clampedH !== undefined && { hPercent: clampedH }),
        ...(rAngAx !== undefined && { rAngAx }),
      };
    }
  }

  const hasAxisGrid = Boolean(catAxEl || primaryValAxEl);
  const gridlines: ChartGridlinesConfig | undefined = hasAxisGrid
    ? {
      primaryMajorHorizontal: Boolean(firstChild(primaryValAxEl, 'majorGridlines')),
      primaryMinorHorizontal: Boolean(firstChild(primaryValAxEl, 'minorGridlines')),
      primaryMajorVertical: Boolean(firstChild(catAxEl, 'majorGridlines')),
      primaryMinorVertical: Boolean(firstChild(catAxEl, 'minorGridlines')),
    }
    : baseElements.gridlines;

  const dTableEl = firstChild(plotArea, 'dTable');
  const dispBlanks = valAttr(chartEl, 'dispBlanksAs');
  const hiddenEmptyMode: ChartHiddenEmptyMode = dispBlanks === 'zero'
    ? 'zero'
    : dispBlanks === 'span'
      ? 'connect'
      : 'gaps';
  const showHiddenCells = valAttr(chartEl, 'plotVisOnly') === '0';

  return {
    id: makeId(),
    name: nextChartName(document),
    chartType,
    placement,
    source: matchedPivotId
      ? { kind: 'pivot', pivotId: matchedPivotId }
      : { kind: 'range', formula: sourceFormula },
    ...(matchedPivotId && { showFieldButtons: true }),
    seriesBy,
    series: matchedPivotId && !resolvedSeries.some(s =>
      s.fillRgb !== undefined || s.colorIndex !== undefined || s.nameRef !== undefined || s.name !== undefined)
      ? []
      : resolvedSeries,
    elements: {
      ...baseElements,
      ...(effectiveTitle && { title: effectiveTitle }),
      legend: legendEl ? { show: true, position: legendPosition } : { show: false, position: 'bottom' },
      ...(axes && { axes }),
      ...(gridlines && { gridlines }),
      ...(plotDataLabels && { dataLabels: plotDataLabels }),
      ...(dTableEl && { dataTable: { show: true, showLegendKeys: valAttr(dTableEl, 'showKeys') !== '0' } }),
    },
    hiddenEmptyMode,
    showHiddenCells,
    styleId: 1,
    paletteId: 'colorful-1',
    ...(view3D && { view3D }),
  };
}

export function importCharts(
  document: WorkbookDocument,
  sheetMetas: readonly ChartSheetMeta[],
  parts: ReadonlyMap<string, Uint8Array>,
  makeId: IdFactory,
  chartDefinedNames?: ReadonlyMap<string, string>,
): ImportChartsResult {
  const importedChartParts = new Set<string>();
  const importedDrawingParts = new Set<string>();
  let hasUnsupportedCharts = false;
  let hasUnimportedDrawings = false;
  let nextDoc = document;

  for (const sheetMeta of sheetMetas) {
    const referencedDrawingRids = new Set(
      childElements(sheetMeta.root, 'drawing')
        .map(el => relId(el))
        .filter((id): id is string => Boolean(id)),
    );
    const seenDrawings = new Set<string>();
    for (const rel of sheetMeta.rels) {
      const isDrawing = rel.type.toLowerCase().endsWith('/drawing') || referencedDrawingRids.has(rel.id);
      if (!isDrawing) continue;
      const drawingKey = rel.target.toLowerCase();
      if (seenDrawings.has(drawingKey)) continue;
      seenDrawings.add(drawingKey);

      const drawingBytes = parts.get(drawingKey);
      if (!drawingBytes) continue;

      let drawingRoot: Element;
      let drawingRels: readonly ChartOoxmlRel[];
      try {
        drawingRoot = parseXmlPart(drawingBytes, `Drawing ${rel.target}`).root;
        drawingRels = readRels(parts, rel.target);
      } catch {
        hasUnimportedDrawings = true;
        continue;
      }

      const relMap = new Map(drawingRels.map(r => [r.id, r]));
      const anchors = childElements(drawingRoot).filter(el =>
        el.localName === 'twoCellAnchor' || el.localName === 'oneCellAnchor' || el.localName === 'absoluteAnchor');

      let drawingHasNonChartShape = false;
      let drawingImportedAChart = false;
      let anchorIndex = 0;

      for (const anchorEl of anchors) {
        anchorIndex++;
        for (const child of childElements(anchorEl)) {
          if (child.localName && nonChartDrawingTags.has(child.localName)) {
            drawingHasNonChartShape = true;
          }
        }
        const chartEls = descendantElements(anchorEl, 'chart');
        for (const chartRefEl of chartEls) {
          const rid = relId(chartRefEl);
          const targetRel = rid ? relMap.get(rid) : undefined;
          if (!targetRel) {
            hasUnsupportedCharts = true;
            continue;
          }
          const chartKey = targetRel.target.toLowerCase();
          const chartBytes = parts.get(chartKey);
          if (!chartBytes) {
            hasUnsupportedCharts = true;
            continue;
          }
          const sheet = nextDoc.sheets.find(s => s.id === sheetMeta.id);
          const placement = readAnchorPlacement(anchorEl, sheetMeta.id, sheet);
          const parsed = parseChartXml(nextDoc, chartBytes, placement, makeId, chartDefinedNames);
          if (!parsed) {
            hasUnsupportedCharts = true;
            continue;
          }
          const existingCharts = nextDoc.charts ?? [];
          nextDoc = {
            ...nextDoc,
            charts: [...existingCharts, {
              ...parsed,
              placement: {
                ...parsed.placement,
                zIndex: anchorIndex,
              },
            }],
          };
          importedChartParts.add(chartKey);
          drawingImportedAChart = true;
        }
      }

      if (drawingHasNonChartShape) hasUnimportedDrawings = true;
      if (drawingImportedAChart && !drawingHasNonChartShape) {
        importedDrawingParts.add(drawingKey);
      }
    }
  }

  return {
    document: nextDoc,
    importedChartParts,
    importedDrawingParts,
    hasUnsupportedCharts,
    hasUnimportedDrawings,
  };
}

const exportableOoxmlChartTypes = new Set<ChartType>([
  'clusteredColumn',
  'stackedColumn',
  'stackedColumn100',
  'clusteredBar',
  'stackedBar',
  'stackedBar100',
  'line',
  'stackedLine',
  'stackedLine100',
  'lineMarkers',
  'stackedLineMarkers',
  'stackedLine100Markers',
  'area',
  'stackedArea',
  'stackedArea100',
  'pie',
  'doughnut',
  'pieOfPie',
  'barOfPie',
  'scatter',
  'scatterSmoothLines',
  'scatterSmoothLinesMarkers',
  'scatterStraightLines',
  'scatterStraightLinesMarkers',
  'bubble',
  'radar',
  'radarMarkers',
  'filledRadar',
  'stockHlc',
  'stockOhlc',
  'stockVhlc',
  'stockVohlc',
  'pie3D',
  'column3D',
  'column3DStandard',
  'stackedColumn3D',
  'stackedColumn100_3D',
  'bar3D',
  'bar3DStandard',
  'stackedBar3D',
  'stackedBar100_3D',
  'line3D',
  'area3D',
  'stackedArea3D',
  'stackedArea100_3D',
  'surface3D',
  'wireframeSurface3D',
]);

export function isExportableOoxmlChart(chart: ChartDocument): boolean {
  if (chart.series.length === 0) return false;
  if (chartExTypes.has(chart.chartType)) return true;
  if (chart.chartType === 'combo') {
    return chart.series.every(s => exportableOoxmlChartTypes.has(s.chartType ?? 'clusteredColumn'));
  }
  return exportableOoxmlChartTypes.has(chart.chartType);
}

export function buildChartExXml(_document: WorkbookDocument, chart: ChartDocument): string {
  const isHierarchy = chart.chartType === 'sunburst' || chart.chartType === 'treemap';
  const numDimType = isHierarchy ? 'size' : 'val';
  const dataXml = chart.series.map((s, idx) => {
    const catXml = s.categoriesRef
      ? `<cx:strDim type="cat"><cx:f>${escapeText(stripLeadingEquals(s.categoriesRef))}</cx:f></cx:strDim>`
      : '';
    const valXml = `<cx:numDim type="${numDimType}"><cx:f>${escapeText(stripLeadingEquals(s.valuesRef))}</cx:f></cx:numDim>`;
    return `<cx:data id="${idx}">${catXml}${valXml}</cx:data>`;
  }).join('');

  const dataLabelsCfg = chart.elements.dataLabels;
  const hierarchyLabelsXml = isHierarchy && dataLabelsCfg?.show
    ? `<cx:dataLabels pos="ctr"><cx:visibility seriesName="${dataLabelsCfg.showSeriesName ? '1' : '0'}" categoryName="${dataLabelsCfg.showCategoryName ? '1' : '0'}" value="${dataLabelsCfg.showValue ? '1' : '0'}"/></cx:dataLabels>`
    : '';

  const seriesXml = chart.series.map((s, idx) => {
    const txXml = s.name
      ? `<cx:tx><cx:txData><cx:v>${escapeText(s.name)}</cx:v></cx:txData></cx:tx>`
      : '';
    if (isHierarchy) {
      return (
        `<cx:series layoutId="${chart.chartType}">${txXml}${hierarchyLabelsXml}` +
        `<cx:dataId val="${idx}"/><cx:layoutPr><cx:parentLabelLayout val="overlapping"/></cx:layoutPr></cx:series>`
      );
    }
    if (chart.chartType === 'pareto' || chart.chartType === 'histogram') {
      const colSeries =
        `<cx:series layoutId="clusteredColumn">${txXml}<cx:dataId val="${idx}"/>` +
        `<cx:layoutPr><cx:binning intervalClosed="r"/></cx:layoutPr><cx:axisId val="1"/></cx:series>`;
      if (chart.chartType === 'pareto' && idx === 0) {
        return colSeries + `<cx:series layoutId="paretoLine" ownerIdx="0"><cx:dataId val="${idx}"/><cx:axisId val="2"/></cx:series>`;
      }
      return colSeries;
    }
    return `<cx:series layoutId="${chart.chartType}">${txXml}<cx:dataId val="${idx}"/><cx:axisId val="1"/></cx:series>`;
  }).join('');

  const titleText = chart.elements.title?.show && chart.elements.title.text
    ? chart.elements.title.text
    : undefined;
  const titleXml = titleText
    ? `<cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>${escapeText(titleText)}</cx:v></cx:txData></cx:tx></cx:title>`
    : '';
  const legendXml = chart.elements.legend?.show
    ? `<cx:legend pos="${chart.elements.legend.position === 'top' ? 't' : chart.elements.legend.position === 'left' ? 'l' : chart.elements.legend.position === 'right' ? 'r' : 'b'}"/>`
    : '';
  const axesXml = isHierarchy
    ? ''
    : chart.chartType === 'pareto'
      ? `<cx:axis id="0"><cx:catScaling gapWidth="0"/><cx:tickLabels/></cx:axis>` +
        `<cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>` +
        `<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>`
      : `<cx:axis id="0"><cx:catScaling/><cx:tickLabels/></cx:axis>` +
        `<cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>`;

  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<cx:chartSpace xmlns:a="${drawingMainNamespace}" xmlns:r="${relationshipNamespace}" xmlns:cx="${chartExNamespace}">` +
    `<cx:chartData>${dataXml}</cx:chartData>` +
    `<cx:chart>${titleXml}<cx:plotArea><cx:plotAreaRegion>${seriesXml}</cx:plotAreaRegion>${axesXml}</cx:plotArea>${legendXml}</cx:chart>` +
    `</cx:chartSpace>`
  );
}

function stripLeadingEquals(formula: string): string {
  const trimmed = formula.trim();
  return trimmed.startsWith('=') ? trimmed.slice(1) : trimmed;
}

function hex6(color: string | undefined): string | undefined {
  if (!color) return undefined;
  const cleaned = color.trim().replace(/^#/u, '').toUpperCase();
  return /^[0-9A-F]{6}$/u.test(cleaned) ? cleaned : undefined;
}

function buildChartRichTitleXml(text: string): string {
  return `<c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeText(text)}</a:t></a:r></a:p></c:rich>`;
}

function buildChartTitleXml(title: ChartTitleConfig | undefined): string {
  if (!title || !title.show) return '';
  let txXml = '';
  if (title.formulaRef) {
    txXml = `<c:tx><c:strRef><c:f>${escapeText(stripLeadingEquals(title.formulaRef))}</c:f></c:strRef></c:tx>`;
  } else if (title.text) {
    txXml = `<c:tx>${buildChartRichTitleXml(title.text)}</c:tx>`;
  }
  const overlayXml = `<c:overlay val="${title.overlay ? '1' : '0'}"/>`;
  return `<c:title>${txXml}${overlayXml}</c:title>`;
}

function mapLabelPosToOoxml(pos: ChartDataLabelPosition | undefined): string | undefined {
  switch (pos) {
    case 'center': return 'ctr';
    case 'insideEnd': return 'inEnd';
    case 'insideBase': return 'inBase';
    case 'outsideEnd': return 'outEnd';
    case 'bestFit': return 'bestFit';
    case 'left': return 'l';
    case 'right': return 'r';
    case 'above': return 't';
    case 'below': return 'b';
    default: return undefined;
  }
}

function buildDataLabelsXml(labels: ChartDataLabelsConfig | undefined): string {
  if (!labels?.show) return '';
  const pos = mapLabelPosToOoxml(labels.position);
  const parts: string[] = [];
  if (pos) parts.push(`<c:dLblPos val="${pos}"/>`);
  parts.push(`<c:showLegendKey val="0"/>`);
  parts.push(`<c:showVal val="${labels.showValue ? '1' : '0'}"/>`);
  parts.push(`<c:showCatName val="${labels.showCategoryName ? '1' : '0'}"/>`);
  parts.push(`<c:showSerName val="${labels.showSeriesName ? '1' : '0'}"/>`);
  parts.push(`<c:showPercent val="${labels.showPercentage ? '1' : '0'}"/>`);
  parts.push(`<c:showBubbleSize val="0"/>`);
  return `<c:dLbls>${parts.join('')}</c:dLbls>`;
}

function buildTrendlinesXml(trendlines: readonly ChartTrendline[] | undefined): string {
  if (!trendlines?.length) return '';
  return trendlines.map(tl => {
    const ooxmlType = tl.type === 'exponential'
      ? 'exp'
      : tl.type === 'logarithmic'
        ? 'log'
        : tl.type === 'polynomial'
          ? 'poly'
          : tl.type === 'power'
            ? 'power'
            : tl.type === 'movingAverage'
              ? 'movingAvg'
              : 'linear';
    const parts: string[] = [];
    if (tl.name) parts.push(`<c:name>${escapeText(tl.name)}</c:name>`);
    parts.push(`<c:trendlineType val="${ooxmlType}"/>`);
    if (tl.type === 'polynomial' && tl.polynomialOrder !== undefined) {
      parts.push(`<c:order val="${Math.round(tl.polynomialOrder)}"/>`);
    }
    if (tl.type === 'movingAverage' && tl.period !== undefined) {
      parts.push(`<c:period val="${Math.round(tl.period)}"/>`);
    }
    if (tl.forward !== undefined) parts.push(`<c:forward val="${tl.forward}"/>`);
    if (tl.backward !== undefined) parts.push(`<c:backward val="${tl.backward}"/>`);
    if (tl.intercept !== undefined) parts.push(`<c:intercept val="${tl.intercept}"/>`);
    parts.push(`<c:dispRSqr val="${tl.displayRSquared ? '1' : '0'}"/>`);
    parts.push(`<c:dispEq val="${tl.displayEquation ? '1' : '0'}"/>`);
    return `<c:trendline>${parts.join('')}</c:trendline>`;
  }).join('');
}

function buildErrorBarsXml(eb: ChartErrorBars | undefined): string {
  if (!eb) return '';
  const typeOoxml = eb.type === 'fixed'
    ? 'fixedVal'
    : eb.type === 'percentage'
      ? 'percentage'
      : eb.type === 'stdDev'
        ? 'stdDev'
        : eb.type === 'stdErr'
          ? 'stdErr'
          : 'cust';
  const parts: string[] = [
    `<c:errDir val="y"/>`,
    `<c:errBarType val="${eb.direction}"/>`,
    `<c:errValType val="${typeOoxml}"/>`,
    `<c:noEndCap val="${eb.cap === false ? '1' : '0'}"/>`,
  ];
  if (eb.type === 'custom') {
    if (eb.plusRef) parts.push(`<c:plus><c:numRef><c:f>${escapeText(stripLeadingEquals(eb.plusRef))}</c:f></c:numRef></c:plus>`);
    if (eb.minusRef) parts.push(`<c:minus><c:numRef><c:f>${escapeText(stripLeadingEquals(eb.minusRef))}</c:f></c:numRef></c:minus>`);
  } else if (eb.value !== undefined) {
    parts.push(`<c:val val="${eb.value}"/>`);
  }
  return `<c:errBars>${parts.join('')}</c:errBars>`;
}

function readCachedValues(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  formulaRef: string,
): {
  readonly isNumeric: boolean;
  readonly values: readonly (string | number | undefined)[];
  readonly formatCode?: string;
} {
  const area = resolveFormulaExtent(document, fallbackSheetId, formulaRef);
  if (!area) return { isNumeric: false, values: [] };
  const sheet = document.sheets.find(s => s.id === area.sheetId);
  if (!sheet) return { isNumeric: false, values: [] };

  const values: (string | number | undefined)[] = [];
  let numericCount = 0;
  let textCount = 0;
  let formatCode: string | undefined;
  for (let r = area.row; r < area.row + area.rows; r++) {
    for (let c = area.column; c < area.column + area.columns; c++) {
      const cell = findCell(sheet, { row: r, column: c });
      if (!formatCode && cell?.style?.numberFormat && cell.style.numberFormat !== 'General') {
        formatCode = cell.style.numberFormat;
      }
      const val = cell ? displayCellValue(cell, false) : undefined;
      if (!val || val.kind === 'blank' || val.kind === 'formula' || val.kind === 'python') {
        values.push(undefined);
      } else if (val.kind === 'number') {
        numericCount++;
        values.push(val.value);
      } else if (val.kind === 'boolean') {
        textCount++;
        values.push(val.value ? 'TRUE' : 'FALSE');
      } else {
        textCount++;
        values.push(val.value);
      }
    }
  }
  return {
    isNumeric: numericCount > 0 && textCount === 0,
    values,
    ...(formatCode !== undefined ? { formatCode } : {}),
  };
}

function buildRefXml(
  document: WorkbookDocument,
  fallbackSheetId: DocumentId,
  formulaRef: string,
  preferNumeric: boolean,
): string {
  const f = `<c:f>${escapeText(stripLeadingEquals(formulaRef))}</c:f>`;
  const cached = readCachedValues(document, fallbackSheetId, formulaRef);
  if (preferNumeric || cached.isNumeric) {
    const pts = cached.values
      .map((v, idx) => (typeof v === 'number' && Number.isFinite(v) ? `<c:pt idx="${idx}"><c:v>${v}</c:v></c:pt>` : ''))
      .filter(Boolean);
    const cacheXml = pts.length > 0
      ? `<c:numCache><c:formatCode>${escapeText(cached.formatCode ?? 'General')}</c:formatCode><c:ptCount val="${cached.values.length}"/>${pts.join('')}</c:numCache>`
      : '';
    return `<c:numRef>${f}${cacheXml}</c:numRef>`;
  }
  const pts = cached.values
    .map((v, idx) => (v !== undefined ? `<c:pt idx="${idx}"><c:v>${escapeText(String(v))}</c:v></c:pt>` : ''))
    .filter(Boolean);
  const cacheXml = pts.length > 0
    ? `<c:strCache><c:ptCount val="${cached.values.length}"/>${pts.join('')}</c:strCache>`
    : '';
  return `<c:strRef>${f}${cacheXml}</c:strRef>`;
}

function buildSeriesSpPrXml(series: ChartSeries): string {
  const fillHex = hex6(series.fillRgb);
  const borderHex = hex6(series.borderRgb);
  const parts: string[] = [];
  if (fillHex) parts.push(`<a:solidFill><a:srgbClr val="${fillHex}"/></a:solidFill>`);
  if (borderHex || series.lineWidth !== undefined) {
    const wAttr = series.lineWidth !== undefined ? ` w="${Math.round(series.lineWidth * 12_700)}"` : '';
    const lnFill = borderHex ? `<a:solidFill><a:srgbClr val="${borderHex}"/></a:solidFill>` : '';
    parts.push(`<a:ln${wAttr}>${lnFill}</a:ln>`);
  }
  return parts.length > 0 ? `<c:spPr>${parts.join('')}</c:spPr>` : '';
}

function isLineWithMarkers(type: ChartType): boolean {
  return type === 'lineMarkers' || type === 'stackedLineMarkers' || type === 'stackedLine100Markers';
}

function isLineType(type: ChartType): boolean {
  return type === 'line' || type === 'stackedLine' || type === 'stackedLine100' || type === 'line3D' || isLineWithMarkers(type);
}

function isPieLikeType(type: ChartType): boolean {
  return type === 'pie' || type === 'pie3D' || type === 'doughnut' || type === 'pieOfPie' || type === 'barOfPie';
}

function isScatterOrBubbleType(type: ChartType): boolean {
  return type === 'scatter' ||
    type === 'scatterSmoothLines' ||
    type === 'scatterSmoothLinesMarkers' ||
    type === 'scatterStraightLines' ||
    type === 'scatterStraightLinesMarkers' ||
    type === 'bubble';
}

function plotMetaForType(type: ChartType): {
  readonly tag: string;
  readonly headerXml: string;
  readonly hasAxes: boolean;
  readonly usesXY: boolean;
  readonly isBubble: boolean;
  readonly hasSeriesAxis?: boolean;
} {
  switch (type) {
    case 'pie3D':
      return { tag: 'pie3DChart', headerXml: '<c:varyColors val="1"/>', hasAxes: false, usesXY: false, isBubble: false };
    case 'column3D':
      return { tag: 'bar3DChart', headerXml: '<c:barDir val="col"/><c:grouping val="clustered"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'column3DStandard':
      return { tag: 'bar3DChart', headerXml: '<c:barDir val="col"/><c:grouping val="standard"/>', hasAxes: true, usesXY: false, isBubble: false, hasSeriesAxis: true };
    case 'stackedColumn3D':
      return { tag: 'bar3DChart', headerXml: '<c:barDir val="col"/><c:grouping val="stacked"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedColumn100_3D':
      return { tag: 'bar3DChart', headerXml: '<c:barDir val="col"/><c:grouping val="percentStacked"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'bar3D':
      return { tag: 'bar3DChart', headerXml: '<c:barDir val="bar"/><c:grouping val="clustered"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'bar3DStandard':
      return { tag: 'bar3DChart', headerXml: '<c:barDir val="bar"/><c:grouping val="standard"/>', hasAxes: true, usesXY: false, isBubble: false, hasSeriesAxis: true };
    case 'stackedBar3D':
      return { tag: 'bar3DChart', headerXml: '<c:barDir val="bar"/><c:grouping val="stacked"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedBar100_3D':
      return { tag: 'bar3DChart', headerXml: '<c:barDir val="bar"/><c:grouping val="percentStacked"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'surface3D':
      return { tag: 'surface3DChart', headerXml: '<c:wireframe val="0"/>', hasAxes: true, usesXY: false, isBubble: false, hasSeriesAxis: true };
    case 'wireframeSurface3D':
      return { tag: 'surface3DChart', headerXml: '<c:wireframe val="1"/>', hasAxes: true, usesXY: false, isBubble: false, hasSeriesAxis: true };
    case 'line3D':
      return { tag: 'line3DChart', headerXml: '<c:grouping val="standard"/>', hasAxes: true, usesXY: false, isBubble: false, hasSeriesAxis: true };
    case 'area3D':
      return { tag: 'area3DChart', headerXml: '<c:grouping val="standard"/>', hasAxes: true, usesXY: false, isBubble: false, hasSeriesAxis: true };
    case 'stackedArea3D':
      return { tag: 'area3DChart', headerXml: '<c:grouping val="stacked"/>', hasAxes: true, usesXY: false, isBubble: false, hasSeriesAxis: true };
    case 'stackedArea100_3D':
      return { tag: 'area3DChart', headerXml: '<c:grouping val="percentStacked"/>', hasAxes: true, usesXY: false, isBubble: false, hasSeriesAxis: true };
    case 'clusteredColumn':
      return { tag: 'barChart', headerXml: '<c:barDir val="col"/><c:grouping val="clustered"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedColumn':
      return { tag: 'barChart', headerXml: '<c:barDir val="col"/><c:grouping val="stacked"/><c:overlap val="100"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedColumn100':
      return { tag: 'barChart', headerXml: '<c:barDir val="col"/><c:grouping val="percentStacked"/><c:overlap val="100"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'clusteredBar':
      return { tag: 'barChart', headerXml: '<c:barDir val="bar"/><c:grouping val="clustered"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedBar':
      return { tag: 'barChart', headerXml: '<c:barDir val="bar"/><c:grouping val="stacked"/><c:overlap val="100"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedBar100':
      return { tag: 'barChart', headerXml: '<c:barDir val="bar"/><c:grouping val="percentStacked"/><c:overlap val="100"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'line':
    case 'lineMarkers':
      return { tag: 'lineChart', headerXml: '<c:grouping val="standard"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedLine':
    case 'stackedLineMarkers':
      return { tag: 'lineChart', headerXml: '<c:grouping val="stacked"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedLine100':
    case 'stackedLine100Markers':
      return { tag: 'lineChart', headerXml: '<c:grouping val="percentStacked"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'area':
      return { tag: 'areaChart', headerXml: '<c:grouping val="standard"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedArea':
      return { tag: 'areaChart', headerXml: '<c:grouping val="stacked"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stackedArea100':
      return { tag: 'areaChart', headerXml: '<c:grouping val="percentStacked"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'pie':
      return { tag: 'pieChart', headerXml: '<c:varyColors val="1"/>', hasAxes: false, usesXY: false, isBubble: false };
    case 'doughnut':
      return { tag: 'doughnutChart', headerXml: '<c:varyColors val="1"/>', hasAxes: false, usesXY: false, isBubble: false };
    case 'pieOfPie':
      return { tag: 'ofPieChart', headerXml: '<c:ofPieType val="pie"/><c:varyColors val="1"/>', hasAxes: false, usesXY: false, isBubble: false };
    case 'barOfPie':
      return { tag: 'ofPieChart', headerXml: '<c:ofPieType val="bar"/><c:varyColors val="1"/>', hasAxes: false, usesXY: false, isBubble: false };
    case 'scatter':
      return { tag: 'scatterChart', headerXml: '<c:scatterStyle val="marker"/>', hasAxes: true, usesXY: true, isBubble: false };
    case 'scatterSmoothLines':
      return { tag: 'scatterChart', headerXml: '<c:scatterStyle val="smooth"/>', hasAxes: true, usesXY: true, isBubble: false };
    case 'scatterSmoothLinesMarkers':
      return { tag: 'scatterChart', headerXml: '<c:scatterStyle val="smoothMarker"/>', hasAxes: true, usesXY: true, isBubble: false };
    case 'scatterStraightLines':
      return { tag: 'scatterChart', headerXml: '<c:scatterStyle val="line"/>', hasAxes: true, usesXY: true, isBubble: false };
    case 'scatterStraightLinesMarkers':
      return { tag: 'scatterChart', headerXml: '<c:scatterStyle val="lineMarker"/>', hasAxes: true, usesXY: true, isBubble: false };
    case 'bubble':
      return { tag: 'bubbleChart', headerXml: '<c:varyColors val="0"/>', hasAxes: true, usesXY: true, isBubble: true };
    case 'radar':
      return { tag: 'radarChart', headerXml: '<c:radarStyle val="standard"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'radarMarkers':
      return { tag: 'radarChart', headerXml: '<c:radarStyle val="marker"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'filledRadar':
      return { tag: 'radarChart', headerXml: '<c:radarStyle val="filled"/>', hasAxes: true, usesXY: false, isBubble: false };
    case 'stockHlc':
    case 'stockOhlc':
    case 'stockVhlc':
    case 'stockVohlc':
      return { tag: 'stockChart', headerXml: '', hasAxes: true, usesXY: false, isBubble: false };
    default:
      return { tag: 'barChart', headerXml: '<c:barDir val="col"/><c:grouping val="clustered"/>', hasAxes: true, usesXY: false, isBubble: false };
  }
}

function buildAxisXml(
  tag: 'catAx' | 'valAx' | 'serAx',
  axId: number,
  crossAxId: number,
  pos: 'b' | 'l' | 'r' | 't',
  cfg: ChartAxisConfig | undefined,
  majorGrid: boolean,
  minorGrid: boolean,
  sourceFormatCode?: string,
): string {
  const scalingParts: string[] = [
    `<c:orientation val="${cfg?.reverseOrder ? 'maxMin' : 'minMax'}"/>`,
  ];
  if (cfg?.logarithmic && cfg.logBase !== undefined && cfg.logBase > 0) {
    scalingParts.push(`<c:logBase val="${cfg.logBase}"/>`);
  }
  if (cfg?.max !== undefined) scalingParts.push(`<c:max val="${cfg.max}"/>`);
  if (cfg?.min !== undefined) scalingParts.push(`<c:min val="${cfg.min}"/>`);

  const parts: string[] = [
    `<c:axId val="${axId}"/>`,
    `<c:scaling>${scalingParts.join('')}</c:scaling>`,
    `<c:delete val="${cfg?.show === false ? '1' : '0'}"/>`,
    `<c:axPos val="${pos}"/>`,
  ];
  if (majorGrid) parts.push('<c:majorGridlines/>');
  if (minorGrid) parts.push('<c:minorGridlines/>');
  if (cfg?.title?.show) parts.push(buildChartTitleXml(cfg.title));
  if (sourceFormatCode) {
    parts.push(`<c:numFmt formatCode="${escapeAttribute(sourceFormatCode)}" sourceLinked="1"/>`);
  }
  parts.push('<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>');
  if (tag === 'valAx') {
    if (cfg?.majorUnit !== undefined) parts.push(`<c:majorUnit val="${cfg.majorUnit}"/>`);
    if (cfg?.minorUnit !== undefined) parts.push(`<c:minorUnit val="${cfg.minorUnit}"/>`);
  }
  parts.push(`<c:crossAx val="${crossAxId}"/>`);
  parts.push('<c:crosses val="autoZero"/>');
  return `<c:${tag}>${parts.join('')}</c:${tag}>`;
}

export function buildChartXml(document: WorkbookDocument, chart: ChartDocument): string {
  const primaryCatAxId = 100001;
  const primaryValAxId = 100002;
  const secondaryValAxId = 100003;
  const seriesAxId = 100004;

  interface PlotGroup {
    readonly type: ChartType;
    readonly secondary: boolean;
    readonly series: { readonly item: ChartSeries; readonly idx: number }[];
  }

  const plotGroups: PlotGroup[] = [];
  if (chart.chartType === 'combo') {
    const map = new Map<string, PlotGroup>();
    chart.series.forEach((item, idx) => {
      const type = item.chartType ?? 'clusteredColumn';
      const secondary = Boolean(item.secondaryAxis);
      const key = `${type}\0${secondary ? '1' : '0'}`;
      let group = map.get(key);
      if (!group) {
        group = { type, secondary, series: [] };
        map.set(key, group);
        plotGroups.push(group);
      }
      group.series.push({ item, idx });
    });
  } else {
    plotGroups.push({
      type: chart.chartType,
      secondary: false,
      series: chart.series.map((item, idx) => ({ item, idx })),
    });
  }

  const hasSecondaryValAxis = plotGroups.some(g => g.secondary);
  let usesAxes = false;
  let usesXYAxes = false;
  let usesSeriesAxis = false;

  const plotsXml = plotGroups.map(group => {
    const meta = plotMetaForType(group.type);
    if (meta.hasAxes) usesAxes = true;
    if (meta.usesXY) usesXYAxes = true;
    if (meta.hasSeriesAxis) usesSeriesAxis = true;

    const serXml = group.series.map(({ item, idx }) => {
      const txXml = item.nameRef
        ? `<c:tx>${buildRefXml(document, chart.placement.sheetId, item.nameRef, false)}</c:tx>`
        : item.name
          ? `<c:tx><c:v>${escapeText(item.name)}</c:v></c:tx>`
          : '';
      const spPrXml = buildSeriesSpPrXml(item);
      const markerXml = isLineType(group.type)
        ? `<c:marker><c:symbol val="${isLineWithMarkers(group.type) ? 'circle' : 'none'}"/></c:marker>`
        : '';
      const dLblsXml = buildDataLabelsXml(item.dataLabels);
      const trendlinesXml = buildTrendlinesXml(item.trendlines);
      const errBarsXml = buildErrorBarsXml(item.errorBars);

      let catOrXXml = '';
      if (meta.usesXY && (item.xValuesRef || item.categoriesRef)) {
        const ref = item.xValuesRef ?? item.categoriesRef!;
        catOrXXml = `<c:xVal>${buildRefXml(document, chart.placement.sheetId, ref, true)}</c:xVal>`;
      } else if (!meta.usesXY && item.categoriesRef) {
        catOrXXml = `<c:cat>${buildRefXml(document, chart.placement.sheetId, item.categoriesRef, false)}</c:cat>`;
      }
      const valTag = meta.usesXY ? 'yVal' : 'val';
      const valXml = `<c:${valTag}>${buildRefXml(document, chart.placement.sheetId, item.valuesRef, true)}</c:${valTag}>`;
      const bubbleXml = meta.isBubble && item.bubbleSizesRef
        ? `<c:bubbleSize>${buildRefXml(document, chart.placement.sheetId, item.bubbleSizesRef, true)}</c:bubbleSize>`
        : '';
      const smoothXml = meta.tag === 'lineChart'
        ? `<c:smooth val="${item.smooth ? '1' : '0'}"/>`
        : '';

      return `<c:ser><c:idx val="${item.colorIndex ?? idx}"/><c:order val="${idx}"/>` +
        `${txXml}${spPrXml}${markerXml}${dLblsXml}${trendlinesXml}${errBarsXml}` +
        `${catOrXXml}${valXml}${bubbleXml}${smoothXml}</c:ser>`;
    }).join('');

    const plotLabelsXml = buildDataLabelsXml(chart.elements.dataLabels);
    const plotSmoothXml = meta.tag === 'lineChart' ? '<c:smooth val="0"/>' : '';
    const valAxId = group.secondary ? secondaryValAxId : primaryValAxId;
    const axIdsXml = meta.hasAxes
      ? `<c:axId val="${primaryCatAxId}"/><c:axId val="${valAxId}"/>${meta.hasSeriesAxis ? `<c:axId val="${seriesAxId}"/>` : ''}`
      : '';
    const extraTagXml = group.type === 'doughnut' ? '<c:holeSize val="50"/>' : '';
    return `<c:${meta.tag}>${meta.headerXml}${serXml}${plotLabelsXml}${plotSmoothXml}${extraTagXml}${axIdsXml}</c:${meta.tag}>`;
  }).join('');

  const firstCatRef = chart.series[0]?.categoriesRef;
  const firstValRef = chart.series[0]?.valuesRef;
  const catFmt = firstCatRef ? readCachedValues(document, chart.placement.sheetId, firstCatRef).formatCode : undefined;
  const valFmt = firstValRef ? readCachedValues(document, chart.placement.sheetId, firstValRef).formatCode : undefined;

  const category = chartCategoryOf(chart.chartType);
  const isBar = category === 'bar';
  const grid = chart.elements.gridlines;
  const showMajorH = isBar ? Boolean(grid?.primaryMajorHorizontal) : grid?.primaryMajorHorizontal !== false;
  const showMajorV = isBar ? grid?.primaryMajorVertical !== false : Boolean(grid?.primaryMajorVertical);

  // Match ExcelLightWeb's tight auto-scaling for non-stacked line charts so Excel
  // does not reset strictly positive series (e.g. 1,422..1,912) down to 0..2,500.
  let valAxisCfg = chart.elements.axes?.value;
  if (
    category === 'line' &&
    !chart.chartType.toLowerCase().includes('stacked') &&
    valAxisCfg?.min === undefined &&
    valAxisCfg?.max === undefined
  ) {
    let minVal = Number.POSITIVE_INFINITY;
    let maxVal = Number.NEGATIVE_INFINITY;
    for (const s of chart.series) {
      if (s.secondaryAxis) continue;
      const cached = readCachedValues(document, chart.placement.sheetId, s.valuesRef);
      for (const v of cached.values) {
        if (typeof v === 'number' && Number.isFinite(v)) {
          if (v < minVal) minVal = v;
          if (v > maxVal) maxVal = v;
        }
      }
    }
    if (Number.isFinite(minVal) && Number.isFinite(maxVal) && minVal > 0 && maxVal > minVal) {
      const scale = computeNiceAxisScale(minVal, maxVal, { includeZero: false });
      if (scale.min > 0) {
        valAxisCfg = valAxisCfg
          ? { ...valAxisCfg, min: scale.min, max: scale.max }
          : { show: true, min: scale.min, max: scale.max };
      }
    }
  }

  const axesXml = usesAxes && !isPieLikeType(chart.chartType)
    ? (usesXYAxes
      ? buildAxisXml('valAx', primaryCatAxId, primaryValAxId, 'b', chart.elements.axes?.category,
          showMajorV, Boolean(grid?.primaryMinorVertical), catFmt)
      : buildAxisXml('catAx', primaryCatAxId, primaryValAxId, 'b', chart.elements.axes?.category,
          showMajorV, Boolean(grid?.primaryMinorVertical), catFmt)) +
      buildAxisXml('valAx', primaryValAxId, primaryCatAxId, 'l', valAxisCfg,
        showMajorH, Boolean(grid?.primaryMinorHorizontal), valFmt) +
      (usesSeriesAxis
        ? buildAxisXml('serAx', seriesAxId, primaryValAxId, 'b', chart.elements.axes?.series, false, false)
        : '') +
      (hasSecondaryValAxis
        ? buildAxisXml('valAx', secondaryValAxId, primaryCatAxId, 'r', chart.elements.axes?.secondaryValue, false, false)
        : '')
    : '';

  const dTableXml = chart.elements.dataTable?.show
    ? `<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="${chart.elements.dataTable.showLegendKeys === false ? '0' : '1'}"/></c:dTable>`
    : '';

  const title = chart.elements.title;
  const titleXml = title?.show ? buildChartTitleXml(title) : '';
  const autoTitleDeletedXml = `<c:autoTitleDeleted val="${title?.show ? '0' : '1'}"/>`;

  const legend = chart.elements.legend;
  const legendXml = legend?.show
    ? (() => {
        const pos = legend.position === 'top'
          ? 't'
          : legend.position === 'left'
            ? 'l'
            : legend.position === 'right' || legend.position === 'overlayRight'
              ? 'r'
              : 'b';
        const overlay = legend.position === 'overlayRight' ? '1' : '0';
        return `<c:legend><c:legendPos val="${pos}"/><c:overlay val="${overlay}"/></c:legend>`;
      })()
    : '';

  const dispBlanks = chart.hiddenEmptyMode === 'zero'
    ? 'zero'
    : chart.hiddenEmptyMode === 'connect'
      ? 'span'
      : 'gap';

  const view3DXml = (() => {
    if (!is3DChartType(chart.chartType) && !chart.view3D) return '';
    const v = chart.view3D;
    const parts: string[] = [];
    if (v?.rotX !== undefined) parts.push(`<c:rotX val="${Math.round(v.rotX)}"/>`);
    if (v?.hPercent !== undefined) parts.push(`<c:hPercent val="${Math.round(v.hPercent)}"/>`);
    if (v?.rotY !== undefined) parts.push(`<c:rotY val="${Math.round(v.rotY)}"/>`);
    if (v?.depthPercent !== undefined) parts.push(`<c:depthPercent val="${Math.round(v.depthPercent)}"/>`);
    if (v?.rAngAx !== undefined) parts.push(`<c:rAngAx val="${v.rAngAx ? '1' : '0'}"/>`);
    if (v?.perspective !== undefined) parts.push(`<c:perspective val="${Math.round(v.perspective)}"/>`);
    return parts.length > 0 ? `<c:view3D>${parts.join('')}</c:view3D>` : '';
  })();
  const wallsXml = is3DChartType(chart.chartType) && !isPieLikeType(chart.chartType)
    ? '<c:floor/><c:sideWall/><c:backWall/>'
    : '';

  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<c:chartSpace xmlns:c="${chartNamespace}" xmlns:a="${drawingMainNamespace}" xmlns:r="${relationshipNamespace}">` +
    `<c:date1904 val="${document.dateSystem === '1904' ? '1' : '0'}"/><c:roundedCorners val="0"/>` +
    '<c:chart>' +
    titleXml +
    autoTitleDeletedXml +
    view3DXml +
    wallsXml +
    `<c:plotArea><c:layout/>${plotsXml}${axesXml}${dTableXml}</c:plotArea>` +
    legendXml +
    `<c:plotVisOnly val="${chart.showHiddenCells ? '0' : '1'}"/>` +
    `<c:dispBlanksAs val="${dispBlanks}"/>` +
    '</c:chart>' +
    '</c:chartSpace>';
}
