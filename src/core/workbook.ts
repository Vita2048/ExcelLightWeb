import type { CustomCellStyle } from './cell-styles';
import type { DefaultShapeStyle } from './drawing';
import type { CustomTableStyle, TableStyleId } from './table-style';

export const documentLimits = Object.freeze({
  // Excel has no fixed worksheet cap (it is bounded only by available memory); this is a browser safety bound.
  sheets: 1000, rows: 1_048_576, columns: 16_384, cells: 1_000_000, formulas: 10_000,
  formulaLength: 8192, textLength: 32767, sheetNameLength: 31, numberFormatLength: 128,
  names: 1000, pythonSourceBytes: 1024 * 1024,
});
/** Same grid as documentLimits. Address is hardcoded so this module does not import columnLetters. */
export const worksheetViewport = Object.freeze({ rows: 1_048_576, columns: 16_384, address: 'A1:XFD1048576' });
/** New =PY anchors start with an empty editor; workbook code is always user-authored. */
export const defaultPythonSource = '';

export type DocumentId = string;
export type IdFactory = () => DocumentId;
export class DocumentError extends Error {}

export interface Coordinate {
  readonly row: number;
  readonly column: number;
}
export interface CellReference extends Coordinate {
  readonly sheetId: DocumentId;
  readonly absoluteRow?: boolean;
  readonly absoluteColumn?: boolean;
  readonly invalid?: boolean;
}
export interface CellExtent extends Coordinate {
  readonly rows: number;
  readonly columns: number;
}
export interface AxisDimension {
  readonly index: number;
  readonly size?: number;
  readonly hidden?: boolean;
  readonly style?: CellStyle;
  readonly outlineLevel?: number;
  readonly collapsed?: boolean;
}
export interface OutlineSettings {
  readonly summaryBelow?: boolean;
  readonly summaryRight?: boolean;
}
export interface FrozenPanes {
  readonly rows: number;
  readonly columns: number;
}
export type SortOn = 'values' | 'cellColor' | 'fontColor' | 'icon';
export interface SortLevel {
  readonly column: number;
  readonly on: SortOn;
  readonly ascending: boolean;
  readonly color?: string;
  readonly icon?: string;
  readonly customList?: readonly string[];
}
export type FilterComparisonOp =
  | 'eq'
  | 'neq'
  | 'gt'
  | 'gte'
  | 'lt'
  | 'lte'
  | 'beginsWith'
  | 'endsWith'
  | 'contains'
  | 'notContains';
export interface FilterClause {
  readonly op: FilterComparisonOp;
  readonly value: string | number;
}
export type FilterCondition =
  | {
      readonly kind: 'custom';
      readonly logic: 'and' | 'or';
      readonly first: FilterClause;
      readonly second?: FilterClause;
    }
  | {
      readonly kind: 'top10';
      readonly top: boolean;
      readonly percent: boolean;
      readonly count: number;
    }
  | {
      readonly kind: 'average';
      readonly above: boolean;
    }
  | {
      readonly kind: 'color';
      readonly target: 'fill' | 'font';
      readonly rgb: string;
    };
export interface FilterCriterion {
  readonly column: number;
  readonly allowed?: readonly string[];
  readonly condition?: FilterCondition;
}
export interface SheetFilter extends CellExtent {
  readonly criteria: readonly FilterCriterion[];
  readonly sort?: { readonly column: number; readonly ascending: boolean };
  readonly sortLevels?: readonly SortLevel[];
}
export interface SheetSortState {
  readonly range: CellExtent;
  readonly header: boolean;
  readonly caseSensitive: boolean;
  readonly levels: readonly SortLevel[];
}

export interface TableDesign {
  readonly style: TableStyleId;
  readonly headerRow: boolean;
  readonly totalRow: boolean;
  readonly firstColumn?: boolean;
  readonly lastColumn?: boolean;
  readonly bandedRows?: boolean;
  readonly bandedColumns?: boolean;
  readonly filterButton?: boolean;
}
export interface WorkbookName {
  readonly id: DocumentId;
  readonly name: string;
  readonly area: CellExtent & { readonly sheetId: DocumentId; readonly invalid?: boolean };
  readonly formula?: string;
  readonly scopeSheetId?: DocumentId;
  readonly comment?: string;
  readonly isTable?: boolean;
  readonly design?: TableDesign;
  readonly headerLabels?: readonly string[];
}

export interface CellBorder {
  readonly style: string;
  readonly rgb?: string;
  readonly colorTheme?: ThemeColorRef;
}
export interface CellFill {
  readonly pattern: string;
  readonly patternRgb?: string;
  readonly gradientRgb?: string;
  readonly shading?: string;
  readonly variant?: number;
}
export interface CellStyle {
  readonly bold?: boolean;
  readonly numberFormat?: string;
  readonly fillRgb?: string;
  readonly fillTheme?: ThemeColorRef;
  readonly fontFamily?: string;
  readonly fontScheme?: ThemeFontScheme;
  readonly fontSize?: number;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly textRgb?: string;
  readonly textTheme?: ThemeColorRef;
  readonly borders?: string;
  readonly alignment?: string;
  readonly wrap?: boolean;
  readonly doubleUnderline?: boolean;
  readonly verticalAlignment?: string;
  readonly strikethrough?: boolean;
  readonly script?: string;
  readonly underlineKind?: string;
  readonly fillDetails?: CellFill;
  readonly borderDetails?: Readonly<Partial<Record<
    'top' | 'right' | 'bottom' | 'left' | 'diagonalUp' | 'diagonalDown', CellBorder>>>;
  readonly textRotation?: number;
  readonly indent?: number;
  readonly shrinkToFit?: boolean;
  readonly readingOrder?: string;
  readonly justifyLastLine?: boolean;
  readonly locked?: boolean;
  readonly hidden?: boolean;
  readonly quotePrefix?: boolean;
}

export const formulaErrors = Object.freeze(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!'] as const);
export type CellScalar =
  | { readonly kind: 'number'; readonly value: number }
  | { readonly kind: 'text'; readonly value: string }
  | { readonly kind: 'boolean'; readonly value: boolean };
export type CellCache =
  | { readonly kind: 'number'; readonly value: number; readonly serializedText?: string }
  | { readonly kind: 'text'; readonly value: string }
  | { readonly kind: 'boolean'; readonly value: boolean }
  | { readonly kind: 'error'; readonly value: typeof formulaErrors[number] };

export interface PythonBinding {
  readonly name: string;
  readonly reference: string;
}

export interface PythonFigure {
  readonly pngBase64: string;
  readonly width: number;
  readonly height: number;
  /** SHA-256 of the PNG for the current live worker session; omitted from native files. */
  readonly figureId?: string;
}

export interface FigurePlacement {
  readonly id: DocumentId;
  readonly sheetId: DocumentId;
  readonly row: number;
  readonly column: number;
  readonly rows: number;
  readonly columns: number;
  readonly offsetX?: number;
  readonly offsetY?: number;
  readonly width?: number;
  readonly height?: number;
  readonly renderedFigure?: PythonFigure | null;
  readonly renderedSourceId?: string | null;
}

export interface PythonTable {
  readonly rows: number;
  readonly columns: number;
  readonly cells: readonly (CellCache | null)[];
  readonly notices: readonly string[];
}

export interface PythonBlock {
  readonly id: DocumentId;
  readonly source: string;
  readonly bindings: readonly PythonBinding[];
  readonly lastValue?: CellCache | null;
  readonly hasResult?: boolean;
  readonly inputFingerprint?: string | null;
  readonly runtimeFingerprint?: string | null;
  readonly status?: 'never' | 'succeeded' | 'failed' | 'cancelled' | 'timedOut' | 'workerExited' | string;
  readonly error?: string | null;
  readonly lastTable?: PythonTable | null;
  readonly spillActive?: boolean;
  readonly lastFigure?: PythonFigure | null;
  readonly placements?: readonly FigurePlacement[];
}

import type { ThemeColorRef, ThemeFontScheme, WorkbookTheme } from './theme';
import type { ChartDocument } from './chart';
import type { CellComment } from './comment';
import type { ConditionalFormatRule } from './conditional-format';
import type { DataValidationRule } from './data-validation';
import type { DrawingObject, MediaAsset } from './drawing';
import type { CellHyperlink } from './hyperlink';
import type { InkStroke } from './ink';
import type { SheetPageSetup, SheetViewMode } from './page-setup';
import type { PivotTableDocument } from './pivot';
import type { CustomPivotStyle, PivotStyleId } from './pivot-style';
import type { CustomSlicerStyle, SlicerDocument, SlicerStyleId } from './slicer';
import type { CustomTimelineStyle, TimelineDocument, TimelineStyleId } from './timeline';
import type { ProtectedRange, SheetProtection, WorkbookProtection } from './protection';
import type { CellTextRun } from './rich-text';
import type { SparklineGroup } from './sparkline';
import type { SheetScenario } from './what-if';

export type SpillKind = 'python' | 'formula' | 'pivot';
export interface SpillDimensions {
  readonly rows: number;
  readonly columns: number;
}
export type CellContent = CellScalar
  | { readonly kind: 'blank' }
  | { readonly kind: 'formula'; readonly source: string; readonly arrayExtent?: SpillDimensions }
  | { readonly kind: 'python'; readonly blockId: DocumentId; readonly source: string; readonly block?: PythonBlock };
export interface CellDocument extends Coordinate {
  readonly id: DocumentId;
  readonly content: CellContent;
  readonly style?: CellStyle;
  readonly richText?: readonly CellTextRun[];
  readonly cache?: CellCache;
  readonly requiresExternalCalculation?: boolean;
  readonly spillOwner?: DocumentId;
  readonly spillKind?: SpillKind;
  readonly spillExtent?: SpillDimensions;
}
export type SheetKind = 'worksheet' | 'chartsheet';
export interface SheetDocument {
  readonly id: DocumentId;
  readonly name: string;
  readonly kind?: SheetKind;
  readonly cells: readonly CellDocument[];
  readonly rows: readonly AxisDimension[];
  readonly columns: readonly AxisDimension[];
  readonly merges: readonly CellExtent[];
  readonly frozenPanes: FrozenPanes;
  readonly outline?: OutlineSettings;
  readonly filter?: SheetFilter;
  readonly sortState?: SheetSortState;
  readonly conditionalFormats?: readonly ConditionalFormatRule[];
  readonly sparklineGroups?: readonly SparklineGroup[];
  readonly dataValidations?: readonly DataValidationRule[];
  readonly comments?: readonly CellComment[];
  readonly hyperlinks?: readonly CellHyperlink[];
  readonly inkStrokes?: readonly InkStroke[];
  readonly pageSetup?: SheetPageSetup;
  readonly protection?: SheetProtection;
  readonly protectedRanges?: readonly ProtectedRange[];
  readonly scenarios?: readonly SheetScenario[];
  readonly scenarioCurrent?: number;
  readonly scenarioShow?: number;
  readonly defaultRowHeight?: number;
  readonly defaultColumnWidth?: number;
  readonly tabColor?: string;
  readonly hidden?: boolean;
}
export type DateSystem = '1900' | '1904';
export type WorkbookCalculationMode = 'automatic' | 'automaticNoTable' | 'manual';
export interface WorkbookDocument {
  readonly id: DocumentId;
  readonly formatVersion: 1;
  readonly dateSystem: DateSystem;
  readonly sheets: readonly SheetDocument[];
  readonly names: readonly WorkbookName[];
  readonly pivots?: readonly PivotTableDocument[];
  readonly slicers?: readonly SlicerDocument[];
  readonly timelines?: readonly TimelineDocument[];
  readonly charts?: readonly ChartDocument[];
  readonly media?: readonly MediaAsset[];
  readonly drawings?: readonly DrawingObject[];
  readonly protection?: WorkbookProtection;
  readonly theme?: WorkbookTheme;
  readonly customTableStyles?: readonly CustomTableStyle[];
  readonly customPivotStyles?: readonly CustomPivotStyle[];
  readonly customCellStyles?: readonly CustomCellStyle[];
  readonly customSlicerStyles?: readonly CustomSlicerStyle[];
  readonly customTimelineStyles?: readonly CustomTimelineStyle[];
  readonly defaultTableStyle?: TableStyleId;
  readonly defaultPivotStyle?: PivotStyleId;
  readonly defaultSlicerStyle?: SlicerStyleId;
  readonly defaultTimelineStyle?: TimelineStyleId;
  readonly defaultShapeStyle?: DefaultShapeStyle;
  readonly defaultFontFamily?: string;
  readonly defaultFontSize?: number;
  /** Saved native calculation mode (persisted in `.exlt` v1 and XLSX `<calcPr calcMode="..."/>`). */
  readonly calculationMode?: WorkbookCalculationMode;
}

export const defaultWorkbookFontFamily = 'Segoe UI';
export const defaultWorkbookFontSize = 11;
export const defaultWorkbookSheetCount = 1;

export interface NewWorkbookOptions {
  readonly defaultFontFamily?: string;
  readonly defaultFontSize?: number;
  readonly defaultSheetView?: SheetViewMode;
  readonly sheetCount?: number;
}

export function emptySheet(id: DocumentId, name: string, viewMode?: SheetViewMode): SheetDocument {
  return {
    id,
    name,
    cells: [],
    rows: [],
    columns: [],
    merges: [],
    frozenPanes: { rows: 0, columns: 0 },
    ...(viewMode && viewMode !== 'normal' ? { pageSetup: { viewMode } } : {}),
  };
}

export function isChartSheet(sheet: Pick<SheetDocument, 'kind'>): boolean {
  return sheet.kind === 'chartsheet';
}

export function emptyChartSheet(id: DocumentId, name: string): SheetDocument {
  return {
    id,
    name,
    kind: 'chartsheet',
    cells: [],
    rows: [],
    columns: [],
    merges: [],
    frozenPanes: { rows: 0, columns: 0 },
    pageSetup: { orientation: 'landscape' },
  };
}

export function newWorkbook(makeId: IdFactory, options?: NewWorkbookOptions): WorkbookDocument {
  const rawCount = options?.sheetCount ?? defaultWorkbookSheetCount;
  const count = Number.isInteger(rawCount)
    ? Math.max(1, Math.min(255, rawCount))
    : defaultWorkbookSheetCount;
  const sheets = Array.from({ length: count }, (_, index) =>
    emptySheet(makeId(), 'Sheet' + (index + 1), options?.defaultSheetView),
  );
  const trimmedFont = options?.defaultFontFamily?.trim();
  const fontSize = options?.defaultFontSize;
  const customFontFamily = trimmedFont && trimmedFont !== defaultWorkbookFontFamily ? trimmedFont : undefined;
  const customFontSize = fontSize !== undefined && Number.isFinite(fontSize) &&
    fontSize >= 6 && fontSize <= 72 && fontSize !== defaultWorkbookFontSize ? fontSize : undefined;
  return {
    id: makeId(),
    formatVersion: 1,
    dateSystem: '1900',
    sheets,
    names: [],
    ...(customFontFamily !== undefined ? { defaultFontFamily: customFontFamily } : {}),
    ...(customFontSize !== undefined ? { defaultFontSize: customFontSize } : {}),
  };
}

export function inRange(value: number, low: number, high: number): boolean {
  return Number.isInteger(value) && value >= low && value <= high;
}

export function isCoordinate({ row, column }: Coordinate): boolean {
  return inRange(row, 1, documentLimits.rows) && inRange(column, 1, documentLimits.columns);
}

export function cellKey({ row, column }: Coordinate): number {
  return (row - 1) * documentLimits.columns + column - 1;
}

const indexes = new WeakMap<SheetDocument, ReadonlyMap<number, CellDocument>>();
const rowStyleIndexes = new WeakMap<SheetDocument, ReadonlyMap<number, CellStyle>>();
const columnStyleIndexes = new WeakMap<SheetDocument, ReadonlyMap<number, CellStyle>>();

function axisStyleMap(
  cache: WeakMap<SheetDocument, ReadonlyMap<number, CellStyle>>,
  sheet: SheetDocument,
  key: 'rows' | 'columns',
): ReadonlyMap<number, CellStyle> {
  let map = cache.get(sheet);
  if (!map) {
    const built = new Map<number, CellStyle>();
    for (const dim of sheet[key]) {
      if (dim.style !== undefined) built.set(dim.index, dim.style);
    }
    cache.set(sheet, built);
    map = built;
  }
  return map;
}

export function findRowStyle(sheet: SheetDocument, row: number): CellStyle | undefined {
  if (!inRange(row, 1, documentLimits.rows)) return undefined;
  if (!isOwned(sheet)) return sheet.rows.find(dim => dim.index === row)?.style;
  return axisStyleMap(rowStyleIndexes, sheet, 'rows').get(row);
}

export function findColumnStyle(sheet: SheetDocument, column: number): CellStyle | undefined {
  if (!inRange(column, 1, documentLimits.columns)) return undefined;
  if (!isOwned(sheet)) return sheet.columns.find(dim => dim.index === column)?.style;
  return axisStyleMap(columnStyleIndexes, sheet, 'columns').get(column);
}

export function resolvedCellStyle(sheet: SheetDocument, point: Coordinate, cell?: CellDocument): CellStyle | undefined {
  const target = cell !== undefined ? cell : findCell(sheet, point);
  if (target?.style !== undefined) return target.style;
  return findRowStyle(sheet, point.row) ?? findColumnStyle(sheet, point.column);
}

export function findCell(sheet: SheetDocument, point: Coordinate): CellDocument | undefined {
  if (!isCoordinate(point)) return undefined;
  // Cache indexes only for snapshots owned by the model. Callers may query mutable builders.
  if (!isOwned(sheet)) return sheet.cells.find(cell => cell.row === point.row && cell.column === point.column);
  let index = indexes.get(sheet);
  if (!index) {
    index = new Map(sheet.cells.map(cell => [cellKey(cell), cell]));
    indexes.set(sheet, index);
  }
  return index.get(cellKey(point));
}

export function findReferencedCell(document: WorkbookDocument, target: CellReference): CellDocument | undefined {
  const sheet = !target.invalid && document.sheets.find(sheet => sheet.id === target.sheetId);
  return sheet && !isChartSheet(sheet) ? findCell(sheet, target) : undefined;
}

// Only DTOs owned here may be structurally shared. Shallow freezing caller objects
// would still let their owners mutate nested records after a command or adoption.
const owned = new WeakSet<object>();

function isOwned(value: object): boolean {
  return owned.has(value);
}

export function ownDto<T>(value: T): T {
  const seen = new Map<object, object>();
  const path = new Set<object>();
  return clone(value);

  function clone<V>(item: V): V {
    if (item === null || typeof item !== 'object') {
      if (typeof item === 'function' || typeof item === 'symbol' || typeof item === 'bigint') {
        throw new DocumentError('Expected a plain document value.');
      }
      return item;
    }
    if (isOwned(item)) return item;
    const cached = seen.get(item);
    if (cached !== undefined) return cached as V;
    const array = Array.isArray(item);
    if (path.has(item) || (!array && Object.getPrototypeOf(item) !== Object.prototype)) {
      throw new DocumentError('Expected an acyclic plain document record.');
    }
    path.add(item);
    let copy: object;
    if (array) {
      const len = item.length;
      const arr = new Array(len);
      for (let i = 0; i < len; i++) {
        arr[i] = clone(item[i]);
      }
      copy = arr;
    } else {
      const obj: Record<string, unknown> = {};
      const src = item as Record<string, unknown>;
      for (const key in src) {
        if (!Object.hasOwn(src, key)) continue;
        const entry = src[key];
        if (entry === undefined) continue;
        const cloned = clone(entry);
        if (key === '__proto__') {
          Object.defineProperty(obj, key, { value: cloned, enumerable: true, writable: true, configurable: true });
        } else {
          obj[key] = cloned;
        }
      }
      copy = obj;
    }
    path.delete(item);
    Object.freeze(copy);
    owned.add(copy);
    seen.set(item, copy);
    return copy as V;
  }
}
