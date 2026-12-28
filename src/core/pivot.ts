import type { PivotStyleId } from './pivot-style';
export type { PivotStyleId };
import type {
  CellExtent, CellReference, CellStyle, DocumentId, WorkbookDocument, WorkbookName,
} from './workbook';

export type PivotSourceArea = WorkbookName['area'];

export type PivotAggregation =
  | 'sum'
  | 'count'
  | 'average'
  | 'max'
  | 'min'
  | 'product'
  | 'countNumbers'
  | 'stdDev'
  | 'stdDevp'
  | 'var'
  | 'varp';

export type PivotShowValuesAs =
  | 'none'
  | 'percentOfGrandTotal'
  | 'percentOfColumnTotal'
  | 'percentOfRowTotal'
  | 'percentOfParentRowTotal'
  | 'percentOfParentColumnTotal'
  | 'percentOf'
  | 'differenceFrom'
  | 'percentDifferenceFrom'
  | 'runningTotalIn'
  | 'rankAscending'
  | 'rankDescending'
  | 'index';

export type PivotReportLayout = 'compact' | 'outline' | 'tabular';
export type PivotSubtotalPosition = 'top' | 'bottom' | 'off';

export interface PivotSortScopeEntry {
  readonly fieldName: string;
  readonly itemLabel: string;
}

export interface PivotSortRule {
  readonly direction: 'asc' | 'desc';
  readonly byValueFieldId?: DocumentId;
  readonly byScope?: readonly PivotSortScopeEntry[];
}

export interface PivotConsolidationRangeSet {
  readonly area: PivotSourceArea;
  readonly pageItems?: readonly string[];
}

export type PivotSource =
  | { readonly kind: 'range'; readonly area: PivotSourceArea }
  | { readonly kind: 'table'; readonly tableId: DocumentId }
  | {
      readonly kind: 'consolidation';
      readonly rangeSets: readonly PivotConsolidationRangeSet[];
      readonly pageFieldNames?: readonly string[];
    };

export type PivotLabelFilterOp =
  | 'equals' | 'notEquals'
  | 'beginsWith' | 'notBeginsWith'
  | 'endsWith' | 'notEndsWith'
  | 'contains' | 'notContains'
  | 'greaterThan' | 'greaterThanOrEqual'
  | 'lessThan' | 'lessThanOrEqual'
  | 'between' | 'notBetween';

export interface PivotLabelFilter {
  readonly op: PivotLabelFilterOp;
  readonly value: string;
  readonly value2?: string;
}

export type PivotValueFilterOp =
  | 'equals' | 'notEquals'
  | 'greaterThan' | 'greaterThanOrEqual'
  | 'lessThan' | 'lessThanOrEqual'
  | 'between' | 'notBetween';

export type PivotValueFilter =
  | {
    readonly kind: 'comparison';
    readonly op: PivotValueFilterOp;
    readonly valueFieldId: DocumentId;
    readonly value: number;
    readonly value2?: number;
  }
  | {
    readonly kind: 'topN';
    readonly direction: 'top' | 'bottom';
    readonly count: number;
    readonly mode: 'items' | 'percent' | 'sum';
    readonly valueFieldId: DocumentId;
  };

export interface PivotAxisField {
  readonly fieldName: string;
  readonly subtotal?: 'automatic' | 'none';
  readonly sort?: PivotSortRule;
  readonly hiddenItems?: readonly string[];
  readonly itemOrder?: readonly string[];
  readonly numberFormat?: string;
  readonly labelFilter?: PivotLabelFilter;
  readonly valueFilter?: PivotValueFilter;
}

export interface PivotValueField {
  readonly id: DocumentId;
  readonly fieldName: string;
  readonly customName?: string;
  readonly aggregation: PivotAggregation;
  readonly showValuesAs?: PivotShowValuesAs;
  readonly baseField?: string;
  readonly baseItem?: string;
  readonly numberFormat?: string;
}

export interface PivotFilterField {
  readonly fieldName: string;
  readonly hiddenItems?: readonly string[];
  readonly multiSelect?: boolean;
}

export interface PivotCalculatedField {
  readonly name: string;
  readonly formula: string;
}

export type PivotGroupBy = 'years' | 'quarters' | 'months' | 'days' | 'hours' | 'minutes' | 'seconds' | 'range';

export interface PivotFieldGroup {
  readonly name: string;
  readonly baseField: string;
  readonly groupBy: PivotGroupBy;
  readonly start?: number;
  readonly end?: number;
  readonly step?: number;
}

export interface PivotTableDocument {
  readonly id: DocumentId;
  readonly name: string;
  readonly source: PivotSource;
  readonly target: CellReference;
  readonly extent?: CellExtent;
  readonly filters: readonly PivotFilterField[];
  readonly columns: readonly PivotAxisField[];
  readonly rows: readonly PivotAxisField[];
  readonly values: readonly PivotValueField[];
  readonly calculatedFields?: readonly PivotCalculatedField[];
  readonly fieldGroups?: readonly PivotFieldGroup[];
  readonly valuesInRows?: boolean;
  readonly valuesPosition?: number | undefined;
  readonly rowHeaderCaption?: string;
  readonly colHeaderCaption?: string;
  readonly reportLayout: PivotReportLayout;
  readonly subtotals: PivotSubtotalPosition;
  readonly grandTotals: { readonly rows: boolean; readonly columns: boolean };
  readonly repeatLabels?: boolean;
  readonly blankRows?: boolean;
  readonly showButtons?: boolean;
  readonly showFieldHeaders?: boolean;
  readonly emptyCellText?: string;
  readonly autoFitColumns?: boolean;
  readonly preserveFormatting?: boolean;
  readonly formatOverrides?: Readonly<Record<string, CellStyle>>;
  readonly mergeLabels?: boolean;
  readonly ownedMerges?: readonly CellExtent[];
  readonly compactIndent?: number;
  readonly filterLayout?: 'downThenOver' | 'overThenDown';
  readonly filterFieldsPerColumn?: number;
  readonly showErrorCells?: boolean;
  readonly errorCellText?: string;
  readonly showEmptyCells?: boolean;
  readonly useCustomLists?: boolean;
  readonly showTooltips?: boolean;
  readonly hideValuesRow?: boolean;
  readonly showEmptyLabels?: boolean;
  readonly fieldListSort?: 'source' | 'alpha';
  readonly printExpandCollapseButtons?: boolean;
  readonly repeatRowLabelsOnPrint?: boolean;
  readonly setPrintTitles?: boolean;
  readonly enableShowDetails?: boolean;
  readonly refreshOnOpen?: boolean;
  readonly altTextTitle?: string;
  readonly altTextDescription?: string;
  readonly style: PivotStyleId;
  readonly styleOptions: {
    readonly rowHeaders: boolean;
    readonly columnHeaders: boolean;
    readonly bandedRows: boolean;
    readonly bandedColumns: boolean;
  };
  readonly collapsedKeys?: readonly string[];
}

const aggregationLabels: Readonly<Record<PivotAggregation, string>> = {
  sum: 'Sum of',
  count: 'Count of',
  average: 'Average of',
  max: 'Max of',
  min: 'Min of',
  product: 'Product of',
  countNumbers: 'Count Numbers of',
  stdDev: 'StdDev of',
  stdDevp: 'StdDevp of',
  var: 'Var of',
  varp: 'Varp of',
};

export const pivotAggregations: readonly PivotAggregation[] = [
  'sum', 'count', 'average', 'max', 'min', 'product', 'countNumbers', 'stdDev', 'stdDevp', 'var', 'varp',
];

export const pivotShowValuesAsModes: readonly PivotShowValuesAs[] = [
  'none',
  'percentOfGrandTotal',
  'percentOfColumnTotal',
  'percentOfRowTotal',
  'percentOfParentRowTotal',
  'percentOfParentColumnTotal',
  'percentOf',
  'differenceFrom',
  'percentDifferenceFrom',
  'runningTotalIn',
  'rankAscending',
  'rankDescending',
  'index',
];

export const pivotReportLayouts: readonly PivotReportLayout[] = ['compact', 'outline', 'tabular'];
export const pivotSubtotalPositions: readonly PivotSubtotalPosition[] = ['top', 'bottom', 'off'];
export const pivotStyles: readonly PivotStyleId[] = ['PivotStyleMedium16', 'PivotStyleMedium7', 'PivotStyleMedium3', 'PivotStyleMedium6'];

export function defaultPivotValueLabel(fieldName: string, aggregation: PivotAggregation): string {
  return `${aggregationLabels[aggregation]} ${fieldName}`;
}

export function nextPivotName(document: WorkbookDocument): string {
  const used = new Set((document.pivots ?? []).map(pivot => pivot.name.toUpperCase()));
  for (let index = 1; ; index++) {
    const candidate = `PivotTable${index}`;
    if (!used.has(candidate.toUpperCase())) return candidate;
  }
}
