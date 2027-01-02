/**
 * What-if data tables (`Data → Forecast → What-If Analysis → Data Table...`).
 *
 * A data table is stored exactly like Excel stores it: a multi-cell array formula
 * `{=TABLE(rowInput,columnInput)}` anchored at the top-left result cell. The result area is
 * the array extent; the input values sit in the row above and the column to the left of it.
 * No separate model is needed, so undo, `.exlt` v1 persistence, structure edits and
 * "can't change part of" protection all reuse the array-formula machinery.
 */
import {
  DocumentError,
  type CellDocument,
  type CellExtent,
} from './workbook';

export const DATA_TABLE_FUNCTION = 'TABLE';
export const DATA_TABLE_PARTIAL_EDIT_MESSAGE = "Cannot change part of a data table.";
export const DATA_TABLE_INVALID_INPUT_MESSAGE = 'Input cell reference is not valid.';
/** Upper bound on result cells times the largest dependency closure evaluated per cell. */
export const dataTableWorkBudget = 5_000_000;

export interface DataTableInputs {
  /** A1-style single cell whose value is replaced by the values in the top row. */
  readonly rowInput?: string;
  /** A1-style single cell whose value is replaced by the values in the left column. */
  readonly columnInput?: string;
}

export type DataTableKind = 'oneVariableRow' | 'oneVariableColumn' | 'twoVariable';

const cellText = String.raw`\$?[A-Za-z]{1,3}\$?[0-9]{1,7}`;
const tablePattern = new RegExp(String.raw`^=?\s*TABLE\(\s*(${cellText})?\s*,\s*(${cellText})?\s*\)\s*$`, 'iu');

export function dataTableSource(inputs: DataTableInputs): string {
  const { rowInput, columnInput } = inputs;
  if (!rowInput && !columnInput) throw new DocumentError(DATA_TABLE_INVALID_INPUT_MESSAGE);
  return `=TABLE(${rowInput ?? ''},${columnInput ?? ''})`;
}

/** Returns the input cells of a `=TABLE(r,c)` source, or `undefined` for any other formula. */
export function parseDataTableSource(source: string): DataTableInputs | undefined {
  const match = tablePattern.exec(source);
  if (!match) return undefined;
  const rowInput = match[1]?.replaceAll('$', '').toUpperCase();
  const columnInput = match[2]?.replaceAll('$', '').toUpperCase();
  if (!rowInput && !columnInput) return undefined;
  return { ...(rowInput ? { rowInput } : {}), ...(columnInput ? { columnInput } : {}) };
}

export function isDataTableSource(source: string): boolean {
  return parseDataTableSource(source) !== undefined;
}

export function dataTableKind(inputs: DataTableInputs): DataTableKind {
  if (inputs.rowInput && inputs.columnInput) return 'twoVariable';
  return inputs.rowInput ? 'oneVariableRow' : 'oneVariableColumn';
}

/** The anchor of a data table: a multi-cell or single-cell array formula whose source is `TABLE(...)`. */
export function isDataTableAnchor(cell: CellDocument | undefined): boolean {
  return cell?.content.kind === 'formula' && cell.content.arrayExtent !== undefined &&
    isDataTableSource(cell.content.source);
}

/** The whole result area of a data table anchor. */
export function dataTableResultExtent(cell: CellDocument): CellExtent | undefined {
  if (!isDataTableAnchor(cell) || cell.content.kind !== 'formula' || !cell.content.arrayExtent) return undefined;
  return { row: cell.row, column: cell.column, rows: cell.content.arrayExtent.rows, columns: cell.content.arrayExtent.columns };
}

/** Parses `D1`, `$D$1`, `d1` into a coordinate. Returns undefined when it is not a single cell. */
export function parseInputCell(text: string, columnIndexOf: (letters: string) => number,
  limits: { readonly rows: number; readonly columns: number }): { readonly row: number; readonly column: number } | undefined {
  const match = /^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$/u.exec(text.trim());
  if (!match) return undefined;
  const column = columnIndexOf(match[1]!.toUpperCase());
  const row = Number(match[2]);
  if (!Number.isInteger(row) || row < 1 || row > limits.rows || column < 1 || column > limits.columns) return undefined;
  return { row, column };
}
