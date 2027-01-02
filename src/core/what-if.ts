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
  findCell,
  type CellDocument,
  type CellExtent,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from './workbook';
import { columnLetters } from './formula-references';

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

// ---------------------------------------------------------------------------
// Scenario Manager (`Data → Forecast → What-If Analysis → Scenario Manager...`)
// ---------------------------------------------------------------------------

export const scenarioLimits = Object.freeze({
  maxScenariosPerSheet: 256,
  maxChangingCells: 32,
  maxNameLength: 255,
  maxCommentLength: 255,
});

export const SCENARIO_TOO_MANY_CELLS_MESSAGE = 'A scenario can have at most 32 changing cells.';
export const SCENARIO_INVALID_REF_MESSAGE = 'Changing cells reference is not valid.';
export const SCENARIO_DUPLICATE_NAME_MESSAGE = 'A scenario with this name already exists.';
export const SCENARIO_NAME_REQUIRED_MESSAGE = 'Enter a scenario name.';
export const SCENARIO_LOCKED_MESSAGE = 'This scenario is locked and cannot be changed while the sheet is protected.';

export interface ScenarioCellValue {
  readonly row: number;
  readonly column: number;
  readonly value: string;
  readonly numFmtId?: number;
}

export interface SheetScenario {
  readonly id: DocumentId;
  readonly name: string;
  readonly changingCells: readonly CellExtent[];
  readonly values: readonly ScenarioCellValue[];
  readonly comment?: string;
  readonly user?: string;
  readonly locked?: boolean;
  readonly hidden?: boolean;
}

/** Expands multi-area extents into deduplicated coordinates in row-major order, enforcing the 32-cell limit. */
export function expandChangingCells(
  extents: readonly CellExtent[],
): readonly { readonly row: number; readonly column: number }[] {
  const out: { row: number; column: number }[] = [];
  const seen = new Set<string>();
  for (const ext of extents) {
    if (!Number.isInteger(ext.row) || !Number.isInteger(ext.column) ||
        !Number.isInteger(ext.rows) || !Number.isInteger(ext.columns) ||
        ext.row < 1 || ext.column < 1 || ext.rows < 1 || ext.columns < 1) {
      throw new DocumentError(SCENARIO_INVALID_REF_MESSAGE);
    }
    if (ext.rows * ext.columns > scenarioLimits.maxChangingCells) {
      throw new DocumentError(SCENARIO_TOO_MANY_CELLS_MESSAGE);
    }
    for (let r = ext.row; r < ext.row + ext.rows; r++) {
      for (let c = ext.column; c < ext.column + ext.columns; c++) {
        const key = `${r}:${c}`;
        if (seen.has(key)) continue;
        seen.add(key);
        out.push({ row: r, column: c });
        if (out.length > scenarioLimits.maxChangingCells) {
          throw new DocumentError(SCENARIO_TOO_MANY_CELLS_MESSAGE);
        }
      }
    }
  }
  if (out.length === 0) throw new DocumentError(SCENARIO_INVALID_REF_MESSAGE);
  return out;
}

/** Formats scenario changing cells as Excel's `$B$2:$B$3,$D$2` string. */
export function formatChangingCellsRef(extents: readonly CellExtent[]): string {
  return extents.map(ext => {
    const start = `$${columnLetters(ext.column)}$${ext.row}`;
    if (ext.rows === 1 && ext.columns === 1) return start;
    const end = `$${columnLetters(ext.column + ext.columns - 1)}$${ext.row + ext.rows - 1}`;
    return `${start}:${end}`;
  }).join(',');
}

/** Parses comma-separated same-sheet cell/range references into extents, enforcing `1..32` total cells. */
export function parseChangingCellsRef(
  raw: string,
  sheetName: string,
  columnIndexOf: (letters: string) => number,
  limits: { readonly rows: number; readonly columns: number },
  enforceScenarioLimit = true,
): readonly CellExtent[] {
  let text = raw.trim();
  if (text.startsWith('=')) text = text.slice(1).trim();
  if (!text) throw new DocumentError(SCENARIO_INVALID_REF_MESSAGE);
  const parts = text.split(',').map(p => p.trim()).filter(Boolean);
  if (parts.length === 0) throw new DocumentError(SCENARIO_INVALID_REF_MESSAGE);

  const extents: CellExtent[] = [];
  for (let part of parts) {
    const bang = part.lastIndexOf('!');
    if (bang >= 0) {
      let sheetPart = part.slice(0, bang).trim();
      part = part.slice(bang + 1).trim();
      if (sheetPart.startsWith("'") && sheetPart.endsWith("'") && sheetPart.length >= 2) {
        sheetPart = sheetPart.slice(1, -1).replaceAll("''", "'");
      }
      if (sheetPart.toUpperCase() !== sheetName.toUpperCase()) {
        throw new DocumentError(SCENARIO_INVALID_REF_MESSAGE);
      }
    }
    const colon = part.indexOf(':');
    if (colon >= 0) {
      const first = parseInputCell(part.slice(0, colon), columnIndexOf, limits);
      const second = parseInputCell(part.slice(colon + 1), columnIndexOf, limits);
      if (!first || !second) throw new DocumentError(SCENARIO_INVALID_REF_MESSAGE);
      extents.push({
        row: Math.min(first.row, second.row),
        column: Math.min(first.column, second.column),
        rows: Math.abs(second.row - first.row) + 1,
        columns: Math.abs(second.column - first.column) + 1,
      });
    } else {
      const cell = parseInputCell(part, columnIndexOf, limits);
      if (!cell) throw new DocumentError(SCENARIO_INVALID_REF_MESSAGE);
      extents.push({ row: cell.row, column: cell.column, rows: 1, columns: 1 });
    }
  }
  if (enforceScenarioLimit) {
    expandChangingCells(extents);
  }
  return extents;
}

export function isScenarioVisibleOnSheet(scenario: SheetScenario, sheetProtected: boolean): boolean {
  return !sheetProtected || !scenario.hidden;
}

export function isScenarioEditableOnSheet(scenario: SheetScenario, sheetProtected: boolean): boolean {
  return !sheetProtected || !scenario.locked;
}

/** Generates a unique case-insensitive scenario name on a worksheet. */
export function uniqueScenarioName(existing: readonly SheetScenario[], baseName: string): string {
  const trimmed = baseName.trim().slice(0, scenarioLimits.maxNameLength) || 'Scenario';
  const taken = new Set(existing.map(sc => sc.name.trim().toUpperCase()));
  if (!taken.has(trimmed.toUpperCase())) return trimmed;
  for (let n = 2; n < 10_000; n++) {
    const suffix = ` (${n})`;
    const candidate = trimmed.slice(0, scenarioLimits.maxNameLength - suffix.length) + suffix;
    if (!taken.has(candidate.toUpperCase())) return candidate;
  }
  return trimmed;
}

/** Parses comma-separated same-sheet cell/range references without Scenario Manager's 32-cell limit. */
export function parseUnboundedRangeRef(
  raw: string,
  sheetName: string,
  columnIndexOf: (letters: string) => number,
  limits: { readonly rows: number; readonly columns: number },
): readonly CellExtent[] {
  const trimmed = raw.trim();
  if (!trimmed) return [];
  return parseChangingCellsRef(trimmed, sheetName, columnIndexOf, limits, false);
}

/** Parses optional comma-separated result cell references; returns `[]` when empty. */
export function parseResultCellsRef(
  raw: string,
  sheetName: string,
  columnIndexOf: (letters: string) => number,
  limits: { readonly rows: number; readonly columns: number },
): readonly CellExtent[] {
  const trimmed = raw.trim();
  if (!trimmed) return [];
  return parseChangingCellsRef(trimmed, sheetName, columnIndexOf, limits, false);
}

/**
 * Resolves a human-readable label for a scenario changing/result cell:
 * matching single-cell defined name, adjacent left text label, adjacent top text label, or `$Col$Row`.
 */
export function resolveScenarioCellLabel(
  document: WorkbookDocument,
  sheet: SheetDocument,
  coord: { readonly row: number; readonly column: number },
): string {
  const defined = document.names.find(n =>
    !n.isTable &&
    !n.area.invalid &&
    n.formula === undefined &&
    n.area.sheetId === sheet.id &&
    n.area.row === coord.row &&
    n.area.column === coord.column &&
    n.area.rows === 1 &&
    n.area.columns === 1 &&
    (n.scopeSheetId === undefined || n.scopeSheetId === sheet.id),
  );
  if (defined) return defined.name;
  if (coord.column > 1) {
    const left = findCell(sheet, { row: coord.row, column: coord.column - 1 });
    if (left?.content.kind === 'text' && left.content.value.trim()) return left.content.value.trim();
  }
  if (coord.row > 1) {
    const above = findCell(sheet, { row: coord.row - 1, column: coord.column });
    if (above?.content.kind === 'text' && above.content.value.trim()) return above.content.value.trim();
  }
  return `$${columnLetters(coord.column)}$${coord.row}`;
}
