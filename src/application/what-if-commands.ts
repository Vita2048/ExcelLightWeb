/**
 * Pure session commands for What-If Analysis (`Data → Forecast → What-If Analysis`).
 *
 * Zero React/DOM imports (compiled under `tsconfig.model.json`).
 */
import { assertNoPartialCseOverlap, extentsOverlap, findCseAnchorAt } from '../core/cse-arrays';
import { columnIndex, columnLetters } from '../core/formula-references';
import { assertSheetUnlockedForEdit } from '../core/protection';
import {
  DATA_TABLE_INVALID_INPUT_MESSAGE,
  dataTableResultExtent,
  dataTableSource,
  isDataTableAnchor,
  parseInputCell,
} from '../core/what-if';
import {
  DocumentError,
  documentLimits,
  findCell,
  type CellContent,
  type CellExtent,
  type CellReference,
  type SheetDocument,
} from '../core/workbook';
import { ordinalNameKey, requireDocument } from '../core/workbook-validation';
import { checkedSheet, rangeSpanKind, type EditRange } from './editing-commands';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { CellEdit, SetCellsCommand } from './workbook-session';

const blank: CellContent = { kind: 'blank' };

function unlockedRangesForSheet(basis: WorkbookSnapshot, sheetId: string): ReadonlySet<string> {
  return new Set(basis.unlockedProtectedRanges?.[sheetId] ?? []);
}

function point(sheetId: string, row: number, column: number): CellReference {
  return { sheetId, row, column };
}

function parseSameSheetInputCell(
  rawText: string,
  sheet: SheetDocument,
): { readonly row: number; readonly column: number; readonly address: string } | undefined {
  let text = rawText.trim();
  if (!text) return undefined;
  if (text.startsWith('=')) text = text.slice(1).trim();
  const bang = text.lastIndexOf('!');
  if (bang >= 0) {
    let sheetPart = text.slice(0, bang).trim();
    text = text.slice(bang + 1).trim();
    if (sheetPart.startsWith("'") && sheetPart.endsWith("'") && sheetPart.length >= 2) {
      sheetPart = sheetPart.slice(1, -1).replaceAll("''", "'");
    }
    if (ordinalNameKey(sheetPart) !== ordinalNameKey(sheet.name)) return undefined;
  }
  const coord = parseInputCell(text, columnIndex, documentLimits);
  if (!coord) return undefined;
  return { ...coord, address: `${columnLetters(coord.column)}${coord.row}` };
}

function containsCoord(extent: CellExtent, coord: { readonly row: number; readonly column: number }): boolean {
  return (
    coord.row >= extent.row &&
    coord.row < extent.row + extent.rows &&
    coord.column >= extent.column &&
    coord.column < extent.column + extent.columns
  );
}

/**
 * Creates a live Excel-compatible `{=TABLE(rowInput,columnInput)}` data table inside `selection`.
 *
 * The top row and left column of `selection` hold the formula(s) and axis input values;
 * the interior `(row+1, col+1) .. (bottom, right)` is the derived result area.
 */
export function createDataTable(
  basis: WorkbookSnapshot,
  selection: EditRange,
  rawRowInput: string,
  rawColumnInput: string,
): SetCellsCommand {
  const sheet = checkedSheet(basis, selection);
  requireDocument(rangeSpanKind(selection) === 'cells', 'Select a bounded cell range for a data table.');
  requireDocument(selection.rows >= 2 && selection.columns >= 2, 'Select at least 2 rows and 2 columns for a data table.');

  const trimmedRow = rawRowInput.trim();
  const trimmedCol = rawColumnInput.trim();
  if (!trimmedRow && !trimmedCol) {
    throw new DocumentError(DATA_TABLE_INVALID_INPUT_MESSAGE);
  }

  const parsedRow = trimmedRow ? parseSameSheetInputCell(trimmedRow, sheet) : undefined;
  if (trimmedRow && !parsedRow) {
    throw new DocumentError(DATA_TABLE_INVALID_INPUT_MESSAGE);
  }
  const parsedCol = trimmedCol ? parseSameSheetInputCell(trimmedCol, sheet) : undefined;
  if (trimmedCol && !parsedCol) {
    throw new DocumentError(DATA_TABLE_INVALID_INPUT_MESSAGE);
  }

  const resultExtent: CellExtent = {
    row: selection.row + 1,
    column: selection.column + 1,
    rows: selection.rows - 1,
    columns: selection.columns - 1,
  };
  requireDocument(resultExtent.rows * resultExtent.columns <= 100_000, 'Data table result range exceeds 100,000 cells.');

  if (parsedRow && containsCoord(resultExtent, parsedRow)) {
    throw new DocumentError(DATA_TABLE_INVALID_INPUT_MESSAGE);
  }
  if (parsedCol && containsCoord(resultExtent, parsedCol)) {
    throw new DocumentError(DATA_TABLE_INVALID_INPUT_MESSAGE);
  }

  assertSheetUnlockedForEdit(sheet, resultExtent, unlockedRangesForSheet(basis, sheet.id));
  assertNoPartialCseOverlap(sheet, [resultExtent]);

  requireDocument(
    !sheet.merges.some(merge => extentsOverlap(merge, resultExtent)),
    'Data tables cannot overlap merged cells.',
  );
  requireDocument(
    !basis.document.names.some(
      name => name.isTable && !name.area.invalid && name.area.sheetId === sheet.id && extentsOverlap(name.area, resultExtent),
    ),
    'Data tables cannot overlap a table.',
  );
  requireDocument(
    !(basis.document.pivots ?? []).some(
      pivot => pivot.target.sheetId === sheet.id && pivot.extent && extentsOverlap(pivot.extent, resultExtent),
    ),
    'Data tables cannot overlap a PivotTable.',
  );
  for (const cell of sheet.cells) {
    if (!containsCoord(resultExtent, cell)) continue;
    if (cell.content.kind === 'python' || (cell.spillOwner && cell.spillKind === 'python')) {
      throw new DocumentError('Data tables cannot overlap a Python cell or spill.');
    }
  }

  const source = dataTableSource({
    ...(parsedRow ? { rowInput: parsedRow.address } : {}),
    ...(parsedCol ? { columnInput: parsedCol.address } : {}),
  });

  const edits: CellEdit[] = [
    {
      target: point(sheet.id, resultExtent.row, resultExtent.column),
      content: {
        kind: 'formula',
        source,
        arrayExtent: { rows: resultExtent.rows, columns: resultExtent.columns },
      },
      preserveStyle: true,
      preserveRichText: false,
      resetCache: true,
    },
  ];
  for (let r = resultExtent.row; r < resultExtent.row + resultExtent.rows; r++) {
    for (let c = resultExtent.column; c < resultExtent.column + resultExtent.columns; c++) {
      if (r === resultExtent.row && c === resultExtent.column) continue;
      const existing = findCell(sheet, { row: r, column: c });
      if (existing && (existing.content.kind !== 'blank' || existing.cache !== undefined || existing.spillOwner !== undefined)) {
        edits.push({
          target: point(sheet.id, r, c),
          content: blank,
          preserveStyle: true,
          preserveRichText: false,
          resetCache: true,
        });
      }
    }
  }

  return {
    kind: 'set-cells',
    label: 'Data Table',
    edits,
  };
}

/**
 * Clears the entire data table containing `target` in one undoable command.
 */
export function clearDataTable(basis: WorkbookSnapshot, target: CellReference): SetCellsCommand {
  const sheet = basis.document.sheets.find(s => s.id === target.sheetId);
  requireDocument(sheet, 'Worksheet not found.');
  const anchor = findCseAnchorAt(sheet, target);
  requireDocument(anchor && isDataTableAnchor(anchor), 'Select a cell inside a data table.');
  const extent = dataTableResultExtent(anchor)!;
  assertSheetUnlockedForEdit(sheet, extent, unlockedRangesForSheet(basis, sheet.id));

  const edits: CellEdit[] = [];
  for (let r = extent.row; r < extent.row + extent.rows; r++) {
    for (let c = extent.column; c < extent.column + extent.columns; c++) {
      edits.push({
        target: point(sheet.id, r, c),
        content: blank,
        preserveStyle: true,
        preserveRichText: false,
        resetCache: true,
      });
    }
  }
  return {
    kind: 'set-cells',
    label: 'Clear Data Table',
    edits,
  };
}

export interface ValidatedGoalSeekInputs {
  readonly setCell: CellReference;
  readonly setCellAddress: string;
  readonly targetValue: number;
  readonly changingCell: CellReference;
  readonly changingCellAddress: string;
}

/**
 * Validates `Set cell`, `To value`, and `By changing cell` for Goal Seek.
 * All references must point to single cells on the active sheet.
 */
export function validateGoalSeekInputs(
  basis: WorkbookSnapshot,
  sheetId: string,
  rawSetCell: string,
  rawToValue: string,
  rawChangingCell: string,
): ValidatedGoalSeekInputs {
  const sheet = basis.document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'Worksheet not found.');

  const parsedSet = parseSameSheetInputCell(rawSetCell, sheet);
  if (!parsedSet) {
    throw new DocumentError('Reference is not valid.');
  }
  const setCellDoc = findCell(sheet, parsedSet);
  const isFormulaTarget =
    setCellDoc?.content.kind === 'formula' ||
    (setCellDoc?.spillKind === 'formula' && setCellDoc.spillOwner !== undefined);
  requireDocument(isFormulaTarget, 'Cell must contain a formula.');

  const trimmedTarget = rawToValue.trim();
  const targetValue = trimmedTarget === '' ? NaN : Number(trimmedTarget);
  requireDocument(Number.isFinite(targetValue), 'You must enter a number.');

  const parsedChanging = parseSameSheetInputCell(rawChangingCell, sheet);
  if (!parsedChanging) {
    throw new DocumentError('Reference is not valid.');
  }
  if (parsedChanging.row === parsedSet.row && parsedChanging.column === parsedSet.column) {
    throw new DocumentError('Cell must contain a value.');
  }
  const changingDoc = findCell(sheet, parsedChanging);
  requireDocument(
    !changingDoc || (
      changingDoc.content.kind !== 'formula' &&
      changingDoc.content.kind !== 'python' &&
      changingDoc.spillOwner === undefined
    ),
    'Cell must contain a value.',
  );

  assertSheetUnlockedForEdit(
    sheet,
    { row: parsedChanging.row, column: parsedChanging.column, rows: 1, columns: 1 },
    unlockedRangesForSheet(basis, sheet.id),
  );

  return {
    setCell: point(sheet.id, parsedSet.row, parsedSet.column),
    setCellAddress: parsedSet.address,
    targetValue,
    changingCell: point(sheet.id, parsedChanging.row, parsedChanging.column),
    changingCellAddress: parsedChanging.address,
  };
}

/**
 * Commits a Goal Seek solution to `changingCell` in one undoable command.
 */
export function applyGoalSeek(
  basis: WorkbookSnapshot,
  changingCell: CellReference,
  value: number,
): SetCellsCommand {
  const sheet = basis.document.sheets.find(s => s.id === changingCell.sheetId);
  requireDocument(sheet, 'Worksheet not found.');
  requireDocument(Number.isFinite(value), 'You must enter a number.');
  assertSheetUnlockedForEdit(
    sheet,
    { row: changingCell.row, column: changingCell.column, rows: 1, columns: 1 },
    unlockedRangesForSheet(basis, sheet.id),
  );
  const existing = findCell(sheet, changingCell);
  requireDocument(
    !existing || (
      existing.content.kind !== 'formula' &&
      existing.content.kind !== 'python' &&
      existing.spillOwner === undefined
    ),
    'Cell must contain a value.',
  );
  return {
    kind: 'set-cells',
    label: 'Goal Seek',
    edits: [
      {
        target: changingCell,
        content: { kind: 'number', value },
        preserveStyle: true,
        preserveRichText: false,
        resetCache: true,
      },
    ],
  };
}
