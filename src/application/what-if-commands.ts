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
  SCENARIO_DUPLICATE_NAME_MESSAGE,
  SCENARIO_LOCKED_MESSAGE,
  SCENARIO_NAME_REQUIRED_MESSAGE,
  dataTableResultExtent,
  dataTableSource,
  expandChangingCells,
  isDataTableAnchor,
  isScenarioEditableOnSheet,
  isScenarioVisibleOnSheet,
  parseInputCell,
  resolveScenarioCellLabel,
  scenarioLimits,
  uniqueScenarioName,
  type ScenarioCellValue,
  type SheetScenario,
} from '../core/what-if';
import {
  DocumentError,
  cellKey,
  documentLimits,
  emptySheet,
  findCell,
  resolvedCellStyle,
  type AxisDimension,
  type CellCache,
  type CellContent,
  type CellDocument,
  type CellExtent,
  type CellReference,
  type CellStyle,
  type DocumentId,
  type IdFactory,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import type { PivotTableDocument } from '../core/pivot';
import { evaluateNative, indexNativeInputs, prepareNativeGraph } from '../calculation/native-calculator';
import { PROTECTED_WORKBOOK_MESSAGE } from '../core/protection';
import { materializePivotDocument } from './pivot-commands';
import { ordinalNameKey, requireDocument } from '../core/workbook-validation';
import { checkedSheet, parseEntry, rangeSpanKind, type EditRange } from './editing-commands';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { CellEdit, SetCellsCommand, StructureCommand } from './workbook-session';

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

// ---------------------------------------------------------------------------
// Scenario Manager commands (`addScenario`, `editScenario`, `deleteScenario`, `showScenario`)
// ---------------------------------------------------------------------------

export interface ScenarioInput {
  readonly name: string;
  readonly changingCells: readonly CellExtent[];
  readonly values: readonly ScenarioCellValue[];
  readonly comment?: string | undefined;
  readonly user?: string | undefined;
  readonly locked?: boolean | undefined;
  readonly hidden?: boolean | undefined;
}

function replaceSheet(doc: WorkbookDocument, sheetId: DocumentId, next: SheetDocument): WorkbookDocument {
  return { ...doc, sheets: doc.sheets.map(s => (s.id === sheetId ? next : s)) };
}

function normalizeScenarioInput(
  sheet: SheetDocument,
  input: ScenarioInput,
  excludeId?: DocumentId,
): Omit<SheetScenario, 'id'> {
  const name = input.name.trim();
  requireDocument(name.length > 0, SCENARIO_NAME_REQUIRED_MESSAGE);
  requireDocument(name.length <= scenarioLimits.maxNameLength, 'Scenario name is too long.');
  const key = name.toUpperCase();
  const duplicate = (sheet.scenarios ?? []).some(sc => sc.id !== excludeId && sc.name.trim().toUpperCase() === key);
  requireDocument(!duplicate, SCENARIO_DUPLICATE_NAME_MESSAGE);
  const coords = expandChangingCells(input.changingCells);
  const valueByKey = new Map(input.values.map(v => [`${v.row}:${v.column}`, v]));
  const values: ScenarioCellValue[] = coords.map(coord => {
    const existing = valueByKey.get(`${coord.row}:${coord.column}`);
    return {
      row: coord.row,
      column: coord.column,
      value: existing?.value ?? '',
      ...(existing?.numFmtId !== undefined ? { numFmtId: existing.numFmtId } : {}),
    };
  });
  const comment = input.comment !== undefined ? input.comment.slice(0, scenarioLimits.maxCommentLength) : undefined;
  const user = input.user !== undefined ? input.user.slice(0, scenarioLimits.maxNameLength) : undefined;
  return {
    name,
    changingCells: input.changingCells.map(e => ({ row: e.row, column: e.column, rows: e.rows, columns: e.columns })),
    values,
    ...(comment !== undefined && comment.length > 0 ? { comment } : {}),
    ...(user !== undefined && user.length > 0 ? { user } : {}),
    ...(input.locked !== undefined ? { locked: input.locked } : {}),
    ...(input.hidden !== undefined ? { hidden: input.hidden } : {}),
  };
}

export function addScenario(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  input: ScenarioInput,
  makeId: IdFactory,
): StructureCommand {
  const sheet = basis.document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'Worksheet not found.');
  requireDocument(
    (sheet.scenarios?.length ?? 0) < scenarioLimits.maxScenariosPerSheet,
    `A worksheet can have at most ${scenarioLimits.maxScenariosPerSheet} scenarios.`,
  );
  const normalized = normalizeScenarioInput(sheet, input);
  const scenario: SheetScenario = { id: makeId(), ...normalized };
  const nextScenarios = [...(sheet.scenarios ?? []), scenario];
  const nextSheet: SheetDocument = { ...sheet, scenarios: nextScenarios };
  return {
    kind: 'structure',
    label: 'Add Scenario',
    document: replaceSheet(basis.document, sheetId, nextSheet),
  };
}

export function editScenario(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  scenarioId: DocumentId,
  input: ScenarioInput,
): StructureCommand {
  const sheet = basis.document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'Worksheet not found.');
  const list = sheet.scenarios ?? [];
  const index = list.findIndex(sc => sc.id === scenarioId);
  requireDocument(index >= 0, 'Scenario not found.');
  const existing = list[index]!;
  requireDocument(isScenarioEditableOnSheet(existing, Boolean(sheet.protection?.enabled)), SCENARIO_LOCKED_MESSAGE);
  const normalized = normalizeScenarioInput(sheet, input, scenarioId);
  const nextList = list.map((sc, i) => (i === index ? { id: existing.id, ...normalized } : sc));
  const nextSheet: SheetDocument = { ...sheet, scenarios: nextList };
  return {
    kind: 'structure',
    label: 'Edit Scenario',
    document: replaceSheet(basis.document, sheetId, nextSheet),
  };
}

export function deleteScenario(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  scenarioId: DocumentId,
): StructureCommand {
  const sheet = basis.document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'Worksheet not found.');
  const list = sheet.scenarios ?? [];
  const index = list.findIndex(sc => sc.id === scenarioId);
  requireDocument(index >= 0, 'Scenario not found.');
  requireDocument(isScenarioEditableOnSheet(list[index]!, Boolean(sheet.protection?.enabled)), SCENARIO_LOCKED_MESSAGE);
  const nextList = list.filter((_, i) => i !== index);
  const { scenarios: _old, scenarioCurrent: oldCur, scenarioShow: oldShow, ...rest } = sheet;
  const adjust = (ptr: number | undefined): number | undefined => {
    if (ptr === undefined || nextList.length === 0) return undefined;
    if (ptr === index) return undefined;
    return ptr > index ? ptr - 1 : ptr;
  };
  const nextCur = adjust(oldCur);
  const nextShow = adjust(oldShow);
  const nextSheet: SheetDocument = {
    ...rest,
    ...(nextList.length > 0 ? { scenarios: nextList } : {}),
    ...(nextCur !== undefined ? { scenarioCurrent: nextCur } : {}),
    ...(nextShow !== undefined ? { scenarioShow: nextShow } : {}),
  };
  return {
    kind: 'structure',
    label: 'Delete Scenario',
    document: replaceSheet(basis.document, sheetId, nextSheet),
  };
}

export function showScenario(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  scenarioId: DocumentId,
  makeId: IdFactory,
  locale?: string,
): StructureCommand {
  const sheet = basis.document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'Worksheet not found.');
  const list = sheet.scenarios ?? [];
  const index = list.findIndex(sc => sc.id === scenarioId);
  requireDocument(index >= 0, 'Scenario not found.');
  const scenario = list[index]!;
  const unlocked = unlockedRangesForSheet(basis, sheetId);

  const cellMap = new Map<number, CellDocument>(sheet.cells.map(c => [cellKey(c), c]));
  for (const entry of scenario.values) {
    assertSheetUnlockedForEdit(sheet, { row: entry.row, column: entry.column, rows: 1, columns: 1 }, unlocked);
    const key = cellKey({ row: entry.row, column: entry.column });
    const existing = cellMap.get(key);
    const style = resolvedCellStyle(sheet, { row: entry.row, column: entry.column }, existing);
    const content = parseEntry(entry.value, style, locale, { makeId, existing: existing?.content });
    if (content.kind === 'blank' && !existing?.style && !existing?.spillOwner) {
      cellMap.delete(key);
    } else {
      cellMap.set(key, {
        id: existing?.id ?? makeId(),
        row: entry.row,
        column: entry.column,
        content,
        ...(existing?.style ? { style: existing.style } : {}),
      });
    }
  }
  const nextCells = [...cellMap.values()].sort((a, b) => cellKey(a) - cellKey(b));
  const nextSheet: SheetDocument = {
    ...sheet,
    cells: nextCells,
    scenarioCurrent: index,
    scenarioShow: index,
  };
  return {
    kind: 'structure',
    label: `Show Scenario (${scenario.name})`,
    document: replaceSheet(basis.document, sheetId, nextSheet),
  };
}

// ---------------------------------------------------------------------------
// Scenario Merge & Reports (`mergeScenarios`, `createScenarioSummary`)
// ---------------------------------------------------------------------------

export function mergeScenarios(
  basis: WorkbookSnapshot,
  targetSheetId: DocumentId,
  sourceScenarios: readonly SheetScenario[],
  makeId: IdFactory,
): { readonly command: StructureCommand; readonly mergedCount: number } {
  const targetSheet = basis.document.sheets.find(s => s.id === targetSheetId);
  requireDocument(targetSheet, 'Worksheet not found.');
  requireDocument(!targetSheet.protection?.enabled, 'Cannot merge scenarios while the sheet is protected.');
  if (sourceScenarios.length === 0) {
    return {
      command: { kind: 'structure', label: 'Merge Scenarios', document: basis.document },
      mergedCount: 0,
    };
  }
  const nextScenarios: SheetScenario[] = [...(targetSheet.scenarios ?? [])];
  for (const sc of sourceScenarios) {
    if (nextScenarios.length >= scenarioLimits.maxScenariosPerSheet) {
      throw new DocumentError(`A worksheet can have at most ${scenarioLimits.maxScenariosPerSheet} scenarios.`);
    }
    const name = uniqueScenarioName(nextScenarios, sc.name);
    nextScenarios.push({
      id: makeId(),
      name,
      changingCells: sc.changingCells.map(e => ({ row: e.row, column: e.column, rows: e.rows, columns: e.columns })),
      values: sc.values.map(v => ({
        row: v.row,
        column: v.column,
        value: v.value,
        ...(v.numFmtId !== undefined ? { numFmtId: v.numFmtId } : {}),
      })),
      ...(sc.comment ? { comment: sc.comment } : {}),
      ...(sc.user ? { user: sc.user } : {}),
      ...(sc.locked !== undefined ? { locked: sc.locked } : {}),
      ...(sc.hidden !== undefined ? { hidden: sc.hidden } : {}),
    });
  }
  const nextSheet: SheetDocument = { ...targetSheet, scenarios: nextScenarios };
  return {
    command: {
      kind: 'structure',
      label: 'Merge Scenarios',
      document: replaceSheet(basis.document, targetSheetId, nextSheet),
    },
    mergedCount: sourceScenarios.length,
  };
}

function uniqueSheetName(doc: WorkbookDocument, base: string): string {
  const taken = new Set(doc.sheets.map(s => ordinalNameKey(s.name)));
  if (!taken.has(ordinalNameKey(base))) return base;
  for (let n = 2; n < 10_000; n++) {
    const candidate = `${base} ${n}`;
    if (!taken.has(ordinalNameKey(candidate))) return candidate;
  }
  return base;
}

function cellScalarContent(cell: CellDocument | undefined): CellContent {
  if (!cell) return { kind: 'blank' };
  if (cell.content.kind === 'number' || cell.content.kind === 'text' || cell.content.kind === 'boolean') {
    return cell.content;
  }
  if (cell.cache) {
    if (cell.cache.kind === 'number') return { kind: 'number', value: cell.cache.value };
    if (cell.cache.kind === 'boolean') return { kind: 'boolean', value: cell.cache.value };
    if (cell.cache.kind === 'text') return { kind: 'text', value: cell.cache.value };
    return { kind: 'text', value: cell.cache.value };
  }
  return { kind: 'blank' };
}

function cacheToContent(cache: CellCache | undefined): CellContent {
  if (!cache) return { kind: 'blank' };
  if (cache.kind === 'number') return { kind: 'number', value: cache.value };
  if (cache.kind === 'boolean') return { kind: 'boolean', value: cache.value };
  return { kind: 'text', value: cache.value };
}

function evaluateSheetWithOverlay(
  doc: WorkbookDocument,
  sheet: SheetDocument,
  overrides: readonly ScenarioCellValue[],
  resultCoords: readonly { readonly row: number; readonly column: number }[],
  makeId: IdFactory,
  locale?: string,
): Map<string, CellContent> {
  const inputs = indexNativeInputs(doc);
  const entry = inputs.get(sheet.id)!;
  const cells = new Map(entry.cells);
  for (const ov of overrides) {
    const key = cellKey({ row: ov.row, column: ov.column });
    const existing = cells.get(key);
    const style = resolvedCellStyle(sheet, { row: ov.row, column: ov.column }, existing);
    const content = parseEntry(ov.value, style, locale, { makeId, existing: existing?.content });
    cells.set(key, {
      id: existing?.id ?? `sc-ov:${ov.row}:${ov.column}`,
      row: ov.row,
      column: ov.column,
      content,
      ...(existing?.style ? { style: existing.style } : {}),
    });
  }
  const overlay = new Map(inputs);
  overlay.set(sheet.id, { sheet, cells });
  const graph = prepareNativeGraph(doc);
  const { updates } = evaluateNative(overlay, graph, undefined, locale !== undefined ? { locale } : {});
  const byCoord = new Map<string, CellCache | undefined>();
  for (const u of updates) {
    if (u.target.sheetId === sheet.id) {
      byCoord.set(`${u.target.row}:${u.target.column}`, u.cache);
    }
  }
  const out = new Map<string, CellContent>();
  for (const rc of resultCoords) {
    const k = `${rc.row}:${rc.column}`;
    const cell = cells.get(cellKey(rc));
    if (cell?.content.kind === 'formula') {
      out.set(k, cacheToContent(byCoord.get(k) ?? cell.cache));
    } else {
      out.set(k, cellScalarContent(cell));
    }
  }
  return out;
}

export function inferScenarioResultCells(
  document: WorkbookDocument,
  sheetId: DocumentId,
): readonly CellExtent[] {
  const sheet = document.sheets.find(s => s.id === sheetId);
  if (!sheet) return [];
  const visible = (sheet.scenarios ?? []).filter(sc => isScenarioVisibleOnSheet(sc, Boolean(sheet.protection?.enabled)));
  if (visible.length === 0) return [];

  const changingCoords: { row: number; column: number }[] = [];
  const seenChanging = new Set<string>();
  for (const sc of visible) {
    for (const coord of expandChangingCells(sc.changingCells)) {
      const k = `${coord.row}:${coord.column}`;
      if (!seenChanging.has(k)) {
        seenChanging.add(k);
        changingCoords.push(coord);
      }
    }
  }
  if (changingCoords.length === 0) return [];

  const graph = prepareNativeGraph(document);
  const visited = new Map<string, { target: CellReference; dependents: readonly { readonly id: string; readonly target: CellReference }[] }>();
  const queue: string[] = [];

  for (const node of graph.nodes.values()) {
    if (node.target.sheetId !== sheetId) continue;
    const touchesChanging = changingCoords.some(cc =>
      node.ranges.some(r => r.sheetId === sheetId && cc.row >= r.top && cc.row <= r.bottom && cc.column >= r.left && cc.column <= r.right),
    );
    if (touchesChanging && !visited.has(node.id)) {
      visited.set(node.id, node);
      queue.push(node.id);
    }
  }

  for (let i = 0; i < queue.length; i++) {
    const cur = graph.nodes.get(queue[i]!);
    if (!cur) continue;
    for (const dep of cur.dependents) {
      if (dep.target.sheetId !== sheetId) continue;
      if (!visited.has(dep.id)) {
        visited.set(dep.id, dep);
        queue.push(dep.id);
      }
    }
  }

  if (visited.size === 0) return [];

  const terminals: CellReference[] = [];
  for (const node of visited.values()) {
    const hasSameSheetDep = node.dependents.some(dep => dep.target.sheetId === sheetId && visited.has(dep.id));
    if (!hasSameSheetDep) {
      terminals.push(node.target);
    }
  }
  const selected = terminals.length > 0 ? terminals : [...visited.values()].map(n => n.target);
  selected.sort((a, b) => a.row - b.row || a.column - b.column);
  return selected.map(t => ({ row: t.row, column: t.column, rows: 1, columns: 1 }));
}

export function createScenarioSummary(
  basis: WorkbookSnapshot,
  sourceSheetId: DocumentId,
  resultExtents: readonly CellExtent[],
  reportType: 'summary' | 'pivot',
  makeId: IdFactory,
  locale?: string,
): { readonly command: StructureCommand; readonly sheetId: DocumentId } {
  const doc = basis.document;
  requireDocument(!doc.protection?.lockStructure, PROTECTED_WORKBOOK_MESSAGE);
  requireDocument(doc.sheets.length < documentLimits.sheets, `A workbook may contain at most ${documentLimits.sheets} worksheets.`);
  const sourceIndex = doc.sheets.findIndex(s => s.id === sourceSheetId);
  requireDocument(sourceIndex >= 0, 'Worksheet not found.');
  const sourceSheet = doc.sheets[sourceIndex]!;
  const visible = (sourceSheet.scenarios ?? []).filter(sc => isScenarioVisibleOnSheet(sc, Boolean(sourceSheet.protection?.enabled)));
  requireDocument(visible.length > 0, 'No scenarios are defined on this sheet.');

  const resultCoords = resultExtents.length > 0 ? expandChangingCells(resultExtents) : [];
  const changingCoordsMap = new Map<string, { row: number; column: number }>();
  for (const sc of visible) {
    for (const coord of expandChangingCells(sc.changingCells)) {
      changingCoordsMap.set(`${coord.row}:${coord.column}`, coord);
    }
  }
  const changingCoords = [...changingCoordsMap.values()].sort((a, b) => a.row - b.row || a.column - b.column);

  const newSheetId = makeId();
  const sheetName = uniqueSheetName(doc, reportType === 'pivot' ? 'Scenario PivotTable' : 'Scenario Summary');

  // Evaluate Current Values + each scenario on a detached overlay.
  const currentResults = evaluateSheetWithOverlay(doc, sourceSheet, [], resultCoords, makeId, locale);
  const scenarioResults = visible.map(sc => ({
    scenario: sc,
    valuesByKey: new Map(sc.values.map(v => [`${v.row}:${v.column}`, v.value])),
    results: evaluateSheetWithOverlay(doc, sourceSheet, sc.values, resultCoords, makeId, locale),
  }));

  const makeStyledCell = (row: number, column: number, content: CellContent, style?: CellStyle): CellDocument => ({
    id: makeId(),
    row,
    column,
    content,
    ...(style && Object.keys(style).length > 0 ? { style } : {}),
  });

  if (reportType === 'pivot') {
    const changingLabel = changingCoords.length > 0
      ? changingCoords.map(c => `$${columnLetters(c.column)}$${c.row}`).join(',')
      : 'Scenario';
    const byField = `${changingLabel} by`;
    const sourceColStart = 27; // AA — hidden backing columns so A1 holds only the PivotTable
    const dataCells: CellDocument[] = [];
    dataCells.push(makeStyledCell(1, sourceColStart, { kind: 'text', value: changingLabel }, { bold: true }));
    dataCells.push(makeStyledCell(1, sourceColStart + 1, { kind: 'text', value: byField }, { bold: true }));
    resultCoords.forEach((rc, i) => {
      const addr = `$${columnLetters(rc.column)}$${rc.row}`;
      dataCells.push(makeStyledCell(1, sourceColStart + 2 + i, { kind: 'text', value: `res ${addr}` }, { bold: true }));
    });
    scenarioResults.forEach((sr, rowIdx) => {
      const r = 2 + rowIdx;
      dataCells.push(makeStyledCell(r, sourceColStart, { kind: 'text', value: sr.scenario.name }));
      dataCells.push(makeStyledCell(r, sourceColStart + 1, { kind: 'text', value: sr.scenario.user ?? 'User' }));
      resultCoords.forEach((rc, colIdx) => {
        const content = sr.results.get(`${rc.row}:${rc.column}`) ?? { kind: 'blank' };
        dataCells.push(makeStyledCell(r, sourceColStart + 2 + colIdx, content));
      });
    });

    const dataRowCount = 1 + scenarioResults.length;
    const dataColCount = 2 + Math.max(1, resultCoords.length);
    const hiddenColumns: AxisDimension[] = [];
    for (let col = sourceColStart; col < sourceColStart + dataColCount; col++) {
      hiddenColumns.push({ index: col, hidden: true });
    }
    const pivotSheet: SheetDocument = {
      ...emptySheet(newSheetId, sheetName),
      cells: dataCells,
      columns: hiddenColumns,
    };
    const sheets = [...doc.sheets];
    sheets.splice(sourceIndex, 0, pivotSheet);

    const pivot: PivotTableDocument = {
      id: makeId(),
      name: `ScenarioPivot_${sheetName.replace(/\s+/g, '_')}`,
      source: {
        kind: 'range',
        area: { sheetId: newSheetId, row: 1, column: sourceColStart, rows: dataRowCount, columns: dataColCount },
      },
      target: { sheetId: newSheetId, row: 1, column: 1 },
      filters: [{ fieldName: byField }],
      columns: [],
      rows: [{ fieldName: changingLabel, subtotal: 'automatic' }],
      values: resultCoords.map(rc => {
        const addr = `$${columnLetters(rc.column)}$${rc.row}`;
        const label = resolveScenarioCellLabel(doc, sourceSheet, rc);
        const numFmt = resolvedCellStyle(sourceSheet, rc, findCell(sourceSheet, rc))?.numberFormat;
        return {
          id: makeId(),
          fieldName: `res ${addr}`,
          customName: label,
          aggregation: 'sum' as const,
          ...(numFmt ? { numberFormat: numFmt } : {}),
        };
      }),
      reportLayout: 'compact',
      subtotals: 'top',
      grandTotals: { rows: false, columns: false },
      style: 'PivotStyleMedium9',
      styleOptions: { rowHeaders: true, columnHeaders: false, bandedRows: false, bandedColumns: false },
    };

    const withSheetDoc: WorkbookDocument = {
      ...doc,
      sheets,
      pivots: [...(doc.pivots ?? []), pivot],
    };
    const materialized = materializePivotDocument(withSheetDoc, pivot, makeId);
    return {
      command: { kind: 'structure', label: 'Scenario PivotTable Report', document: materialized },
      sheetId: newSheetId,
    };
  }

  // Standard Scenario Summary worksheet (Excel built-in AutoFormat palette & outline grouping)
  const cells: CellDocument[] = [];
  const summaryRows: AxisDimension[] = [];
  const lastCol = 4 + visible.length;
  const bannerStyle: CellStyle = { fillRgb: '800080', textRgb: 'FFFFFF', bold: true };
  const bannerHeaderStyle: CellStyle = { ...bannerStyle, alignment: 'right' };
  const sectionStyle: CellStyle = { fillRgb: 'C0C0C0', textRgb: '000080', bold: true };
  const sectionPadStyle: CellStyle = { fillRgb: 'C0C0C0' };
  const thinTopBottom = {
    top: { style: 'thin', rgb: '000000' },
    bottom: { style: 'thin', rgb: '000000' },
  } as const;
  const labelStyle: CellStyle = { fillRgb: 'C0C0C0', bold: true, alignment: 'right', borderDetails: thinTopBottom };

  // Row 2: Purple title banner
  cells.push(makeStyledCell(2, 2, { kind: 'text', value: 'Scenario Summary' }, { ...bannerStyle, fontSize: 12 }));
  for (let col = 3; col <= lastCol; col++) {
    cells.push(makeStyledCell(2, col, blank, bannerStyle));
  }
  // Row 3: Purple column header banner
  cells.push(makeStyledCell(3, 2, blank, bannerStyle));
  cells.push(makeStyledCell(3, 3, blank, bannerStyle));
  cells.push(makeStyledCell(3, 4, { kind: 'text', value: 'Current Values:' }, bannerHeaderStyle));
  visible.forEach((sc, i) => {
    cells.push(makeStyledCell(3, 5 + i, { kind: 'text', value: sc.name }, bannerHeaderStyle));
  });

  // Row 4: Collapsed scenario comments row (outline "+" on row 3)
  visible.forEach((sc, i) => {
    if (sc.comment) {
      cells.push(makeStyledCell(4, 5 + i, { kind: 'text', value: sc.comment }));
    }
  });
  summaryRows.push({ index: 4, hidden: true, outlineLevel: 1 });

  // Row 5: Changing Cells section header
  let row = 5;
  cells.push(makeStyledCell(row, 2, { kind: 'text', value: 'Changing Cells:' }, sectionStyle));
  cells.push(makeStyledCell(row, 3, blank, sectionPadStyle));
  row++;

  for (const cc of changingCoords) {
    const label = resolveScenarioCellLabel(doc, sourceSheet, cc);
    const addr = `$${columnLetters(cc.column)}$${cc.row}`;
    const existing = findCell(sourceSheet, cc);
    const numFmt = resolvedCellStyle(sourceSheet, cc, existing)?.numberFormat;
    if (label !== addr) {
      cells.push(makeStyledCell(row, 2, { kind: 'text', value: addr }, labelStyle));
      cells.push(makeStyledCell(row, 3, { kind: 'text', value: label }, labelStyle));
    } else {
      cells.push(makeStyledCell(row, 2, blank, labelStyle));
      cells.push(makeStyledCell(row, 3, { kind: 'text', value: addr }, labelStyle));
    }
    const currentStyle: CellStyle = { ...(numFmt ? { numberFormat: numFmt } : {}), borderDetails: thinTopBottom };
    const scenarioStyle: CellStyle = { fillRgb: 'C0C0C0', ...(numFmt ? { numberFormat: numFmt } : {}), borderDetails: thinTopBottom };
    cells.push(makeStyledCell(row, 4, cellScalarContent(existing), currentStyle));
    scenarioResults.forEach((sr, i) => {
      const raw = sr.valuesByKey.get(`${cc.row}:${cc.column}`);
      const content = raw !== undefined
        ? parseEntry(raw, resolvedCellStyle(sourceSheet, cc, existing), locale, { makeId })
        : cellScalarContent(existing);
      cells.push(makeStyledCell(row, 5 + i, content, scenarioStyle));
    });
    summaryRows.push({ index: row, outlineLevel: 1 });
    row++;
  }

  if (resultCoords.length > 0) {
    cells.push(makeStyledCell(row, 2, { kind: 'text', value: 'Result Cells:' }, sectionStyle));
    cells.push(makeStyledCell(row, 3, blank, sectionPadStyle));
    row++;
    for (const rc of resultCoords) {
      const label = resolveScenarioCellLabel(doc, sourceSheet, rc);
      const addr = `$${columnLetters(rc.column)}$${rc.row}`;
      const numFmt = resolvedCellStyle(sourceSheet, rc, findCell(sourceSheet, rc))?.numberFormat;
      if (label !== addr) {
        cells.push(makeStyledCell(row, 2, { kind: 'text', value: addr }, labelStyle));
        cells.push(makeStyledCell(row, 3, { kind: 'text', value: label }, labelStyle));
      } else {
        cells.push(makeStyledCell(row, 2, blank, labelStyle));
        cells.push(makeStyledCell(row, 3, { kind: 'text', value: addr }, labelStyle));
      }
      const valueStyle: CellStyle = { ...(numFmt ? { numberFormat: numFmt } : {}), borderDetails: thinTopBottom };
      cells.push(makeStyledCell(row, 4, currentResults.get(`${rc.row}:${rc.column}`) ?? blank, valueStyle));
      scenarioResults.forEach((sr, i) => {
        cells.push(makeStyledCell(row, 5 + i, sr.results.get(`${rc.row}:${rc.column}`) ?? blank, valueStyle));
      });
      summaryRows.push({ index: row, outlineLevel: 1 });
      row++;
    }
  }

  cells.push(makeStyledCell(row, 2, {
    kind: 'text',
    value: 'Notes: Current Values column represents values of changing cells at time Scenario Summary Report was created. Changing cells for each scenario are highlighted in gray.',
  }));

  const summaryColumns: AxisDimension[] = [];
  for (let col = 4; col <= lastCol; col++) {
    summaryColumns.push({ index: col, outlineLevel: 1, size: 105 });
  }

  const summarySheet: SheetDocument = {
    ...emptySheet(newSheetId, sheetName),
    cells: cells.sort((a, b) => cellKey(a) - cellKey(b)),
    rows: summaryRows,
    columns: summaryColumns,
    outline: { summaryBelow: false, summaryRight: true },
  };
  const sheets = [...doc.sheets];
  sheets.splice(sourceIndex, 0, summarySheet);
  return {
    command: {
      kind: 'structure',
      label: 'Scenario Summary',
      document: { ...doc, sheets },
    },
    sheetId: newSheetId,
  };
}
