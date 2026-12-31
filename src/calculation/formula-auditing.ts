import type { FormulaSpillResult } from '../application/workbook-protocol';
import type { NumberSeparators } from '../core/formats/cell-format';
import {
  columnLetters,
  parseFormula,
  quoteSheet,
  referenceBox,
  type FormulaExpression,
  type FormulaReference,
  type StructuredReference,
} from '../core/formula-references';
import {
  cellKey,
  documentLimits,
  findCell,
  type CellCache,
  type CellDocument,
  type CellReference,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { lastColumn, lastRow, resolveStructuredReference, resolveWorkbookName } from '../core/workbook-names';
import { ordinalNameKey } from '../core/workbook-validation';
import {
  evaluateFormulaValueAt,
  indexNativeInputs,
  prepareNativeGraph,
  type CalculationOptions,
} from './native-calculator';

export interface AuditArea {
  readonly sheetId: DocumentId;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

export interface AuditArrow {
  readonly id: string;
  readonly kind: 'precedent' | 'dependent' | 'error';
  readonly level: number;
  readonly from: AuditArea;
  readonly to: CellReference;
  readonly crossSheet: boolean;
  readonly isError: boolean;
}

export interface CrossSheetLink {
  readonly sheetId: DocumentId;
  readonly sheetName: string;
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
  readonly addressLabel: string;
}

export interface FormulaErrorEntry {
  readonly target: CellReference;
  readonly sheetName: string;
  readonly address: string;
  readonly formula: string;
  readonly errorCode: string;
  readonly title: string;
  readonly explanation: string;
}

export interface CircularReferenceEntry {
  readonly target: CellReference;
  readonly sheetName: string;
  readonly address: string;
}

export interface WatchEntry {
  readonly id: string;
  readonly sheetId: DocumentId;
  readonly row: number;
  readonly column: number;
}

export interface EvalSegment {
  readonly text: string;
  readonly underline?: boolean;
  readonly italic?: boolean;
}

type EvalConstant = { readonly kind: 'literal'; readonly value: string | number | boolean } | { readonly kind: 'error'; readonly value: string };

type EvalNode =
  | { readonly id: number; readonly kind: 'literal'; readonly value: string | number | boolean }
  | { readonly id: number; readonly kind: 'error'; readonly value: string }
  | { readonly id: number; readonly kind: 'missing' }
  | { readonly id: number; readonly kind: 'array'; readonly rows: readonly (readonly EvalConstant[])[] }
  | { readonly id: number; readonly kind: 'name'; readonly name: string }
  | { readonly id: number; readonly kind: 'reference'; readonly raw: string; readonly reference: FormulaReference }
  | { readonly id: number; readonly kind: 'structured'; readonly raw: string; readonly reference: StructuredReference }
  | { readonly id: number; readonly kind: 'spill'; readonly target: EvalNode }
  | { readonly id: number; readonly kind: 'invoke'; readonly callee: EvalNode; readonly args: readonly EvalNode[] }
  | { readonly id: number; readonly kind: 'union'; readonly parts: readonly EvalNode[] }
  | { readonly id: number; readonly kind: 'unary'; readonly operator: string; readonly value: EvalNode }
  | { readonly id: number; readonly kind: 'binary'; readonly operator: string; readonly left: EvalNode; readonly right: EvalNode }
  | { readonly id: number; readonly kind: 'call'; readonly name: string; readonly args: readonly EvalNode[] }
  | { readonly id: number; readonly kind: 'evaluated'; readonly display: string; readonly evalText: string; readonly cache: CellCache; readonly spill?: FormulaSpillResult };

export interface EvalFrame {
  readonly target: CellReference;
  readonly referenceLabel: string;
  readonly source: string;
  readonly root: EvalNode;
  readonly italicNodeId?: number;
  readonly done: boolean;
}

export interface EvaluationSession {
  readonly frames: readonly EvalFrame[];
  readonly separator: ',' | ';';
  readonly nextId: number;
}

const errorDescriptions: Readonly<Record<string, { readonly title: string; readonly explanation: string }>> = {
  '#DIV/0!': {
    title: 'Divide by Zero Error',
    explanation: 'The formula or function used is dividing by zero or empty cells.',
  },
  '#VALUE!': {
    title: 'Error in Value',
    explanation: 'A value used in the formula is of the wrong data type.',
  },
  '#REF!': {
    title: 'Invalid Cell Reference Error',
    explanation: 'The formula refers to a cell that is not valid or has been deleted.',
  },
  '#NAME?': {
    title: 'Invalid Name Error',
    explanation: 'The formula contains unrecognized text, function name, or defined name.',
  },
  '#NUM!': {
    title: 'Number Error',
    explanation: 'The formula contains invalid numeric values or produces a number outside supported limits.',
  },
  '#N/A': {
    title: 'Value Not Available Error',
    explanation: 'A value is not available to a function or formula.',
  },
  '#NULL!': {
    title: 'Null Error',
    explanation: 'The formula specifies an intersection of two areas that do not intersect.',
  },
  '#SPILL!': {
    title: 'Spill Range Blocked Error',
    explanation: 'The dynamic array formula cannot spill because its output range is obstructed.',
  },
  '#CALC!': {
    title: 'Calculation Error',
    explanation: 'The calculation engine encountered an unsupported array or lambda operation.',
  },
};

const referenceKeepingFunctions = new Set([
  'ROW', 'COLUMN', 'ROWS', 'COLUMNS', 'ISBLANK', 'ISFORMULA', 'FORMULATEXT', 'CELL', 'SHEET', 'SHEETS', 'OFFSET', 'AREAS',
]);

const binaryPrecedence: Readonly<Record<string, number>> = {
  '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1,
  '&': 2,
  '+': 3, '-': 3,
  '*': 4, '/': 4,
  '^': 5,
  ' ': 7,
  ':': 8,
};

function areaKey(area: AuditArea): string {
  return `${area.sheetId}:${area.top}:${area.left}:${area.bottom}:${area.right}`;
}

function refKey(ref: CellReference): string {
  return `${ref.sheetId}:${ref.row}:${ref.column}`;
}

function arrowKey(kind: AuditArrow['kind'], from: AuditArea, to: CellReference): string {
  return `${kind}:${areaKey(from)}->${refKey(to)}`;
}

function makeArrowId(kind: AuditArrow['kind'], level: number, from: AuditArea, to: CellReference): string {
  return `${kind}:${level}:${areaKey(from)}->${refKey(to)}`;
}

export function areaContainsPoint(area: AuditArea, point: CellReference): boolean {
  return (
    area.sheetId === point.sheetId &&
    point.row >= area.top &&
    point.row <= area.bottom &&
    point.column >= area.left &&
    point.column <= area.right
  );
}

export function formatAuditCellAddress(point: Coordinate, absolute = false): string {
  const col = columnLetters(point.column);
  return absolute ? `$${col}$${point.row}` : `${col}${point.row}`;
}

const simpleSheetPattern = /^[\p{L}_][\p{L}\p{N}_.]*$/u;

function formatSheetPrefix(name: string): string {
  return simpleSheetPattern.test(name) ? `${name}!` : quoteSheet(name);
}

export function formatAuditAreaLabel(area: AuditArea, sheetName?: string, absolute = false): string {
  const prefix = sheetName ? formatSheetPrefix(sheetName) : '';
  const start = formatAuditCellAddress({ row: area.top, column: area.left }, absolute);
  if (area.top === area.bottom && area.left === area.right) {
    return `${prefix}${start}`;
  }
  const end = formatAuditCellAddress({ row: area.bottom, column: area.right }, absolute);
  return `${prefix}${start}:${end}`;
}

function cellHasError(cell: CellDocument | undefined): boolean {
  if (!cell) return false;
  if (cell.content.kind === 'formula' && cell.cache?.kind === 'error') return true;
  if ((cell.spillKind === 'formula' || cell.spillKind === 'pivot') && cell.cache?.kind === 'error') return true;
  if (cell.content.kind === 'python' && cell.content.block?.hasResult && cell.content.block.lastValue?.kind === 'error') return true;
  return false;
}

function areaHasError(sheetMap: ReadonlyMap<DocumentId, SheetDocument>, area: AuditArea): boolean {
  const sheet = sheetMap.get(area.sheetId);
  if (!sheet) return false;
  for (const cell of sheet.cells) {
    if (
      cell.row >= area.top &&
      cell.row <= area.bottom &&
      cell.column >= area.left &&
      cell.column <= area.right &&
      cellHasError(cell)
    ) {
      return true;
    }
  }
  return false;
}

function pointHasError(sheetMap: ReadonlyMap<DocumentId, SheetDocument>, point: CellReference): boolean {
  const sheet = sheetMap.get(point.sheetId);
  if (!sheet) return false;
  return cellHasError(findCell(sheet, point));
}

function resolveFormulaReferenceArea(
  document: WorkbookDocument,
  sheetsByName: ReadonlyMap<string, SheetDocument>,
  contextSheet: SheetDocument,
  ref: FormulaReference,
): AuditArea | undefined {
  if (ref.endSheet !== undefined) return undefined;
  const targetSheet = ref.sheet === undefined ? contextSheet : sheetsByName.get(ordinalNameKey(ref.sheet));
  if (!targetSheet) return undefined;
  const bounds = referenceBox(ref);
  if (bounds.bottom > documentLimits.rows || bounds.right > documentLimits.columns) return undefined;
  return { sheetId: targetSheet.id, ...bounds };
}

function collectExpressionPrecedents(
  document: WorkbookDocument,
  sheetsByName: ReadonlyMap<string, SheetDocument>,
  sheetsById: ReadonlyMap<DocumentId, SheetDocument>,
  contextSheet: SheetDocument,
  target: CellReference,
  expression: FormulaExpression,
): AuditArea[] {
  const seen = new Set<string>();
  const areas: AuditArea[] = [];

  function push(area: AuditArea | undefined) {
    if (!area) return;
    const key = areaKey(area);
    if (seen.has(key)) return;
    seen.add(key);
    areas.push(area);
  }

  function walk(expr: FormulaExpression, scope: ReadonlySet<string>) {
    switch (expr.kind) {
      case 'reference':
        push(resolveFormulaReferenceArea(document, sheetsByName, contextSheet, expr.reference));
        break;
      case 'name': {
        if (!scope.has(expr.name.toUpperCase())) {
          const area = resolveWorkbookName(document, expr.name, target.sheetId);
          if (area && !area.invalid) {
            push({
              sheetId: area.sheetId,
              top: area.row,
              left: area.column,
              bottom: lastRow(area),
              right: lastColumn(area),
            });
          }
        }
        break;
      }
      case 'structured': {
        const area = resolveStructuredReference(document, expr.reference, target);
        if (area && !area.invalid) {
          push({
            sheetId: area.sheetId,
            top: area.row,
            left: area.column,
            bottom: lastRow(area),
            right: lastColumn(area),
          });
        }
        break;
      }
      case 'spill': {
        if (expr.target.kind === 'reference') {
          const anchor = resolveFormulaReferenceArea(document, sheetsByName, contextSheet, expr.target.reference);
          if (anchor) {
            if (anchor.top === anchor.bottom && anchor.left === anchor.right) {
              const anchorSheet = sheetsById.get(anchor.sheetId);
              const anchorCell = anchorSheet ? findCell(anchorSheet, { row: anchor.top, column: anchor.left }) : undefined;
              if (anchorCell?.spillExtent) {
                push({
                  sheetId: anchor.sheetId,
                  top: anchor.top,
                  left: anchor.left,
                  bottom: anchor.top + anchorCell.spillExtent.rows - 1,
                  right: anchor.left + anchorCell.spillExtent.columns - 1,
                });
                break;
              }
            }
            push(anchor);
            break;
          }
        }
        walk(expr.target, scope);
        break;
      }
      case 'invoke':
        walk(expr.callee, scope);
        for (const arg of expr.args) walk(arg, scope);
        break;
      case 'union':
        for (const part of expr.parts) walk(part, scope);
        break;
      case 'unary':
        walk(expr.value, scope);
        break;
      case 'binary':
        walk(expr.left, scope);
        walk(expr.right, scope);
        break;
      case 'call': {
        if (expr.name === 'LET') {
          const inner = new Set(scope);
          for (let i = 0; i < expr.args.length - 1; i += 2) {
            if (i + 1 < expr.args.length) walk(expr.args[i + 1]!, inner);
            const nameNode = expr.args[i];
            if (nameNode?.kind === 'name') inner.add(nameNode.name.toUpperCase());
          }
          if (expr.args.length > 0 && expr.args.length % 2 === 1) {
            walk(expr.args.at(-1)!, inner);
          }
          break;
        }
        if (expr.name === 'LAMBDA') {
          const inner = new Set(scope);
          for (let i = 0; i < expr.args.length - 1; i++) {
            const param = expr.args[i];
            if (param?.kind === 'name') inner.add(param.name.toUpperCase());
          }
          if (expr.args.length > 0) walk(expr.args.at(-1)!, inner);
          break;
        }
        for (const arg of expr.args) walk(arg, scope);
        break;
      }
    }
  }

  walk(expression, new Set());
  return areas;
}

/** Returns deduplicated precedent areas referenced directly by `target`'s formula. */
export function directPrecedents(document: WorkbookDocument, target: CellReference): readonly AuditArea[] {
  const sheetsById = new Map(document.sheets.map(s => [s.id, s]));
  const contextSheet = sheetsById.get(target.sheetId);
  if (!contextSheet) return [];
  const cell = findCell(contextSheet, target);
  if (!cell || cell.content.kind !== 'formula') return [];
  let parsed: ReturnType<typeof parseFormula>;
  try {
    parsed = parseFormula(cell.content.source);
  } catch {
    return [];
  }
  const sheetsByName = new Map(document.sheets.map(s => [ordinalNameKey(s.name), s]));
  return collectExpressionPrecedents(document, sheetsByName, sheetsById, contextSheet, target, parsed.expression);
}

/** Returns all formula cells across the workbook whose direct precedents include `target`. */
export function directDependents(document: WorkbookDocument, target: CellReference): readonly CellReference[] {
  const sheetsById = new Map(document.sheets.map(s => [s.id, s]));
  const sheetsByName = new Map(document.sheets.map(s => [ordinalNameKey(s.name), s]));
  const dependents: CellReference[] = [];
  for (const sheet of document.sheets) {
    const formulas = sheet.cells
      .filter(cell => cell.content.kind === 'formula')
      .sort((a, b) => cellKey(a) - cellKey(b));
    for (const cell of formulas) {
      if (cell.content.kind !== 'formula') continue;
      let parsed: ReturnType<typeof parseFormula>;
      try {
        parsed = parseFormula(cell.content.source);
      } catch {
        continue;
      }
      const cellRef: CellReference = { sheetId: sheet.id, row: cell.row, column: cell.column };
      const precedents = collectExpressionPrecedents(document, sheetsByName, sheetsById, sheet, cellRef, parsed.expression);
      if (precedents.some(area => areaContainsPoint(area, target))) {
        dependents.push(cellRef);
      }
    }
  }
  return dependents;
}

/** Advances precedent arrows by one level starting from `active`, or adds level 1 if untraced. */
export function tracePrecedentsStep(
  document: WorkbookDocument,
  active: CellReference,
  existing: readonly AuditArrow[],
): readonly AuditArrow[] {
  const sheetsById = new Map(document.sheets.map(s => [s.id, s]));
  const existingKeys = new Set(existing.map(a => arrowKey(a.kind, a.from, a.to)));
  const precedentArrows = existing.filter(a => a.kind === 'precedent');
  const activeKey = refKey(active);
  const hasRootArrows = precedentArrows.some(a => refKey(a.to) === activeKey);

  const additions: AuditArrow[] = [];
  const pushArrow = (level: number, from: AuditArea, to: CellReference) => {
    const key = arrowKey('precedent', from, to);
    if (existingKeys.has(key)) return;
    existingKeys.add(key);
    const crossSheet = from.sheetId !== to.sheetId;
    const isError = pointHasError(sheetsById, to) || areaHasError(sheetsById, from);
    additions.push({
      id: makeArrowId('precedent', level, from, to),
      kind: 'precedent',
      level,
      from,
      to,
      crossSheet,
      isError,
    });
  };

  if (!hasRootArrows) {
    for (const from of directPrecedents(document, active)) {
      pushArrow(1, from, active);
    }
    return additions.length ? [...existing, ...additions] : existing;
  }

  // BFS backwards from `active` along existing same-sheet precedent arrows to find unexpanded formula frontier.
  const incomingByTo = new Map<string, AuditArrow[]>();
  for (const arrow of precedentArrows) {
    const key = refKey(arrow.to);
    const list = incomingByTo.get(key);
    if (list) list.push(arrow);
    else incomingByTo.set(key, [arrow]);
  }

  const visited = new Set<string>([activeKey]);
  const queue: CellReference[] = [active];
  const frontier = new Map<string, { readonly target: CellReference; readonly level: number }>();

  while (queue.length > 0) {
    const curr = queue.shift()!;
    const arrows = incomingByTo.get(refKey(curr)) ?? [];
    for (const arrow of arrows) {
      if (arrow.crossSheet) continue;
      const sheet = sheetsById.get(arrow.from.sheetId);
      if (!sheet) continue;
      for (const cell of sheet.cells) {
        if (
          cell.content.kind !== 'formula' ||
          cell.row < arrow.from.top ||
          cell.row > arrow.from.bottom ||
          cell.column < arrow.from.left ||
          cell.column > arrow.from.right
        ) {
          continue;
        }
        const cellRef: CellReference = { sheetId: sheet.id, row: cell.row, column: cell.column };
        const key = refKey(cellRef);
        if (visited.has(key)) continue;
        visited.add(key);
        if (incomingByTo.has(key)) {
          queue.push(cellRef);
        } else {
          const nextLevel = arrow.level + 1;
          const prev = frontier.get(key);
          if (!prev || nextLevel > prev.level) {
            frontier.set(key, { target: cellRef, level: nextLevel });
          }
        }
      }
    }
  }

  for (const { target, level } of frontier.values()) {
    for (const from of directPrecedents(document, target)) {
      pushArrow(level, from, target);
    }
  }
  return additions.length ? [...existing, ...additions] : existing;
}

/** Advances dependent arrows by one level starting from `active`, or adds level 1 if untraced. */
export function traceDependentsStep(
  document: WorkbookDocument,
  active: CellReference,
  existing: readonly AuditArrow[],
): readonly AuditArrow[] {
  const sheetsById = new Map(document.sheets.map(s => [s.id, s]));
  const existingKeys = new Set(existing.map(a => arrowKey(a.kind, a.from, a.to)));
  const dependentArrows = existing.filter(a => a.kind === 'dependent');
  const activeKey = refKey(active);
  const isSingleCellFrom = (arrow: AuditArrow, pt: CellReference) =>
    arrow.from.sheetId === pt.sheetId &&
    arrow.from.top === pt.row &&
    arrow.from.bottom === pt.row &&
    arrow.from.left === pt.column &&
    arrow.from.right === pt.column;

  const hasRootArrows = dependentArrows.some(a => isSingleCellFrom(a, active));
  const additions: AuditArrow[] = [];
  const pushArrow = (level: number, origin: CellReference, dep: CellReference) => {
    const from: AuditArea = { sheetId: origin.sheetId, top: origin.row, left: origin.column, bottom: origin.row, right: origin.column };
    const key = arrowKey('dependent', from, dep);
    if (existingKeys.has(key)) return;
    existingKeys.add(key);
    const crossSheet = origin.sheetId !== dep.sheetId;
    const isError = pointHasError(sheetsById, origin) || pointHasError(sheetsById, dep);
    additions.push({
      id: makeArrowId('dependent', level, from, dep),
      kind: 'dependent',
      level,
      from,
      to: dep,
      crossSheet,
      isError,
    });
  };

  if (!hasRootArrows) {
    for (const dep of directDependents(document, active)) {
      pushArrow(1, active, dep);
    }
    return additions.length ? [...existing, ...additions] : existing;
  }

  const outgoingByFrom = new Map<string, AuditArrow[]>();
  for (const arrow of dependentArrows) {
    if (arrow.from.top !== arrow.from.bottom || arrow.from.left !== arrow.from.right) continue;
    const key = `${arrow.from.sheetId}:${arrow.from.top}:${arrow.from.left}`;
    const list = outgoingByFrom.get(key);
    if (list) list.push(arrow);
    else outgoingByFrom.set(key, [arrow]);
  }

  const visited = new Set<string>([activeKey]);
  const queue: CellReference[] = [active];
  const frontier = new Map<string, { readonly origin: CellReference; readonly level: number }>();

  while (queue.length > 0) {
    const curr = queue.shift()!;
    const arrows = outgoingByFrom.get(refKey(curr)) ?? [];
    for (const arrow of arrows) {
      if (arrow.crossSheet) continue;
      const key = refKey(arrow.to);
      if (visited.has(key)) continue;
      visited.add(key);
      if (outgoingByFrom.has(key)) {
        queue.push(arrow.to);
      } else {
        const nextLevel = arrow.level + 1;
        const prev = frontier.get(key);
        if (!prev || nextLevel > prev.level) {
          frontier.set(key, { origin: arrow.to, level: nextLevel });
        }
      }
    }
  }

  for (const { origin, level } of frontier.values()) {
    for (const dep of directDependents(document, origin)) {
      pushArrow(level, origin, dep);
    }
  }
  return additions.length ? [...existing, ...additions] : existing;
}

/** Removes all arrows or peels back the highest level of precedent/dependent arrows. */
export function removeArrows(
  existing: readonly AuditArrow[],
  scope: 'all' | 'precedents' | 'dependents',
): readonly AuditArrow[] {
  if (existing.length === 0) return existing;
  if (scope === 'all') return [];
  const matchesKind = (kind: AuditArrow['kind']) =>
    scope === 'precedents' ? kind === 'precedent' || kind === 'error' : kind === 'dependent';
  let maxLevel = 0;
  for (const arrow of existing) {
    if (matchesKind(arrow.kind) && arrow.level > maxLevel) {
      maxLevel = arrow.level;
    }
  }
  if (maxLevel === 0) return existing;
  return existing.filter(arrow => !(matchesKind(arrow.kind) && arrow.level === maxLevel));
}

export function describeFormulaError(errorCode: string): { readonly title: string; readonly explanation: string } {
  return errorDescriptions[errorCode] ?? {
    title: 'Formula Error',
    explanation: 'The formula evaluated to an error value.',
  };
}

/** Collects all formula cells with cached error values on `sheetId` (or all sheets). */
export function findFormulaErrors(document: WorkbookDocument, sheetId?: DocumentId): readonly FormulaErrorEntry[] {
  const entries: FormulaErrorEntry[] = [];
  for (const sheet of document.sheets) {
    if (sheetId && sheet.id !== sheetId) continue;
    const sorted = [...sheet.cells]
      .filter(cell => cell.content.kind === 'formula' && cell.cache?.kind === 'error')
      .sort((a, b) => cellKey(a) - cellKey(b));
    for (const cell of sorted) {
      if (cell.content.kind !== 'formula' || cell.cache?.kind !== 'error') continue;
      const errorCode = cell.cache.value;
      const meta = describeFormulaError(errorCode);
      entries.push({
        target: { sheetId: sheet.id, row: cell.row, column: cell.column },
        sheetName: sheet.name,
        address: formatAuditCellAddress(cell, true),
        formula: cell.content.source,
        errorCode,
        title: meta.title,
        explanation: meta.explanation,
      });
    }
  }
  return entries;
}

/** Traces upstream error-bearing precedents from `target` back to root error(s). */
export function traceErrorArrows(document: WorkbookDocument, target: CellReference): readonly AuditArrow[] {
  const sheetsById = new Map(document.sheets.map(s => [s.id, s]));
  const targetSheet = sheetsById.get(target.sheetId);
  if (!targetSheet) return [];
  const targetCell = findCell(targetSheet, target);
  if (!targetCell || !cellHasError(targetCell)) return [];

  const arrows: AuditArrow[] = [];
  const seenArrows = new Set<string>();
  const visited = new Set<string>([refKey(target)]);
  const queue: { readonly cell: CellReference; readonly level: number }[] = [{ cell: target, level: 1 }];

  while (queue.length > 0) {
    const { cell, level } = queue.shift()!;
    const precedents = directPrecedents(document, cell);
    const errorPrecedents = precedents.filter(area => areaHasError(sheetsById, area));
    const chosen = errorPrecedents.length > 0 ? errorPrecedents : cell === target ? precedents : [];

    for (const from of chosen) {
      const key = arrowKey('error', from, cell);
      if (!seenArrows.has(key)) {
        seenArrows.add(key);
        arrows.push({
          id: makeArrowId('error', level, from, cell),
          kind: 'error',
          level,
          from,
          to: cell,
          crossSheet: from.sheetId !== cell.sheetId,
          isError: true,
        });
      }
      if (errorPrecedents.length > 0 && from.sheetId === cell.sheetId) {
        const sheet = sheetsById.get(from.sheetId);
        if (!sheet) continue;
        for (const candidate of sheet.cells) {
          if (
            candidate.content.kind === 'formula' &&
            candidate.row >= from.top &&
            candidate.row <= from.bottom &&
            candidate.column >= from.left &&
            candidate.column <= from.right &&
            cellHasError(candidate)
          ) {
            const candidateRef: CellReference = { sheetId: sheet.id, row: candidate.row, column: candidate.column };
            const ck = refKey(candidateRef);
            if (!visited.has(ck)) {
              visited.add(ck);
              queue.push({ cell: candidateRef, level: level + 1 });
            }
          }
        }
      }
    }
  }
  return arrows;
}

/** Lists all cells participating in circular reference cycles across the workbook. */
export function findCircularReferences(document: WorkbookDocument): readonly CircularReferenceEntry[] {
  const graph = prepareNativeGraph(document);
  if (graph.cycles.size === 0) return [];
  const sheetOrder = new Map(document.sheets.map((s, idx) => [s.id, idx]));
  const sheetsById = new Map(document.sheets.map(s => [s.id, s]));
  const entries: CircularReferenceEntry[] = [];
  for (const node of graph.cycles) {
    const sheet = sheetsById.get(node.target.sheetId);
    if (!sheet) continue;
    entries.push({
      target: node.target,
      sheetName: sheet.name,
      address: `${formatSheetPrefix(sheet.name)}${formatAuditCellAddress(node.target, false)}`,
    });
  }
  entries.sort((a, b) => {
    const sheetDiff = (sheetOrder.get(a.target.sheetId) ?? 0) - (sheetOrder.get(b.target.sheetId) ?? 0);
    if (sheetDiff !== 0) return sheetDiff;
    return a.target.row - b.target.row || a.target.column - b.target.column;
  });
  return entries;
}

/** Builds cross-sheet target metadata for any cross-sheet arrow attached to a cell. */
export function resolveCrossSheetLinksForArrow(
  document: WorkbookDocument,
  arrow: AuditArrow,
): readonly CrossSheetLink[] {
  const sheetsById = new Map(document.sheets.map(s => [s.id, s]));
  if (arrow.kind === 'dependent') {
    const sheet = sheetsById.get(arrow.to.sheetId);
    if (!sheet) return [];
    const area: AuditArea = {
      sheetId: sheet.id,
      top: arrow.to.row,
      left: arrow.to.column,
      bottom: arrow.to.row,
      right: arrow.to.column,
    };
    return [{
      ...area,
      sheetName: sheet.name,
      addressLabel: formatAuditAreaLabel(area, sheet.name, false),
    }];
  }
  const sheet = sheetsById.get(arrow.from.sheetId);
  if (!sheet) return [];
  return [{
    ...arrow.from,
    sheetName: sheet.name,
    addressLabel: formatAuditAreaLabel(arrow.from, sheet.name, false),
  }];
}

function escapeStringLiteral(value: string): string {
  return `"${value.replaceAll('"', '""')}"`;
}

function formatScalarLiteral(cache: CellCache): string {
  if (cache.kind === 'error') return cache.value;
  if (cache.kind === 'boolean') return cache.value ? 'TRUE' : 'FALSE';
  if (cache.kind === 'text') return escapeStringLiteral(cache.value);
  return Object.is(cache.value, -0) ? '0' : String(cache.value);
}

function formatEvaluatedResult(
  cache: CellCache,
  spill: FormulaSpillResult | undefined,
  separator: ',' | ';',
): { readonly display: string; readonly evalText: string } {
  if (spill && spill.cells.length > 0 && (spill.rows > 1 || spill.columns > 1)) {
    const colSep = separator;
    const rowSep = ';';
    const formatMatrix = (cs: string) => {
      const rows: string[] = [];
      for (let r = 0; r < spill.rows; r++) {
        const cols: string[] = [];
        for (let c = 0; c < spill.columns; c++) {
          const cellCache = spill.cells[r * spill.columns + c];
          cols.push(cellCache ? formatScalarLiteral(cellCache) : '0');
        }
        rows.push(cols.join(colSep));
      }
      return `{${rows.join(rowSep)}}`;
    };
    return {
      display: formatMatrix(colSep),
      evalText: formatMatrix(','),
    };
  }
  const literal = formatScalarLiteral(cache);
  return { display: literal, evalText: literal };
}

function astToEvalNode(
  expression: FormulaExpression,
  source: string,
  allocId: () => number,
): EvalNode {
  const id = allocId();
  switch (expression.kind) {
    case 'literal':
      return { id, kind: 'literal', value: expression.value };
    case 'error':
      return { id, kind: 'error', value: expression.value };
    case 'missing':
      return { id, kind: 'missing' };
    case 'array':
      return { id, kind: 'array', rows: expression.rows };
    case 'name':
      return { id, kind: 'name', name: expression.name };
    case 'reference':
      return { id, kind: 'reference', raw: source.slice(expression.reference.start, expression.reference.end), reference: expression.reference };
    case 'structured':
      return { id, kind: 'structured', raw: source.slice(expression.reference.start, expression.reference.end), reference: expression.reference };
    case 'spill':
      return { id, kind: 'spill', target: astToEvalNode(expression.target, source, allocId) };
    case 'invoke':
      return {
        id,
        kind: 'invoke',
        callee: astToEvalNode(expression.callee, source, allocId),
        args: expression.args.map(arg => astToEvalNode(arg, source, allocId)),
      };
    case 'union':
      return { id, kind: 'union', parts: expression.parts.map(part => astToEvalNode(part, source, allocId)) };
    case 'unary':
      return { id, kind: 'unary', operator: expression.operator, value: astToEvalNode(expression.value, source, allocId) };
    case 'binary':
      return {
        id,
        kind: 'binary',
        operator: expression.operator,
        left: astToEvalNode(expression.left, source, allocId),
        right: astToEvalNode(expression.right, source, allocId),
      };
    case 'call':
      return {
        id,
        kind: 'call',
        name: expression.name,
        args: expression.args.map(arg => astToEvalNode(arg, source, allocId)),
      };
  }
}

function nodeIsConstant(node: EvalNode): boolean {
  return node.kind === 'literal' || node.kind === 'error' || node.kind === 'missing' || node.kind === 'array' || node.kind === 'evaluated';
}

function constantBoolTruthiness(node: EvalNode): boolean | 'error' | undefined {
  if (node.kind === 'error') return 'error';
  if (node.kind === 'literal') {
    if (typeof node.value === 'boolean') return node.value;
    if (typeof node.value === 'number') return node.value !== 0;
    return undefined;
  }
  if (node.kind === 'evaluated') {
    if (node.cache.kind === 'error') return 'error';
    if (node.cache.kind === 'boolean') return node.cache.value;
    if (node.cache.kind === 'number') return node.cache.value !== 0;
  }
  return undefined;
}

function isErrorNode(node: EvalNode): boolean {
  return node.kind === 'error' || (node.kind === 'evaluated' && node.cache.kind === 'error');
}

function isNaErrorNode(node: EvalNode): boolean {
  return (node.kind === 'error' && node.value === '#N/A') ||
    (node.kind === 'evaluated' && node.cache.kind === 'error' && node.cache.value === '#N/A');
}

function resolveSingleCellTarget(
  document: WorkbookDocument,
  target: CellReference,
  node: EvalNode,
): CellReference | undefined {
  const sheetsById = new Map(document.sheets.map(s => [s.id, s]));
  const sheetsByName = new Map(document.sheets.map(s => [ordinalNameKey(s.name), s]));
  const contextSheet = sheetsById.get(target.sheetId);
  if (!contextSheet) return undefined;

  if (node.kind === 'reference') {
    const area = resolveFormulaReferenceArea(document, sheetsByName, contextSheet, node.reference);
    if (area && area.top === area.bottom && area.left === area.right) {
      return { sheetId: area.sheetId, row: area.top, column: area.left };
    }
    return undefined;
  }
  if (node.kind === 'name') {
    const area = resolveWorkbookName(document, node.name, target.sheetId);
    if (area && !area.invalid && area.rows === 1 && area.columns === 1) {
      return { sheetId: area.sheetId, row: area.row, column: area.column };
    }
    return undefined;
  }
  if (node.kind === 'structured') {
    const area = resolveStructuredReference(document, node.reference, target);
    if (area && !area.invalid && area.rows === 1 && area.columns === 1) {
      return { sheetId: area.sheetId, row: area.row, column: area.column };
    }
    return undefined;
  }
  return undefined;
}

function isMultiCellRangeNode(
  document: WorkbookDocument,
  target: CellReference,
  node: EvalNode,
  scope: ReadonlySet<string>,
): boolean {
  const sheetsById = new Map(document.sheets.map(s => [s.id, s]));
  const sheetsByName = new Map(document.sheets.map(s => [ordinalNameKey(s.name), s]));
  const contextSheet = sheetsById.get(target.sheetId);
  if (!contextSheet) return false;
  if (node.kind === 'reference') {
    const area = resolveFormulaReferenceArea(document, sheetsByName, contextSheet, node.reference);
    return !area || area.top !== area.bottom || area.left !== area.right;
  }
  if (node.kind === 'name') {
    if (scope.has(node.name.toUpperCase())) return true;
    const area = resolveWorkbookName(document, node.name, target.sheetId);
    return !!area && !area.invalid && (area.rows !== 1 || area.columns !== 1);
  }
  if (node.kind === 'structured') {
    const area = resolveStructuredReference(document, node.reference, target);
    return !!area && !area.invalid && (area.rows !== 1 || area.columns !== 1);
  }
  if (node.kind === 'spill' || node.kind === 'union') return true;
  if (node.kind === 'binary' && (node.operator === ':' || node.operator === ' ')) return true;
  return false;
}

function findNextReducibleNode(
  document: WorkbookDocument,
  target: CellReference,
  root: EvalNode,
): EvalNode | undefined {
  function find(
    node: EvalNode,
    preserveRangeArg: boolean,
    preserveRefArg: boolean,
    scope: ReadonlySet<string>,
  ): EvalNode | undefined {
    switch (node.kind) {
      case 'literal':
      case 'error':
      case 'missing':
      case 'array':
      case 'evaluated':
        return undefined;
      case 'reference':
      case 'structured':
        if (preserveRefArg) return undefined;
        if (preserveRangeArg && isMultiCellRangeNode(document, target, node, scope)) return undefined;
        return node;
      case 'name':
        if (scope.has(node.name.toUpperCase())) return undefined;
        if (preserveRefArg) return undefined;
        if (preserveRangeArg && isMultiCellRangeNode(document, target, node, scope)) return undefined;
        return node;
      case 'spill':
        if (preserveRefArg || preserveRangeArg) return undefined;
        return node;
      case 'union':
        if (preserveRangeArg || preserveRefArg) return undefined;
        for (const part of node.parts) {
          const hit = find(part, true, false, scope);
          if (hit) return hit;
        }
        return node;
      case 'unary': {
        const inner = find(node.value, false, false, scope);
        if (inner) return inner;
        // Avoid redundant step if unary '-' is directly on a literal number at the root.
        if (node === root && node.operator === '-' && node.value.kind === 'literal' && typeof node.value.value === 'number') {
          return undefined;
        }
        return node;
      }
      case 'binary': {
        if (node.operator === ':' || node.operator === ' ') {
          if (preserveRangeArg || preserveRefArg) return undefined;
          return node;
        }
        const left = find(node.left, false, false, scope);
        if (left) return left;
        const right = find(node.right, false, false, scope);
        if (right) return right;
        return node;
      }
      case 'invoke': {
        for (const arg of node.args) {
          const hit = find(arg, true, false, scope);
          if (hit) return hit;
        }
        return node;
      }
      case 'call': {
        if (node.name === 'IF' && node.args.length >= 2) {
          const cond = node.args[0]!;
          const condHit = find(cond, false, false, scope);
          if (condHit) return condHit;
          const truth = constantBoolTruthiness(cond);
          if (truth === 'error') return node;
          if (truth === true) {
            const thenHit = find(node.args[1]!, false, false, scope);
            if (thenHit) return thenHit;
          } else if (truth === false && node.args[2]) {
            const elseHit = find(node.args[2]!, false, false, scope);
            if (elseHit) return elseHit;
          }
          return node;
        }
        if ((node.name === 'IFERROR' || node.name === 'IFNA') && node.args.length >= 2) {
          const primary = node.args[0]!;
          const primaryHit = find(primary, false, false, scope);
          if (primaryHit) return primaryHit;
          const shouldFallback = node.name === 'IFERROR' ? isErrorNode(primary) : isNaErrorNode(primary);
          if (shouldFallback) {
            const fbHit = find(node.args[1]!, false, false, scope);
            if (fbHit) return fbHit;
          }
          return node;
        }
        if (node.name === 'LET') {
          const inner = new Set(scope);
          for (let i = 0; i < node.args.length - 1; i += 2) {
            const nameArg = node.args[i];
            const valArg = node.args[i + 1];
            if (valArg) {
              const hit = find(valArg, true, false, inner);
              if (hit) return hit;
            }
            if (nameArg?.kind === 'name') inner.add(nameArg.name.toUpperCase());
          }
          return node;
        }
        if (node.name === 'LAMBDA') {
          return node;
        }
        const keepRef = referenceKeepingFunctions.has(node.name);
        for (let i = 0; i < node.args.length; i++) {
          const argKeepRef = keepRef && i === 0;
          const hit = find(node.args[i]!, true, argKeepRef, scope);
          if (hit) return hit;
        }
        return node;
      }
    }
  }

  return find(root, false, false, new Set());
}

function serializeEvalNode(
  node: EvalNode,
  separator: ',' | ';',
  canonical: boolean,
): string {
  const argSep = canonical ? ',' : separator;
  const colSep = canonical ? ',' : separator;

  function emit(n: EvalNode, parentPrec: number, isRightChild: boolean): string {
    switch (n.kind) {
      case 'literal':
        if (typeof n.value === 'string') return escapeStringLiteral(n.value);
        if (typeof n.value === 'boolean') return n.value ? 'TRUE' : 'FALSE';
        return String(n.value);
      case 'error':
        return n.value;
      case 'missing':
        return '';
      case 'array':
        return `{${n.rows.map(row => row.map(c =>
          c.kind === 'error' ? c.value
            : typeof c.value === 'string' ? escapeStringLiteral(c.value)
              : typeof c.value === 'boolean' ? (c.value ? 'TRUE' : 'FALSE')
                : String(c.value),
        ).join(colSep)).join(';')}}`;
      case 'name':
        return n.name;
      case 'reference':
      case 'structured':
        return n.raw;
      case 'evaluated':
        return canonical ? n.evalText : n.display;
      case 'spill':
        return `${emit(n.target, 9, false)}#`;
      case 'union':
        return `(${n.parts.map(p => emit(p, 0, false)).join(argSep)})`;
      case 'unary': {
        if (n.operator === '%') {
          const inner = emit(n.value, 6, false);
          return parentPrec > 6 ? `(${inner}%)` : `${inner}%`;
        }
        const prec = 6;
        const inner = emit(n.value, prec, false);
        const text = `${n.operator}${inner}`;
        return parentPrec > prec ? `(${text})` : text;
      }
      case 'binary': {
        const prec = binaryPrecedence[n.operator] ?? 1;
        const left = emit(n.left, prec, false);
        const right = emit(n.right, isRightChild ? prec : prec + 1, true);
        const text = n.operator === ' ' ? `${left} ${right}` : `${left}${n.operator}${right}`;
        return parentPrec > prec || (parentPrec === prec && isRightChild) ? `(${text})` : text;
      }
      case 'call':
        return `${n.name}(${n.args.map(a => emit(a, 0, false)).join(argSep)})`;
      case 'invoke':
        return `${emit(n.callee, 9, false)}(${n.args.map(a => emit(a, 0, false)).join(argSep)})`;
    }
  }

  return emit(node, 0, false);
}

function replaceEvalNode(root: EvalNode, targetId: number, replacement: EvalNode): EvalNode {
  if (root.id === targetId) return replacement;
  switch (root.kind) {
    case 'literal':
    case 'error':
    case 'missing':
    case 'array':
    case 'name':
    case 'reference':
    case 'structured':
    case 'evaluated':
      return root;
    case 'spill':
      return { ...root, target: replaceEvalNode(root.target, targetId, replacement) };
    case 'unary':
      return { ...root, value: replaceEvalNode(root.value, targetId, replacement) };
    case 'binary':
      return {
        ...root,
        left: replaceEvalNode(root.left, targetId, replacement),
        right: replaceEvalNode(root.right, targetId, replacement),
      };
    case 'union':
      return { ...root, parts: root.parts.map(p => replaceEvalNode(p, targetId, replacement)) };
    case 'call':
      return { ...root, args: root.args.map(a => replaceEvalNode(a, targetId, replacement)) };
    case 'invoke':
      return {
        ...root,
        callee: replaceEvalNode(root.callee, targetId, replacement),
        args: root.args.map(a => replaceEvalNode(a, targetId, replacement)),
      };
  }
}

function buildFrame(
  document: WorkbookDocument,
  target: CellReference,
  nextIdStart: number,
  separator: ',' | ';',
): { readonly frame: EvalFrame; readonly nextId: number } {
  const sheet = document.sheets.find(s => s.id === target.sheetId);
  const sheetName = sheet?.name ?? 'Sheet1';
  const referenceLabel = `${formatSheetPrefix(sheetName)}${formatAuditCellAddress(target, true)}`;
  const cell = sheet ? findCell(sheet, target) : undefined;
  let nextId = nextIdStart;
  const allocId = () => nextId++;

  if (!cell || cell.content.kind !== 'formula') {
    let cache: CellCache = { kind: 'number', value: 0 };
    if (cell?.content.kind === 'number') cache = { kind: 'number', value: cell.content.value };
    else if (cell?.content.kind === 'text') cache = { kind: 'text', value: cell.content.value };
    else if (cell?.content.kind === 'boolean') cache = { kind: 'boolean', value: cell.content.value };
    else if (cell?.content.kind === 'python' && cell.content.block?.hasResult && cell.content.block.lastValue) {
      cache = cell.content.block.lastValue;
    }
    const { display, evalText } = formatEvaluatedResult(cache, undefined, separator);
    return {
      frame: {
        target,
        referenceLabel,
        source: display,
        root: { id: allocId(), kind: 'evaluated', display, evalText, cache },
        done: true,
      },
      nextId,
    };
  }

  try {
    const parsed = parseFormula(cell.content.source);
    const root = astToEvalNode(parsed.expression, cell.content.source, allocId);
    const done = findNextReducibleNode(document, target, root) === undefined;
    return {
      frame: {
        target,
        referenceLabel,
        source: cell.content.source,
        root,
        done,
      },
      nextId,
    };
  } catch {
    const cache: CellCache = cell.cache ?? { kind: 'error', value: '#VALUE!' };
    const { display, evalText } = formatEvaluatedResult(cache, undefined, separator);
    return {
      frame: {
        target,
        referenceLabel,
        source: cell.content.source,
        root: { id: allocId(), kind: 'evaluated', display, evalText, cache },
        done: true,
      },
      nextId,
    };
  }
}

/** Creates an initial Evaluate Formula session for `target`. */
export function createEvaluationSession(
  document: WorkbookDocument,
  target: CellReference,
  separator: ',' | ';' = ',',
): EvaluationSession {
  const { frame, nextId } = buildFrame(document, target, 1, separator);
  return { frames: [frame], separator, nextId };
}

/** Resets an Evaluate Formula session back to its root target cell. */
export function restartEvaluation(
  document: WorkbookDocument,
  session: EvaluationSession,
): EvaluationSession {
  const rootFrame = session.frames[0];
  if (!rootFrame) return session;
  return createEvaluationSession(document, rootFrame.target, session.separator);
}

/** Renders the active evaluation frame into text segments with underline and italic spans. */
export function renderEvaluationSegments(
  document: WorkbookDocument,
  session: EvaluationSession,
): readonly EvalSegment[] {
  const frame = session.frames.at(-1);
  if (!frame) return [];
  const nextNode = frame.done ? undefined : findNextReducibleNode(document, frame.target, frame.root);
  const underlineId = nextNode?.id;
  const italicId = frame.italicNodeId;
  const argSep = session.separator;
  const colSep = session.separator;

  const segments: EvalSegment[] = [];
  const pushText = (text: string, underline = false, italic = false) => {
    if (!text) return;
    const prev = segments.at(-1);
    if (prev && Boolean(prev.underline) === underline && Boolean(prev.italic) === italic) {
      segments[segments.length - 1] = {
        text: prev.text + text,
        ...(underline ? { underline: true } : {}),
        ...(italic ? { italic: true } : {}),
      };
    } else {
      segments.push({
        text,
        ...(underline ? { underline: true } : {}),
        ...(italic ? { italic: true } : {}),
      });
    }
  };

  function emit(n: EvalNode, parentPrec: number, isRightChild: boolean, u: boolean, it: boolean) {
    const activeU = u || n.id === underlineId;
    const activeIt = it || n.id === italicId;

    switch (n.kind) {
      case 'literal': {
        const text = typeof n.value === 'string'
          ? escapeStringLiteral(n.value)
          : typeof n.value === 'boolean'
            ? (n.value ? 'TRUE' : 'FALSE')
            : String(n.value);
        pushText(text, activeU, activeIt);
        return;
      }
      case 'error':
        pushText(n.value, activeU, activeIt);
        return;
      case 'missing':
        return;
      case 'array': {
        const text = `{${n.rows.map(row => row.map(c =>
          c.kind === 'error' ? c.value
            : typeof c.value === 'string' ? escapeStringLiteral(c.value)
              : typeof c.value === 'boolean' ? (c.value ? 'TRUE' : 'FALSE')
                : String(c.value),
        ).join(colSep)).join(';')}}`;
        pushText(text, activeU, activeIt);
        return;
      }
      case 'name':
        pushText(n.name, activeU, activeIt);
        return;
      case 'reference':
      case 'structured':
        pushText(n.raw, activeU, activeIt);
        return;
      case 'evaluated':
        pushText(n.display, activeU, activeIt);
        return;
      case 'spill':
        emit(n.target, 9, false, activeU, activeIt);
        pushText('#', activeU, activeIt);
        return;
      case 'union':
        pushText('(', activeU, activeIt);
        n.parts.forEach((p, idx) => {
          if (idx > 0) pushText(argSep, activeU, activeIt);
          emit(p, 0, false, activeU, activeIt);
        });
        pushText(')', activeU, activeIt);
        return;
      case 'unary': {
        if (n.operator === '%') {
          const wrap = parentPrec > 6;
          if (wrap) pushText('(', activeU, activeIt);
          emit(n.value, 6, false, activeU, activeIt);
          pushText('%', activeU, activeIt);
          if (wrap) pushText(')', activeU, activeIt);
          return;
        }
        const prec = 6;
        const wrap = parentPrec > prec;
        if (wrap) pushText('(', activeU, activeIt);
        pushText(n.operator, activeU, activeIt);
        emit(n.value, prec, false, activeU, activeIt);
        if (wrap) pushText(')', activeU, activeIt);
        return;
      }
      case 'binary': {
        const prec = binaryPrecedence[n.operator] ?? 1;
        const wrap = parentPrec > prec || (parentPrec === prec && isRightChild);
        if (wrap) pushText('(', activeU, activeIt);
        emit(n.left, prec, false, activeU, activeIt);
        pushText(n.operator, activeU, activeIt);
        emit(n.right, isRightChild ? prec : prec + 1, true, activeU, activeIt);
        if (wrap) pushText(')', activeU, activeIt);
        return;
      }
      case 'call':
        pushText(`${n.name}(`, activeU, activeIt);
        n.args.forEach((a, idx) => {
          if (idx > 0) pushText(argSep, activeU, activeIt);
          emit(a, 0, false, activeU, activeIt);
        });
        pushText(')', activeU, activeIt);
        return;
      case 'invoke':
        emit(n.callee, 9, false, activeU, activeIt);
        pushText('(', activeU, activeIt);
        n.args.forEach((a, idx) => {
          if (idx > 0) pushText(argSep, activeU, activeIt);
          emit(a, 0, false, activeU, activeIt);
        });
        pushText(')', activeU, activeIt);
        return;
    }
  }

  emit(frame.root, 0, false, false, false);
  return segments;
}

/** Evaluates the underlined sub-expression in the active frame by one step. */
export function evaluateNextStep(
  document: WorkbookDocument,
  session: EvaluationSession,
  options?: CalculationOptions,
): EvaluationSession {
  const frame = session.frames.at(-1);
  if (!frame || frame.done) return session;
  const nextNode = findNextReducibleNode(document, frame.target, frame.root);
  if (!nextNode) {
    return {
      ...session,
      frames: [...session.frames.slice(0, -1), { ...frame, done: true }],
    };
  }

  const exprText = serializeEvalNode(nextNode, session.separator, true);
  const sharedInputs = indexNativeInputs(document);
  const evaluated = evaluateFormulaValueAt(document, frame.target, '=' + exprText, options, sharedInputs, true);
  const { display, evalText } = formatEvaluatedResult(evaluated.cache, evaluated.spill, session.separator);
  const newId = session.nextId;
  const replacement: EvalNode = {
    id: newId,
    kind: 'evaluated',
    display,
    evalText,
    cache: evaluated.cache,
    ...(evaluated.spill ? { spill: evaluated.spill } : {}),
  };
  const updatedRoot = replaceEvalNode(frame.root, nextNode.id, replacement);
  const done = nodeIsConstant(updatedRoot) || findNextReducibleNode(document, frame.target, updatedRoot) === undefined;

  return {
    ...session,
    nextId: newId + 1,
    frames: [
      ...session.frames.slice(0, -1),
      {
        ...frame,
        root: updatedRoot,
        italicNodeId: newId,
        done,
      },
    ],
  };
}

/** Returns true when the underlined sub-expression points to a single formula cell that can be stepped into. */
export function canStepIn(document: WorkbookDocument, session: EvaluationSession): boolean {
  const frame = session.frames.at(-1);
  if (!frame || frame.done || session.frames.length >= 32) return false;
  const nextNode = findNextReducibleNode(document, frame.target, frame.root);
  if (!nextNode) return false;
  const resolved = resolveSingleCellTarget(document, frame.target, nextNode);
  if (!resolved) return false;
  const sheet = document.sheets.find(s => s.id === resolved.sheetId);
  const cell = sheet ? findCell(sheet, resolved) : undefined;
  return cell?.content.kind === 'formula';
}

/** Pushes a nested Evaluate Formula frame for the underlined single-cell formula reference. */
export function stepInEvaluation(
  document: WorkbookDocument,
  session: EvaluationSession,
): EvaluationSession {
  const frame = session.frames.at(-1);
  if (!frame || frame.done || session.frames.length >= 32) return session;
  const nextNode = findNextReducibleNode(document, frame.target, frame.root);
  if (!nextNode) return session;
  const resolved = resolveSingleCellTarget(document, frame.target, nextNode);
  if (!resolved) return session;
  const sheet = document.sheets.find(s => s.id === resolved.sheetId);
  const cell = sheet ? findCell(sheet, resolved) : undefined;
  if (!cell || cell.content.kind !== 'formula') return session;

  const built = buildFrame(document, resolved, session.nextId, session.separator);
  return {
    ...session,
    frames: [...session.frames, built.frame],
    nextId: built.nextId,
  };
}

/** Returns true when the active evaluation session has a parent frame to step out to. */
export function canStepOut(session: EvaluationSession): boolean {
  return session.frames.length > 1;
}

/** Finishes evaluating the top frame and substitutes its result into the parent frame. */
export function stepOutEvaluation(
  document: WorkbookDocument,
  session: EvaluationSession,
  options?: CalculationOptions,
): EvaluationSession {
  if (session.frames.length <= 1) return session;
  const topFrame = session.frames.at(-1)!;
  const parentFrame = session.frames.at(-2)!;
  const parentNext = findNextReducibleNode(document, parentFrame.target, parentFrame.root);
  const exprText = serializeEvalNode(topFrame.root, session.separator, true);
  const evaluated = evaluateFormulaValueAt(document, topFrame.target, '=' + exprText, options, undefined, true);
  const { display, evalText } = formatEvaluatedResult(evaluated.cache, evaluated.spill, session.separator);

  const remainingFrames = session.frames.slice(0, -1);
  if (!parentNext) {
    return {
      ...session,
      frames: remainingFrames,
    };
  }

  const newId = session.nextId;
  const replacement: EvalNode = {
    id: newId,
    kind: 'evaluated',
    display,
    evalText,
    cache: evaluated.cache,
    ...(evaluated.spill ? { spill: evaluated.spill } : {}),
  };
  const updatedRoot = replaceEvalNode(parentFrame.root, parentNext.id, replacement);
  const done = nodeIsConstant(updatedRoot) || findNextReducibleNode(document, parentFrame.target, updatedRoot) === undefined;

  return {
    ...session,
    nextId: newId + 1,
    frames: [
      ...remainingFrames.slice(0, -1),
      {
        ...parentFrame,
        root: updatedRoot,
        italicNodeId: newId,
        done,
      },
    ],
  };
}

/** Builds blue tracer arrows connecting cells participating in circular reference cycles. */
export function traceCircularReferenceArrows(document: WorkbookDocument): readonly AuditArrow[] {
  const graph = prepareNativeGraph(document);
  if (graph.cycles.size === 0) return [];
  const cycleNodes = [...graph.cycles];
  const arrows: AuditArrow[] = [];
  const seen = new Set<string>();
  for (const node of cycleNodes) {
    for (const area of directPrecedents(document, node.target)) {
      if (!cycleNodes.some(other => areaContainsPoint(area, other.target))) continue;
      const id = `circular:${area.sheetId}:${area.top}:${area.left}:${area.bottom}:${area.right}->${node.target.sheetId}:${node.target.row}:${node.target.column}`;
      if (seen.has(id)) continue;
      seen.add(id);
      arrows.push({
        id,
        kind: 'precedent',
        level: 1,
        from: area,
        to: node.target,
        crossSheet: area.sheetId !== node.target.sheetId,
        isError: false,
      });
    }
  }
  return arrows;
}

/**
 * Parses a text cell value as a finite plain number using the active separators.
 * Returns `undefined` for blanks, non-numeric strings, or malformed grouping.
 */
export function parseNumberStoredAsText(
  text: string,
  separators: NumberSeparators = { decimal: '.', group: ',' },
): number | undefined {
  const trimmed = text.trim();
  if (!trimmed) return undefined;
  let body = trimmed;
  let sign = '';
  if (body[0] === '+' || body[0] === '-') {
    sign = body[0]!;
    body = body.slice(1);
  }
  if (!body) return undefined;
  let exp = '';
  const expMatch = /[eE]([+-]?\d+)$/u.exec(body);
  if (expMatch) {
    exp = 'e' + expMatch[1]!;
    body = body.slice(0, expMatch.index);
  }
  const dec = separators.decimal;
  const grp = separators.group;
  let intPart = body;
  let fracPart = '';
  let hasDecimal = false;
  if (dec) {
    const decIdx = body.indexOf(dec);
    if (decIdx >= 0) {
      if (body.indexOf(dec, decIdx + dec.length) >= 0) return undefined;
      intPart = body.slice(0, decIdx);
      fracPart = body.slice(decIdx + dec.length);
      hasDecimal = true;
    }
  }
  if (grp) {
    const spaceLikeGroup = grp === ' ' || grp === '\u00a0' || grp === '\u202f';
    const normalizedInt = spaceLikeGroup ? intPart.replace(/[ \u00a0\u202f]/gu, grp) : intPart;
    if (normalizedInt.includes(grp)) {
      const escapedGrp = grp.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&');
      const groupedPattern = new RegExp(`^\\d{1,3}(?:${escapedGrp}\\d{3})+$`, 'u');
      if (!groupedPattern.test(normalizedInt)) return undefined;
      intPart = normalizedInt.split(grp).join('');
    }
  }
  if (intPart && !/^\d+$/u.test(intPart)) return undefined;
  if (fracPart && !/^\d+$/u.test(fracPart)) return undefined;
  if (!intPart && !fracPart) return undefined;
  const canonical = `${sign}${intPart || '0'}${hasDecimal && fracPart ? '.' + fracPart : ''}${exp}`;
  const value = Number(canonical);
  return Number.isFinite(value) ? value : undefined;
}
