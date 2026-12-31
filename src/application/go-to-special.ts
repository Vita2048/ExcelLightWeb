import { directDependents, directPrecedents } from '../calculation/formula-auditing';
import {
  cellKey,
  documentLimits,
  type CellDocument,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';

export type GoToSpecialKind =
  | 'comments'
  | 'constants'
  | 'formulas'
  | 'blanks'
  | 'currentRegion'
  | 'currentArray'
  | 'objects'
  | 'rowDifferences'
  | 'columnDifferences'
  | 'precedents'
  | 'dependents'
  | 'lastCell'
  | 'visibleCells'
  | 'conditionalFormats'
  | 'dataValidation';

export interface GoToSpecialValueFlags {
  readonly numbers: boolean;
  readonly text: boolean;
  readonly logicals: boolean;
  readonly errors: boolean;
}

export interface GoToSpecialOptions {
  readonly kind: GoToSpecialKind;
  readonly valueFlags?: GoToSpecialValueFlags;
  readonly traceScope?: 'direct' | 'all';
  readonly ruleScope?: 'all' | 'same';
}

export interface GoToArea {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

export interface GoToSelectionInput {
  readonly anchor: Coordinate;
  readonly areas: readonly GoToArea[];
}

export type GoToSpecialResult =
  | { readonly kind: 'cells'; readonly areas: readonly GoToArea[]; readonly anchor?: Coordinate }
  | { readonly kind: 'objects' }
  | { readonly kind: 'none' };

export const defaultGoToValueFlags: GoToSpecialValueFlags = {
  numbers: true,
  text: true,
  logicals: true,
  errors: true,
};

function isSingleCellSelection(areas: readonly GoToArea[]): boolean {
  if (areas.length !== 1) return false;
  const a = areas[0]!;
  return a.top === a.bottom && a.left === a.right;
}

function isCellPopulated(cell: CellDocument | undefined): boolean {
  if (!cell) return false;
  if (cell.content.kind !== 'blank') return true;
  if (cell.spillOwner !== undefined) return true;
  if (cell.cache !== undefined) return true;
  return false;
}

function computeUsedBounds(sheet: SheetDocument): GoToArea | undefined {
  let minR = Number.POSITIVE_INFINITY;
  let maxR = 0;
  let minC = Number.POSITIVE_INFINITY;
  let maxC = 0;
  const touch = (r: number, c: number) => {
    if (r < minR) minR = r;
    if (r > maxR) maxR = r;
    if (c < minC) minC = c;
    if (c > maxC) maxC = c;
  };
  for (const cell of sheet.cells) {
    if (isCellPopulated(cell) || cell.style !== undefined) {
      touch(cell.row, cell.column);
    }
  }
  for (const comment of sheet.comments ?? []) {
    touch(comment.row, comment.column);
  }
  for (const m of sheet.merges) {
    touch(m.row, m.column);
    touch(m.row + m.rows - 1, m.column + m.columns - 1);
  }
  if (maxR === 0 || maxC === 0) return undefined;
  return { top: minR, left: minC, bottom: maxR, right: maxC };
}

function areaContains(area: GoToArea, r: number, c: number): boolean {
  return r >= area.top && r <= area.bottom && c >= area.left && c <= area.right;
}

function inAnyArea(areas: readonly GoToArea[], r: number, c: number): boolean {
  for (const a of areas) {
    if (areaContains(a, r, c)) return true;
  }
  return false;
}

function clampArea(area: GoToArea): GoToArea {
  return {
    top: Math.max(1, Math.min(documentLimits.rows, area.top)),
    left: Math.max(1, Math.min(documentLimits.columns, area.left)),
    bottom: Math.max(1, Math.min(documentLimits.rows, area.bottom)),
    right: Math.max(1, Math.min(documentLimits.columns, area.right)),
  };
}

/** Coalesce a set of 1-based coordinates into minimal rectangular areas (row runs merged vertically). */
export function coalesceCoordsToAreas(coords: readonly Coordinate[]): GoToArea[] {
  if (coords.length === 0) return [];
  const byRow = new Map<number, number[]>();
  const seen = new Set<number>();
  for (const pt of coords) {
    const k = cellKey(pt);
    if (seen.has(k)) continue;
    seen.add(k);
    let cols = byRow.get(pt.row);
    if (!cols) {
      cols = [];
      byRow.set(pt.row, cols);
    }
    cols.push(pt.column);
  }
  const sortedRows = [...byRow.keys()].sort((a, b) => a - b);
  interface ActiveRun {
    top: number;
    bottom: number;
    left: number;
    right: number;
  }
  const finished: GoToArea[] = [];
  let active = new Map<string, ActiveRun>();

  for (const row of sortedRows) {
    const cols = byRow.get(row)!.sort((a, b) => a - b);
    const runs: [number, number][] = [];
    let start = cols[0]!;
    let end = start;
    for (let i = 1; i < cols.length; i++) {
      const c = cols[i]!;
      if (c === end + 1) end = c;
      else {
        runs.push([start, end]);
        start = c;
        end = c;
      }
    }
    runs.push([start, end]);

    const nextActive = new Map<string, ActiveRun>();
    for (const [l, r] of runs) {
      const key = `${l}:${r}`;
      const prev = active.get(key);
      if (prev && prev.bottom === row - 1) {
        nextActive.set(key, { top: prev.top, bottom: row, left: l, right: r });
        active.delete(key);
      } else {
        nextActive.set(key, { top: row, bottom: row, left: l, right: r });
      }
    }
    for (const leftover of active.values()) {
      finished.push(leftover);
    }
    active = nextActive;
  }
  for (const rem of active.values()) finished.push(rem);
  finished.sort((a, b) => a.top - b.top || a.left - b.left);
  return finished;
}

function matchesConstantFlags(cell: CellDocument, flags: GoToSpecialValueFlags): boolean {
  switch (cell.content.kind) {
    case 'number': return flags.numbers;
    case 'text': return flags.text;
    case 'boolean': return flags.logicals;
    default: return false;
  }
}

function matchesFormulaFlags(cell: CellDocument, flags: GoToSpecialValueFlags): boolean {
  if (cell.content.kind !== 'formula') return false;
  if (!cell.cache) {
    return flags.numbers || (flags.numbers && flags.text && flags.logicals && flags.errors);
  }
  switch (cell.cache.kind) {
    case 'number': return flags.numbers;
    case 'text': return flags.text;
    case 'boolean': return flags.logicals;
    case 'error': return flags.errors;
  }
}

function cellComparisonKey(cell: CellDocument | undefined): string {
  if (!cell) return 'blank';
  switch (cell.content.kind) {
    case 'blank': return 'blank';
    case 'number': return `n:${cell.content.value}`;
    case 'text': return `t:${cell.content.value}`;
    case 'boolean': return `b:${cell.content.value ? 1 : 0}`;
    case 'formula': return `f:${cell.content.source.trim().toLowerCase()}`;
    case 'python': return `p:${cell.content.source.trim()}`;
  }
}

function areasSignature(areas: readonly { readonly row: number; readonly column: number; readonly rows: number; readonly columns: number }[]): string {
  return areas.map(a => `${a.row}:${a.column}:${a.rows}:${a.columns}`).sort().join('|');
}

function expandRangesToCoords(
  ranges: readonly { readonly row: number; readonly column: number; readonly rows: number; readonly columns: number }[],
  scopeAreas: readonly GoToArea[] | undefined,
): Coordinate[] {
  const out: Coordinate[] = [];
  for (const r of ranges) {
    const rArea: GoToArea = {
      top: r.row,
      left: r.column,
      bottom: r.row + r.rows - 1,
      right: r.column + r.columns - 1,
    };
    const targets = scopeAreas ?? [rArea];
    for (const s of targets) {
      const top = Math.max(rArea.top, s.top);
      const bottom = Math.min(rArea.bottom, s.bottom);
      const left = Math.max(rArea.left, s.left);
      const right = Math.min(rArea.right, s.right);
      if (top > bottom || left > right) continue;
      for (let row = top; row <= bottom; row++) {
        for (let column = left; column <= right; column++) {
          out.push({ row, column });
        }
      }
    }
  }
  return out;
}

export function resolveGoToSpecial(
  document: WorkbookDocument,
  sheetId: DocumentId,
  selection: GoToSelectionInput,
  options: GoToSpecialOptions,
): GoToSpecialResult {
  const sheet = document.sheets.find(s => s.id === sheetId);
  if (!sheet) return { kind: 'none' };

  const flags = options.valueFlags ?? defaultGoToValueFlags;
  const scopeIsWholeSheet = isSingleCellSelection(selection.areas);
  const byKey = new Map<number, CellDocument>();
  for (const cell of sheet.cells) byKey.set(cellKey(cell), cell);

  const scopeAreas = scopeIsWholeSheet ? undefined : selection.areas.map(clampArea);

  switch (options.kind) {
    case 'comments': {
      const coords = (sheet.comments ?? [])
        .filter(c => !scopeAreas || inAnyArea(scopeAreas, c.row, c.column))
        .map(c => ({ row: c.row, column: c.column }));
      const areas = coalesceCoordsToAreas(coords);
      return areas.length > 0 ? { kind: 'cells', areas } : { kind: 'none' };
    }

    case 'constants': {
      const coords: Coordinate[] = [];
      for (const cell of sheet.cells) {
        if (scopeAreas && !inAnyArea(scopeAreas, cell.row, cell.column)) continue;
        if (matchesConstantFlags(cell, flags)) coords.push({ row: cell.row, column: cell.column });
      }
      const areas = coalesceCoordsToAreas(coords);
      return areas.length > 0 ? { kind: 'cells', areas } : { kind: 'none' };
    }

    case 'formulas': {
      const coords: Coordinate[] = [];
      for (const cell of sheet.cells) {
        if (scopeAreas && !inAnyArea(scopeAreas, cell.row, cell.column)) continue;
        if (matchesFormulaFlags(cell, flags)) coords.push({ row: cell.row, column: cell.column });
      }
      const areas = coalesceCoordsToAreas(coords);
      return areas.length > 0 ? { kind: 'cells', areas } : { kind: 'none' };
    }

    case 'blanks': {
      const targets = scopeAreas ?? (() => {
        const used = computeUsedBounds(sheet);
        return used ? [used] : [];
      })();
      const coords: Coordinate[] = [];
      for (const a of targets) {
        if ((a.bottom - a.top + 1) * (a.right - a.left + 1) > 250_000) continue;
        for (let r = a.top; r <= a.bottom; r++) {
          for (let c = a.left; c <= a.right; c++) {
            const cell = byKey.get(cellKey({ row: r, column: c }));
            if (!isCellPopulated(cell)) coords.push({ row: r, column: c });
          }
        }
      }
      const areas = coalesceCoordsToAreas(coords);
      return areas.length > 0 ? { kind: 'cells', areas } : { kind: 'none' };
    }

    case 'currentRegion': {
      const start = selection.anchor;
      const hasData = (r: number, c: number) =>
        r >= 1 && r <= documentLimits.rows && c >= 1 && c <= documentLimits.columns &&
        isCellPopulated(byKey.get(cellKey({ row: r, column: c })));
      if (!hasData(start.row, start.column)) {
        return { kind: 'cells', areas: [{ top: start.row, left: start.column, bottom: start.row, right: start.column }], anchor: start };
      }
      const visited = new Set<number>();
      const queue: Coordinate[] = [start];
      visited.add(cellKey(start));
      let minR = start.row;
      let maxR = start.row;
      let minC = start.column;
      let maxC = start.column;
      while (queue.length > 0) {
        const cur = queue.shift()!;
        if (cur.row < minR) minR = cur.row;
        if (cur.row > maxR) maxR = cur.row;
        if (cur.column < minC) minC = cur.column;
        if (cur.column > maxC) maxC = cur.column;
        for (let dr = -1; dr <= 1; dr++) {
          for (let dc = -1; dc <= 1; dc++) {
            if (dr === 0 && dc === 0) continue;
            const nr = cur.row + dr;
            const nc = cur.column + dc;
            if (!hasData(nr, nc)) continue;
            const k = cellKey({ row: nr, column: nc });
            if (visited.has(k)) continue;
            visited.add(k);
            queue.push({ row: nr, column: nc });
          }
        }
      }
      return { kind: 'cells', areas: [{ top: minR, left: minC, bottom: maxR, right: maxC }], anchor: start };
    }

    case 'currentArray': {
      const anchor = selection.anchor;
      for (const c of sheet.cells) {
        if (c.content.kind === 'formula' && c.content.arrayExtent) {
          const a: GoToArea = {
            top: c.row,
            left: c.column,
            bottom: c.row + c.content.arrayExtent.rows - 1,
            right: c.column + c.content.arrayExtent.columns - 1,
          };
          if (areaContains(a, anchor.row, anchor.column)) {
            return { kind: 'cells', areas: [a], anchor: { row: a.top, column: a.left } };
          }
        }
      }
      const cell = byKey.get(cellKey(anchor));
      const ownerId = cell?.spillKind === 'formula' ? cell.spillOwner : undefined;
      if (ownerId) {
        const coords = sheet.cells
          .filter(c => c.spillKind === 'formula' && c.spillOwner === ownerId)
          .map(c => ({ row: c.row, column: c.column }));
        const areas = coalesceCoordsToAreas(coords);
        if (areas.length > 0) return { kind: 'cells', areas };
      }
      return { kind: 'none' };
    }

    case 'objects': {
      const hasDrawings = (document.drawings ?? []).some(d => d.placement.sheetId === sheetId && !d.hidden);
      const hasCharts = (document.charts ?? []).some(c => c.placement.sheetId === sheetId);
      const hasInk = (sheet.inkStrokes ?? []).length > 0;
      const hasSlicers = (document.slicers ?? []).some(s => s.sheetId === sheetId);
      const hasTimelines = (document.timelines ?? []).some(t => t.sheetId === sheetId);
      return (hasDrawings || hasCharts || hasInk || hasSlicers || hasTimelines) ? { kind: 'objects' } : { kind: 'none' };
    }

    case 'rowDifferences': {
      const anchorCol = selection.anchor.column;
      const coords: Coordinate[] = [];
      for (const a of selection.areas) {
        for (let r = a.top; r <= a.bottom; r++) {
          const refKey = cellComparisonKey(byKey.get(cellKey({ row: r, column: anchorCol })));
          for (let c = a.left; c <= a.right; c++) {
            if (c === anchorCol) continue;
            const curKey = cellComparisonKey(byKey.get(cellKey({ row: r, column: c })));
            if (curKey !== refKey) coords.push({ row: r, column: c });
          }
        }
      }
      const areas = coalesceCoordsToAreas(coords);
      return areas.length > 0 ? { kind: 'cells', areas } : { kind: 'none' };
    }

    case 'columnDifferences': {
      const anchorRow = selection.anchor.row;
      const coords: Coordinate[] = [];
      for (const a of selection.areas) {
        for (let c = a.left; c <= a.right; c++) {
          const refKey = cellComparisonKey(byKey.get(cellKey({ row: anchorRow, column: c })));
          for (let r = a.top; r <= a.bottom; r++) {
            if (r === anchorRow) continue;
            const curKey = cellComparisonKey(byKey.get(cellKey({ row: r, column: c })));
            if (curKey !== refKey) coords.push({ row: r, column: c });
          }
        }
      }
      const areas = coalesceCoordsToAreas(coords);
      return areas.length > 0 ? { kind: 'cells', areas } : { kind: 'none' };
    }

    case 'precedents':
    case 'dependents': {
      const allLevels = options.traceScope === 'all';
      const seeds: Coordinate[] = [];
      if (scopeIsWholeSheet) {
        seeds.push(selection.anchor);
      } else {
        for (const a of selection.areas) {
          for (let r = a.top; r <= a.bottom; r++) {
            for (let c = a.left; c <= a.right; c++) seeds.push({ row: r, column: c });
          }
        }
      }
      const visitedKeys = new Set<string>();
      const resultAreas: GoToArea[] = [];
      const queue = seeds.map(s => ({ sheetId, row: s.row, column: s.column }));
      for (const q of queue) visitedKeys.add(`${q.sheetId}:${q.row}:${q.column}`);

      let guard = 0;
      while (queue.length > 0 && guard < 2000) {
        guard++;
        const cur = queue.shift()!;
        if (options.kind === 'precedents') {
          const precs = directPrecedents(document, cur);
          for (const p of precs) {
            if (p.sheetId === sheetId) {
              resultAreas.push({
                top: p.top,
                left: p.left,
                bottom: p.bottom,
                right: p.right,
              });
            }
            if (allLevels && (p.bottom - p.top + 1) * (p.right - p.left + 1) <= 500) {
              for (let r = p.top; r <= p.bottom; r++) {
                for (let c = p.left; c <= p.right; c++) {
                  const k = `${p.sheetId}:${r}:${c}`;
                  if (!visitedKeys.has(k)) {
                    visitedKeys.add(k);
                    queue.push({ sheetId: p.sheetId, row: r, column: c });
                  }
                }
              }
            }
          }
        } else {
          const deps = directDependents(document, cur);
          for (const d of deps) {
            if (d.sheetId === sheetId) {
              resultAreas.push({ top: d.row, left: d.column, bottom: d.row, right: d.column });
            }
            if (allLevels) {
              const k = `${d.sheetId}:${d.row}:${d.column}`;
              if (!visitedKeys.has(k)) {
                visitedKeys.add(k);
                queue.push(d);
              }
            }
          }
        }
      }
      if (resultAreas.length === 0) return { kind: 'none' };
      const dedup = new Map<string, GoToArea>();
      for (const a of resultAreas) dedup.set(`${a.top}:${a.left}:${a.bottom}:${a.right}`, a);
      const areas = [...dedup.values()].sort((a, b) => a.top - b.top || a.left - b.left);
      return { kind: 'cells', areas };
    }

    case 'lastCell': {
      const used = computeUsedBounds(sheet);
      if (!used) return { kind: 'cells', areas: [{ top: 1, left: 1, bottom: 1, right: 1 }], anchor: { row: 1, column: 1 } };
      return {
        kind: 'cells',
        areas: [{ top: used.bottom, left: used.right, bottom: used.bottom, right: used.right }],
        anchor: { row: used.bottom, column: used.right },
      };
    }

    case 'visibleCells': {
      const hiddenRows = new Set(sheet.rows.filter(r => r.hidden).map(r => r.index));
      const hiddenCols = new Set(sheet.columns.filter(c => c.hidden).map(c => c.index));
      const coords: Coordinate[] = [];
      for (const rawArea of selection.areas) {
        const a = clampArea(rawArea);
        if ((a.bottom - a.top + 1) * (a.right - a.left + 1) > 250_000) {
          // If no hidden tracks overlap this huge area, keep the rectangle directly.
          const hasHiddenR = [...hiddenRows].some(r => r >= a.top && r <= a.bottom);
          const hasHiddenC = [...hiddenCols].some(c => c >= a.left && c <= a.right);
          if (!hasHiddenR && !hasHiddenC) return { kind: 'cells', areas: selection.areas };
          continue;
        }
        for (let r = a.top; r <= a.bottom; r++) {
          if (hiddenRows.has(r)) continue;
          for (let c = a.left; c <= a.right; c++) {
            if (hiddenCols.has(c)) continue;
            coords.push({ row: r, column: c });
          }
        }
      }
      const areas = coalesceCoordsToAreas(coords);
      return areas.length > 0 ? { kind: 'cells', areas } : { kind: 'none' };
    }

    case 'conditionalFormats': {
      const rules = sheet.conditionalFormats ?? [];
      if (rules.length === 0) return { kind: 'none' };
      const anchor = selection.anchor;
      const matching = options.ruleScope === 'same'
        ? (() => {
          const anchorRules = rules.filter(rule => rule.appliesTo.some(a =>
            anchor.row >= a.row && anchor.row < a.row + a.rows &&
            anchor.column >= a.column && anchor.column < a.column + a.columns,
          ));
          if (anchorRules.length === 0) return [];
          const sigs = new Set(anchorRules.map(r => `${r.kind}:${areasSignature(r.appliesTo)}`));
          return rules.filter(r => sigs.has(`${r.kind}:${areasSignature(r.appliesTo)}`));
        })()
        : rules;
      const coords = matching.flatMap(rule => expandRangesToCoords(rule.appliesTo, scopeAreas));
      const areas = coalesceCoordsToAreas(coords);
      return areas.length > 0 ? { kind: 'cells', areas } : { kind: 'none' };
    }

    case 'dataValidation': {
      const rules = sheet.dataValidations ?? [];
      if (rules.length === 0) return { kind: 'none' };
      const anchor = selection.anchor;
      const matching = options.ruleScope === 'same'
        ? (() => {
          const anchorRule = rules.find(rule => rule.sqref.some(a =>
            anchor.row >= a.row && anchor.row < a.row + a.rows &&
            anchor.column >= a.column && anchor.column < a.column + a.columns,
          ));
          if (!anchorRule) return [];
          const sig = `${anchorRule.type}:${anchorRule.operator ?? ''}:${anchorRule.formula1 ?? ''}:${anchorRule.formula2 ?? ''}`;
          return rules.filter(r => `${r.type}:${r.operator ?? ''}:${r.formula1 ?? ''}:${r.formula2 ?? ''}` === sig);
        })()
        : rules;
      const coords = matching.flatMap(rule => expandRangesToCoords(rule.sqref, scopeAreas));
      const areas = coalesceCoordsToAreas(coords);
      return areas.length > 0 ? { kind: 'cells', areas } : { kind: 'none' };
    }
  }
}
