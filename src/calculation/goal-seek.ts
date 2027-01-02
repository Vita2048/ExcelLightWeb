/**
 * Pure incremental Goal Seek solver (`Data → Forecast → What-If Analysis → Goal Seek...`).
 *
 * Evaluates candidate values for `changingCell` on a detached cell-index overlay over
 * `native-calculator.ts` so authored workbook state is never mutated until the user
 * confirms `OK` via `applyGoalSeek`. Zero React/DOM imports.
 */
import {
  cellKey,
  findReferencedCell,
  type CellDocument,
  type CellReference,
  type WorkbookDocument,
} from '../core/workbook';
import {
  evaluateNative,
  indexNativeInputs,
  prepareNativeGraph,
  type CalculationOptions,
  type NativeInputs,
} from './native-calculator';

export const GOAL_SEEK_DEFAULT_MAX_ITERATIONS = 100;
export const GOAL_SEEK_DEFAULT_MAX_CHANGE = 0.001;

export interface GoalSeekRequest {
  readonly setCell: CellReference;
  readonly targetValue: number;
  readonly changingCell: CellReference;
  readonly maxIterations?: number;
  readonly maxChange?: number;
}

export type GoalSeekStatus = 'running' | 'found' | 'no-solution' | 'error';

export type GoalSeekReason =
  | 'converged'
  | 'max-iterations'
  | 'independent'
  | 'formula-error'
  | 'non-numeric';

export interface GoalSeekState {
  readonly status: GoalSeekStatus;
  readonly iteration: number;
  readonly maxIterations: number;
  readonly targetValue: number;
  readonly currentX: number;
  readonly currentValue: number | null;
  readonly error?: string;
  readonly reason?: GoalSeekReason;
}

type NativeGraph = ReturnType<typeof prepareNativeGraph>;
type FormulaNode = NativeGraph['order'][number];

interface EvalResult {
  readonly ok: true;
  readonly value: number;
}
interface EvalFailure {
  readonly ok: false;
  readonly reason: 'formula-error' | 'non-numeric';
  readonly error: string;
}

interface InternalContext {
  readonly inputs: NativeInputs;
  readonly graph: NativeGraph;
  readonly options: CalculationOptions;
  readonly changingCell: CellReference;
  readonly changingCellId: string | undefined;
  readonly changingCellStyle: CellDocument['style'] | undefined;
  readonly setCell: CellReference;
  readonly anchorCell: CellDocument;
  readonly closure: ReadonlySet<FormulaNode>;
  readonly maxChange: number;
  readonly maxIterations: number;
  readonly targetValue: number;
}

interface Bracket {
  readonly xLo: number;
  readonly gLo: number;
  readonly xHi: number;
  readonly gHi: number;
}

export interface GoalSeekSession {
  readonly state: GoalSeekState;
  readonly _ctx: InternalContext;
  readonly _prevX: number | undefined;
  readonly _prevG: number | undefined;
  readonly _lastX: number;
  readonly _lastG: number | undefined;
  readonly _bestX: number;
  readonly _bestValue: number | null;
  readonly _bestAbsG: number;
  readonly _bracket: Bracket | undefined;
  readonly _probeIndex: number;
  readonly _x0: number;
}

const probeOffsets = [1, -1, 10, -10, 100, -100, 1000, -1000, 1e4, -1e4, 1e6, -1e6];

function evalAt(ctx: InternalContext, x: number): EvalResult | EvalFailure {
  const sheetEntry = ctx.inputs.get(ctx.changingCell.sheetId);
  if (!sheetEntry) {
    return { ok: false, reason: 'formula-error', error: '#REF!' };
  }
  const cells = new Map(sheetEntry.cells);
  cells.set(cellKey(ctx.changingCell), {
    id: ctx.changingCellId ?? `goal-seek:${ctx.changingCell.row}:${ctx.changingCell.column}`,
    row: ctx.changingCell.row,
    column: ctx.changingCell.column,
    content: { kind: 'number', value: x },
    ...(ctx.changingCellStyle ? { style: ctx.changingCellStyle } : {}),
  });
  const overlay = new Map(ctx.inputs);
  overlay.set(ctx.changingCell.sheetId, { sheet: sheetEntry.sheet, cells });

  const { updates } = evaluateNative(overlay, ctx.graph, ctx.closure, ctx.options);
  const update = updates.find(
    u =>
      u.target.sheetId === ctx.setCell.sheetId &&
      u.target.row === ctx.anchorCell.row &&
      u.target.column === ctx.anchorCell.column,
  );
  if (!update) {
    return { ok: false, reason: 'formula-error', error: '#REF!' };
  }

  let cache = update.cache;
  if (ctx.setCell.row !== ctx.anchorCell.row || ctx.setCell.column !== ctx.anchorCell.column) {
    const spill = update.spill;
    if (!spill) return { ok: false, reason: 'formula-error', error: '#REF!' };
    const r = ctx.setCell.row - ctx.anchorCell.row;
    const c = ctx.setCell.column - ctx.anchorCell.column;
    if (r < 0 || r >= spill.rows || c < 0 || c >= spill.columns) {
      return { ok: false, reason: 'formula-error', error: '#REF!' };
    }
    cache = spill.cells[r * spill.columns + c] ?? undefined;
  }

  if (!cache) return { ok: true, value: 0 };
  if (cache.kind === 'error') {
    return { ok: false, reason: 'formula-error', error: cache.value };
  }
  if (cache.kind === 'number') {
    if (!Number.isFinite(cache.value)) {
      return { ok: false, reason: 'formula-error', error: '#NUM!' };
    }
    return { ok: true, value: cache.value };
  }
  if (cache.kind === 'boolean') {
    return { ok: true, value: cache.value ? 1 : 0 };
  }
  return { ok: false, reason: 'non-numeric', error: 'Formula did not evaluate to a number.' };
}

function buildClosure(
  graph: NativeGraph,
  anchorNode: FormulaNode,
  changingCellId: string | undefined,
): ReadonlySet<FormulaNode> {
  const members = new Set<FormulaNode>();
  const stack: FormulaNode[] = [anchorNode];
  while (stack.length > 0) {
    const next = stack.pop()!;
    if (members.has(next) || (changingCellId !== undefined && next.id === changingCellId)) continue;
    members.add(next);
    for (const input of next.inputs) {
      stack.push(input);
    }
  }
  return members;
}

function sameFinite(a: number, b: number): boolean {
  return Math.abs(a - b) <= 1e-12 * (1 + Math.max(Math.abs(a), Math.abs(b)));
}

function initialChangingValue(cell: CellDocument | undefined): number {
  if (!cell) return 0;
  if (cell.content.kind === 'number' && Number.isFinite(cell.content.value)) {
    return cell.content.value;
  }
  if (cell.content.kind === 'boolean') return cell.content.value ? 1 : 0;
  return 0;
}

/**
 * Creates a deterministic, incremental Goal Seek session over a detached overlay of `document`.
 */
export function createGoalSeekSession(
  document: WorkbookDocument,
  request: GoalSeekRequest,
  options: CalculationOptions = {},
): GoalSeekSession {
  const maxIterations = Math.max(1, Math.min(10_000, Math.floor(request.maxIterations ?? GOAL_SEEK_DEFAULT_MAX_ITERATIONS)));
  const maxChange = Math.max(0, request.maxChange ?? GOAL_SEEK_DEFAULT_MAX_CHANGE);
  const { setCell, changingCell, targetValue } = request;

  const inputs = indexNativeInputs(document);
  const graph = prepareNativeGraph(document);

  const setDoc = findReferencedCell(document, setCell);
  const setSheet = document.sheets.find(s => s.id === setCell.sheetId);
  const anchorCell = setDoc?.content.kind === 'formula'
    ? setDoc
    : (setDoc?.spillKind === 'formula' && setDoc.spillOwner
      ? setSheet?.cells.find(c => c.id === setDoc.spillOwner && c.content.kind === 'formula')
      : undefined);

  const changingDoc = findReferencedCell(document, changingCell);
  const x0 = initialChangingValue(changingDoc);

  if (!anchorCell) {
    const ctx: InternalContext = {
      inputs, graph, options, changingCell,
      changingCellId: changingDoc?.id, changingCellStyle: changingDoc?.style,
      setCell, anchorCell: setDoc ?? { id: 'missing', row: setCell.row, column: setCell.column, content: { kind: 'blank' } },
      closure: new Set(), maxChange, maxIterations, targetValue,
    };
    return {
      state: {
        status: 'error',
        iteration: 0,
        maxIterations,
        targetValue,
        currentX: x0,
        currentValue: null,
        error: 'Cell must contain a formula.',
        reason: 'formula-error',
      },
      _ctx: ctx,
      _prevX: undefined,
      _prevG: undefined,
      _lastX: x0,
      _lastG: undefined,
      _bestX: x0,
      _bestValue: null,
      _bestAbsG: Infinity,
      _bracket: undefined,
      _probeIndex: 0,
      _x0: x0,
    };
  }

  const anchorNode = graph.nodes.get(anchorCell.id);
  const closure = anchorNode ? buildClosure(graph, anchorNode, changingDoc?.id) : new Set<FormulaNode>();
  const ctx: InternalContext = {
    inputs, graph, options, changingCell,
    changingCellId: changingDoc?.id, changingCellStyle: changingDoc?.style,
    setCell, anchorCell, closure, maxChange, maxIterations, targetValue,
  };

  const initial = evalAt(ctx, x0);
  if (!initial.ok) {
    // Give the solver a chance to recover from a singularity at x0 (e.g. =1/A1 starting at 0)
    // by staying in 'running' and letting stepGoalSeek probe away from x0.
    return {
      state: {
        status: 'running',
        iteration: 0,
        maxIterations,
        targetValue,
        currentX: x0,
        currentValue: null,
        error: initial.error,
        reason: initial.reason,
      },
      _ctx: ctx,
      _prevX: undefined,
      _prevG: undefined,
      _lastX: x0,
      _lastG: undefined,
      _bestX: x0,
      _bestValue: null,
      _bestAbsG: Infinity,
      _bracket: undefined,
      _probeIndex: 0,
      _x0: x0,
    };
  }

  const g0 = initial.value - targetValue;
  const absG0 = Math.abs(g0);
  const converged = absG0 <= maxChange;

  return {
    state: {
      status: converged ? 'found' : 'running',
      iteration: 0,
      maxIterations,
      targetValue,
      currentX: x0,
      currentValue: initial.value,
      ...(converged ? { reason: 'converged' as const } : {}),
    },
    _ctx: ctx,
    _prevX: undefined,
    _prevG: undefined,
    _lastX: x0,
    _lastG: g0,
    _bestX: x0,
    _bestValue: initial.value,
    _bestAbsG: absG0,
    _bracket: undefined,
    _probeIndex: 0,
    _x0: x0,
  };
}

/**
 * Advances a Goal Seek session by a single deterministic iteration.
 */
export function stepGoalSeek(session: GoalSeekSession): GoalSeekSession {
  const { state, _ctx: ctx } = session;
  if (state.status !== 'running') return session;

  const nextIter = state.iteration + 1;
  let candidateX: number;
  let nextProbeIndex = session._probeIndex;

  if (session._bracket) {
    const { xLo, gLo, xHi, gHi } = session._bracket;
    const mid = (xLo + xHi) / 2;
    const denom = gHi - gLo;
    if (Number.isFinite(denom) && Math.abs(denom) > 1e-18) {
      const secant = xHi - gHi * (xHi - xLo) / denom;
      const margin = 0.05 * Math.abs(xHi - xLo);
      if (Number.isFinite(secant) && secant > Math.min(xLo, xHi) + margin && secant < Math.max(xLo, xHi) - margin) {
        candidateX = secant;
      } else {
        candidateX = mid;
      }
    } else {
      candidateX = mid;
    }
  } else if (session._lastG === undefined) {
    // Initial point produced an error (e.g. =1/A1 at A1=0): probe nearby finite points.
    if (nextProbeIndex >= probeOffsets.length) {
      return {
        ...session,
        state: {
          status: 'error',
          iteration: state.iteration,
          maxIterations: ctx.maxIterations,
          targetValue: ctx.targetValue,
          currentX: session._bestX,
          currentValue: session._bestValue,
          error: state.error ?? '#VALUE!',
          reason: state.reason ?? 'formula-error',
        },
      };
    }
    candidateX = session._x0 + probeOffsets[nextProbeIndex++]!;
  } else if (session._prevX !== undefined && session._prevG !== undefined) {
    const denom = session._lastG - session._prevG;
    if (Number.isFinite(denom) && Math.abs(denom) > 1e-15) {
      let step = -session._lastG * (session._lastX - session._prevX) / denom;
      const maxStep = Math.max(100, Math.abs(session._lastX) * 10 + Math.abs(session._lastX - session._prevX) * 4);
      if (!Number.isFinite(step)) {
        step = probeOffsets[nextProbeIndex++ % probeOffsets.length]!;
      } else if (Math.abs(step) > maxStep) {
        step = Math.sign(step) * maxStep;
      }
      candidateX = session._lastX + step;
      if (sameFinite(candidateX, session._lastX)) {
        if (nextProbeIndex >= probeOffsets.length) {
          return {
            ...session,
            state: {
              status: 'no-solution',
              iteration: nextIter,
              maxIterations: ctx.maxIterations,
              targetValue: ctx.targetValue,
              currentX: session._bestX,
              currentValue: session._bestValue,
              reason: 'max-iterations',
            },
          };
        }
        candidateX = session._x0 + probeOffsets[nextProbeIndex++]!;
      }
    } else {
      // Zero slope / flat response: expand probe offsets before concluding independence.
      if (nextProbeIndex >= probeOffsets.length) {
        return {
          ...session,
          state: {
            status: 'no-solution',
            iteration: nextIter,
            maxIterations: ctx.maxIterations,
            targetValue: ctx.targetValue,
            currentX: session._bestX,
            currentValue: session._bestValue,
            reason: 'independent',
          },
        };
      }
      candidateX = session._x0 + probeOffsets[nextProbeIndex++]!;
    }
  } else {
    // First secant step: choose a small deterministic perturbation.
    const delta = Math.abs(session._lastX) > 1 ? Math.abs(session._lastX) * 0.01 : 0.01;
    candidateX = session._lastX + delta;
  }

  if (!Number.isFinite(candidateX)) {
    return {
      ...session,
      state: {
        status: 'no-solution',
        iteration: nextIter,
        maxIterations: ctx.maxIterations,
        targetValue: ctx.targetValue,
        currentX: session._bestX,
        currentValue: session._bestValue,
        reason: 'max-iterations',
      },
    };
  }

  const evaluated = evalAt(ctx, candidateX);
  if (!evaluated.ok) {
    // If we have a bracket, bisect toward the valid midpoint instead of giving up immediately.
    if (session._bracket && nextIter < ctx.maxIterations) {
      const nextBracket: Bracket = {
        xLo: session._bracket.xLo,
        gLo: session._bracket.gLo,
        xHi: (session._bracket.xLo + session._bracket.xHi) / 2,
        gHi: session._bracket.gHi,
      };
      return {
        ...session,
        _bracket: nextBracket,
        _probeIndex: nextProbeIndex,
        state: {
          status: 'running',
          iteration: nextIter,
          maxIterations: ctx.maxIterations,
          targetValue: ctx.targetValue,
          currentX: session._bestX,
          currentValue: session._bestValue,
          error: evaluated.error,
          reason: evaluated.reason,
        },
      };
    }
    if (session._lastG === undefined && nextProbeIndex < probeOffsets.length && nextIter < ctx.maxIterations) {
      return {
        ...session,
        _probeIndex: nextProbeIndex,
        state: {
          status: 'running',
          iteration: nextIter,
          maxIterations: ctx.maxIterations,
          targetValue: ctx.targetValue,
          currentX: candidateX,
          currentValue: null,
          error: evaluated.error,
          reason: evaluated.reason,
        },
      };
    }
    return {
      ...session,
      state: {
        status: 'error',
        iteration: nextIter,
        maxIterations: ctx.maxIterations,
        targetValue: ctx.targetValue,
        currentX: session._bestX,
        currentValue: session._bestValue,
        error: evaluated.error,
        reason: evaluated.reason,
      },
    };
  }

  const y = evaluated.value;
  const g = y - ctx.targetValue;
  const absG = Math.abs(g);

  let bestX = session._bestX;
  let bestValue = session._bestValue;
  let bestAbsG = session._bestAbsG;
  if (absG < bestAbsG) {
    bestX = candidateX;
    bestValue = y;
    bestAbsG = absG;
  }

  let bracket = session._bracket;
  if (bracket) {
    if (Math.sign(g) === Math.sign(bracket.gLo)) {
      bracket = { xLo: candidateX, gLo: g, xHi: bracket.xHi, gHi: bracket.gHi };
    } else {
      bracket = { xLo: bracket.xLo, gLo: bracket.gLo, xHi: candidateX, gHi: g };
    }
  } else if (session._lastG !== undefined && session._lastG !== 0 && g !== 0 && Math.sign(g) !== Math.sign(session._lastG)) {
    bracket = session._lastX < candidateX
      ? { xLo: session._lastX, gLo: session._lastG, xHi: candidateX, gHi: g }
      : { xLo: candidateX, gLo: g, xHi: session._lastX, gHi: session._lastG };
  }

  if (absG <= ctx.maxChange) {
    let finalX = candidateX;
    let finalY = y;
    let finalG = g;
    let finalAbsG = absG;
    if (finalAbsG > 1e-9 && session._lastG !== undefined && nextIter < ctx.maxIterations) {
      let pPrevX = session._lastX;
      let pPrevG = session._lastG;
      for (let polish = 0; polish < 2 && finalAbsG > 1e-9; polish++) {
        const pDenom = finalG - pPrevG;
        if (!Number.isFinite(pDenom) || Math.abs(pDenom) <= 1e-18) break;
        const pX = finalX - finalG * (finalX - pPrevX) / pDenom;
        if (!Number.isFinite(pX) || sameFinite(pX, finalX)) break;
        const pEval = evalAt(ctx, pX);
        if (!pEval.ok) break;
        const pG = pEval.value - ctx.targetValue;
        const pAbsG = Math.abs(pG);
        if (pAbsG >= finalAbsG) break;
        pPrevX = finalX;
        pPrevG = finalG;
        finalX = pX;
        finalY = pEval.value;
        finalG = pG;
        finalAbsG = pAbsG;
      }
    }
    if (finalAbsG > 0) {
      const snapTol = 1e-9 * (1 + Math.abs(finalX));
      const snapCandidates = [Math.round(finalX), ...([1, 2, 3, 4, 6].map(d => Number(finalX.toFixed(d))))];
      for (const candidate of snapCandidates) {
        if (!Number.isFinite(candidate) || Math.abs(candidate - finalX) > snapTol) continue;
        const snapped = evalAt(ctx, candidate);
        if (!snapped.ok) continue;
        const sG = snapped.value - ctx.targetValue;
        const sAbsG = Math.abs(sG);
        if (sAbsG < finalAbsG || (sAbsG === finalAbsG && snapped.value === ctx.targetValue)) {
          finalX = candidate;
          finalY = snapped.value;
          finalG = sG;
          finalAbsG = sAbsG;
          if (finalAbsG === 0) break;
        }
      }
    }
    return {
      ...session,
      _prevX: session._lastX,
      _prevG: session._lastG,
      _lastX: finalX,
      _lastG: finalG,
      _bestX: finalX,
      _bestValue: finalY,
      _bestAbsG: finalAbsG,
      _bracket: bracket,
      _probeIndex: nextProbeIndex,
      state: {
        status: 'found',
        iteration: nextIter,
        maxIterations: ctx.maxIterations,
        targetValue: ctx.targetValue,
        currentX: finalX,
        currentValue: finalY,
        reason: 'converged',
      },
    };
  }

  if (nextIter >= ctx.maxIterations) {
    return {
      ...session,
      _prevX: session._lastX,
      _prevG: session._lastG,
      _lastX: candidateX,
      _lastG: g,
      _bestX: bestX,
      _bestValue: bestValue,
      _bestAbsG: bestAbsG,
      _bracket: bracket,
      _probeIndex: nextProbeIndex,
      state: {
        status: 'no-solution',
        iteration: nextIter,
        maxIterations: ctx.maxIterations,
        targetValue: ctx.targetValue,
        currentX: bestX,
        currentValue: bestValue,
        reason: 'max-iterations',
      },
    };
  }

  return {
    ...session,
    _prevX: session._lastX,
    _prevG: session._lastG,
    _lastX: candidateX,
    _lastG: g,
    _bestX: bestX,
    _bestValue: bestValue,
    _bestAbsG: bestAbsG,
    _bracket: bracket,
    _probeIndex: nextProbeIndex,
    state: {
      status: 'running',
      iteration: nextIter,
      maxIterations: ctx.maxIterations,
      targetValue: ctx.targetValue,
      currentX: candidateX,
      currentValue: y,
    },
  };
}

/**
 * Runs a Goal Seek session to completion deterministically.
 */
export function runGoalSeek(session: GoalSeekSession): GoalSeekSession {
  let current = session;
  while (current.state.status === 'running') {
    const next = stepGoalSeek(current);
    if (next === current) break;
    current = next;
  }
  return current;
}
