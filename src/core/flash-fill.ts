export type FlashFillTokenKind = 'word' | 'number' | 'alnum';

export type PositionExpr =
  | { readonly kind: 'constIndex'; readonly offset: number }
  | { readonly kind: 'token'; readonly tokenKind: FlashFillTokenKind; readonly occurrence: number; readonly edge: 'start' | 'end' }
  | { readonly kind: 'delim'; readonly char: string; readonly occurrence: number; readonly edge: 'start' | 'end' }
  | { readonly kind: 'relative'; readonly anchor: PositionExpr; readonly delta: number };

export type CaseTransform = 'none' | 'upper' | 'lower' | 'proper';

export type FlashFillAtom =
  | { readonly kind: 'const'; readonly value: string }
  | {
    readonly kind: 'substr';
    readonly col: number;
    readonly start: PositionExpr;
    readonly end: PositionExpr;
    readonly transform: CaseTransform;
  };

export type FlashFillProgram = readonly FlashFillAtom[];

export interface FlashFillExample {
  readonly inputs: readonly string[];
  readonly output: string;
}

interface TokenSpan {
  readonly start: number;
  readonly end: number;
}

interface IndexedInput {
  readonly text: string;
  readonly words: readonly TokenSpan[];
  readonly numbers: readonly TokenSpan[];
  readonly alnums: readonly TokenSpan[];
  readonly delims: ReadonlyMap<string, readonly number[]>;
}

const wordRegex = /\p{L}+/gu;
const numberRegex = /\d+/gu;
const alnumRegex = /(?:\p{L}|\d)+/gu;
const singleAlnumRegex = /^[\p{L}\d]$/u;

function collectSpans(text: string, pattern: RegExp): TokenSpan[] {
  pattern.lastIndex = 0;
  const spans: TokenSpan[] = [];
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(text)) !== null) {
    spans.push({ start: match.index, end: match.index + match[0].length });
  }
  return spans;
}

function indexInput(text: string): IndexedInput {
  const delims = new Map<string, number[]>();
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (singleAlnumRegex.test(ch)) continue;
    let list = delims.get(ch);
    if (!list) {
      list = [];
      delims.set(ch, list);
    }
    list.push(i);
  }
  return {
    text,
    words: collectSpans(text, wordRegex),
    numbers: collectSpans(text, numberRegex),
    alnums: collectSpans(text, alnumRegex),
    delims,
  };
}

function evalPosition(indexed: IndexedInput, expr: PositionExpr): number | null {
  switch (expr.kind) {
    case 'constIndex': {
      const pos = expr.offset >= 0 ? expr.offset : indexed.text.length + 1 + expr.offset;
      return pos >= 0 && pos <= indexed.text.length ? pos : null;
    }
    case 'token': {
      const list = expr.tokenKind === 'word'
        ? indexed.words
        : expr.tokenKind === 'number'
          ? indexed.numbers
          : indexed.alnums;
      const idx = expr.occurrence >= 0 ? expr.occurrence : list.length + expr.occurrence;
      const span = list[idx];
      if (!span) return null;
      return expr.edge === 'start' ? span.start : span.end;
    }
    case 'delim': {
      const list = indexed.delims.get(expr.char);
      if (!list) return null;
      const idx = expr.occurrence >= 0 ? expr.occurrence : list.length + expr.occurrence;
      const pos = list[idx];
      if (pos === undefined) return null;
      return expr.edge === 'start' ? pos : pos + 1;
    }
    case 'relative': {
      const anchor = evalPosition(indexed, expr.anchor);
      if (anchor === null) return null;
      const pos = anchor + expr.delta;
      return pos >= 0 && pos <= indexed.text.length ? pos : null;
    }
  }
}

export function applyCaseTransform(text: string, transform: CaseTransform): string {
  switch (transform) {
    case 'none': return text;
    case 'upper': return text.toUpperCase();
    case 'lower': return text.toLowerCase();
    case 'proper':
      return text.replace(/\p{L}+/gu, word => word[0]!.toUpperCase() + word.slice(1).toLowerCase());
  }
}

function evalAtom(indexedInputs: readonly IndexedInput[], atom: FlashFillAtom): string | null {
  if (atom.kind === 'const') return atom.value;
  const source = indexedInputs[atom.col];
  if (!source) return null;
  const start = evalPosition(source, atom.start);
  const end = evalPosition(source, atom.end);
  if (start === null || end === null || start > end) return null;
  return applyCaseTransform(source.text.slice(start, end), atom.transform);
}

/** Evaluates a synthesized Flash Fill program against one row of source strings. */
export function applyFlashFill(program: FlashFillProgram, inputs: readonly string[]): string | null {
  const indexed = inputs.map(indexInput);
  let out = '';
  for (const atom of program) {
    const piece = evalAtom(indexed, atom);
    if (piece === null) return null;
    out += piece;
  }
  return out;
}

interface CandidatePos {
  readonly expr: PositionExpr;
  readonly cost: number;
  readonly isStartOrEnd?: boolean;
}

function positionCandidatesByIndex(indexed: IndexedInput): readonly CandidatePos[][] {
  const len = indexed.text.length;
  const buckets: CandidatePos[][] = Array.from({ length: len + 1 }, () => []);

  const push = (idx: number, expr: PositionExpr, cost: number, isStartOrEnd = false) => {
    if (idx < 0 || idx > len) return;
    buckets[idx]!.push({ expr, cost, isStartOrEnd });
  };

  push(0, { kind: 'constIndex', offset: 0 }, 0.1, true);
  push(len, { kind: 'constIndex', offset: -1 }, 0.1, true);

  const addTokens = (tokenKind: FlashFillTokenKind, list: readonly TokenSpan[], baseCost: number) => {
    const count = list.length;
    for (let i = 0; i < count; i++) {
      const span = list[i]!;
      const firstBonus = i === 0 ? -0.05 : 0;
      const lastBonus = i === count - 1 ? -0.06 : 0;
      push(span.start, { kind: 'token', tokenKind, occurrence: i, edge: 'start' }, baseCost + i * 0.04 + firstBonus);
      push(span.end, { kind: 'token', tokenKind, occurrence: i, edge: 'end' }, baseCost + i * 0.04 + firstBonus);
      push(span.start, { kind: 'token', tokenKind, occurrence: i - count, edge: 'start' }, baseCost + (count - 1 - i) * 0.04 + lastBonus);
      push(span.end, { kind: 'token', tokenKind, occurrence: i - count, edge: 'end' }, baseCost + (count - 1 - i) * 0.04 + lastBonus);
    }
  };

  addTokens('word', indexed.words, 0.7);
  addTokens('alnum', indexed.alnums, 0.78);
  addTokens('number', indexed.numbers, 0.74);

  for (const [char, positions] of indexed.delims) {
    const count = positions.length;
    for (let i = 0; i < count; i++) {
      const pos = positions[i]!;
      push(pos, { kind: 'delim', char, occurrence: i, edge: 'start' }, 0.85 + i * 0.04);
      push(pos + 1, { kind: 'delim', char, occurrence: i, edge: 'end' }, 0.85 + i * 0.04);
      push(pos, { kind: 'delim', char, occurrence: i - count, edge: 'start' }, 0.88 + (count - 1 - i) * 0.04);
      push(pos + 1, { kind: 'delim', char, occurrence: i - count, edge: 'end' }, 0.88 + (count - 1 - i) * 0.04);
    }
  }

  // Relative offsets from token starts (initials, prefixes) and string bounds.
  const addRelativeFrom = (idx: number, anchor: PositionExpr, anchorCost: number) => {
    for (let delta = 1; delta <= 4; delta++) {
      if (idx + delta <= len) {
        push(idx + delta, { kind: 'relative', anchor, delta }, anchorCost + 0.35 + delta * 0.08);
      }
    }
  };

  addRelativeFrom(0, { kind: 'constIndex', offset: 0 }, 0.45);
  for (let delta = 1; delta <= 4; delta++) {
    if (len - delta >= 0) {
      push(len - delta, { kind: 'relative', anchor: { kind: 'constIndex', offset: -1 }, delta: -delta }, 1.45 + delta * 0.15);
    }
  }
  const addTokenRelatives = (tokenKind: FlashFillTokenKind, list: readonly TokenSpan[], baseCost: number) => {
    const count = list.length;
    for (let i = 0; i < count; i++) {
      const span = list[i]!;
      addRelativeFrom(span.start, { kind: 'token', tokenKind, occurrence: i, edge: 'start' }, baseCost + i * 0.04);
      addRelativeFrom(span.start, { kind: 'token', tokenKind, occurrence: i - count, edge: 'start' }, baseCost + (count - 1 - i) * 0.04 + 0.03);
    }
  };
  addTokenRelatives('word', indexed.words, 0.7);
  addTokenRelatives('alnum', indexed.alnums, 0.78);

  // Fixed numeric offsets for fixed-width data (e.g. phone numbers without delimiters).
  for (let idx = 1; idx < len; idx++) {
    push(idx, { kind: 'constIndex', offset: idx }, 1.55);
    push(idx, { kind: 'constIndex', offset: idx - len - 1 }, 1.65);
  }

  for (const list of buckets) {
    list.sort((a, b) => a.cost - b.cost);
  }
  return buckets;
}

const caseTransforms: readonly CaseTransform[] = ['none', 'upper', 'lower', 'proper'];
const caseCost: Readonly<Record<CaseTransform, number>> = {
  none: 0,
  upper: 0.3,
  lower: 0.3,
  proper: 0.32,
};

interface SearchNode {
  readonly pos: readonly number[];
  readonly cost: number;
  readonly atoms: readonly FlashFillAtom[];
  readonly hasSubstr: boolean;
}

class MinHeap<T> {
  private readonly items: T[] = [];
  constructor(private readonly compare: (a: T, b: T) => number) {}
  get size(): number { return this.items.length; }
  push(value: T): void {
    this.items.push(value);
    let idx = this.items.length - 1;
    while (idx > 0) {
      const parent = (idx - 1) >> 1;
      if (this.compare(this.items[idx]!, this.items[parent]!) >= 0) break;
      [this.items[idx], this.items[parent]] = [this.items[parent]!, this.items[idx]!];
      idx = parent;
    }
  }
  pop(): T | undefined {
    if (this.items.length === 0) return undefined;
    const top = this.items[0]!;
    const last = this.items.pop()!;
    if (this.items.length > 0) {
      this.items[0] = last;
      let idx = 0;
      const len = this.items.length;
      while (true) {
        let best = idx;
        const left = idx * 2 + 1;
        const right = left + 1;
        if (left < len && this.compare(this.items[left]!, this.items[best]!) < 0) best = left;
        if (right < len && this.compare(this.items[right]!, this.items[best]!) < 0) best = right;
        if (best === idx) break;
        [this.items[idx], this.items[best]] = [this.items[best]!, this.items[idx]!];
        idx = best;
      }
    }
    return top;
  }
}

function commonPrefixLength(examples: readonly FlashFillExample[], pos: readonly number[]): number {
  const first = examples[0]!;
  const firstOffset = pos[0]!;
  const maxLen = first.output.length - firstOffset;
  let k = 0;
  while (k < maxLen) {
    const ch = first.output[firstOffset + k]!;
    for (let e = 1; e < examples.length; e++) {
      const ex = examples[e]!;
      const off = pos[e]!;
      if (off + k >= ex.output.length || ex.output[off + k] !== ch) return k;
    }
    k++;
  }
  return k;
}

/**
 * Synthesizes a minimal-cost Flash Fill program consistent with all input/output examples,
 * or returns `null` if no non-trivial pattern exists.
 */
export function synthesizeFlashFill(examples: readonly FlashFillExample[]): FlashFillProgram | null {
  if (examples.length === 0) return null;
  const colCount = examples[0]!.inputs.length;
  if (colCount === 0) return null;
  for (const ex of examples) {
    if (ex.inputs.length !== colCount || ex.output.length === 0) return null;
  }

  const indexedAll: IndexedInput[][] = examples.map(ex => ex.inputs.map(indexInput));
  const firstBuckets: readonly (readonly CandidatePos[][])[] = indexedAll[0]!.map(positionCandidatesByIndex);

  const targetLengths = examples.map(ex => ex.output.length);
  const startPos = examples.map(() => 0);

  const heap = new MinHeap<SearchNode>((a, b) => a.cost - b.cost);
  const bestCost = new Map<string, number>();

  const stateKey = (pos: readonly number[], hasSubstr: boolean) => pos.join(',') + '|' + (hasSubstr ? '1' : '0');

  heap.push({ pos: startPos, cost: 0, atoms: [], hasSubstr: false });
  bestCost.set(stateKey(startPos, false), 0);

  let expansions = 0;
  const maxExpansions = 3000;

  while (heap.size > 0 && expansions < maxExpansions) {
    const current = heap.pop()!;
    const key = stateKey(current.pos, current.hasSubstr);
    if (current.cost > (bestCost.get(key) ?? Infinity) + 1e-9) continue;

    let done = true;
    for (let e = 0; e < examples.length; e++) {
      if (current.pos[e]! < targetLengths[e]!) {
        done = false;
        break;
      }
    }
    if (done) {
      if (!current.hasSubstr) continue;
      // Verify the complete program on all examples before returning.
      let valid = true;
      for (const ex of examples) {
        if (applyFlashFill(current.atoms, ex.inputs) !== ex.output) {
          valid = false;
          break;
        }
      }
      if (valid) return current.atoms;
      continue;
    }

    expansions++;
    const ex0Out = examples[0]!.output;
    const pos0 = current.pos[0]!;

    // 1. Try substring atoms across all source columns.
    const bestEdgeByNext = new Map<string, { atom: FlashFillAtom; cost: number; nextPos: number[] }>();

    for (let col = 0; col < colCount; col++) {
      const src0 = examples[0]!.inputs[col]!;
      const buckets = firstBuckets[col]!;
      const len0 = src0.length;

      for (let startIdx = 0; startIdx < len0; startIdx++) {
        const startExprs = buckets[startIdx]!;
        if (startExprs.length === 0) continue;

        for (let endIdx = startIdx + 1; endIdx <= len0; endIdx++) {
          const endExprs = buckets[endIdx]!;
          if (endExprs.length === 0) continue;

          const slice0 = src0.slice(startIdx, endIdx);
          for (const transform of caseTransforms) {
            const val0 = applyCaseTransform(slice0, transform);
            if (!ex0Out.startsWith(val0, pos0)) continue;

            // Find the lowest-cost (startExpr, endExpr) pair that matches all remaining examples.
            const maxPairs = Math.min(startExprs.length, 6) * Math.min(endExprs.length, 6);
            let matchedAtom: FlashFillAtom | undefined;
            let matchedCost = Infinity;
            let matchedNextPos: number[] | undefined;

            const sLimit = Math.min(startExprs.length, 6);
            const eLimit = Math.min(endExprs.length, 6);
            for (let si = 0; si < sLimit; si++) {
              const se = startExprs[si]!;
              for (let ei = 0; ei < eLimit; ei++) {
                const ee = endExprs[ei]!;
                const isWhole = se.expr.kind === 'constIndex' && se.expr.offset === 0 &&
                  ee.expr.kind === 'constIndex' && ee.expr.offset === -1;
                const exprCost = (isWhole ? 1.0 : 0.9 + se.cost + ee.cost) + caseCost[transform];
                if (exprCost >= matchedCost) continue;

                const atom: FlashFillAtom = {
                  kind: 'substr',
                  col,
                  start: se.expr,
                  end: ee.expr,
                  transform,
                };

                const nextPos = new Array<number>(examples.length);
                nextPos[0] = pos0 + val0.length;
                let ok = true;
                for (let e = 1; e < examples.length; e++) {
                  const valE = evalAtom(indexedAll[e]!, atom);
                  if (valE === null || valE.length === 0 || !examples[e]!.output.startsWith(valE, current.pos[e]!)) {
                    ok = false;
                    break;
                  }
                  nextPos[e] = current.pos[e]! + valE.length;
                }
                if (ok) {
                  matchedAtom = atom;
                  matchedCost = exprCost;
                  matchedNextPos = nextPos;
                }
                if (maxPairs === 1) break;
              }
            }

            if (matchedAtom && matchedNextPos) {
              const edgeKey = matchedNextPos.join(',');
              const prev = bestEdgeByNext.get(edgeKey);
              if (!prev || matchedCost < prev.cost) {
                bestEdgeByNext.set(edgeKey, { atom: matchedAtom, cost: matchedCost, nextPos: matchedNextPos });
              }
            }
          }
        }
      }
    }

    for (const edge of bestEdgeByNext.values()) {
      const nextCost = current.cost + edge.cost;
      const nextKey = stateKey(edge.nextPos, true);
      if (nextCost < (bestCost.get(nextKey) ?? Infinity)) {
        bestCost.set(nextKey, nextCost);
        heap.push({
          pos: edge.nextPos,
          cost: nextCost,
          atoms: [...current.atoms, edge.atom],
          hasSubstr: true,
        });
      }
    }

    // 2. Try constant prefix literals common to all examples at current positions.
    const lcpLen = commonPrefixLength(examples, current.pos);
    if (lcpLen > 0) {
      const tryLengths = new Set<number>();
      for (let k = 1; k <= Math.min(lcpLen, 12); k++) tryLengths.add(k);
      tryLengths.add(lcpLen);

      for (const k of tryLengths) {
        const literal = ex0Out.slice(pos0, pos0 + k);
        const hasAlnum = /[\p{L}\d]/u.test(literal);
        const literalCost = hasAlnum ? 4.5 + k * 2.5 : 1.2 + k * 0.35;
        const nextPos = current.pos.map(p => p + k);
        const nextCost = current.cost + literalCost;
        const nextKey = stateKey(nextPos, current.hasSubstr);
        if (nextCost < (bestCost.get(nextKey) ?? Infinity)) {
          bestCost.set(nextKey, nextCost);
          heap.push({
            pos: nextPos,
            cost: nextCost,
            atoms: [...current.atoms, { kind: 'const', value: literal }],
            hasSubstr: current.hasSubstr,
          });
        }
      }
    }
  }

  return null;
}
