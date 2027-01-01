import { parseFormula } from './formula-references';

export interface FormulaCorrection {
  readonly corrected: string;
  readonly silent: boolean;
}

interface TextSegment {
  readonly kind: 'code' | 'string' | 'sheet';
  readonly text: string;
}

function isValidFormula(formula: string): boolean {
  if (!formula.startsWith('=') || formula.length < 2) return false;
  try {
    parseFormula(formula);
    return true;
  } catch {
    return false;
  }
}

/** Splits a formula into code segments, double-quoted string literals, and single-quoted sheet names. */
function splitSegments(formula: string): { segments: TextSegment[]; unclosedString: boolean } {
  const segments: TextSegment[] = [];
  let i = 0;
  let codeStart = 0;
  let unclosedString = false;

  while (i < formula.length) {
    const ch = formula[i]!;
    if (ch === '"') {
      if (i > codeStart) segments.push({ kind: 'code', text: formula.slice(codeStart, i) });
      const start = i++;
      let closed = false;
      while (i < formula.length) {
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') {
            i += 2;
            continue;
          }
          i++;
          closed = true;
          break;
        }
        i++;
      }
      if (!closed) {
        unclosedString = true;
        segments.push({ kind: 'string', text: formula.slice(start) + '"' });
      } else {
        segments.push({ kind: 'string', text: formula.slice(start, i) });
      }
      codeStart = i;
      continue;
    }
    if (ch === "'") {
      if (i > codeStart) segments.push({ kind: 'code', text: formula.slice(codeStart, i) });
      const start = i++;
      while (i < formula.length) {
        if (formula[i] === "'") {
          if (formula[i + 1] === "'") {
            i += 2;
            continue;
          }
          i++;
          break;
        }
        i++;
      }
      segments.push({ kind: 'sheet', text: formula.slice(start, i) });
      codeStart = i;
      continue;
    }
    i++;
  }
  if (codeStart < formula.length) {
    segments.push({ kind: 'code', text: formula.slice(codeStart) });
  }
  return { segments, unclosedString };
}

function countParenBalance(formula: string): { open: number; extraClose: number } {
  const { segments } = splitSegments(formula);
  let depth = 0;
  let extraClose = 0;
  for (const seg of segments) {
    if (seg.kind !== 'code') continue;
    for (let i = 0; i < seg.text.length; i++) {
      const ch = seg.text[i]!;
      if (ch === '(') depth++;
      else if (ch === ')') {
        if (depth > 0) depth--;
        else extraClose++;
      }
    }
  }
  return { open: depth, extraClose };
}

function balanceParens(formula: string): string {
  const { open, extraClose } = countParenBalance(formula);
  let result = formula;
  if (extraClose > 0) {
    let remaining = extraClose;
    while (remaining > 0) {
      const match = /\)\s*$/u.exec(result);
      if (!match) break;
      result = result.slice(0, match.index);
      remaining--;
    }
  }
  if (open > 0) {
    result += ')'.repeat(open);
  }
  return result;
}

function repairCodeSegment(code: string): string {
  let out = code;
  // Remove whitespace between a function identifier and '(' (e.g. SUM (A1:A5) -> SUM(A1:A5))
  out = out.replace(/([\p{L}_][\p{L}\p{N}_.]*)\s+\(/gu, '$1(');
  // Remove whitespace around range colon ':' (e.g. A1 : A5 -> A1:A5)
  out = out.replace(/\s*:\s*/gu, ':');
  // Fix reversed comparison operators: => -> >=, =< -> <=, >< -> <>
  out = out.replace(/=>/gu, '>=').replace(/=</gu, '<=').replace(/><(?!=)/gu, '<>');
  // Collapse duplicate binary operators: ++ -> +, ** -> *, // -> /
  out = out.replace(/\+{2,}/gu, '+').replace(/\*{2,}/gu, '*').replace(/\/{2,}/gu, '/');
  // Insert missing '*' between number or ')' and '(' or identifier (avoiding scientific notation e/E)
  out = out.replace(/(\d(?:\.\d+)?)(\s*)\(/gu, '$1*(');
  out = out.replace(/\)\s*\(/gu, ')*(');
  out = out.replace(/\)\s*([A-Za-z_][\w.]*)/gu, (match, ident: string) => {
    // Do not turn )( or something unexpected; only insert * before cell refs / identifiers
    return ident ? `)*${ident}` : match;
  });
  out = out.replace(/(\d(?:\.\d+)?)\s*([A-Za-z_][\w.]*)/gu, (match, num: string, ident: string) => {
    if (/^e$/iu.test(ident)) return match;
    return `${num}*${ident}`;
  });
  // Strip trailing binary operator immediately before ')' or end of formula
  out = out.replace(/[+\-*/^&]+\s*\)/gu, ')');
  out = out.replace(/[+\-*/^&]+\s*$/u, '');
  return out;
}

function applyFullRepair(formula: string): string {
  const { segments } = splitSegments(formula);
  const repaired = segments.map(seg => (seg.kind === 'code' ? repairCodeSegment(seg.text) : seg.text)).join('');
  return balanceParens(repaired);
}

/**
 * Analyzes user-entered cell text for Excel-compatible formula shorthand and typo corrections.
 * Returns `undefined` if the input is already valid, not a formula, or cannot be repaired cleanly.
 */
export function analyzeFormulaCorrection(input: string): FormulaCorrection | undefined {
  if (!input) return undefined;
  const trimmed = input.trim();
  if (!trimmed) return undefined;

  // Leading shorthand (@FUNC, +expr, -expr) when not starting with '='
  if (!trimmed.startsWith('=')) {
    if (/^@[A-Za-z_][\w.]*\s*\(/u.test(trimmed)) {
      const candidate = '=' + trimmed.slice(1);
      if (isValidFormula(candidate)) {
        return { corrected: candidate, silent: true };
      }
      const nested = analyzeFormulaCorrection(candidate);
      if (nested) {
        return { corrected: nested.corrected, silent: nested.silent };
      }
      return undefined;
    }
    if ((trimmed.startsWith('+') || trimmed.startsWith('-')) && trimmed.length >= 2) {
      const rest = trimmed.slice(1).trimStart();
      const startsFormulaToken =
        /^[A-Za-z_][\w.]*\s*\(/u.test(rest) ||
        /^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*(?:\s*:\s*\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)?(?=$|[\s+\-*/^&(),<>=])/u.test(rest);
      const isPlainNumber = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu.test(trimmed);
      if (startsFormulaToken && !isPlainNumber) {
        const candidate = trimmed.startsWith('+') ? '=' + rest : '=' + trimmed;
        if (isValidFormula(candidate)) {
          return { corrected: candidate, silent: true };
        }
      }
    }
    return undefined;
  }

  // Starts with '=': already valid formulas need no correction
  if (isValidFormula(input)) return undefined;

  // Check simple missing trailing closing parenthesis first
  const { open, extraClose } = countParenBalance(input);
  const { unclosedString } = splitSegments(input);
  if (!unclosedString && extraClose === 0 && open > 0) {
    const withParens = input + ')'.repeat(open);
    if (isValidFormula(withParens)) {
      return { corrected: withParens, silent: open === 1 };
    }
  }

  // Full Excel typo repair pass (always prompted)
  const repaired = applyFullRepair(input);
  if (repaired !== input && isValidFormula(repaired)) {
    return { corrected: repaired, silent: false };
  }

  return undefined;
}
