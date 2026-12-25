import { stepFontSizeValue } from './formats/appearance';
import type { ThemeColorRef, ThemeFontScheme } from './theme';
import type { CellStyle } from './workbook';

export const richTextLimits = Object.freeze({
  maxRunsPerCell: 256,
});

export interface CellRunStyle {
  readonly fontFamily?: string;
  readonly fontSize?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly doubleUnderline?: boolean;
  readonly underlineKind?: string;
  readonly strikethrough?: boolean;
  readonly textRgb?: string;
  readonly textTheme?: ThemeColorRef;
  readonly fontScheme?: ThemeFontScheme;
  readonly script?: string;
}

export interface CellTextRun {
  readonly text: string;
  readonly style?: CellRunStyle;
}

export type CellRunStylePatch = {
  readonly [K in keyof CellRunStyle]?: CellRunStyle[K] | undefined;
};

export const cellRunStyleKeys = Object.freeze([
  'fontFamily',
  'fontSize',
  'bold',
  'italic',
  'underline',
  'doubleUnderline',
  'underlineKind',
  'strikethrough',
  'textRgb',
  'textTheme',
  'fontScheme',
  'script',
] as const);

const booleanRunKeys = new Set<keyof CellRunStyle>([
  'bold',
  'italic',
  'underline',
  'doubleUnderline',
  'strikethrough',
]);

function cleanRunStyle(style: CellRunStyle | undefined, baseStyle?: CellStyle): CellRunStyle | undefined {
  if (!style) return undefined;
  const cleaned: Record<string, unknown> = {};
  for (const key of cellRunStyleKeys) {
    const value = style[key];
    if (value === undefined) continue;
    if (baseStyle !== undefined) {
      if (booleanRunKeys.has(key)) {
        if (Boolean(value) === Boolean(baseStyle[key])) continue;
      } else if (value === baseStyle[key]) {
        continue;
      }
    } else if (booleanRunKeys.has(key) && value === false) {
      continue;
    }
    cleaned[key] = value;
  }
  return Object.keys(cleaned).length > 0 ? (cleaned as CellRunStyle) : undefined;
}

function stableRunStyleKey(style: CellRunStyle | undefined): string {
  if (!style) return '';
  const keys = Object.keys(style).sort();
  if (keys.length === 0) return '';
  return JSON.stringify(keys.map(k => [k, (style as Record<string, unknown>)[k]]));
}

/**
 * Drops empty runs, removes style fields redundant with `baseStyle`, merges adjacent
 * identically styled runs, and returns `undefined` if no run carries any style override.
 */
export function normalizeCellTextRuns(
  runs: readonly CellTextRun[],
  baseStyle?: CellStyle,
): CellTextRun[] | undefined {
  const out: CellTextRun[] = [];
  let hasAnyStyle = false;
  for (const run of runs) {
    if (run.text.length === 0) continue;
    const style = cleanRunStyle(run.style, baseStyle);
    if (style) hasAnyStyle = true;
    const prev = out[out.length - 1];
    if (prev && stableRunStyleKey(prev.style) === stableRunStyleKey(style)) {
      out[out.length - 1] = {
        text: prev.text + run.text,
        ...(prev.style ? { style: prev.style } : {}),
      };
    } else {
      out.push({
        text: run.text,
        ...(style ? { style } : {}),
      });
    }
  }
  return hasAnyStyle && out.length > 0 ? out : undefined;
}

export function resolvedCellTextRuns(
  text: string,
  runs?: readonly CellTextRun[],
): CellTextRun[] {
  if (!text) return [];
  if (!runs || runs.length === 0) return [{ text }];
  const joined = runs.map(r => r.text).join('');
  if (joined === text) {
    return normalizeCellTextRuns(runs) ?? [{ text }];
  }
  return [{ text }];
}

/**
 * Resolves the effective `CellStyle` for a single run by overlaying `runStyle` on top of
 * the cell's effective `baseStyle`.
 */
export function resolveRunCellStyle(
  baseStyle: CellStyle | undefined,
  runStyle: CellRunStyle | undefined,
): CellStyle | undefined {
  if (!runStyle) return baseStyle;
  const merged: Record<string, unknown> = { ...(baseStyle ?? {}), ...runStyle };
  if (runStyle.underline === false) {
    delete merged.doubleUnderline;
    delete merged.underlineKind;
  }
  if (runStyle.doubleUnderline === false && merged.underlineKind === 'doubleAccounting') {
    delete merged.underlineKind;
  }
  return Object.keys(merged).length > 0 ? (merged as CellStyle) : undefined;
}

function mergeRunPatch(
  base: CellRunStyle | undefined,
  patch: CellRunStylePatch,
  cellBaseStyle?: CellStyle,
): CellRunStyle | undefined {
  const merged: Record<string, unknown> = { ...base };
  for (const [k, v] of Object.entries(patch)) {
    if (v === undefined) delete merged[k];
    else merged[k] = v;
  }
  return cleanRunStyle(merged as CellRunStyle, cellBaseStyle);
}

export function applyStyleToCellTextRange(
  text: string,
  existingRuns: readonly CellTextRun[] | undefined,
  rawStart: number,
  rawEnd: number,
  patch: CellRunStylePatch,
  baseStyle?: CellStyle,
): CellTextRun[] | undefined {
  const start = Math.max(0, Math.min(text.length, Math.min(rawStart, rawEnd)));
  const end = Math.max(0, Math.min(text.length, Math.max(rawStart, rawEnd)));
  const runs = resolvedCellTextRuns(text, existingRuns);
  if (start >= end || runs.length === 0) {
    return normalizeCellTextRuns(runs, baseStyle);
  }

  const result: CellTextRun[] = [];
  let cursor = 0;
  for (const run of runs) {
    const runStart = cursor;
    const runEnd = cursor + run.text.length;
    cursor = runEnd;

    if (runEnd <= start || runStart >= end) {
      result.push(run);
      continue;
    }

    if (runStart < start) {
      result.push({
        text: run.text.slice(0, start - runStart),
        ...(run.style ? { style: run.style } : {}),
      });
    }

    const overlapStart = Math.max(0, start - runStart);
    const overlapEnd = Math.min(run.text.length, end - runStart);
    const nextStyle = mergeRunPatch(run.style, patch, baseStyle);
    result.push({
      text: run.text.slice(overlapStart, overlapEnd),
      ...(nextStyle ? { style: nextStyle } : {}),
    });

    if (runEnd > end) {
      result.push({
        text: run.text.slice(end - runStart),
        ...(run.style ? { style: run.style } : {}),
      });
    }
  }
  return normalizeCellTextRuns(result, baseStyle);
}

export function updateCellTextPreservingRuns(
  oldText: string,
  existingRuns: readonly CellTextRun[] | undefined,
  newText: string,
  baseStyle?: CellStyle,
  insertOverride?: CellRunStyle,
): CellTextRun[] | undefined {
  if (!newText) return undefined;
  if (!insertOverride && (!existingRuns || existingRuns.length === 0)) return undefined;
  if (!oldText) {
    return normalizeCellTextRuns([{
      text: newText,
      ...(insertOverride ? { style: insertOverride } : {}),
    }], baseStyle);
  }
  const runs = existingRuns?.length ? resolvedCellTextRuns(oldText, existingRuns) : [{ text: oldText }];
  if (oldText === newText) return normalizeCellTextRuns(runs, baseStyle);

  let prefix = 0;
  const minLen = Math.min(oldText.length, newText.length);
  while (prefix < minLen && oldText[prefix] === newText[prefix]) {
    prefix++;
  }

  let suffix = 0;
  while (
    suffix < oldText.length - prefix &&
    suffix < newText.length - prefix &&
    oldText[oldText.length - 1 - suffix] === newText[newText.length - 1 - suffix]
  ) {
    suffix++;
  }

  const oldMidEnd = oldText.length - suffix;
  const insertedText = newText.slice(prefix, newText.length - suffix);

  let insertStyle: CellRunStyle | undefined;
  let pos = 0;
  for (const run of runs) {
    const nextPos = pos + run.text.length;
    if (prefix <= nextPos) {
      insertStyle = run.style;
      break;
    }
    pos = nextPos;
  }
  if (insertOverride) insertStyle = mergeRunPatch(insertStyle, insertOverride, baseStyle);

  const nextRuns: CellTextRun[] = [];
  let cursor = 0;
  let inserted = false;
  for (const run of runs) {
    const runStart = cursor;
    const runEnd = cursor + run.text.length;
    cursor = runEnd;

    if (runEnd <= prefix) {
      nextRuns.push(run);
      continue;
    }
    if (!inserted && runStart <= prefix) {
      if (prefix > runStart) {
        nextRuns.push({
          text: run.text.slice(0, prefix - runStart),
          ...(run.style ? { style: run.style } : {}),
        });
      }
      if (insertedText.length > 0) {
        nextRuns.push({
          text: insertedText,
          ...(insertStyle ? { style: insertStyle } : {}),
        });
      }
      inserted = true;
    }
    if (runEnd > oldMidEnd) {
      const keepFrom = Math.max(0, oldMidEnd - runStart);
      nextRuns.push({
        text: run.text.slice(keepFrom),
        ...(run.style ? { style: run.style } : {}),
      });
    }
  }
  if (!inserted && insertedText.length > 0) {
    nextRuns.push({
      text: insertedText,
      ...(insertStyle ? { style: insertStyle } : {}),
    });
  }
  return normalizeCellTextRuns(nextRuns, baseStyle);
}

/**
 * Propagates whole-cell font style changes to existing rich-text runs by stripping
 * run overrides for properties that changed at the cell level, then normalizing against `nextBase`.
 */
export function propagateCellFontStyleToRuns(
  runs: readonly CellTextRun[] | undefined,
  priorBase: CellStyle | undefined,
  nextBase: CellStyle | undefined,
): CellTextRun[] | undefined {
  if (!runs || runs.length === 0) return undefined;
  const changedKeys = new Set<keyof CellRunStyle>();
  for (const key of cellRunStyleKeys) {
    if (booleanRunKeys.has(key)) {
      if (Boolean(priorBase?.[key]) !== Boolean(nextBase?.[key])) {
        changedKeys.add(key);
      }
    } else if (priorBase?.[key] !== nextBase?.[key]) {
      changedKeys.add(key);
    }
  }
  if (changedKeys.size === 0) {
    return normalizeCellTextRuns(runs, nextBase);
  }
  const stripped: CellTextRun[] = runs.map(run => {
    if (!run.style) return run;
    const nextStyle: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(run.style)) {
      if (!changedKeys.has(k as keyof CellRunStyle) && v !== undefined) {
        nextStyle[k] = v;
      }
    }
    return Object.keys(nextStyle).length > 0
      ? { text: run.text, style: nextStyle as CellRunStyle }
      : { text: run.text };
  });
  return normalizeCellTextRuns(stripped, nextBase);
}

export interface CellRunStyleQuery {
  readonly style: CellStyle;
  readonly mixed: {
    readonly fontFamily: boolean;
    readonly fontSize: boolean;
    readonly bold: boolean;
    readonly italic: boolean;
    readonly underline: boolean;
    readonly strikethrough: boolean;
    readonly textRgb: boolean;
    readonly script: boolean;
  };
}

const emptyMixed: CellRunStyleQuery['mixed'] = {
  fontFamily: false,
  fontSize: false,
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  textRgb: false,
  script: false,
};

/**
 * Maps a font appearance patch onto run overrides. Present boolean `undefined`
 * values become explicit `false` so a toggle can override a bold or underlined base style.
 */
export function fontAppearanceToRunPatch(patch: CellRunStylePatch): CellRunStylePatch {
  const out: Record<string, unknown> = {};
  for (const key of cellRunStyleKeys) {
    if (!Object.prototype.hasOwnProperty.call(patch, key)) continue;
    const value = patch[key];
    out[key] = booleanRunKeys.has(key) && value === undefined ? false : value;
  }
  return out;
}

function runStyleAt(base: CellStyle | undefined, run: CellTextRun | undefined, typing?: CellRunStyle): CellStyle {
  return resolveRunCellStyle(resolveRunCellStyle(base, run?.style), typing) ?? {};
}

/**
 * Effective font for a caret or character range. A collapsed caret uses the run
 * before the caret, then `typing`. A range reports keys that differ as mixed.
 */
export function queryCellRunStyle(
  text: string,
  existingRuns: readonly CellTextRun[] | undefined,
  baseStyle: CellStyle | undefined,
  rawStart: number,
  rawEnd: number,
  typing?: CellRunStyle,
): CellRunStyleQuery {
  const start = Math.max(0, Math.min(text.length, Math.min(rawStart, rawEnd)));
  const end = Math.max(0, Math.min(text.length, Math.max(rawStart, rawEnd)));
  const runs = text ? resolvedCellTextRuns(text, existingRuns) : [];
  if (runs.length === 0) return { style: runStyleAt(baseStyle, undefined, typing), mixed: emptyMixed };
  if (start === end) {
    const index = Math.max(0, start - 1);
    let pos = 0;
    let chosen = runs[0]!;
    for (const run of runs) {
      if (index < pos + run.text.length) {
        chosen = run;
        break;
      }
      pos += run.text.length;
    }
    return { style: runStyleAt(baseStyle, chosen, typing), mixed: emptyMixed };
  }
  const picked: CellStyle[] = [];
  let pos = 0;
  for (const run of runs) {
    const runStart = pos;
    const runEnd = pos + run.text.length;
    pos = runEnd;
    if (runEnd > start && runStart < end) picked.push(runStyleAt(baseStyle, run));
  }
  if (picked.length === 0) return { style: runStyleAt(baseStyle, undefined, typing), mixed: emptyMixed };
  const mixed = { ...emptyMixed };
  const style: Record<string, unknown> = { ...picked[0] };
  const underlineKeys = ['underline', 'doubleUnderline', 'underlineKind'] as const;
  let underlineDiffers = false;
  for (const key of cellRunStyleKeys) {
    const first = picked[0]![key];
    const differs = picked.some(item => item[key] !== first);
    if (underlineKeys.includes(key as typeof underlineKeys[number]) && differs) underlineDiffers = true;
    if (key === 'underline' || key === 'doubleUnderline' || key === 'underlineKind') continue;
    if (differs) {
      if (key === 'fontFamily' || key === 'fontSize' || key === 'bold' || key === 'italic' || key === 'strikethrough' || key === 'textRgb' || key === 'script') {
        mixed[key] = true;
      }
      delete style[key];
    }
  }
  mixed.underline = underlineDiffers;
  if (underlineDiffers) {
    delete style.underline;
    delete style.doubleUnderline;
    delete style.underlineKind;
  }
  return { style: style as CellStyle, mixed };
}

export function stepFontSizeInCellTextRange(
  text: string,
  existingRuns: readonly CellTextRun[] | undefined,
  baseStyle: CellStyle | undefined,
  rawStart: number,
  rawEnd: number,
  direction: 1 | -1,
): CellTextRun[] | undefined {
  const start = Math.max(0, Math.min(text.length, Math.min(rawStart, rawEnd)));
  const end = Math.max(0, Math.min(text.length, Math.max(rawStart, rawEnd)));
  const baseSize = baseStyle?.fontSize ?? 11;
  const runs = resolvedCellTextRuns(text, existingRuns);
  if (start >= end || runs.length === 0) return normalizeCellTextRuns(runs, baseStyle);
  const result: CellTextRun[] = [];
  let cursor = 0;
  for (const run of runs) {
    const runStart = cursor;
    const runEnd = cursor + run.text.length;
    cursor = runEnd;
    if (runEnd <= start || runStart >= end) {
      result.push(run);
      continue;
    }
    if (runStart < start) {
      result.push({
        text: run.text.slice(0, start - runStart),
        ...(run.style ? { style: run.style } : {}),
      });
    }
    const overlapStart = Math.max(0, start - runStart);
    const overlapEnd = Math.min(run.text.length, end - runStart);
    const nextSize = stepFontSizeValue(run.style?.fontSize ?? baseSize, direction);
    const nextStyle = mergeRunPatch(run.style, { fontSize: nextSize }, baseStyle);
    result.push({
      text: run.text.slice(overlapStart, overlapEnd),
      ...(nextStyle ? { style: nextStyle } : {}),
    });
    if (runEnd > end) {
      result.push({
        text: run.text.slice(end - runStart),
        ...(run.style ? { style: run.style } : {}),
      });
    }
  }
  return normalizeCellTextRuns(result, baseStyle);
}
