import type { DrawingTextRun, DrawingTextStyle } from './drawing';
import { stepFontSizeValue } from './formats/appearance';

export type DrawingTextStylePatchMap = {
  readonly [K in keyof DrawingTextStyle]?: DrawingTextStyle[K] | undefined;
};

function cleanStyle(style: DrawingTextStyle | undefined): DrawingTextStyle | undefined {
  if (!style) return undefined;
  const entries = Object.entries(style).filter(([, v]) => v !== undefined);
  if (entries.length === 0) return undefined;
  return Object.fromEntries(entries) as DrawingTextStyle;
}

function stableStyleKey(style: DrawingTextStyle | undefined): string {
  if (!style) return '';
  const cleaned = cleanStyle(style);
  if (!cleaned) return '';
  const keys = Object.keys(cleaned).sort();
  return JSON.stringify(keys.map(k => [k, (cleaned as Record<string, unknown>)[k]]));
}

export function normalizeTextRuns(runs: readonly DrawingTextRun[]): DrawingTextRun[] {
  const out: DrawingTextRun[] = [];
  for (const run of runs) {
    if (run.text.length === 0) continue;
    const style = cleanStyle(run.style);
    const prev = out[out.length - 1];
    if (prev && stableStyleKey(prev.style) === stableStyleKey(style)) {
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
  return out;
}

export function resolvedTextRuns(
  text: string,
  runs?: readonly DrawingTextRun[],
): DrawingTextRun[] {
  if (!text) return [];
  if (!runs || runs.length === 0) return [{ text }];
  const joined = runs.map(r => r.text).join('');
  if (joined === text) return normalizeTextRuns(runs);
  return [{ text }];
}

function mergeStyle(
  base: DrawingTextStyle | undefined,
  patch: DrawingTextStylePatchMap,
): DrawingTextStyle | undefined {
  const merged: Record<string, unknown> = { ...base };
  for (const [k, v] of Object.entries(patch)) {
    if (v === undefined) delete merged[k];
    else merged[k] = v;
  }
  return cleanStyle(merged as DrawingTextStyle);
}

export function applyStyleToTextRange(
  text: string,
  existingRuns: readonly DrawingTextRun[] | undefined,
  rawStart: number,
  rawEnd: number,
  patch: DrawingTextStylePatchMap,
): DrawingTextRun[] {
  const start = Math.max(0, Math.min(text.length, Math.min(rawStart, rawEnd)));
  const end = Math.max(0, Math.min(text.length, Math.max(rawStart, rawEnd)));
  const runs = resolvedTextRuns(text, existingRuns);
  if (start >= end || runs.length === 0) return runs;

  const result: DrawingTextRun[] = [];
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
    const nextStyle = mergeStyle(run.style, patch);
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
  return normalizeTextRuns(result);
}

export function updateTextPreservingRuns(
  oldText: string,
  existingRuns: readonly DrawingTextRun[] | undefined,
  newText: string,
): DrawingTextRun[] {
  if (!newText) return [];
  if (!existingRuns || existingRuns.length === 0) return [];
  const runs = resolvedTextRuns(oldText, existingRuns);
  if (oldText === newText) return runs;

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

  // Pick insertion style from the run touching the cursor/prefix
  let insertStyle: DrawingTextStyle | undefined;
  let pos = 0;
  for (const run of runs) {
    const nextPos = pos + run.text.length;
    if (prefix <= nextPos) {
      insertStyle = run.style;
      break;
    }
    pos = nextPos;
  }

  const nextRuns: DrawingTextRun[] = [];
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
  return normalizeTextRuns(nextRuns);
}

export function stepFontSizeInTextRange(
  text: string,
  existingRuns: readonly DrawingTextRun[] | undefined,
  baseSize: number,
  rawStart: number,
  rawEnd: number,
  direction: 1 | -1,
): DrawingTextRun[] {
  const start = Math.max(0, Math.min(text.length, Math.min(rawStart, rawEnd)));
  const end = Math.max(0, Math.min(text.length, Math.max(rawStart, rawEnd)));
  const runs = resolvedTextRuns(text, existingRuns);
  if (start >= end || runs.length === 0) return runs;

  const result: DrawingTextRun[] = [];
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
    const currentSize = run.style?.fontSize ?? baseSize;
    const nextSize = stepFontSizeValue(currentSize, direction);
    const nextStyle = cleanStyle({ ...run.style, fontSize: nextSize });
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
  return normalizeTextRuns(result);
}

export function stepWholeShapeFontSize(
  _text: string,
  existingRuns: readonly DrawingTextRun[] | undefined,
  baseStyle: DrawingTextStyle | undefined,
  direction: 1 | -1,
): { readonly textStyle: DrawingTextStyle; readonly textRuns: DrawingTextRun[] | undefined } {
  const baseSize = baseStyle?.fontSize ?? 11;
  const nextBaseSize = stepFontSizeValue(baseSize, direction);
  const nextTextStyle: DrawingTextStyle = { ...baseStyle, fontSize: nextBaseSize };
  if (!existingRuns || existingRuns.length === 0) {
    return { textStyle: nextTextStyle, textRuns: undefined };
  }

  const mapped = existingRuns.map(run => {
    const explicitSize = run.style?.fontSize;
    if (explicitSize === undefined) return run;
    const stepped = stepFontSizeValue(explicitSize, direction);
    if (stepped === nextBaseSize) {
      const { fontSize: _drop, ...restStyle } = run.style ?? {};
      const cleaned = cleanStyle(restStyle as DrawingTextStyle);
      return cleaned ? { text: run.text, style: cleaned } : { text: run.text };
    }
    return { text: run.text, style: { ...run.style, fontSize: stepped } };
  });
  const normalized = normalizeTextRuns(mapped);
  const hasAnyRunStyle = normalized.some(r => r.style && Object.keys(r.style).length > 0);
  return {
    textStyle: nextTextStyle,
    textRuns: hasAnyRunStyle ? normalized : undefined,
  };
}

export function getEffectiveStyleAtRange(
  text: string,
  existingRuns: readonly DrawingTextRun[] | undefined,
  baseStyle: DrawingTextStyle | undefined,
  rawStart: number,
  rawEnd: number,
): DrawingTextStyle {
  const start = Math.max(0, Math.min(text.length, Math.min(rawStart, rawEnd)));
  const end = Math.max(0, Math.min(text.length, Math.max(rawStart, rawEnd)));
  const runs = resolvedTextRuns(text, existingRuns);
  if (runs.length === 0) return baseStyle ?? {};

  let cursor = 0;
  for (const run of runs) {
    const runStart = cursor;
    const runEnd = cursor + run.text.length;
    cursor = runEnd;
    if (start < end ? (runEnd > start && runStart < end) : start <= runEnd) {
      return { ...baseStyle, ...run.style };
    }
  }
  return baseStyle ?? {};
}

export function clearRunKeysForWholeShapePatch(
  existingRuns: readonly DrawingTextRun[] | undefined,
  patch: DrawingTextStylePatchMap,
): DrawingTextRun[] | undefined {
  if (!existingRuns || existingRuns.length === 0) return undefined;
  const patchKeys = new Set(Object.keys(patch));
  if (patchKeys.size === 0) return [...existingRuns];

  const stripped = existingRuns.map(run => {
    if (!run.style) return run;
    const filteredEntries = Object.entries(run.style).filter(([k, v]) => v !== undefined && !patchKeys.has(k));
    if (filteredEntries.length === 0) return { text: run.text };
    return {
      text: run.text,
      style: Object.fromEntries(filteredEntries) as DrawingTextStyle,
    };
  });
  const normalized = normalizeTextRuns(stripped);
  if (normalized.every(r => !r.style || Object.keys(r.style).length === 0)) {
    return undefined;
  }
  return normalized;
}
