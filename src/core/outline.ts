import type { AxisDimension, SheetDocument } from './workbook';

export const outlineLimits = Object.freeze({ maxLevel: 7 });

export interface OutlineGroup {
  readonly level: number;
  readonly start: number;
  readonly end: number;
  readonly summaryIndex: number;
  readonly collapsed: boolean;
}

export function effectiveOutlineSettings(sheet: SheetDocument): { readonly summaryBelow: boolean; readonly summaryRight: boolean } {
  return {
    summaryBelow: sheet.outline?.summaryBelow !== false,
    summaryRight: sheet.outline?.summaryRight !== false,
  };
}

export function isDimensionEmpty(dim: AxisDimension): boolean {
  return dim.size === undefined && !dim.hidden && !dim.style && !dim.outlineLevel && !dim.collapsed;
}

export function maxOutlineLevel(dimensions: readonly AxisDimension[]): number {
  let max = 0;
  for (const dim of dimensions) {
    const level = dim.outlineLevel ?? 0;
    if (level > max) max = level;
  }
  return Math.min(outlineLimits.maxLevel, max);
}

/**
 * Computes contiguous outline groups at each level (1..maxLevel) from sparse AxisDimension records.
 * Groups are ordered by ascending level, then ascending start index.
 */
export function computeOutlineGroups(
  dimensions: readonly AxisDimension[],
  summaryAfter: boolean,
  maxIndex: number,
): readonly OutlineGroup[] {
  const maxLevel = maxOutlineLevel(dimensions);
  if (maxLevel === 0) return [];

  const byIndex = new Map<number, AxisDimension>();
  const outlined: AxisDimension[] = [];
  for (const dim of dimensions) {
    byIndex.set(dim.index, dim);
    if ((dim.outlineLevel ?? 0) > 0) outlined.push(dim);
  }
  outlined.sort((a, b) => a.index - b.index);

  const groups: OutlineGroup[] = [];
  for (let level = 1; level <= maxLevel; level++) {
    let runStart = 0;
    let runEnd = 0;
    const flush = () => {
      if (runStart <= 0) return;
      const summaryIndex = summaryAfter ? Math.min(maxIndex, runEnd + 1) : Math.max(1, runStart - 1);
      const summaryDim = byIndex.get(summaryIndex);
      let allHidden = runEnd >= runStart;
      if (allHidden) {
        for (let idx = runStart; idx <= runEnd; idx++) {
          if (!byIndex.get(idx)?.hidden) {
            allHidden = false;
            break;
          }
        }
      }
      groups.push({
        level,
        start: runStart,
        end: runEnd,
        summaryIndex,
        collapsed: summaryDim?.collapsed === true || allHidden,
      });
      runStart = 0;
      runEnd = 0;
    };

    for (const dim of outlined) {
      if ((dim.outlineLevel ?? 0) < level) continue;
      if (runStart === 0) {
        runStart = dim.index;
        runEnd = dim.index;
      } else if (dim.index === runEnd + 1) {
        runEnd = dim.index;
      } else {
        flush();
        runStart = dim.index;
        runEnd = dim.index;
      }
    }
    flush();
  }
  return groups;
}
