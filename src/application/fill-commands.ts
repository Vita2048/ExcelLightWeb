import { assertNoPartialCseOverlap } from '../core/cse-arrays';
import { excelDateParts } from '../core/date-serial-probe';
import { formatCellValue } from '../core/formats/cell-format';
import { temporalParts } from '../core/formats/format-code';
import { formatLocale } from '../core/formats/format-locales';
import { inferFormulaNumberFormat } from '../core/formats/formula-auto-format';
import { parseTemporalEntry } from '../core/formats/temporal';
import { copyReferences, intersection, type ReferenceBox } from '../core/formula-references';
import { assertSheetUnlockedForEdit } from '../core/protection';
import {
  DocumentError,
  documentLimits as limits,
  findCell,
  resolvedCellStyle,
  type CellContent,
  type CellDocument,
  type CellExtent,
  type CellStyle,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { requireDocument } from '../core/workbook-validation';
import { transformPythonBlock } from '../python/references';
import { builtinCustomSortLists } from './data-commands';
import { checkedSheet, type EditRange } from './editing-commands';
import { unlockedRangesForSheet, type WorkbookSnapshot } from './workbook-protocol';
import type { CellEdit, SetCellsCommand } from './workbook-session';

export type SeriesIn = 'rows' | 'columns';
export type SeriesType = 'linear' | 'growth' | 'date' | 'autoFill';
export type SeriesDateUnit = 'day' | 'weekday' | 'month' | 'year';

export interface FillSeriesOptions {
  readonly seriesIn: SeriesIn;
  readonly type: SeriesType;
  readonly dateUnit: SeriesDateUnit;
  readonly trend: boolean;
  readonly stepValue: number;
  readonly stopValue?: number;
}

export interface FillJustifyOptions {
  readonly measureText?: (text: string, fontFamily: string, fontSize: number, bold: boolean) => number;
}

export interface FillJustifyResult {
  readonly command: SetCellsCommand;
  readonly lineCount: number;
  readonly extendedBelow: boolean;
}

const DAY_MS = 86_400_000;
const EPOCH_MS = Date.UTC(1899, 11, 31);
const MARCH_1900_MS = Date.UTC(1900, 2, 1);
const LAST_SERIAL = 2_958_465;

function extentBox(extent: CellExtent): ReferenceBox {
  return {
    top: extent.row,
    left: extent.column,
    bottom: extent.row + extent.rows - 1,
    right: extent.column + extent.columns - 1,
  };
}

function datePartsToSerial(year: number, month: number, day: number): number {
  if (year === 1900 && month === 2 && day === 29) return 60;
  const stamp = Date.UTC(year, month - 1, day);
  return (stamp - EPOCH_MS) / DAY_MS + (stamp >= MARCH_1900_MS ? 1 : 0);
}

function daysInMonth(year: number, month: number): number {
  if (year === 1900 && month === 2) return 29;
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

function isWeekdaySerial(daySerial: number): boolean {
  const day = Math.floor(daySerial);
  // Excel serial 60 is the fictitious 1900-02-29 (treated as Wednesday).
  if (day === 60) return true;
  if (day < 1) return false;
  // Serial 1 = 1900-01-01 (Monday). Adjust for serial 60 skip after day 60.
  const effectiveDay = day > 60 ? day - 1 : day;
  const dow = (effectiveDay - 1) % 7; // 0=Mon .. 4=Fri, 5=Sat, 6=Sun
  return dow < 5;
}

function addWeekdays(baseDay: number, step: number): number {
  const steps = Math.trunc(step);
  if (steps === 0) return baseDay;
  const dir = steps > 0 ? 1 : -1;
  let remaining = Math.abs(steps);
  let cur = Math.floor(baseDay);
  while (remaining > 0) {
    cur += dir;
    if (cur < 0 || cur > LAST_SERIAL) return NaN;
    if (isWeekdaySerial(cur)) remaining -= 1;
  }
  return cur;
}

function addMonths(baseDay: number, months: number): number {
  const [y, m, d] = excelDateParts(Math.floor(baseDay));
  const totalMonths = y * 12 + (m - 1) + Math.trunc(months);
  if (totalMonths < 1900 * 12) return NaN;
  const targetYear = Math.floor(totalMonths / 12);
  const targetMonth = (totalMonths % 12) + 1;
  const targetDay = Math.min(d, daysInMonth(targetYear, targetMonth));
  const serial = datePartsToSerial(targetYear, targetMonth, targetDay);
  return serial >= 0 && serial <= LAST_SERIAL ? serial : NaN;
}

function addYears(baseDay: number, years: number): number {
  const [y, m, d] = excelDateParts(Math.floor(baseDay));
  const targetYear = y + Math.trunc(years);
  if (targetYear < 1900 || targetYear > 9999) return NaN;
  const targetDay = Math.min(d, daysInMonth(targetYear, m));
  const serial = datePartsToSerial(targetYear, m, targetDay);
  return serial >= 0 && serial <= LAST_SERIAL ? serial : NaN;
}

function isDateFormatted(style: CellStyle | undefined): boolean {
  return Boolean(temporalParts(style?.numberFormat).date);
}

function numericCellValue(cell: CellDocument | undefined): number | undefined {
  if (!cell) return undefined;
  if (cell.content.kind === 'number') return cell.content.value;
  if ((cell.content.kind === 'formula' || cell.content.kind === 'python') && cell.cache?.kind === 'number') {
    return cell.cache.value;
  }
  return undefined;
}

function parseDateString(text: string, styleFormat: string | undefined, locale: string | undefined): number | undefined {
  const trimmed = text.trim();
  if (!trimmed) return undefined;
  const effectiveFormat = styleFormat && temporalParts(styleFormat).date
    ? styleFormat
    : formatLocale(locale).shortDate;
  return parseTemporalEntry(trimmed, effectiveFormat, locale)
    ?? parseTemporalEntry(trimmed, 'dd.mm.yyyy', 'cs-CZ')
    ?? parseTemporalEntry(trimmed, 'm/d/yyyy', 'en-US');
}

function resolveSeriesDateFormat(
  document: WorkbookDocument,
  sheetId: string,
  cell: CellDocument | undefined,
  style: CellStyle | undefined,
  locale: string | undefined,
): string {
  if (style?.numberFormat && temporalParts(style.numberFormat).date) {
    return style.numberFormat;
  }
  if (cell?.content.kind === 'formula') {
    const inferred = inferFormulaNumberFormat(document, sheetId, cell.content.source, locale);
    if (inferred && temporalParts(inferred).date) return inferred;
  }
  return formatLocale(locale).shortDate;
}

function dateStartValue(
  cell: CellDocument | undefined,
  style: CellStyle | undefined,
  locale: string | undefined,
): number | undefined {
  const num = numericCellValue(cell);
  if (num !== undefined) return num;
  if (cell?.content.kind === 'text') {
    return parseDateString(cell.content.value, style?.numberFormat, locale);
  }
  return undefined;
}

function hasPassedStop(value: number, start: number, step: number, stop: number | undefined, isGrowth: boolean): boolean {
  if (stop === undefined) return false;
  const eps = 1e-12 * Math.max(1, Math.abs(stop));
  if (isGrowth) {
    if (start === 0) return false;
    const increasing = stop >= start;
    return increasing ? value > stop + eps : value < stop - eps;
  }
  if (step > 0) return value > stop + eps;
  if (step < 0) return value < stop - eps;
  return false;
}

function olsLinear(points: readonly (readonly [number, number])[]): { a: number; b: number } {
  const n = points.length;
  let sumX = 0;
  let sumY = 0;
  let sumXX = 0;
  let sumXY = 0;
  for (const [x, y] of points) {
    sumX += x;
    sumY += y;
    sumXX += x * x;
    sumXY += x * y;
  }
  const denom = n * sumXX - sumX * sumX;
  if (Math.abs(denom) < 1e-15) {
    return { a: sumY / n, b: 0 };
  }
  const b = (n * sumXY - sumX * sumY) / denom;
  const a = (sumY - b * sumX) / n;
  return { a, b };
}

function assertEditableRange(basis: WorkbookSnapshot, sheet: SheetDocument, range: EditRange, label: string): void {
  const total = range.rows * range.columns;
  requireDocument(total <= limits.cells, `Cannot ${label} more than ${limits.cells.toLocaleString()} cells at once.`);
  assertSheetUnlockedForEdit(sheet, range, unlockedRangesForSheet(basis, sheet.id));
  assertNoPartialCseOverlap(sheet, [range]);
  requireDocument(!sheet.merges.some(merge => intersection(extentBox(merge), extentBox(range))),
    `Unmerge cells before using ${label}.`);
}

function assertNotPythonSpillCell(cell: CellDocument | undefined, label: string): void {
  requireDocument(
    !cell?.spillOwner && !(cell?.content.kind === 'python' && cell.content.block?.spillActive),
    `Cannot modify part of a Python spill with ${label}.`,
  );
}

function preserveCasing(sample: string, target: string): string {
  if (sample.length === 0) return target;
  if (sample === sample.toUpperCase() && sample !== sample.toLowerCase()) {
    return target.toUpperCase();
  }
  if (sample === sample.toLowerCase() && sample !== sample.toUpperCase()) {
    return target.toLowerCase();
  }
  if (sample[0] === sample[0]?.toUpperCase() && sample.slice(1) === sample.slice(1).toLowerCase()) {
    return target[0] ? target[0].toUpperCase() + target.slice(1).toLowerCase() : target;
  }
  return target;
}

function matchCustomList(
  seeds: readonly string[],
  lists: readonly (readonly string[])[],
): { list: readonly string[]; startIndex: number; step: number; sample: string } | undefined {
  if (seeds.length === 0) return undefined;
  const lowerSeeds = seeds.map(s => s.trim().toLowerCase());
  for (const list of lists) {
    if (list.length < 2) continue;
    const lowerList = list.map(v => v.trim().toLowerCase());
    const firstIdx = lowerList.indexOf(lowerSeeds[0]!);
    if (firstIdx < 0) continue;
    if (lowerSeeds.length === 1) {
      return { list, startIndex: firstIdx, step: 1, sample: seeds[0]! };
    }
    // Check if subsequent seeds follow a consistent cyclic step.
    const secondIdx = lowerList.indexOf(lowerSeeds[1]!);
    if (secondIdx < 0) continue;
    const step = (secondIdx - firstIdx + list.length) % list.length;
    if (step === 0) continue;
    let matches = true;
    for (let i = 2; i < lowerSeeds.length; i++) {
      const expected = (firstIdx + i * step) % list.length;
      if (lowerList[expected] !== lowerSeeds[i]) {
        matches = false;
        break;
      }
    }
    if (matches) {
      return { list, startIndex: firstIdx, step, sample: seeds[0]! };
    }
  }
  return undefined;
}

function parseTrailingNumber(text: string): { prefix: string; num: number; width: number } | undefined {
  const m = /^(.+?)(\d+)$/u.exec(text);
  if (!m) return undefined;
  const numStr = m[2]!;
  return {
    prefix: m[1]!,
    num: Number(numStr),
    width: numStr.length > 1 && numStr.startsWith('0') ? numStr.length : 0,
  };
}

function normalizeStyleForEdit(style: CellStyle | undefined): CellStyle | undefined {
  return style && Object.keys(style).length > 0 ? style : undefined;
}

function emptyCommand(label: string): SetCellsCommand {
  return { kind: 'set-cells', label, edits: [] };
}

export function inferSeriesDefaults(
  sheet: SheetDocument,
  range: EditRange,
  document?: WorkbookDocument,
  locale?: string,
): FillSeriesOptions {
  const seriesIn: SeriesIn = range.rows > 1 && range.rows >= range.columns ? 'columns' : 'rows';
  const first = findCell(sheet, { row: range.row, column: range.column });
  const firstStyle = resolvedCellStyle(sheet, { row: range.row, column: range.column }, first);
  const firstNum = numericCellValue(first);
  const firstInferredFormat = document && first?.content.kind === 'formula'
    ? inferFormulaNumberFormat(document, sheet.id, first.content.source, locale)
    : undefined;
  const isDate = (firstNum !== undefined && (
    isDateFormatted(firstStyle) || Boolean(firstInferredFormat && temporalParts(firstInferredFormat).date)
  )) || (first?.content.kind === 'text' && parseDateString(first.content.value, firstStyle?.numberFormat, locale) !== undefined);
  let stepValue = 1;
  const secondCoord = seriesIn === 'columns'
    ? (range.rows >= 2 ? { row: range.row + 1, column: range.column } : undefined)
    : (range.columns >= 2 ? { row: range.row, column: range.column + 1 } : undefined);
  if (firstNum !== undefined && secondCoord) {
    const second = findCell(sheet, secondCoord);
    const secondNum = numericCellValue(second);
    if (secondNum !== undefined) {
      stepValue = Number((secondNum - firstNum).toPrecision(12));
    }
  }
  return {
    seriesIn,
    type: isDate ? 'date' : 'linear',
    dateUnit: 'day',
    trend: false,
    stepValue,
  };
}

export function fillSeries(
  basis: WorkbookSnapshot,
  range: EditRange,
  options: FillSeriesOptions,
  makeId: () => string,
  customLists: readonly (readonly string[])[] = [],
  locale?: string,
): SetCellsCommand {
  const sheet = checkedSheet(basis, range);
  assertEditableRange(basis, sheet, range, 'Fill Series');

  const { seriesIn, type, dateUnit, trend, stepValue, stopValue } = options;
  if (!trend && type !== 'autoFill') {
    requireDocument(Number.isFinite(stepValue), 'Enter a valid step value.');
  }
  if (stopValue !== undefined) {
    requireDocument(Number.isFinite(stopValue), 'Enter a valid stop value.');
  }

  const isVertical = seriesIn === 'columns';
  const edits: CellEdit[] = [];

  const pushNumberEdit = (row: number, col: number, value: number, sourceStyle: CellStyle | undefined) => {
    const existing = findCell(sheet, { row, column: col });
    assertNotPythonSpillCell(existing, 'Fill Series');
    const rounded = Number.isFinite(value) ? (Object.is(value, -0) ? 0 : value) : NaN;
    requireDocument(Number.isFinite(rounded), 'Series value exceeded numeric limits.');
    const targetStyle = normalizeStyleForEdit(existing?.style) ?? normalizeStyleForEdit(sourceStyle);
    edits.push({
      target: { sheetId: sheet.id, row, column: col },
      content: { kind: 'number', value: rounded },
      preserveStyle: targetStyle === undefined,
      ...(targetStyle !== undefined && { style: targetStyle }),
      preserveRichText: false,
      resetCache: true,
    });
  };

  // Single-cell selection: only extend when stopValue is provided for linear/growth/date without trend.
  if (range.rows === 1 && range.columns === 1) {
    if (type === 'autoFill' || trend || stopValue === undefined) {
      return emptyCommand('Fill Series');
    }
    const anchor = findCell(sheet, { row: range.row, column: range.column });
    const anchorStyle = resolvedCellStyle(sheet, { row: range.row, column: range.column }, anchor);
    const start = type === 'date'
      ? dateStartValue(anchor, anchorStyle, locale)
      : numericCellValue(anchor);
    if (start === undefined) {
      return emptyCommand('Fill Series');
    }
    assertNotPythonSpillCell(anchor, 'Fill Series');
    const sourceStyle = type === 'date' && !isDateFormatted(anchorStyle)
      ? { ...anchorStyle, numberFormat: resolveSeriesDateFormat(basis.document, sheet.id, anchor, anchorStyle, locale) }
      : anchorStyle;
    const maxOffset = (isVertical ? limits.rows - range.row : limits.columns - range.column);
    const maxSteps = Math.min(maxOffset, limits.cells - 1);

    if (type === 'linear') {
      requireDocument(stepValue !== 0 || stopValue === start, 'Step value cannot be 0 when filling to a stop value.');
    } else if (type === 'growth') {
      requireDocument(
        (stepValue > 0 && stepValue !== 1) || stopValue === start || start === 0,
        'Growth series requires a positive step value other than 1 when filling to a stop value.',
      );
    } else if (type === 'date') {
      requireDocument(stepValue !== 0 || stopValue === start, 'Step value cannot be 0 when filling to a stop value.');
    }

    const generated: number[] = [];
    const baseDay = Math.floor(start);
    const frac = start - baseDay;
    let prevDay = baseDay;
    for (let i = 1; i <= maxSteps; i++) {
      let next: number;
      if (type === 'linear') {
        next = start + i * stepValue;
      } else if (type === 'growth') {
        next = start * Math.pow(stepValue, i);
      } else {
        // date
        if (dateUnit === 'day') {
          next = start + i * stepValue;
        } else if (dateUnit === 'weekday') {
          prevDay = addWeekdays(prevDay, stepValue);
          next = prevDay + frac;
        } else if (dateUnit === 'month') {
          next = addMonths(baseDay, i * stepValue) + frac;
        } else {
          next = addYears(baseDay, i * stepValue) + frac;
        }
      }
      if (!Number.isFinite(next)) break;
      if (type === 'date' && (next < 0 || next > LAST_SERIAL)) break;
      if (hasPassedStop(next, start, stepValue, stopValue, type === 'growth')) break;
      generated.push(next);
      if (stepValue === 0) break;
    }

    if (generated.length === 0) {
      return emptyCommand('Fill Series');
    }
    const extendedRange: EditRange = isVertical
      ? { sheetId: sheet.id, row: range.row, column: range.column, rows: generated.length + 1, columns: 1 }
      : { sheetId: sheet.id, row: range.row, column: range.column, rows: 1, columns: generated.length + 1 };
    assertEditableRange(basis, sheet, extendedRange, 'Fill Series');

    for (let i = 0; i < generated.length; i++) {
      const r = isVertical ? range.row + 1 + i : range.row;
      const c = isVertical ? range.column : range.column + 1 + i;
      pushNumberEdit(r, c, generated[i]!, sourceStyle);
    }
    return { kind: 'set-cells', label: 'Fill Series', edits };
  }

  const laneCount = isVertical ? range.columns : range.rows;
  const laneLen = isVertical ? range.rows : range.columns;
  const allLists: readonly (readonly string[])[] = [
    ...builtinCustomSortLists.map(entry => entry.values),
    ...customLists,
  ];

  const coordAt = (lane: number, idx: number) => ({
    row: isVertical ? range.row + idx : range.row + lane,
    column: isVertical ? range.column + lane : range.column + idx,
  });

  for (let lane = 0; lane < laneCount; lane++) {
    const startCoord = coordAt(lane, 0);
    const startCell = findCell(sheet, startCoord);
    const startStyle = resolvedCellStyle(sheet, startCoord, startCell);

    if (type === 'autoFill') {
      // Collect leading contiguous non-blank seed cells in this lane.
      const seeds: (CellDocument | undefined)[] = [];
      let seedLen = 0;
      for (let i = 0; i < laneLen; i++) {
        const c = coordAt(lane, i);
        const cell = findCell(sheet, c);
        if (!cell || cell.content.kind === 'blank') break;
        seeds.push(cell);
        seedLen++;
      }
      if (seedLen === 0 || seedLen >= laneLen) continue;

      const allNumbers = seeds.every(c => c?.content.kind === 'number');
      const allText = seeds.every(c => c?.content.kind === 'text');
      const firstIsDate = seeds[0]?.content.kind === 'number' && isDateFormatted(startStyle);

      if (allNumbers) {
        const nums = seeds.map(c => (c!.content as { kind: 'number'; value: number }).value);
        let a = nums[0]!;
        let b = 0;
        if (nums.length === 1) {
          b = firstIsDate ? 1 : 0;
        } else {
          const fit = olsLinear(nums.map((y, idx) => [idx, y] as const));
          a = fit.a;
          b = fit.b;
        }
        for (let i = seedLen; i < laneLen; i++) {
          const target = coordAt(lane, i);
          pushNumberEdit(target.row, target.column, a + b * i, startStyle);
        }
        continue;
      }

      if (allText) {
        const texts = seeds.map(c => (c!.content as { kind: 'text'; value: string }).value);
        const matchedList = matchCustomList(texts, allLists);
        if (matchedList) {
          for (let i = seedLen; i < laneLen; i++) {
            const target = coordAt(lane, i);
            const existing = findCell(sheet, target);
            assertNotPythonSpillCell(existing, 'Fill Series');
            const listIdx = (matchedList.startIndex + i * matchedList.step) % matchedList.list.length;
            const nextText = preserveCasing(matchedList.sample, matchedList.list[listIdx]!);
            const targetStyle = normalizeStyleForEdit(existing?.style) ?? normalizeStyleForEdit(startStyle);
            edits.push({
              target: { sheetId: sheet.id, row: target.row, column: target.column },
              content: { kind: 'text', value: nextText },
              preserveStyle: targetStyle === undefined,
              ...(targetStyle !== undefined && { style: targetStyle }),
              preserveRichText: false,
              resetCache: true,
            });
          }
          continue;
        }

        // Check quarter pattern (Q1..Q4 / Quarter 1..4) when single seed.
        if (texts.length === 1) {
          const quarterMatch = /^(Q|Quarter\s+)([1-4])$/iu.exec(texts[0]!.trim());
          if (quarterMatch) {
            const prefix = quarterMatch[1]!;
            const startQ = Number(quarterMatch[2]!);
            for (let i = seedLen; i < laneLen; i++) {
              const target = coordAt(lane, i);
              const existing = findCell(sheet, target);
              assertNotPythonSpillCell(existing, 'Fill Series');
              const q = ((startQ - 1 + i) % 4) + 1;
              const targetStyle = normalizeStyleForEdit(existing?.style) ?? normalizeStyleForEdit(startStyle);
              edits.push({
                target: { sheetId: sheet.id, row: target.row, column: target.column },
                content: { kind: 'text', value: `${prefix}${q}` },
                preserveStyle: targetStyle === undefined,
                ...(targetStyle !== undefined && { style: targetStyle }),
                preserveRichText: false,
                resetCache: true,
              });
            }
            continue;
          }
        }

        // Check trailing integer pattern ("Item 1" -> "Item 2", "Item 3" ...).
        const parsedTrailing = texts.map(parseTrailingNumber);
        if (
          parsedTrailing.every((p): p is NonNullable<typeof p> => p !== undefined) &&
          parsedTrailing.every(p => p.prefix === parsedTrailing[0]!.prefix)
        ) {
          const prefix = parsedTrailing[0]!.prefix;
          const width = parsedTrailing[0]!.width;
          const startNum = parsedTrailing[0]!.num;
          const step = parsedTrailing.length >= 2
            ? parsedTrailing[1]!.num - startNum
            : 1;
          for (let i = seedLen; i < laneLen; i++) {
            const target = coordAt(lane, i);
            const existing = findCell(sheet, target);
            assertNotPythonSpillCell(existing, 'Fill Series');
            const num = Math.max(0, startNum + i * step);
            const formatted = width > 0 ? String(num).padStart(width, '0') : String(num);
            const targetStyle = normalizeStyleForEdit(existing?.style) ?? normalizeStyleForEdit(startStyle);
            edits.push({
              target: { sheetId: sheet.id, row: target.row, column: target.column },
              content: { kind: 'text', value: `${prefix}${formatted}` },
              preserveStyle: targetStyle === undefined,
              ...(targetStyle !== undefined && { style: targetStyle }),
              preserveRichText: false,
              resetCache: true,
            });
          }
          continue;
        }
      }

      // Generic fallback: repeat seed cycle (translating formula/Python references).
      for (let i = seedLen; i < laneLen; i++) {
        const seedIdx = i % seedLen;
        const srcCoord = coordAt(lane, seedIdx);
        const srcCell = seeds[seedIdx]!;
        assertNotPythonSpillCell(srcCell, 'Fill Series');
        const target = coordAt(lane, i);
        const existing = findCell(sheet, target);
        assertNotPythonSpillCell(existing, 'Fill Series');
        const dr = target.row - srcCoord.row;
        const dc = target.column - srcCoord.column;
        let content: CellContent;
        if (srcCell.content.kind === 'formula') {
          content = { kind: 'formula', source: copyReferences(srcCell.content.source, dr, dc) };
        } else if (srcCell.content.kind === 'python' && srcCell.content.block) {
          const nextBlockId = makeId();
          content = {
            kind: 'python',
            blockId: nextBlockId,
            source: srcCell.content.source,
            block: {
              ...transformPythonBlock(srcCell.content.block, ref => copyReferences(ref, dr, dc)),
              status: 'never',
              placements: [],
            },
          };
        } else {
          content = srcCell.content;
        }
        const srcStyle = resolvedCellStyle(sheet, srcCoord, srcCell);
        const targetStyle = normalizeStyleForEdit(existing?.style) ?? normalizeStyleForEdit(srcStyle);
        edits.push({
          target: { sheetId: sheet.id, row: target.row, column: target.column },
          content,
          preserveStyle: targetStyle === undefined,
          ...(targetStyle !== undefined && { style: targetStyle }),
          preserveRichText: false,
          resetCache: true,
          ...(content.kind === 'formula' && srcCell.requiresExternalCalculation && { requiresExternalCalculation: true }),
        });
      }
      continue;
    }

    if (trend && (type === 'linear' || type === 'growth')) {
      const points: [number, number][] = [];
      for (let i = 0; i < laneLen; i++) {
        const cell = findCell(sheet, coordAt(lane, i));
        const val = numericCellValue(cell);
        if (val !== undefined) {
          if (type === 'growth' && val <= 0) continue;
          points.push([i, val]);
        }
      }
      if (points.length === 0) continue;
      if (type === 'linear') {
        if (points.length === 1) {
          const [i0, y0] = points[0]!;
          for (let i = 0; i < laneLen; i++) {
            const target = coordAt(lane, i);
            pushNumberEdit(target.row, target.column, y0 + (i - i0), startStyle);
          }
        } else {
          const { a, b } = olsLinear(points);
          for (let i = 0; i < laneLen; i++) {
            const target = coordAt(lane, i);
            pushNumberEdit(target.row, target.column, a + b * i, startStyle);
          }
        }
      } else {
        requireDocument(points.length >= 2, 'Growth trend requires at least two positive numeric values.');
        const { a, b } = olsLinear(points.map(([x, y]) => [x, Math.log(y)] as const));
        for (let i = 0; i < laneLen; i++) {
          const target = coordAt(lane, i);
          pushNumberEdit(target.row, target.column, Math.exp(a + b * i), startStyle);
        }
      }
      continue;
    }

    // Standard linear, growth, or date series from the leading numeric/cached-date/text-date cell in the lane.
    const start = type === 'date'
      ? dateStartValue(startCell, startStyle, locale)
      : numericCellValue(startCell);
    if (start === undefined) continue;
    if (type === 'date' && (start < 0 || start > LAST_SERIAL)) continue;

    const effectiveStyle = type === 'date' && !isDateFormatted(startStyle)
      ? { ...startStyle, numberFormat: resolveSeriesDateFormat(basis.document, sheet.id, startCell, startStyle, locale) }
      : startStyle;

    const baseDay = Math.floor(start);
    const frac = start - baseDay;
    let prevDay = baseDay;

    for (let i = 1; i < laneLen; i++) {
      let next: number;
      if (type === 'linear') {
        next = start + i * stepValue;
      } else if (type === 'growth') {
        next = start * Math.pow(stepValue, i);
      } else {
        if (dateUnit === 'day') {
          next = start + i * stepValue;
        } else if (dateUnit === 'weekday') {
          prevDay = addWeekdays(prevDay, stepValue);
          next = prevDay + frac;
        } else if (dateUnit === 'month') {
          next = addMonths(baseDay, i * stepValue) + frac;
        } else {
          next = addYears(baseDay, i * stepValue) + frac;
        }
      }
      if (!Number.isFinite(next)) break;
      if (type === 'date' && (next < 0 || next > LAST_SERIAL)) break;
      if (hasPassedStop(next, start, stepValue, stopValue, type === 'growth')) break;
      const target = coordAt(lane, i);
      pushNumberEdit(target.row, target.column, next, effectiveStyle);
    }
  }

  return { kind: 'set-cells', label: 'Fill Series', edits };
}

function defaultMeasureText(text: string, _fontFamily: string, fontSize: number, bold: boolean): number {
  return text.length * fontSize * (bold ? 0.64 : 0.6);
}

function wrapParagraph(
  words: readonly string[],
  maxWidthPx: number,
  measure: (text: string) => number,
): string[] {
  const lines: string[] = [];
  let current = '';
  for (const word of words) {
    if (!word) continue;
    if (!current) {
      current = word;
      continue;
    }
    const candidate = `${current} ${word}`;
    if (measure(candidate) <= maxWidthPx) {
      current = candidate;
    } else {
      lines.push(current);
      current = word;
    }
  }
  if (current) lines.push(current);
  return lines;
}

export function fillJustify(
  basis: WorkbookSnapshot,
  range: EditRange,
  options?: FillJustifyOptions,
): FillJustifyResult {
  const sheet = checkedSheet(basis, range);
  assertEditableRange(basis, sheet, range, 'Fill Justify');

  const col = range.column;
  const paragraphs: string[][] = [];
  let currentParagraph: string[] = [];
  let hasAnyText = false;

  for (let r = range.row; r < range.row + range.rows; r++) {
    const cell = findCell(sheet, { row: r, column: col });
    if (!cell || cell.content.kind === 'blank') {
      if (currentParagraph.length > 0) {
        paragraphs.push(currentParagraph);
        currentParagraph = [];
      }
      continue;
    }
    assertNotPythonSpillCell(cell, 'Fill Justify');
    requireDocument(cell.content.kind === 'text', 'Fill Justify only supports text cells.');
    const raw = cell.content.value;
    if (!raw.trim()) {
      if (currentParagraph.length > 0) {
        paragraphs.push(currentParagraph);
        currentParagraph = [];
      }
      continue;
    }
    hasAnyText = true;
    const parts = raw.split(/\r?\n/u);
    for (let p = 0; p < parts.length; p++) {
      const partWords = parts[p]!.trim().split(/\s+/u).filter(Boolean);
      if (partWords.length > 0) {
        currentParagraph.push(...partWords);
      }
      if (p < parts.length - 1 && currentParagraph.length > 0) {
        paragraphs.push(currentParagraph);
        currentParagraph = [];
      }
    }
  }
  if (currentParagraph.length > 0) {
    paragraphs.push(currentParagraph);
  }

  if (!hasAnyText) {
    return { command: emptyCommand('Fill Justify'), lineCount: 0, extendedBelow: false };
  }

  // Sum visible column widths across the selection.
  const defaultColW = sheet.defaultColumnWidth ?? 96;
  const colMap = new Map<number, { size?: number; hidden?: boolean }>();
  if (sheet.columns) {
    for (const dim of sheet.columns) {
      colMap.set(dim.index, dim);
    }
  }
  let totalWidth = 0;
  for (let c = range.column; c < range.column + range.columns; c++) {
    const dim = colMap.get(c);
    if (dim?.hidden) continue;
    totalWidth += dim?.size ?? defaultColW;
  }
  const maxWidthPx = Math.max(24, totalWidth - 4);

  const topLeftCell = findCell(sheet, { row: range.row, column: col });
  const topLeftStyle = resolvedCellStyle(sheet, { row: range.row, column: col }, topLeftCell);
  const fontFamily = topLeftStyle?.fontFamily ?? basis.document.defaultFontFamily ?? 'Segoe UI';
  const fontSize = topLeftStyle?.fontSize ?? basis.document.defaultFontSize ?? 11;
  const bold = Boolean(topLeftStyle?.bold);
  const measureFn = options?.measureText ?? defaultMeasureText;
  const measure = (text: string) => measureFn(text, fontFamily, fontSize, bold);

  const lines: string[] = [];
  for (const paraWords of paragraphs) {
    lines.push(...wrapParagraph(paraWords, maxWidthPx, measure));
  }

  const extendedBelow = lines.length > range.rows;
  if (extendedBelow) {
    const endRow = range.row + lines.length - 1;
    requireDocument(endRow <= limits.rows, 'Justified text extends past the last worksheet row.');
    const overflowRange: EditRange = {
      sheetId: sheet.id,
      row: range.row + range.rows,
      column: col,
      rows: lines.length - range.rows,
      columns: 1,
    };
    assertEditableRange(basis, sheet, overflowRange, 'Fill Justify');
    for (let r = overflowRange.row; r < overflowRange.row + overflowRange.rows; r++) {
      const existing = findCell(sheet, { row: r, column: col });
      if (existing && existing.content.kind !== 'blank') {
        throw new DocumentError(
          'Text will extend below selected range and overwrite existing cells. Select more rows or clear cells below.',
        );
      }
    }
  }

  const edits: CellEdit[] = [];
  const inheritedStyle = normalizeStyleForEdit(topLeftCell?.style);
  for (let i = 0; i < lines.length; i++) {
    const r = range.row + i;
    const existing = findCell(sheet, { row: r, column: col });
    const targetStyle = normalizeStyleForEdit(existing?.style) ?? inheritedStyle;
    edits.push({
      target: { sheetId: sheet.id, row: r, column: col },
      content: { kind: 'text', value: lines[i]! },
      preserveStyle: targetStyle === undefined,
      ...(targetStyle !== undefined && { style: targetStyle }),
      preserveRichText: false,
      resetCache: true,
    });
  }
  for (let r = range.row + lines.length; r < range.row + range.rows; r++) {
    edits.push({
      target: { sheetId: sheet.id, row: r, column: col },
      content: { kind: 'blank' },
      preserveStyle: true,
      preserveRichText: false,
      resetCache: true,
    });
  }

  return {
    command: { kind: 'set-cells', label: 'Fill Justify', edits },
    lineCount: lines.length,
    extendedBelow,
  };
}

export type AutoFillDirection = 'down' | 'right' | 'up' | 'left';

export interface AutoFillDragOptions {
  readonly source: EditRange;
  readonly target: EditRange;
  readonly direction: AutoFillDirection;
  readonly ctrlKey: boolean;
  readonly customLists?: readonly (readonly string[])[];
  readonly locale?: string;
}

function sameRange(a: EditRange, b: EditRange): boolean {
  return a.sheetId === b.sheetId && a.row === b.row && a.column === b.column &&
    a.rows === b.rows && a.columns === b.columns;
}

function modPos(n: number, m: number): number {
  return ((n % m) + m) % m;
}

interface ComputedAutoFillCell {
  readonly content: CellContent;
  readonly style: CellStyle | undefined;
  readonly requiresExternalCalculation?: boolean;
}

function computeAutoFillLaneCell(
  sheet: SheetDocument,
  document: WorkbookDocument | undefined,
  source: EditRange,
  direction: AutoFillDirection,
  lane: number,
  i: number,
  ctrlKey: boolean,
  allLists: readonly (readonly string[])[],
  locale: string | undefined,
  makeId: () => string,
): ComputedAutoFillCell | undefined {
  const isVertical = direction === 'down' || direction === 'up';
  const seedLen = isVertical ? source.rows : source.columns;
  if (seedLen <= 0) return undefined;

  const seedCoord = (idx: number) => ({
    row: isVertical ? source.row + idx : source.row + lane,
    column: isVertical ? source.column + lane : source.column + idx,
  });
  const targetCoord = {
    row: isVertical ? source.row + i : source.row + lane,
    column: isVertical ? source.column + lane : source.column + i,
  };

  const seeds: (CellDocument | undefined)[] = [];
  for (let s = 0; s < seedLen; s++) {
    seeds.push(findCell(sheet, seedCoord(s)));
  }

  const startCoord = seedCoord(0);
  const startCell = seeds[0];
  const startStyle = resolvedCellStyle(sheet, startCoord, startCell);

  const allNumbers = seeds.every(c => c?.content.kind === 'number');
  const allText = seeds.every(c => c?.content.kind === 'text');

  // 1. All plain numeric seeds
  if (allNumbers) {
    const nums = seeds.map(c => (c!.content as { kind: 'number'; value: number }).value);
    const firstIsDate = isDateFormatted(startStyle);
    const repeatCycle = ctrlKey ? nums.length >= 2 : false;
    if (!repeatCycle) {
      let val: number;
      if (nums.length === 1) {
        const shouldIncrement = firstIsDate ? !ctrlKey : ctrlKey;
        val = shouldIncrement ? nums[0]! + i : nums[0]!;
      } else {
        const { a, b } = olsLinear(nums.map((y, idx) => [idx, y] as const));
        val = a + b * i;
      }
      if (!Number.isFinite(val)) return undefined;
      const srcIdx = modPos(i, seedLen);
      const srcStyle = resolvedCellStyle(sheet, seedCoord(srcIdx), seeds[srcIdx]);
      return {
        content: { kind: 'number', value: Object.is(val, -0) ? 0 : val },
        style: normalizeStyleForEdit(srcStyle),
      };
    }
  }

  // 2. All text seeds
  if (allText && !ctrlKey) {
    const texts = seeds.map(c => (c!.content as { kind: 'text'; value: string }).value);
    const matchedList = matchCustomList(texts, allLists);
    if (matchedList) {
      const listIdx = modPos(matchedList.startIndex + i * matchedList.step, matchedList.list.length);
      const nextText = preserveCasing(matchedList.sample, matchedList.list[listIdx]!);
      return {
        content: { kind: 'text', value: nextText },
        style: normalizeStyleForEdit(startStyle),
      };
    }

    // Single quarter pattern (Q1..Q4 / Quarter 1..4)
    if (texts.length === 1) {
      const quarterMatch = /^(Q|Quarter\s+)([1-4])$/iu.exec(texts[0]!.trim());
      if (quarterMatch) {
        const prefix = quarterMatch[1]!;
        const startQ = Number(quarterMatch[2]!);
        const q = modPos(startQ - 1 + i, 4) + 1;
        return {
          content: { kind: 'text', value: `${prefix}${q}` },
          style: normalizeStyleForEdit(startStyle),
        };
      }

      // Single parseable date string (e.g., "30.12.2026")
      const parsedDate = parseDateString(texts[0]!, startStyle?.numberFormat, locale);
      if (parsedDate !== undefined) {
        const val = parsedDate + i;
        if (val >= 0 && val <= LAST_SERIAL) {
          const dateFmt = startStyle?.numberFormat && temporalParts(startStyle.numberFormat).date
            ? startStyle.numberFormat
            : document
              ? resolveSeriesDateFormat(document, sheet.id, startCell, startStyle, locale)
              : formatLocale(locale).shortDate;
          return {
            content: { kind: 'number', value: val },
            style: { ...startStyle, numberFormat: dateFmt },
          };
        }
      }
    }

    // Trailing integer pattern ("Item 1" -> "Item 2", "Row 01" -> "Row 02")
    const parsedTrailing = texts.map(parseTrailingNumber);
    if (
      parsedTrailing.every((p): p is NonNullable<typeof p> => p !== undefined) &&
      parsedTrailing.every(p => p.prefix === parsedTrailing[0]!.prefix)
    ) {
      const prefix = parsedTrailing[0]!.prefix;
      const width = parsedTrailing[0]!.width;
      const startNum = parsedTrailing[0]!.num;
      const step = parsedTrailing.length >= 2 ? parsedTrailing[1]!.num - startNum : 1;
      const num = startNum + i * step;
      if (num >= 0) {
        const formatted = width > 0 ? String(num).padStart(width, '0') : String(num);
        return {
          content: { kind: 'text', value: `${prefix}${formatted}` },
          style: normalizeStyleForEdit(startStyle),
        };
      }
    }
  }

  // 3. Fallback: repeat seed cycle (translating formula/Python references)
  const srcIdx = modPos(i, seedLen);
  const srcCoord = seedCoord(srcIdx);
  const srcCell = seeds[srcIdx];
  const srcStyle = resolvedCellStyle(sheet, srcCoord, srcCell);
  if (!srcCell || srcCell.content.kind === 'blank') {
    return { content: { kind: 'blank' }, style: normalizeStyleForEdit(srcStyle) };
  }
  const dr = targetCoord.row - srcCoord.row;
  const dc = targetCoord.column - srcCoord.column;
  let content: CellContent;
  if (srcCell.content.kind === 'formula') {
    content = { kind: 'formula', source: copyReferences(srcCell.content.source, dr, dc) };
  } else if (srcCell.content.kind === 'python' && srcCell.content.block) {
    content = {
      kind: 'python',
      blockId: makeId(),
      source: srcCell.content.source,
      block: {
        ...transformPythonBlock(srcCell.content.block, ref => copyReferences(ref, dr, dc)),
        status: 'never',
        placements: [],
      },
    };
  } else {
    content = srcCell.content;
  }
  return {
    content,
    style: normalizeStyleForEdit(srcStyle),
    ...(content.kind === 'formula' && srcCell.requiresExternalCalculation && { requiresExternalCalculation: true }),
  };
}

export function autoFillRange(
  basis: WorkbookSnapshot,
  options: AutoFillDragOptions,
  makeId: () => string,
): SetCellsCommand {
  const { source, target, direction, ctrlKey, customLists = [], locale } = options;
  if (sameRange(source, target)) return emptyCommand('AutoFill');
  const sheet = checkedSheet(basis, target);
  assertEditableRange(basis, sheet, target, 'AutoFill');

  const isVertical = direction === 'down' || direction === 'up';
  const laneCount = isVertical ? source.columns : source.rows;
  const allLists: readonly (readonly string[])[] = [
    ...builtinCustomSortLists.map(entry => entry.values),
    ...customLists,
  ];
  const edits: CellEdit[] = [];

  for (let lane = 0; lane < laneCount; lane++) {
    const startIdx = direction === 'down'
      ? source.rows
      : direction === 'right'
        ? source.columns
        : direction === 'up'
          ? -(source.row - target.row)
          : -(source.column - target.column);
    const endIdx = direction === 'down'
      ? target.rows - 1
      : direction === 'right'
        ? target.columns - 1
        : -1;

    for (let i = startIdx; i <= endIdx; i++) {
      const targetRow = isVertical ? source.row + i : source.row + lane;
      const targetCol = isVertical ? source.column + lane : source.column + i;
      const existing = findCell(sheet, { row: targetRow, column: targetCol });
      assertNotPythonSpillCell(existing, 'AutoFill');
      const computed = computeAutoFillLaneCell(
        sheet,
        basis.document,
        source,
        direction,
        lane,
        i,
        ctrlKey,
        allLists,
        locale,
        makeId,
      );
      if (!computed) continue;
      edits.push({
        target: { sheetId: sheet.id, row: targetRow, column: targetCol },
        content: computed.content,
        preserveStyle: computed.style === undefined,
        ...(computed.style !== undefined && { style: computed.style }),
        preserveRichText: false,
        resetCache: true,
        ...(computed.requiresExternalCalculation && { requiresExternalCalculation: true }),
      });
    }
  }

  return { kind: 'set-cells', label: 'AutoFill', edits };
}

export function previewAutoFillLastValue(
  sheet: SheetDocument,
  options: AutoFillDragOptions,
): string | undefined {
  const { source, target, direction, ctrlKey, customLists = [], locale } = options;
  if (sameRange(source, target)) return undefined;
  const allLists: readonly (readonly string[])[] = [
    ...builtinCustomSortLists.map(entry => entry.values),
    ...customLists,
  ];
  const tipIndex = direction === 'down'
    ? target.rows - 1
    : direction === 'right'
      ? target.columns - 1
      : direction === 'up'
        ? -(source.row - target.row)
        : -(source.column - target.column);

  const computed = computeAutoFillLaneCell(
    sheet,
    undefined,
    source,
    direction,
    0,
    tipIndex,
    ctrlKey,
    allLists,
    locale,
    () => 'preview-id',
  );
  if (!computed || computed.content.kind === 'blank') return undefined;
  if (computed.content.kind === 'text') return computed.content.value;
  if (computed.content.kind === 'boolean') return computed.content.value ? 'TRUE' : 'FALSE';
  if (computed.content.kind === 'formula') return computed.content.source;
  if (computed.content.kind === 'number') {
    const tempCell: CellDocument = {
      id: 'preview',
      row: 1,
      column: 1,
      content: computed.content,
      ...(computed.style !== undefined && { style: computed.style }),
    };
    return formatCellValue(tempCell, computed.style?.numberFormat).text;
  }
  return undefined;
}
