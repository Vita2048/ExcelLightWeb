import { describe, expect, it, vi } from 'vitest';
import { evaluateSheetSparklines } from '../../src/calculation/sparkline';
import type { SparklineGroup } from '../../src/core/sparkline';
import { newWorkbook, type CellDocument, type SheetDocument, type WorkbookDocument } from '../../src/core/workbook';
import {
  defaultSparklineColors,
  describeSparkline,
  drawSparkline,
  resolveSparklineColor,
} from '../../src/grid/sparkline-rendering';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function makeMockCtx() {
  const calls: { op: string; args: unknown[]; fillStyle?: string }[] = [];
  const ctx = {
    fillStyle: '',
    strokeStyle: '',
    lineWidth: 1,
    lineJoin: 'miter',
    lineCap: 'butt',
    save: vi.fn(() => calls.push({ op: 'save', args: [] })),
    restore: vi.fn(() => calls.push({ op: 'restore', args: [] })),
    beginPath: vi.fn(() => calls.push({ op: 'beginPath', args: [] })),
    rect: vi.fn((...args: unknown[]) => calls.push({ op: 'rect', args })),
    clip: vi.fn(() => calls.push({ op: 'clip', args: [] })),
    moveTo: vi.fn((...args: unknown[]) => calls.push({ op: 'moveTo', args })),
    lineTo: vi.fn((...args: unknown[]) => calls.push({ op: 'lineTo', args })),
    stroke: vi.fn(() => calls.push({ op: 'stroke', args: [] })),
    fill: vi.fn(() => calls.push({ op: 'fill', args: [] })),
    arc: vi.fn((...args: unknown[]) => calls.push({ op: 'arc', args })),
    fillRect: vi.fn((...args: unknown[]) => calls.push({ op: 'fillRect', args, fillStyle: ctx.fillStyle })),
  };
  return { ctx: ctx as unknown as CanvasRenderingContext2D, raw: ctx, calls };
}

function num(makeId: () => string, row: number, column: number, value: number): CellDocument {
  return { id: makeId(), row, column, content: { kind: 'number', value } };
}

describe('sparkline grid rendering & accessible description', () => {
  it('draws Line sparklines with gaps, span bridging, markers, zero axis, RTL, and forced colors', () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [
        num(makeId, 1, 1, 10),
        // B1 blank
        num(makeId, 1, 3, -5),
        num(makeId, 1, 4, 25),
      ],
      sparklineGroups: [
        {
          id: makeId(),
          type: 'line',
          sparklines: [{ location: { row: 1, column: 5 }, formula: 'A1:D1' }],
          displayEmptyCellsAs: 'gap',
          displayXAxis: true,
          markers: true,
          high: true,
          low: true,
          first: true,
          last: true,
          negative: true,
          lineWeight: 1.5,
        },
        {
          id: makeId(),
          type: 'line',
          sparklines: [{ location: { row: 2, column: 5 }, formula: 'A1:D1' }],
          displayEmptyCellsAs: 'span',
          rightToLeft: true,
        },
      ],
    };
    const doc: WorkbookDocument = { ...base, sheets: [sheet] };
    const evaluated = evaluateSheetSparklines(doc, sheet);

    const gapLine = evaluated.get(1, 5)!;
    expect(describeSparkline(gapLine)).toBe('Line sparkline (4 points)');
    expect(describeSparkline(undefined)).toBeUndefined();

    const m1 = makeMockCtx();
    drawSparkline(m1.ctx, gapLine, { x: 0, y: 0, width: 96, height: 26 }, 1, false);
    // Zero axis + 2 polyline segments (1 point before gap -> arc, 2 points after gap -> stroke)
    expect(m1.raw.beginPath).toHaveBeenCalled();
    expect(m1.raw.arc).toHaveBeenCalledTimes(1);
    expect(m1.raw.stroke).toHaveBeenCalledTimes(2); // axis + 2-point segment
    expect(m1.raw.fillRect).toHaveBeenCalledTimes(3); // 3 non-null markers

    const spanLine = evaluated.get(2, 5)!;
    const m2 = makeMockCtx();
    drawSparkline(m2.ctx, spanLine, { x: 0, y: 0, width: 96, height: 26 }, 1, true);
    // Span connects across the blank cell into one continuous 3-point polyline
    expect(m2.raw.arc).not.toHaveBeenCalled();
    expect(m2.raw.stroke).toHaveBeenCalledTimes(1);
    const moveToArgs = m2.calls.filter(c => c.op === 'moveTo').map(c => c.args[0] as number);
    const lineToArgs = m2.calls.filter(c => c.op === 'lineTo').map(c => c.args[0] as number);
    // Right-to-left: first point sits at right edge, later points move left
    expect(moveToArgs[0]!).toBeGreaterThan(lineToArgs[0]!);
  });

  it('draws Column and Win/Loss sparklines and resolves forced-colors tokens', () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [
        num(makeId, 1, 1, 10),
        num(makeId, 1, 2, -5),
        num(makeId, 1, 3, 0),
        num(makeId, 1, 4, 20),
      ],
      sparklineGroups: [
        {
          id: makeId(),
          type: 'column',
          sparklines: [{ location: { row: 1, column: 5 }, formula: 'A1:D1' }],
          negative: true,
        },
        {
          id: makeId(),
          type: 'stacked',
          sparklines: [{ location: { row: 2, column: 5 }, formula: 'A1:D1' }],
          displayXAxis: true,
        },
      ],
    };
    const doc: WorkbookDocument = { ...base, sheets: [sheet] };
    const evaluated = evaluateSheetSparklines(doc, sheet);

    const col = evaluated.get(1, 5)!;
    expect(describeSparkline(col)).toBe('Column sparkline (4 points)');
    const mCol = makeMockCtx();
    drawSparkline(mCol.ctx, col, { x: 10, y: 20, width: 96, height: 26 }, 1, false);
    // Value 0 is omitted -> 3 bars drawn
    expect(mCol.raw.fillRect).toHaveBeenCalledTimes(3);

    const winLoss = evaluated.get(2, 5)!;
    expect(describeSparkline(winLoss)).toBe('Win/Loss sparkline (4 points)');
    const mWl = makeMockCtx();
    drawSparkline(mWl.ctx, winLoss, { x: 10, y: 20, width: 96, height: 26 }, 1, false);
    // Axis stroked once + 3 Win/Loss bars (value 0 omitted)
    expect(mWl.raw.stroke).toHaveBeenCalledTimes(1);
    expect(mWl.raw.fillRect).toHaveBeenCalledTimes(3);
    const rects = mWl.calls.filter(c => c.op === 'fillRect').map(c => c.args as [number, number, number, number]);
    // Positive bar sits higher (smaller y) than negative bar
    expect(rects[0]![1]).toBeLessThan(rects[1]![1]);

    const group: SparklineGroup = {
      id: makeId(),
      type: 'line',
      sparklines: [{ location: { row: 1, column: 1 }, formula: 'A1:B1' }],
      colors: { series: '112233' },
    };
    expect(resolveSparklineColor(group, 'series', false)).toBe('#112233');
    expect(resolveSparklineColor(group, 'high', false)).toBe(defaultSparklineColors.high);
    expect(resolveSparklineColor(group, 'series', true)).toBe('CanvasText');
    expect(resolveSparklineColor(group, 'axis', true)).toBe('GrayText');
    expect(resolveSparklineColor(group, 'high', true)).toBe('Highlight');
  });

  it('highlights only the true maximum bar with the High Point color in Win/Loss sparklines', () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [
        num(makeId, 1, 1, 2240),
        num(makeId, 1, 2, 5252),
        num(makeId, 1, 3, 346),
        num(makeId, 1, 4, 7330),
      ],
      sparklineGroups: [
        {
          id: makeId(),
          type: 'stacked',
          high: true,
          colors: { series: '376092', high: 'D00000' },
          sparklines: [{ location: { row: 1, column: 5 }, formula: 'A1:D1' }],
        },
      ],
    };
    const doc: WorkbookDocument = { ...base, sheets: [sheet] };
    const evaluated = evaluateSheetSparklines(doc, sheet).get(1, 5)!;
    const mock = makeMockCtx();
    drawSparkline(mock.ctx, evaluated, { x: 0, y: 0, width: 96, height: 26 }, 1, false);

    const barColors = mock.calls.filter(c => c.op === 'fillRect').map(c => c.fillStyle?.toUpperCase());
    expect(barColors).toEqual(['#376092', '#376092', '#376092', '#D00000']);
  });
});
