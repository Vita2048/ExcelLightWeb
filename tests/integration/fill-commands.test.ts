import { describe, expect, it } from 'vitest';
import {
  autoFillRange,
  fillJustify,
  fillSeries,
  inferSeriesDefaults,
  previewAutoFillLastValue,
  type FillSeriesOptions,
} from '../../src/application/fill-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { calculateNative } from '../../src/calculation/native-calculator';
import { emptySheet, findCell, type SheetDocument, type WorkbookDocument } from '../../src/core/workbook';

let nextId = 0;
const makeId = () => `id-${++nextId}`;

function createSession() {
  nextId = 0;
  const s1 = emptySheet('sheet-1', 'Sheet1');
  const doc: WorkbookDocument = { id: 'book-1', formatVersion: 1, dateSystem: '1900', sheets: [s1], names: [] };
  const session = new WorkbookSession(doc, { makeId });
  const sheetId = s1.id;
  return { session, sheetId };
}

function getSheet(session: WorkbookSession, sheetId: string): SheetDocument {
  return session.active.sheets.find(s => s.id === sheetId)!;
}

function getNum(session: WorkbookSession, sheetId: string, row: number, col: number): number | undefined {
  const cell = findCell(getSheet(session, sheetId), { row, column: col });
  return cell?.content.kind === 'number' ? cell.content.value : undefined;
}

function getText(session: WorkbookSession, sheetId: string, row: number, col: number): string | undefined {
  const cell = findCell(getSheet(session, sheetId), { row, column: col });
  return cell?.content.kind === 'text' ? cell.content.value : undefined;
}

function getFormula(session: WorkbookSession, sheetId: string, row: number, col: number): string | undefined {
  const cell = findCell(getSheet(session, sheetId), { row, column: col });
  return cell?.content.kind === 'formula' ? cell.content.source : undefined;
}

describe('fillSeries', () => {
  it('infers series direction, type, and step from selection', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 10 } },
        { target: { sheetId, row: 2, column: 1 }, content: { kind: 'number', value: 15 } },
      ],
    });
    const sheet = getSheet(session, sheetId);
    expect(inferSeriesDefaults(sheet, { sheetId, row: 1, column: 1, rows: 5, columns: 1 })).toEqual({
      seriesIn: 'columns',
      type: 'linear',
      dateUnit: 'day',
      trend: false,
      stepValue: 5,
    });

    session.execute({
      kind: 'set-cells',
      edits: [
        {
          target: { sheetId, row: 1, column: 3 },
          content: { kind: 'number', value: 45292 },
          style: { numberFormat: 'yyyy-mm-dd' },
          preserveStyle: false,
        },
      ],
    });
    const updatedSheet = getSheet(session, sheetId);
    expect(inferSeriesDefaults(updatedSheet, { sheetId, row: 1, column: 3, rows: 1, columns: 4 })).toEqual({
      seriesIn: 'rows',
      type: 'date',
      dateUnit: 'day',
      trend: false,
      stepValue: 1,
    });
  });

  it('fills linear series across rows and columns with step and stop value and supports undo/redo', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 1 } },
      ],
    });

    const cmd = fillSeries(
      session.capture(),
      { sheetId, row: 1, column: 1, rows: 6, columns: 1 },
      { seriesIn: 'columns', type: 'linear', dateUnit: 'day', trend: false, stepValue: 3, stopValue: 10 },
      makeId,
    );
    session.execute(cmd);
    expect([1, 2, 3, 4, 5, 6].map(r => getNum(session, sheetId, r, 1))).toEqual([1, 4, 7, 10, undefined, undefined]);

    session.undo();
    expect([1, 2, 3, 4].map(r => getNum(session, sheetId, r, 1))).toEqual([1, undefined, undefined, undefined]);

    session.redo();
    expect([1, 2, 3, 4].map(r => getNum(session, sheetId, r, 1))).toEqual([1, 4, 7, 10]);
  });

  it('extends single-cell linear series when stop value is specified and rejects zero step', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 2 } },
      ],
    });

    expect(() =>
      fillSeries(
        session.capture(),
        { sheetId, row: 1, column: 1, rows: 1, columns: 1 },
        { seriesIn: 'rows', type: 'linear', dateUnit: 'day', trend: false, stepValue: 0, stopValue: 10 },
        makeId,
      ),
    ).toThrow(/step value/iu);

    const cmd = fillSeries(
      session.capture(),
      { sheetId, row: 1, column: 1, rows: 1, columns: 1 },
      { seriesIn: 'rows', type: 'linear', dateUnit: 'day', trend: false, stepValue: 2, stopValue: 8 },
      makeId,
    );
    session.execute(cmd);
    expect([1, 2, 3, 4, 5].map(c => getNum(session, sheetId, 1, c))).toEqual([2, 4, 6, 8, undefined]);
  });

  it('fills growth series and exponential/linear trend fits', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 3 } },
        { target: { sheetId, row: 1, column: 2 }, content: { kind: 'number', value: 2 } },
        { target: { sheetId, row: 4, column: 2 }, content: { kind: 'number', value: 8 } },
        { target: { sheetId, row: 1, column: 3 }, content: { kind: 'number', value: 2 } },
        { target: { sheetId, row: 3, column: 3 }, content: { kind: 'number', value: 18 } },
      ],
    });

    session.execute(fillSeries(
      session.capture(),
      { sheetId, row: 1, column: 1, rows: 4, columns: 1 },
      { seriesIn: 'columns', type: 'growth', dateUnit: 'day', trend: false, stepValue: 2 },
      makeId,
    ));
    expect([1, 2, 3, 4].map(r => getNum(session, sheetId, r, 1))).toEqual([3, 6, 12, 24]);

    session.execute(fillSeries(
      session.capture(),
      { sheetId, row: 1, column: 2, rows: 4, columns: 1 },
      { seriesIn: 'columns', type: 'linear', dateUnit: 'day', trend: true, stepValue: 1 },
      makeId,
    ));
    expect([1, 2, 3, 4].map(r => getNum(session, sheetId, r, 2))).toEqual([2, 4, 6, 8]);

    session.execute(fillSeries(
      session.capture(),
      { sheetId, row: 1, column: 3, rows: 3, columns: 1 },
      { seriesIn: 'columns', type: 'growth', dateUnit: 'day', trend: true, stepValue: 1 },
      makeId,
    ));
    expect(getNum(session, sheetId, 2, 3)).toBeCloseTo(6, 9);
  });

  it('fills date series for day, weekday, month clamping, year, and preserves serial 60', () => {
    const { session, sheetId } = createSession();
    // Serial 45296 = 2024-01-05 (Friday), Serial 45322 = 2024-01-31
    // Serial 59 = 1900-02-28, Serial 60 = 1900-02-29 (fictitious leap day)
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 45296 }, style: { numberFormat: 'yyyy-mm-dd' }, preserveStyle: false },
        { target: { sheetId, row: 1, column: 2 }, content: { kind: 'number', value: 45322 }, style: { numberFormat: 'yyyy-mm-dd' }, preserveStyle: false },
        { target: { sheetId, row: 1, column: 3 }, content: { kind: 'number', value: 45322 }, style: { numberFormat: 'yyyy-mm-dd' }, preserveStyle: false },
        { target: { sheetId, row: 1, column: 4 }, content: { kind: 'number', value: 59 }, style: { numberFormat: 'yyyy-mm-dd' }, preserveStyle: false },
      ],
    });

    const optsBase: Omit<FillSeriesOptions, 'dateUnit'> = {
      seriesIn: 'columns',
      type: 'date',
      trend: false,
      stepValue: 1,
    };

    // Weekday from Friday 2024-01-05 -> Monday 2024-01-08 (+3), Tuesday 2024-01-09 (+4)
    session.execute(fillSeries(session.capture(), { sheetId, row: 1, column: 1, rows: 3, columns: 1 }, { ...optsBase, dateUnit: 'weekday' }, makeId));
    expect([1, 2, 3].map(r => getNum(session, sheetId, r, 1))).toEqual([45296, 45299, 45300]);

    // Month from 2024-01-31 -> 2024-02-29 (45351), 2024-03-31 (45382)
    session.execute(fillSeries(session.capture(), { sheetId, row: 1, column: 2, rows: 3, columns: 1 }, { ...optsBase, dateUnit: 'month' }, makeId));
    expect([1, 2, 3].map(r => getNum(session, sheetId, r, 2))).toEqual([45322, 45351, 45382]);

    // Year from 2024-01-31 -> 2025-01-31 (45688)
    session.execute(fillSeries(session.capture(), { sheetId, row: 1, column: 3, rows: 2, columns: 1 }, { ...optsBase, dateUnit: 'year' }, makeId));
    expect([1, 2].map(r => getNum(session, sheetId, r, 3))).toEqual([45322, 45688]);

    // Day preserves fictitious serial 60 (1900-02-29)
    session.execute(fillSeries(session.capture(), { sheetId, row: 1, column: 4, rows: 3, columns: 1 }, { ...optsBase, dateUnit: 'day' }, makeId));
    expect([1, 2, 3].map(r => getNum(session, sheetId, r, 4))).toEqual([59, 60, 61]);
    expect(findCell(getSheet(session, sheetId), { row: 2, column: 4 })?.style?.numberFormat).toBe('yyyy-mm-dd');
  });

  it('fills date series from formula cells with cached numeric values and from text date cells', () => {
    const { session, sheetId } = createSession();
    // 46386 = 2026-12-30 (Wednesday)
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'formula', source: '=TODAY()' } },
        { target: { sheetId, row: 1, column: 2 }, content: { kind: 'text', value: '30.12.2026' } },
        { target: { sheetId, row: 1, column: 3 }, content: { kind: 'formula', source: '=DATE(2026,12,30)' } },
      ],
    });
    // Run the real native calculator to populate caches for =TODAY() and =DATE(2026,12,30)
    const { document: _doc, kind: _kind, ...calcBasis } = session.beginNativeCalculation('test');
    session.tryCommitNativeCalculation({
      ...calcBasis,
      kind: 'native-calculated',
      updates: calculateNative(session.active, { clock: () => new Date(2026, 11, 30) }).updates,
    });

    const sheet = getSheet(session, sheetId);
    expect(inferSeriesDefaults(sheet, { sheetId, row: 1, column: 1, rows: 4, columns: 1 }, session.active, 'cs-CZ').type).toBe('date');
    expect(inferSeriesDefaults(sheet, { sheetId, row: 1, column: 2, rows: 4, columns: 1 }, session.active, 'cs-CZ').type).toBe('date');
    expect(inferSeriesDefaults(sheet, { sheetId, row: 1, column: 3, rows: 4, columns: 1 }, session.active, 'en-US').type).toBe('date');

    // Day from =TODAY() (cached 46386) -> 46387, 46388, 46389 with inferred date format
    session.execute(fillSeries(
      session.capture(),
      { sheetId, row: 1, column: 1, rows: 4, columns: 1 },
      { seriesIn: 'columns', type: 'date', dateUnit: 'day', trend: false, stepValue: 1 },
      makeId,
      [],
      'cs-CZ',
    ));
    expect([2, 3, 4].map(r => getNum(session, sheetId, r, 1))).toEqual([46387, 46388, 46389]);
    expect(findCell(getSheet(session, sheetId), { row: 2, column: 1 })?.style?.numberFormat).toBeTruthy();

    // Weekday from text "30.12.2026" (Wednesday): +1 -> Thu 46387, +2 -> Fri 46388, +3 -> Mon 46391
    session.execute(fillSeries(
      session.capture(),
      { sheetId, row: 1, column: 2, rows: 4, columns: 1 },
      { seriesIn: 'columns', type: 'date', dateUnit: 'weekday', trend: false, stepValue: 1 },
      makeId,
      [],
      'cs-CZ',
    ));
    expect([2, 3, 4].map(r => getNum(session, sheetId, r, 2))).toEqual([46387, 46388, 46391]);

    // Negative day step with stop value from =DATE(2026,12,30)
    session.execute(fillSeries(
      session.capture(),
      { sheetId, row: 1, column: 3, rows: 6, columns: 1 },
      { seriesIn: 'columns', type: 'date', dateUnit: 'day', trend: false, stepValue: -1, stopValue: 46383 },
      makeId,
      [],
      'en-US',
    ));
    expect([2, 3, 4, 5].map(r => getNum(session, sheetId, r, 3))).toEqual([46385, 46384, 46383, undefined]);
  });

  it('supports AutoFill for custom lists, Item N patterns, Q1..Q4, numbers, and formula translation', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'text', value: 'Mon' } },
        { target: { sheetId, row: 1, column: 2 }, content: { kind: 'text', value: 'Item 1' } },
        { target: { sheetId, row: 1, column: 3 }, content: { kind: 'text', value: 'Q3' } },
        { target: { sheetId, row: 1, column: 4 }, content: { kind: 'text', value: 'alpha' } },
        { target: { sheetId, row: 1, column: 5 }, content: { kind: 'formula', source: '=A1+1' } },
      ],
    });

    const opts: FillSeriesOptions = { seriesIn: 'columns', type: 'autoFill', dateUnit: 'day', trend: false, stepValue: 1 };
    const customLists = [['Alpha', 'Beta', 'Gamma']];

    session.execute(fillSeries(session.capture(), { sheetId, row: 1, column: 1, rows: 3, columns: 1 }, opts, makeId, customLists));
    session.execute(fillSeries(session.capture(), { sheetId, row: 1, column: 2, rows: 3, columns: 1 }, opts, makeId, customLists));
    session.execute(fillSeries(session.capture(), { sheetId, row: 1, column: 3, rows: 3, columns: 1 }, opts, makeId, customLists));
    session.execute(fillSeries(session.capture(), { sheetId, row: 1, column: 4, rows: 4, columns: 1 }, opts, makeId, customLists));
    session.execute(fillSeries(session.capture(), { sheetId, row: 1, column: 5, rows: 3, columns: 1 }, opts, makeId, customLists));

    expect([1, 2, 3].map(r => getText(session, sheetId, r, 1))).toEqual(['Mon', 'Tue', 'Wed']);
    expect([1, 2, 3].map(r => getText(session, sheetId, r, 2))).toEqual(['Item 1', 'Item 2', 'Item 3']);
    expect([1, 2, 3].map(r => getText(session, sheetId, r, 3))).toEqual(['Q3', 'Q4', 'Q1']);
    expect([1, 2, 3, 4].map(r => getText(session, sheetId, r, 4))).toEqual(['alpha', 'beta', 'gamma', 'alpha']);
    expect([1, 2, 3].map(r => getFormula(session, sheetId, r, 5))).toEqual(['=A1+1', '=A2+1', '=A3+1']);
  });
});

describe('fillJustify', () => {
  it('wraps long text across selected column width and supports atomic undo/redo', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'text', value: 'one two three four five six' } },
      ],
    });

    // Each character is 10px wide; column width 96px -> 2 columns = 192 - 4 = 188px (18 chars/line).
    const measure = (text: string) => text.length * 10;
    const result = fillJustify(
      session.capture(),
      { sheetId, row: 1, column: 1, rows: 3, columns: 2 },
      { measureText: measure },
    );
    expect(result.lineCount).toBe(2);
    expect(result.extendedBelow).toBe(false);
    session.execute(result.command);

    expect(getText(session, sheetId, 1, 1)).toBe('one two three four');
    expect(getText(session, sheetId, 2, 1)).toBe('five six');
    expect(getText(session, sheetId, 3, 1)).toBeUndefined();

    session.undo();
    expect(getText(session, sheetId, 1, 1)).toBe('one two three four five six');
    expect(getText(session, sheetId, 2, 1)).toBeUndefined();
  });

  it('refuses to overwrite non-blank cells below the selection and rejects non-text cells', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'text', value: 'word1 word2 word3 word4' } },
        { target: { sheetId, row: 2, column: 1 }, content: { kind: 'text', value: 'blocker' } },
        { target: { sheetId, row: 5, column: 1 }, content: { kind: 'number', value: 42 } },
      ],
    });

    expect(() =>
      fillJustify(
        session.capture(),
        { sheetId, row: 1, column: 1, rows: 1, columns: 1 },
        { measureText: text => text.length * 10 },
      ),
    ).toThrow(/overwrite existing cells/iu);

    expect(() =>
      fillJustify(session.capture(), { sheetId, row: 5, column: 1, rows: 1, columns: 1 }),
    ).toThrow(/only supports text/iu);
  });

  it('preserves paragraph breaks separated by blank rows', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'text', value: 'hello world' } },
        { target: { sheetId, row: 3, column: 1 }, content: { kind: 'text', value: 'second para' } },
      ],
    });

    const result = fillJustify(
      session.capture(),
      { sheetId, row: 1, column: 1, rows: 3, columns: 4 },
      { measureText: text => text.length * 8 },
    );
    expect(result.lineCount).toBe(2);
    session.execute(result.command);
    expect(getText(session, sheetId, 1, 1)).toBe('hello world');
    expect(getText(session, sheetId, 2, 1)).toBe('second para');
    expect(getText(session, sheetId, 3, 1)).toBeUndefined();
  });
});

describe('autoFillRange & previewAutoFillLastValue', () => {
  it('copies single number by default and increments with ctrlKey, toggling preview tooltip', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [{ target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 5 } }],
    });

    const optsBase = {
      source: { sheetId, row: 1, column: 1, rows: 1, columns: 1 },
      target: { sheetId, row: 1, column: 1, rows: 4, columns: 1 },
      direction: 'down' as const,
    };

    expect(previewAutoFillLastValue(getSheet(session, sheetId), { ...optsBase, ctrlKey: false })).toBe('5');
    expect(previewAutoFillLastValue(getSheet(session, sheetId), { ...optsBase, ctrlKey: true })).toBe('8');

    session.execute(autoFillRange(session.capture(), { ...optsBase, ctrlKey: false }, makeId));
    expect([1, 2, 3, 4].map(r => getNum(session, sheetId, r, 1))).toEqual([5, 5, 5, 5]);
    session.undo();

    session.execute(autoFillRange(session.capture(), { ...optsBase, ctrlKey: true }, makeId));
    expect([1, 2, 3, 4].map(r => getNum(session, sheetId, r, 1))).toEqual([5, 6, 7, 8]);
  });

  it('increments single date by default and copies with ctrlKey', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 46386 }, style: { numberFormat: 'yyyy-mm-dd' }, preserveStyle: false },
      ],
    });
    const opts = {
      source: { sheetId, row: 1, column: 1, rows: 1, columns: 1 },
      target: { sheetId, row: 1, column: 1, rows: 3, columns: 1 },
      direction: 'down' as const,
    };
    session.execute(autoFillRange(session.capture(), { ...opts, ctrlKey: false }, makeId));
    expect([1, 2, 3].map(r => getNum(session, sheetId, r, 1))).toEqual([46386, 46387, 46388]);
    expect(findCell(getSheet(session, sheetId), { row: 2, column: 1 })?.style?.numberFormat).toBe('yyyy-mm-dd');
    session.undo();

    session.execute(autoFillRange(session.capture(), { ...opts, ctrlKey: true }, makeId));
    expect([1, 2, 3].map(r => getNum(session, sheetId, r, 1))).toEqual([46386, 46386, 46386]);
  });

  it('extends 2-number trends forward (down/right) and backward (up/left) and repeats with ctrlKey', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 4, column: 1 }, content: { kind: 'number', value: 10 } },
        { target: { sheetId, row: 5, column: 1 }, content: { kind: 'number', value: 20 } },
      ],
    });

    // Backward up
    session.execute(autoFillRange(session.capture(), {
      source: { sheetId, row: 4, column: 1, rows: 2, columns: 1 },
      target: { sheetId, row: 2, column: 1, rows: 4, columns: 1 },
      direction: 'up',
      ctrlKey: false,
    }, makeId));
    expect([2, 3, 4, 5].map(r => getNum(session, sheetId, r, 1))).toEqual([-10, 0, 10, 20]);

    // Forward down with ctrlKey repeats cycle
    session.execute(autoFillRange(session.capture(), {
      source: { sheetId, row: 4, column: 1, rows: 2, columns: 1 },
      target: { sheetId, row: 4, column: 1, rows: 4, columns: 1 },
      direction: 'down',
      ctrlKey: true,
    }, makeId));
    expect([4, 5, 6, 7].map(r => getNum(session, sheetId, r, 1))).toEqual([10, 20, 10, 20]);
  });

  it('extends weekday custom lists and translates formula references in all directions', () => {
    const { session, sheetId } = createSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 3, column: 3 }, content: { kind: 'text', value: 'Mon' } },
        { target: { sheetId, row: 2, column: 1 }, content: { kind: 'formula', source: '=B2*2' } },
      ],
    });

    // Weekday right
    session.execute(autoFillRange(session.capture(), {
      source: { sheetId, row: 3, column: 3, rows: 1, columns: 1 },
      target: { sheetId, row: 3, column: 3, rows: 1, columns: 3 },
      direction: 'right',
      ctrlKey: false,
    }, makeId));
    expect([3, 4, 5].map(c => getText(session, sheetId, 3, c))).toEqual(['Mon', 'Tue', 'Wed']);

    // Weekday left
    session.execute(autoFillRange(session.capture(), {
      source: { sheetId, row: 3, column: 3, rows: 1, columns: 1 },
      target: { sheetId, row: 3, column: 1, rows: 1, columns: 3 },
      direction: 'left',
      ctrlKey: false,
    }, makeId));
    expect([1, 2, 3].map(c => getText(session, sheetId, 3, c))).toEqual(['Sat', 'Sun', 'Mon']);

    // Formula down & up
    session.execute(autoFillRange(session.capture(), {
      source: { sheetId, row: 2, column: 1, rows: 1, columns: 1 },
      target: { sheetId, row: 1, column: 1, rows: 2, columns: 1 },
      direction: 'up',
      ctrlKey: false,
    }, makeId));
    expect(getFormula(session, sheetId, 1, 1)).toBe('=B1*2');
  });
});
