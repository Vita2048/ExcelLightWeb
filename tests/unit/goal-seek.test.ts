import { describe, expect, it } from 'vitest';
import { createGoalSeekSession, runGoalSeek, stepGoalSeek } from '../../src/calculation/goal-seek';
import { emptySheet, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function num(id: string, row: number, column: number, value: number): CellDocument {
  return { id, row, column, content: { kind: 'number', value } };
}

function formula(id: string, row: number, column: number, source: string, extent?: { rows: number; columns: number }): CellDocument {
  return {
    id, row, column,
    content: extent ? { kind: 'formula', source, arrayExtent: extent } : { kind: 'formula', source },
    ...(extent && extent.rows * extent.columns > 1 ? { spillExtent: extent } : {}),
  };
}

function docOf(cells: CellDocument[]): WorkbookDocument {
  return {
    id: 'wb-gs',
    formatVersion: 1,
    dateSystem: '1900',
    names: [],
    sheets: [{ ...emptySheet('s1', 'Sheet1'), cells }],
  };
}

describe('Goal Seek solver', () => {
  it('solves a linear equation', () => {
    const doc = docOf([num('a1', 1, 1, 0), formula('b1', 1, 2, '=2*A1+3')]);
    const session = runGoalSeek(createGoalSeekSession(doc, {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: 11,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    }));
    expect(session.state.status).toBe('found');
    expect(session.state.currentX).toBeCloseTo(4, 3);
    expect(session.state.currentValue!).toBeCloseTo(11, 3);
  });

  it('solves non-linear quadratic and PMT equations', () => {
    const quad = docOf([num('a1', 1, 1, 1), formula('b1', 1, 2, '=A1^2')]);
    const qRes = runGoalSeek(createGoalSeekSession(quad, {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: 25,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    }));
    expect(qRes.state.status).toBe('found');
    expect(Math.abs(qRes.state.currentX)).toBeCloseTo(5, 3);
    expect(qRes.state.currentValue!).toBeCloseTo(25, 3);

    const pmt = docOf([num('a1', 1, 1, 10000), formula('b1', 1, 2, '=PMT(0.05/12,60,-A1)')]);
    const pRes = runGoalSeek(createGoalSeekSession(pmt, {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: 500,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    }));
    expect(pRes.state.status).toBe('found');
    expect(pRes.state.currentValue!).toBeCloseTo(500, 3);

    const pmtRate = docOf([num('a1', 1, 1, 0.05), formula('b1', 1, 2, '=PMT(A1/12,30*12,250000)')]);
    const rRes = runGoalSeek(createGoalSeekSession(pmtRate, {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: -1500,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    }));
    expect(rRes.state.status).toBe('found');
    expect(rRes.state.currentX).toBeCloseTo(0.06007, 5);
    expect(Math.abs(rRes.state.currentValue! - (-1500))).toBeLessThan(1e-6);

    const exactSnap = docOf([num('a1', 1, 1, 1), formula('b1', 1, 2, '=A1^2-4')]);
    const sRes = runGoalSeek(createGoalSeekSession(exactSnap, {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: 0,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    }));
    expect(sRes.state.status).toBe('found');
    expect(sRes.state.currentX).toBe(2);
    expect(sRes.state.currentValue).toBe(0);
  });

  it('reports no solution for unreachable targets and flat/independent formulas', () => {
    const impossible = docOf([num('a1', 1, 1, 2), formula('b1', 1, 2, '=A1^2+10')]);
    const iRes = runGoalSeek(createGoalSeekSession(impossible, {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: 0,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    }));
    expect(iRes.state.status).toBe('no-solution');

    const flat = docOf([num('a1', 1, 1, 1), formula('b1', 1, 2, '=5+5')]);
    const fRes = runGoalSeek(createGoalSeekSession(flat, {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: 20,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    }));
    expect(fRes.state.status).toBe('no-solution');
    expect(fRes.state.reason).toBe('independent');
  });

  it('recovers from singularity at x0 and reports constant formula errors', () => {
    const inv = docOf([num('a1', 1, 1, 0), formula('b1', 1, 2, '=1/A1')]);
    const r1 = runGoalSeek(createGoalSeekSession(inv, {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: 0.5,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    }));
    expect(r1.state.status).toBe('found');
    expect(r1.state.currentX).toBeCloseTo(2, 2);

    const err = docOf([num('a1', 1, 1, 1), formula('b1', 1, 2, '=1/0')]);
    const r2 = runGoalSeek(createGoalSeekSession(err, {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: 1,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    }));
    expect(r2.state.status).toBe('error');
    expect(r2.state.error).toBe('#DIV/0!');
  });

  it('solves when setCell depends on a data table', () => {
    const doc = docOf([
      num('d1', 1, 4, 1),
      num('e1', 1, 5, 1),
      num('k', 2, 1, 1), // changing cell A2
      formula('corner', 3, 1, '=D1*E1*A2'), // A3
      num('h1', 3, 2, 3), // B3
      num('v1', 4, 1, 4), // A4
      formula('tbl', 4, 2, '=TABLE(D1,E1)', { rows: 1, columns: 1 }), // B4 = 12 * A2
      formula('target', 5, 2, '=B4+1'), // B5 = 12 * A2 + 1
    ]);
    const res = runGoalSeek(createGoalSeekSession(doc, {
      setCell: { sheetId: 's1', row: 5, column: 2 },
      targetValue: 25,
      changingCell: { sheetId: 's1', row: 2, column: 1 },
    }));
    expect(res.state.status).toBe('found');
    expect(res.state.currentX).toBeCloseTo(2, 3);
    expect(res.state.currentValue!).toBeCloseTo(25, 3);
  });

  it('produces identical results when stepping manually vs runGoalSeek', () => {
    const doc = docOf([num('a1', 1, 1, 1), formula('b1', 1, 2, '=A1^3-2*A1-5')]);
    const request = {
      setCell: { sheetId: 's1', row: 1, column: 2 },
      targetValue: 0,
      changingCell: { sheetId: 's1', row: 1, column: 1 },
    };
    const auto = runGoalSeek(createGoalSeekSession(doc, request));
    let manual = createGoalSeekSession(doc, request);
    while (manual.state.status === 'running') {
      manual = stepGoalSeek(manual);
    }
    expect(manual.state).toEqual(auto.state);
    expect(auto.state.status).toBe('found');
    expect(auto.state.currentX).toBeCloseTo(2.09455, 3);
  });
});
