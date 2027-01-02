import { describe, expect, it } from 'vitest';
import { calculateNative } from '../../src/calculation/native-calculator';
import { runNativeGeneration } from '../../src/calculation/native-generation';
import { emptySheet, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { applyFormulaSpillUpdates } from '../../src/core/python-spills';

function makeIdFactory() {
  let n = 0;
  return () => `id-${++n}`;
}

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

function buildDoc(cells: CellDocument[]): WorkbookDocument {
  const sheet = { ...emptySheet('sheet-1', 'Sheet1'), cells };
  return { id: 'wb-1', formatVersion: 1, dateSystem: '1900', sheets: [sheet], names: [] };
}

function getValue(doc: WorkbookDocument, row: number, column: number) {
  const cell = doc.sheets[0]!.cells.find(c => c.row === row && c.column === column);
  if (!cell) return undefined;
  return cell.cache ?? (cell.content.kind === 'number' || cell.content.kind === 'text' || cell.content.kind === 'boolean' ? cell.content : undefined);
}

describe('What-If Data Tables calculation engine', () => {
  it('evaluates a 2-variable data table with transitive dependents', () => {
    const makeId = makeIdFactory();
    const doc = buildDoc([
      num('d1', 1, 4, 1), // D1
      num('e1', 1, 5, 1), // E1
      formula('f1', 2, 1, '=D1*10'), // A2 depends on D1
      formula('corner', 3, 1, '=A2+E1'), // A3 corner formula
      num('h1', 3, 2, 1), // B3 = 1
      num('h2', 3, 3, 2), // C3 = 2
      num('h3', 3, 4, 3), // D3 = 3
      num('v1', 4, 1, 4), // A4 = 4
      num('v2', 5, 1, 5), // A5 = 5
      formula('tbl', 4, 2, '=TABLE(D1,E1)', { rows: 2, columns: 3 }),
    ]);

    const result = calculateNative(doc);
    const updated = applyFormulaSpillUpdates(doc, result.updates, makeId);
    expect(getValue(updated, 4, 2)).toEqual({ kind: 'number', value: 14 }); // 1*10+4
    expect(getValue(updated, 4, 3)).toEqual({ kind: 'number', value: 24 }); // 2*10+4
    expect(getValue(updated, 4, 4)).toEqual({ kind: 'number', value: 34 }); // 3*10+4
    expect(getValue(updated, 5, 2)).toEqual({ kind: 'number', value: 15 }); // 1*10+5
    expect(getValue(updated, 5, 4)).toEqual({ kind: 'number', value: 35 }); // 3*10+5
  });

  it('evaluates a 1-variable row-input table with multiple formulas', () => {
    const makeId = makeIdFactory();
    const doc = buildDoc([
      num('x', 1, 1, 10), // A1 input
      num('r1', 3, 2, 2), // B3
      num('r2', 3, 3, 3), // C3
      num('r3', 3, 4, 4), // D3
      formula('f1', 4, 1, '=A1*2'), // A4
      formula('f2', 5, 1, '=A1^2'), // A5
      formula('tbl', 4, 2, '=TABLE(A1,)', { rows: 2, columns: 3 }),
    ]);

    const result = calculateNative(doc);
    const updated = applyFormulaSpillUpdates(doc, result.updates, makeId);
    expect(getValue(updated, 4, 2)).toEqual({ kind: 'number', value: 4 });
    expect(getValue(updated, 4, 3)).toEqual({ kind: 'number', value: 6 });
    expect(getValue(updated, 4, 4)).toEqual({ kind: 'number', value: 8 });
    expect(getValue(updated, 5, 2)).toEqual({ kind: 'number', value: 4 });
    expect(getValue(updated, 5, 3)).toEqual({ kind: 'number', value: 9 });
    expect(getValue(updated, 5, 4)).toEqual({ kind: 'number', value: 16 });
  });

  it('evaluates a 1-variable column-input table with multiple formulas', () => {
    const makeId = makeIdFactory();
    const doc = buildDoc([
      num('y', 1, 1, 5), // A1 input
      formula('f1', 3, 2, '=A1+10'), // B3
      formula('f2', 3, 3, '=A1*3'), // C3
      num('c1', 4, 1, 1), // A4
      num('c2', 5, 1, 2), // A5
      num('c3', 6, 1, 3), // A6
      formula('tbl', 4, 2, '=TABLE(,A1)', { rows: 3, columns: 2 }),
    ]);

    const result = calculateNative(doc);
    const updated = applyFormulaSpillUpdates(doc, result.updates, makeId);
    expect(getValue(updated, 4, 2)).toEqual({ kind: 'number', value: 11 });
    expect(getValue(updated, 5, 2)).toEqual({ kind: 'number', value: 12 });
    expect(getValue(updated, 6, 2)).toEqual({ kind: 'number', value: 13 });
    expect(getValue(updated, 4, 3)).toEqual({ kind: 'number', value: 3 });
    expect(getValue(updated, 5, 3)).toEqual({ kind: 'number', value: 6 });
    expect(getValue(updated, 6, 3)).toEqual({ kind: 'number', value: 9 });
  });

  it('evaluates a 1x1 data table', () => {
    const makeId = makeIdFactory();
    const doc = buildDoc([
      num('x', 1, 1, 2),
      formula('f', 2, 1, '=A1*7'),
      num('v', 1, 2, 6),
      formula('tbl', 2, 2, '=TABLE(A1,)', { rows: 1, columns: 1 }),
    ]);

    const result = calculateNative(doc);
    const updated = applyFormulaSpillUpdates(doc, result.updates, makeId);
    expect(getValue(updated, 2, 2)).toEqual({ kind: 'number', value: 42 });
  });

  it('propagates error values from axis cells instead of turning them into text', () => {
    const makeId = makeIdFactory();
    const doc = buildDoc([
      num('x', 1, 1, 1),
      formula('f', 3, 2, '=A1+1'), // B3
      formula('c1', 4, 1, '=1/0'), // A4 = #DIV/0!
      num('c2', 5, 1, 5), // A5 = 5
      formula('tbl', 4, 2, '=TABLE(,A1)', { rows: 2, columns: 1 }),
    ]);

    const result = calculateNative(doc);
    const updated = applyFormulaSpillUpdates(doc, result.updates, makeId);
    expect(getValue(updated, 4, 2)).toEqual({ kind: 'error', value: '#DIV/0!' });
    expect(getValue(updated, 5, 2)).toEqual({ kind: 'number', value: 6 });
  });

  it('skips data table recalculation when skipDataTables is set and refreshes on explicit workbook pass', () => {
    const makeId = makeIdFactory();
    const doc1 = buildDoc([
      num('x', 1, 1, 2),
      num('r1', 3, 2, 3),
      formula('f1', 4, 1, '=A1*2'),
      formula('norm', 1, 3, '=A1+100'),
      formula('tbl', 4, 2, '=TABLE(A1,)', { rows: 1, columns: 1 }),
    ]);

    const gen1 = runNativeGeneration(doc1, 'automatic', undefined, {});
    const after1 = applyFormulaSpillUpdates(doc1, gen1.updates, makeId);
    expect(getValue(after1, 4, 2)).toEqual({ kind: 'number', value: 6 });
    expect(getValue(after1, 1, 3)).toEqual({ kind: 'number', value: 102 });

    // Edit axis cell r1 (3,2) from 3 to 10 AND input A1 (1,1) from 2 to 5
    const doc2: WorkbookDocument = {
      ...after1,
      sheets: [{
        ...after1.sheets[0]!,
        cells: after1.sheets[0]!.cells.map(c =>
          c.row === 3 && c.column === 2 ? { ...c, content: { kind: 'number', value: 10 } }
            : c.row === 1 && c.column === 1 ? { ...c, content: { kind: 'number', value: 5 } }
              : c),
      }],
    };

    const gen2 = runNativeGeneration(doc2, 'automatic', gen1.generation, { skipDataTables: true });
    const after2 = applyFormulaSpillUpdates(doc2, gen2.updates, makeId);
    expect(getValue(after2, 1, 3)).toEqual({ kind: 'number', value: 105 }); // normal formula updated
    expect(getValue(after2, 4, 2)).toEqual({ kind: 'number', value: 6 }); // data table stayed stale
    expect(gen2.staleCellIds).toContain('tbl');

    const gen3 = runNativeGeneration(after2, 'workbook', gen2.generation, { skipDataTables: true });
    const after3 = applyFormulaSpillUpdates(after2, gen3.updates, makeId);
    expect(getValue(after3, 4, 2)).toEqual({ kind: 'number', value: 20 }); // refreshed on explicit calc
  });

  it('guards against excessive what-if recursion depth', () => {
    const doc = buildDoc([
      num('x', 1, 1, 1),
      formula('f', 2, 1, '=A1'),
      formula('tbl', 2, 2, '=TABLE(A1,)', { rows: 1, columns: 1 }),
    ]);
    const result = calculateNative(doc, { whatIfDepth: 2 });
    const update = result.updates.find(u => u.target.row === 2 && u.target.column === 2);
    expect(update?.cache).toEqual({ kind: 'error', value: '#VALUE!' });
  });
});
