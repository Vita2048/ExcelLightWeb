import { describe, expect, it } from 'vitest';
import { calculateNative } from '../../src/calculation/native-calculator';
import { findCell, newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

let seq = 1;
const makeId = () => `30000000-0000-4000-8000-${String(seq++).padStart(12, '0')}`;

function calc(cells: readonly CellDocument[]): WorkbookDocument {
  const base = newWorkbook(makeId);
  const doc: WorkbookDocument = {
    ...base,
    sheets: [{ ...base.sheets[0]!, cells }],
  };
  const result = calculateNative(doc, { locale: 'en-US' });
  const map = new Map(result.updates.map(u => [`${u.target.row}:${u.target.column}`, u.cache]));
  return {
    ...doc,
    sheets: [{
      ...doc.sheets[0]!,
      cells: cells.map(c => {
        const cache = map.get(`${c.row}:${c.column}`);
        return cache ? { ...c, cache } : c;
      }),
    }],
  };
}

describe('VLOOKUP and HLOOKUP binary search approximate mode', () => {
  it('handles exact, between-values, duplicates, below-min, text headers, blanks, and HLOOKUP', () => {
    const sheet = calc([
      // Table A1:B7 with header, blanks, and duplicate 20
      { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Key' } },
      { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Val' } },
      { id: makeId(), row: 2, column: 1, content: { kind: 'number', value: 10 } },
      { id: makeId(), row: 2, column: 2, content: { kind: 'text', value: 'ten' } },
      { id: makeId(), row: 3, column: 1, content: { kind: 'number', value: 20 } },
      { id: makeId(), row: 3, column: 2, content: { kind: 'text', value: 'first20' } },
      { id: makeId(), row: 4, column: 1, content: { kind: 'number', value: 20 } },
      { id: makeId(), row: 4, column: 2, content: { kind: 'text', value: 'last20' } },
      { id: makeId(), row: 6, column: 1, content: { kind: 'number', value: 50 } },
      { id: makeId(), row: 6, column: 2, content: { kind: 'text', value: 'fifty' } },
      // Horizontal table A9:D10
      { id: makeId(), row: 9, column: 1, content: { kind: 'number', value: 1 } },
      { id: makeId(), row: 9, column: 2, content: { kind: 'number', value: 5 } },
      { id: makeId(), row: 9, column: 3, content: { kind: 'number', value: 10 } },
      { id: makeId(), row: 10, column: 1, content: { kind: 'text', value: 'a' } },
      { id: makeId(), row: 10, column: 2, content: { kind: 'text', value: 'b' } },
      { id: makeId(), row: 10, column: 3, content: { kind: 'text', value: 'c' } },
      // Formulas in column D
      { id: makeId(), row: 1, column: 4, content: { kind: 'formula', source: '=VLOOKUP(10,A1:B7,2,TRUE)' } },
      { id: makeId(), row: 2, column: 4, content: { kind: 'formula', source: '=VLOOKUP(35,A1:B7,2,TRUE)' } },
      { id: makeId(), row: 3, column: 4, content: { kind: 'formula', source: '=VLOOKUP(20,A1:B7,2,TRUE)' } },
      { id: makeId(), row: 4, column: 4, content: { kind: 'formula', source: '=VLOOKUP(5,A1:B7,2,TRUE)' } },
      { id: makeId(), row: 5, column: 4, content: { kind: 'formula', source: '=VLOOKUP(100,A1:B7,2,TRUE)' } },
      { id: makeId(), row: 6, column: 4, content: { kind: 'formula', source: '=HLOOKUP(7,A9:D10,2,TRUE)' } },
    ]).sheets[0]!;

    expect(findCell(sheet, { row: 1, column: 4 })?.cache).toEqual({ kind: 'text', value: 'ten' });
    expect(findCell(sheet, { row: 2, column: 4 })?.cache).toEqual({ kind: 'text', value: 'last20' });
    expect(findCell(sheet, { row: 3, column: 4 })?.cache).toEqual({ kind: 'text', value: 'last20' });
    expect(findCell(sheet, { row: 4, column: 4 })?.cache).toEqual({ kind: 'error', value: '#N/A' });
    expect(findCell(sheet, { row: 5, column: 4 })?.cache).toEqual({ kind: 'text', value: 'fifty' });
    expect(findCell(sheet, { row: 6, column: 4 })?.cache).toEqual({ kind: 'text', value: 'b' });
  });

  it('matches Excel binary search behavior on the unsorted VLOOKUP-Practice-Problems A1:B11 table', () => {
    const rows: [number, string][] = [
      [109, 'Irene Scott'],
      [106, 'Frank Lee'],
      [108, 'Henry Adams'],
      [105, 'Emily Davis'],
      [102, 'Bob Smith'],
      [110, 'Jack White'],
      [104, 'David Chen'],
      [101, 'Alice Wong'],
      [107, 'Grace Hall'],
      [103, 'Carol Jones'],
    ];
    const cells: CellDocument[] = [
      { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'EmpID' } },
      { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Name' } },
      ...rows.flatMap(([idVal, name], i): CellDocument[] => [
        { id: makeId(), row: i + 2, column: 1, content: { kind: 'number', value: idVal } },
        { id: makeId(), row: i + 2, column: 2, content: { kind: 'text', value: name } },
      ]),
      { id: makeId(), row: 1, column: 4, content: { kind: 'formula', source: '=VLOOKUP(104,A1:B11,2)' } },
      { id: makeId(), row: 2, column: 4, content: { kind: 'formula', source: '=VLOOKUP(104,A1:B11,2,FALSE)' } },
    ];
    const sheet = calc(cells).sheets[0]!;
    expect(findCell(sheet, { row: 1, column: 4 })?.cache).toEqual({ kind: 'text', value: 'Alice Wong' });
    expect(findCell(sheet, { row: 2, column: 4 })?.cache).toEqual({ kind: 'text', value: 'David Chen' });
  });

  it('evaluates approximate VLOOKUP on a 10,000-row sorted table quickly', () => {
    const cells: CellDocument[] = [];
    for (let i = 1; i <= 10_000; i++) {
      cells.push({ id: makeId(), row: i, column: 1, content: { kind: 'number', value: i * 10 } });
      cells.push({ id: makeId(), row: i, column: 2, content: { kind: 'number', value: i } });
    }
    cells.push({ id: makeId(), row: 1, column: 4, content: { kind: 'formula', source: '=VLOOKUP(98765,A1:B10000,2,TRUE)' } });
    cells.push({ id: makeId(), row: 2, column: 4, content: { kind: 'formula', source: '=VLOOKUP(50000,A:B,2,TRUE)' } });
    const sheet = calc(cells).sheets[0]!;
    expect(findCell(sheet, { row: 1, column: 4 })?.cache).toEqual({ kind: 'number', value: 9876 });
    expect(findCell(sheet, { row: 2, column: 4 })?.cache).toEqual({ kind: 'number', value: 5000 });
  });

  it('uses binary search across MATCH (+1/-1), LOOKUP, and XLOOKUP/XMATCH (±2) on large ranges', () => {
    const cells: CellDocument[] = [];
    // Sorted ascending 1..2000 in A1:A2000 (values 10, 20, ..., 20000), labels in B1:B2000
    for (let i = 1; i <= 2000; i++) {
      cells.push({ id: makeId(), row: i, column: 1, content: { kind: 'number', value: i * 10 } });
      cells.push({ id: makeId(), row: i, column: 2, content: { kind: 'text', value: `R${i}` } });
    }
    // Sorted descending 50, 40, 30, 30, 10 in C1:C5
    [50, 40, 30, 30, 10].forEach((v, i) => {
      cells.push({ id: makeId(), row: i + 1, column: 3, content: { kind: 'number', value: v } });
    });
    // Non-empty idiom data in E1:E5 (with blanks at E3, E5)
    cells.push({ id: makeId(), row: 1, column: 5, content: { kind: 'text', value: 'first' } });
    cells.push({ id: makeId(), row: 2, column: 5, content: { kind: 'text', value: 'second' } });
    cells.push({ id: makeId(), row: 4, column: 5, content: { kind: 'text', value: 'last' } });

    cells.push({ id: makeId(), row: 1, column: 7, content: { kind: 'formula', source: '=MATCH(15005,A1:A2000,1)' } });
    cells.push({ id: makeId(), row: 2, column: 7, content: { kind: 'formula', source: '=MATCH(5,A1:A2000,1)' } });
    cells.push({ id: makeId(), row: 3, column: 7, content: { kind: 'formula', source: '=MATCH(35,C1:C5,-1)' } });
    cells.push({ id: makeId(), row: 4, column: 7, content: { kind: 'formula', source: '=MATCH(60,C1:C5,-1)' } });
    cells.push({ id: makeId(), row: 5, column: 7, content: { kind: 'formula', source: '=LOOKUP(15005,A1:A2000,B1:B2000)' } });
    cells.push({ id: makeId(), row: 6, column: 7, content: { kind: 'formula', source: '=LOOKUP(2,1/(E1:E5<>""),E1:E5)' } });
    cells.push({ id: makeId(), row: 7, column: 7, content: { kind: 'formula', source: '=XLOOKUP(12340,A1:A2000,B1:B2000,"miss",0,2)' } });
    cells.push({ id: makeId(), row: 8, column: 7, content: { kind: 'formula', source: '=XLOOKUP(12345,A1:A2000,B1:B2000,"miss",-1,2)' } });
    cells.push({ id: makeId(), row: 9, column: 7, content: { kind: 'formula', source: '=XLOOKUP(12345,A1:A2000,B1:B2000,"miss",1,2)' } });
    cells.push({ id: makeId(), row: 10, column: 7, content: { kind: 'formula', source: '=XMATCH(30,C1:C5,0,-2)' } });
    cells.push({ id: makeId(), row: 11, column: 7, content: { kind: 'formula', source: '=LOOKUP(15005,A1:B2000)' } });

    const sheet = calc(cells).sheets[0]!;
    expect(findCell(sheet, { row: 1, column: 7 })?.cache).toEqual({ kind: 'number', value: 1500 });
    expect(findCell(sheet, { row: 2, column: 7 })?.cache).toEqual({ kind: 'error', value: '#N/A' });
    expect(findCell(sheet, { row: 3, column: 7 })?.cache).toEqual({ kind: 'number', value: 2 });
    expect(findCell(sheet, { row: 4, column: 7 })?.cache).toEqual({ kind: 'error', value: '#N/A' });
    expect(findCell(sheet, { row: 5, column: 7 })?.cache).toEqual({ kind: 'text', value: 'R1500' });
    expect(findCell(sheet, { row: 6, column: 7 })?.cache).toEqual({ kind: 'text', value: 'last' });
    expect(findCell(sheet, { row: 7, column: 7 })?.cache).toEqual({ kind: 'text', value: 'R1234' });
    expect(findCell(sheet, { row: 8, column: 7 })?.cache).toEqual({ kind: 'text', value: 'R1234' });
    expect(findCell(sheet, { row: 9, column: 7 })?.cache).toEqual({ kind: 'text', value: 'R1235' });
    expect(findCell(sheet, { row: 10, column: 7 })?.cache).toEqual({ kind: 'number', value: 3 });
    expect(findCell(sheet, { row: 11, column: 7 })?.cache).toEqual({ kind: 'text', value: 'R1500' });
  });
});
