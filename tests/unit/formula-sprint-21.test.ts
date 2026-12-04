import { describe, expect, it } from 'vitest';
import { calculateNative } from '../../src/calculation/native-calculator';
import { emptySheet, ownDto, type CellCache, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts } from '../../src/persistence/bounded-zip';
import { addXlfnPrefixes, isDynamicArrayFormula, stripXlfnPrefixes } from '../../src/persistence/xlsx/xlsx-formulas';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

function formula(id: string, row: number, column: number, source: string): CellDocument {
  return { id, row, column, content: { kind: 'formula', source } };
}
function num(id: string, row: number, column: number, value: number): CellDocument {
  return { id, row, column, content: { kind: 'number', value } };
}
function text(id: string, row: number, column: number, value: string): CellDocument {
  return { id, row, column, content: { kind: 'text', value } };
}
function bool(id: string, row: number, column: number, value: boolean): CellDocument {
  return { id, row, column, content: { kind: 'boolean', value } };
}

/** Category, Item, Region, Sales, Qty, Keep on rows 1–7. Trim blanks live in I1:K4 with J2=1, J3=2, K3=3. */
function sample(): CellDocument[] {
  const rows: (string | number | boolean)[][] = [
    ['Category', 'Item', 'Region', 'Sales', 'Qty', 'Keep'],
    ['Fruit', 'Apple', 'East', 10, 1, true],
    ['Fruit', 'Banana', 'East', 20, 2, true],
    ['Fruit', 'Apple', 'West', 6, 3, true],
    ['Veg', 'Carrot', 'East', 5, 4, false],
    ['Veg', 'Pepper', 'West', 15, 5, true],
    ['Fruit', 'Apple', 'East', 4, 6, true],
  ];
  const cells: CellDocument[] = [];
  rows.forEach((row, r) => row.forEach((value, c) => {
    const id = `s-${r}-${c}`;
    if (typeof value === 'number') cells.push(num(id, r + 1, c + 1, value));
    else if (typeof value === 'boolean') cells.push(bool(id, r + 1, c + 1, value));
    else cells.push(text(id, r + 1, c + 1, value));
  }));
  cells.push(num('j2', 2, 10, 1), num('j3', 3, 10, 2), num('k3', 3, 11, 3));
  return cells;
}

function workbook(formulaSource: string, extra: CellDocument[] = []): WorkbookDocument {
  return ownDto({
    id: 'sprint-21',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [{ ...emptySheet('one', 'Sheet1'), cells: [...sample(), ...extra, formula('fx', 40, 20, formulaSource)] }],
    names: [],
  });
}

function shown(cache: CellCache | null | undefined): string | number | boolean | null {
  if (!cache) return null;
  if (cache.kind === 'error') return cache.value;
  if (cache.kind === 'number' || cache.kind === 'boolean' || cache.kind === 'text') return cache.value;
  return null;
}

function grid(source: string, extra: CellDocument[] = []): (string | number | boolean | null)[][] {
  const result = calculateNative(workbook(source, extra), { locale: 'en-US' });
  const update = result.updates.find(item => item.target.row === 40 && item.target.column === 20);
  expect(update?.cache?.kind, source).not.toBe('error');
  const rows = update?.spill?.rows ?? 1;
  const columns = update?.spill?.columns ?? 1;
  const cells = update?.spill?.cells;
  const out: (string | number | boolean | null)[][] = [];
  for (let r = 0; r < rows; r++) {
    const line: (string | number | boolean | null)[] = [];
    for (let c = 0; c < columns; c++) line.push(shown(cells ? cells[r * columns + c] : update?.cache));
    out.push(line);
  }
  return out;
}

function scalar(source: string, extra: CellDocument[] = []): CellCache | undefined {
  const result = calculateNative(workbook(source, extra), { locale: 'en-US' });
  return result.updates.find(item => item.target.row === 40 && item.target.column === 20)?.cache;
}

describe('sprint 2.1 grouping, trimming, and eta boundaries', () => {
  it('groups one field with a grand total and hides the automatic header', () => {
    expect(grid('=GROUPBY(A1:A7,D1:D7,SUM)')).toEqual([
      ['Fruit', 40],
      ['Veg', 20],
      ['Total', 60],
    ]);
  });

  it('shows source headers and a single total row when field headers are shown', () => {
    expect(grid('=GROUPBY(A1:A7,D1:D7,SUM,3,1)')).toEqual([
      ['Category', 'Sales'],
      ['Fruit', 40],
      ['Veg', 20],
      ['Total', 60],
    ]);
  });

  it('nests subtotals under two row fields', () => {
    expect(grid('=GROUPBY(A1:B7,D1:D7,SUM,3,2)')).toEqual([
      ['Category', 'Item', 'Sales'],
      ['Fruit', 'Apple', 20],
      ['Fruit', 'Banana', 20],
      ['Fruit', 'Total', 40],
      ['Veg', 'Carrot', 5],
      ['Veg', 'Pepper', 15],
      ['Veg', 'Total', 20],
      ['Total', null, 60],
    ]);
  });

  it('treats field_headers 0 as data, so the text header sums to zero', () => {
    expect(grid('=GROUPBY(A1:A7,D1:D7,SUM,0,1)')).toEqual([
      ['Category', 0],
      ['Fruit', 40],
      ['Veg', 20],
      ['Total', 60],
    ]);
  });

  it('labels each eta function when several are stacked horizontally', () => {
    expect(grid('=GROUPBY(A2:A7,D2:D7,HSTACK(SUM,AVERAGE),0,1)')).toEqual([
      ['', 'Sum', 'Average'],
      ['Fruit', 40, 10],
      ['Veg', 20, 10],
      ['Total', 60, 10],
    ]);
  });

  it('stacks eta functions vertically with a label column', () => {
    expect(grid('=GROUPBY(A2:A7,D2:D7,VSTACK(SUM,AVERAGE),0,0)')).toEqual([
      ['', '', ''],
      ['Fruit', 'Sum', 40],
      ['Fruit', 'Average', 10],
      ['Veg', 'Sum', 20],
      ['Veg', 'Average', 10],
    ]);
  });

  it('uses the filtered grand total as the PERCENTOF denominator', () => {
    const body = grid('=GROUPBY(A2:A7,D2:D7,PERCENTOF,0,1)');
    expect(body[0]).toEqual(['Fruit', 40 / 60]);
    expect(body[1]).toEqual(['Veg', 20 / 60]);
    expect(body[2]).toEqual(['Total', 1]);
  });

  it('sorts groups by an aggregate column and can put totals above the detail', () => {
    expect(grid('=GROUPBY(A2:A7,D2:D7,SUM,0,1,2)')).toEqual([
      ['Veg', 20],
      ['Fruit', 40],
      ['Total', 60],
    ]);
    expect(grid('=GROUPBY(A2:A7,D2:D7,SUM,0,-1)')).toEqual([
      ['Total', 60],
      ['Fruit', 40],
      ['Veg', 20],
    ]);
  });

  it('keeps table relationship flat when subtotals were requested', () => {
    expect(grid('=GROUPBY(A2:B7,D2:D7,SUM,0,2,,,1)')).toEqual([
      ['Fruit', 'Apple', 20],
      ['Fruit', 'Banana', 20],
      ['Veg', 'Carrot', 5],
      ['Veg', 'Pepper', 15],
      ['Total', null, 60],
    ]);
  });

  it('drops rows the filter marks false and rejects a mismatched filter', () => {
    expect(grid('=GROUPBY(A2:A7,D2:D7,SUM,0,1,,F2:F7)')).toEqual([
      ['Fruit', 40],
      ['Veg', 15],
      ['Total', 55],
    ]);
    expect(scalar('=GROUPBY(A2:A7,D2:D7,SUM,0,0,,,F1:F3)')?.value).toBe('#VALUE!');
    expect(scalar('=GROUPBY(1,2,3)')?.value).toBe('#VALUE!');
  });

  it('pivots category by region and divides by the column total or the grand total', () => {
    expect(grid('=PIVOTBY(A2:A7,C2:C7,D2:D7,SUM,0,0,,0)')).toEqual([
      [null, 'East', 'West'],
      ['Fruit', 34, 6],
      ['Veg', 5, 15],
    ]);
    expect(grid('=PIVOTBY(A1:A7,C1:C7,D1:D7,SUM,3,1,,1)')).toEqual([
      ['Category', 'East', 'West', 'Total'],
      ['Fruit', 34, 6, 40],
      ['Veg', 5, 15, 20],
      ['Total', 39, 21, 60],
    ]);
    const share = grid('=PIVOTBY(A2:A7,C2:C7,D2:D7,PERCENTOF,0,0,,0,,,2)');
    expect(share[1]?.[1]).toBeCloseTo(34 / 60, 11);
    expect(share[1]?.[2]).toBeCloseTo(6 / 60, 11);
    expect(share[2]?.[1]).toBeCloseTo(5 / 60, 11);
    const byColumn = grid('=PIVOTBY(A1:A7,C1:C7,D1:D7,PERCENTOF,3,1,,1,,,0)');
    expect(byColumn[1]).toEqual(['Fruit', 34 / 39, 6 / 21, 40 / 60]);
    expect(byColumn[3]?.[1]).toBeCloseTo(1, 11);
    expect(byColumn[3]?.[3]).toBeCloseTo(1, 11);
  });

  it('returns zero for a missing pivot intersection and rejects a non-lambda', () => {
    expect(grid('=PIVOTBY({"a";"a";"b"},{"x";"y";"y"},{1;2;3},SUM,0,0,,0)')).toEqual([
      [null, 'x', 'y'],
      ['a', 1, 2],
      ['b', 0, 3],
    ]);
    expect(scalar('=PIVOTBY(1,2,3,4)')?.value).toBe('#VALUE!');
  });

  it('trims blank edges and leaves zeros and FALSE in place', () => {
    expect(grid('=TRIMRANGE(I1:K4)')).toEqual([
      [1, null],
      [2, 3],
    ]);
    expect(grid('=TRIMRANGE(I1:K4,1,0)')).toEqual([
      [null, 1, null],
      [null, 2, 3],
      [null, null, null],
    ]);
    expect(grid('=TRIMRANGE(I1:K4,0,1)')).toEqual([
      [null, null],
      [1, null],
      [2, 3],
      [null, null],
    ]);
    expect(grid('=TRIMRANGE(I1:K4,2,2)')).toEqual([
      [null, null, null],
      [null, 1, null],
      [null, 2, 3],
    ]);
    expect(grid('=TRIMRANGE(I1:K4,0,0)')).toHaveLength(4);
    expect(scalar('=TRIMRANGE("bad")')?.value).toBe('#VALUE!');
    expect(scalar('=TRIMRANGE(I1:K1)')?.value).toBe('#CALC!');
  });

  it('does not eta-reduce a bare function name outside GROUPBY and PIVOTBY', () => {
    expect(scalar('=SUM')?.value).toBe('#NAME?');
    expect(scalar('=MAP(D2:D4,SUM)')?.value).toBe('#NAME?');
    expect(scalar('=BYROW(D2:E4,SUM)')?.value).toBe('#NAME?');
    expect(scalar('=MAP(D2:D4,LAMBDA(x,SUM(x)))')?.value).not.toBe('#NAME?');
  });
});

describe('sprint 2.1 OOXML prefixes', () => {
  it('prefixes the 2013 and 365 names and leaves the legacy math names bare', () => {
    expect(addXlfnPrefixes('ACOT(1)+CSC(1)+MUNIT(2)+GROUPBY(A1,B1,SUM)+TRIMRANGE(A1)+PERCENTOF(A1,B1)'))
      .toBe('_xlfn.ACOT(1)+_xlfn.CSC(1)+_xlfn.MUNIT(2)+_xlfn.GROUPBY(A1,B1,SUM)+_xlfn.TRIMRANGE(A1)+_xlfn.PERCENTOF(A1,B1)');
    expect(addXlfnPrefixes('SINH(1)+SQRTPI(1)+ISO.CEILING(1.2)+MDETERM(A1:B2)+MINVERSE(A1:B2)+ROMAN(9)'))
      .toBe('SINH(1)+SQRTPI(1)+ISO.CEILING(1.2)+MDETERM(A1:B2)+MINVERSE(A1:B2)+ROMAN(9)');
    expect(stripXlfnPrefixes('_xlfn.GROUPBY(A1,B1,SUM)')).toBe('GROUPBY(A1,B1,SUM)');
    expect(isDynamicArrayFormula('=MUNIT(2)')).toBe(true);
    expect(isDynamicArrayFormula('=MINVERSE(A1:B2)')).toBe(true);
    expect(isDynamicArrayFormula('=GROUPBY(A1:A2,B1:B2,SUM)')).toBe(true);
    expect(isDynamicArrayFormula('=MDETERM(A1:B2)')).toBe(false);
    expect(isDynamicArrayFormula('=SINH(1)')).toBe(false);
  });

  it('round-trips _xlfn.MUNIT and a bare SINH formula through xlsx', async () => {
    const doc = ownDto({
      id: 'xlfn-21',
      formatVersion: 1,
      dateSystem: '1900',
      sheets: [{
        ...emptySheet('one', 'Sheet1'),
        cells: [
          formula('munit', 1, 1, '=MUNIT(2)'),
          formula('sinh', 1, 4, '=SINH(0)'),
          formula('ceil', 1, 5, '=ISO.CEILING(1.2)'),
          formula('group', 5, 1, '=GROUPBY(A1:A1,D1:D1,SUM)'),
        ],
      }],
      names: [],
    } satisfies WorkbookDocument);
    const exported = await writeXlsx(doc);
    const parts = await readProbeParts(exported.blob);
    const xml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml'));
    expect(xml).toContain('_xlfn.MUNIT(');
    expect(xml).toContain('<f t="array"');
    expect(xml).not.toContain('_xlfn.SINH(');
    expect(xml).not.toContain('_xlfn.ISO.CEILING(');
    expect(xml).toContain('_xlfn.GROUPBY(');
    let nextId = 0;
    const imported = await importXlsx(exported.blob, { makeId: () => `id-${++nextId}` });
    const sources = imported.document.sheets[0]?.cells.map(cell => cell.content.kind === 'formula' ? cell.content.source : '');
    expect(sources).toContain('=MUNIT(2)');
    expect(sources).toContain('=SINH(0)');
  });

  it('fixes review defects: PERMUTATIONA(1,1e12), COTH(1000), small-scale MDETERM/MINVERSE, PRECISE drift, ARABIC concise/negative, PIVOTBY VSTACK, GROUPBY filter with headers, and bare _xlfn.PERCENTOF', () => {
    expect(scalar('=PERMUTATIONA(1,1000000000000)')?.value).toBe(1);
    expect(scalar('=PERMUTATIONA(0,1000000000000)')?.value).toBe(0);
    expect(scalar('=COTH(1000)')?.value).toBe(1);
    expect(scalar('=ACOTH(10000000000)')?.value as number).toBeCloseTo(1e-10, 18);
    expect(scalar('=MDETERM({0.0000000000001,0;0,0.0000000000001})')?.value as number).toBeCloseTo(1e-26, 36);
    expect(grid('=MINVERSE({0.0000000000001,0;0,0.0000000000001})')[0]?.[0]).toBeCloseTo(1e13, -1);
    expect(scalar('=FLOOR.PRECISE(0.3,0.1)')?.value).toBeCloseTo(0.3, 12);
    expect(scalar('=CEILING.PRECISE(0.14,0.02)')?.value).toBeCloseTo(0.14, 12);
    expect(scalar('=ARABIC("-IV")')?.value).toBe(-4);
    expect(scalar('=ARABIC(ROMAN(499,4))')?.value).toBe(499);

    const pivotStacked = grid('=PIVOTBY(A2:A7,C2:C7,D2:D7,VSTACK(SUM,AVERAGE),0,0,,0)');
    expect(pivotStacked).toHaveLength(5);
    expect(pivotStacked[0]).toEqual([null, null, 'East', 'West']);
    expect(pivotStacked[1]).toEqual(['Fruit', 'Sum', 34, 6]);
    expect(pivotStacked[2]?.slice(0, 2)).toEqual(['Fruit', 'Average']);
    expect(pivotStacked[2]?.[2]).toBeCloseTo(34 / 3, 11);
    expect(pivotStacked[2]?.[3]).toBe(6);
    expect(pivotStacked[3]).toEqual(['Veg', 'Sum', 5, 15]);
    expect(pivotStacked[4]).toEqual(['Veg', 'Average', 5, 15]);
    expect(grid('=GROUPBY(A1:A7,D1:D7,SUM,3,1,,F1:F7)')).toEqual([
      ['Category', 'Sales'],
      ['Fruit', 40],
      ['Veg', 15],
      ['Total', 55],
    ]);
    expect(grid('=GROUPBY(A2:B7,D2:D7,SUM,0,0,{-2,1},,1)').slice(0, 2)).toEqual([
      ['Veg', 'Pepper', 15],
      ['Veg', 'Carrot', 5],
    ]);

    expect(stripXlfnPrefixes('=_xlfn.GROUPBY(A1:A7,D1:D7,_xlfn.PERCENTOF)')).toBe('=GROUPBY(A1:A7,D1:D7,PERCENTOF)');
    expect(isDynamicArrayFormula('=PERCENTOF(D2:D4,D2:D7)')).toBe(false);
  });
});
