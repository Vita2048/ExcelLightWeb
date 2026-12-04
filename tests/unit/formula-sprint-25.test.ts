import { describe, expect, it } from 'vitest';
import { calculateNative } from '../../src/calculation/native-calculator';
import { emptySheet, ownDto, type CellCache, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { addXlfnPrefixes, stripXlfnPrefixes } from '../../src/persistence/xlsx/xlsx-formulas';

function formula(id: string, row: number, column: number, source: string): CellDocument {
  return { id, row, column, content: { kind: 'formula', source } };
}

function text(id: string, row: number, column: number, value: string): CellDocument {
  return { id, row, column, content: { kind: 'text', value } };
}

function num(id: string, row: number, column: number, value: number): CellDocument {
  return { id, row, column, content: { kind: 'number', value } };
}

const sample = (): CellDocument[] => [
  text('name', 1, 1, 'Name'), text('age', 1, 2, 'Age'), text('score', 1, 3, 'Score'),
  text('a', 2, 1, 'Alice'), num('a-age', 2, 2, 30), num('a-score', 2, 3, 90),
  text('b', 3, 1, 'Bob'), num('b-age', 3, 2, 25), num('b-score', 3, 3, 80),
  text('c', 4, 1, 'Carol'), num('c-age', 4, 2, 35), num('c-score', 4, 3, 95),
  text('crit-name', 1, 4, 'Name'), text('crit-wild', 2, 4, 'A*'),
  text('crit-age', 1, 5, 'Age'), text('crit-old', 2, 5, '>26'),
  text('crit-missing', 1, 6, 'Nope'), text('crit-zoe', 2, 6, 'Zoe'),
];

function workbook(cells: CellDocument[], sheets = 1): WorkbookDocument {
  return ownDto({
    id: 'sprint-25',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: sheets === 1
      ? [{ ...emptySheet('one', 'Sheet1'), cells }]
      : [
        { ...emptySheet('one', 'Sheet1'), cells },
        { ...emptySheet('two', 'Data Sheet'), cells: [num('other', 1, 1, 7)] },
      ],
    names: [],
  });
}

function cacheOf(source: string, sheets = 1): CellCache | undefined {
  const result = calculateNative(workbook([...sample(), formula('fx', 10, 20, source)], sheets), { locale: 'en-US' });
  return result.updates.find(item => item.target.row === 10 && item.target.column === 20)?.cache;
}

function valueOf(source: string, sheets = 1): string | number | boolean {
  const cache = cacheOf(source, sheets);
  if (!cache) return 'missing';
  if (cache.kind === 'error') return cache.value;
  return cache.value;
}

function grid(source: string): (string | number | boolean | null)[][] {
  const result = calculateNative(workbook([...sample(), formula('fx', 10, 20, source)]), { locale: 'en-US' });
  const update = result.updates.find(item => item.target.row === 10 && item.target.column === 20);
  const columns = update?.spill?.columns ?? 1;
  const rows = update?.spill?.rows ?? 1;
  const cells = update?.spill?.cells;
  const shown = (cache: CellCache | null | undefined) =>
    !cache || cache.kind === 'error' ? null : cache.value;
  return Array.from({ length: rows }, (_, row) =>
    Array.from({ length: columns }, (_, column) => shown(cells ? cells[row * columns + column] : update?.cache)));
}

describe('sprint 2.5 database functions', () => {
  it('filters records with headers, criteria rows, and wildcards', () => {
    expect(valueOf('=DSUM(A1:C4,"Score",D1:D2)')).toBe(90);
    expect(valueOf('=DAVERAGE(A1:C4,"Score",E1:E2)')).toBeCloseTo(92.5, 11);
    expect(valueOf('=DCOUNT(A1:C4,,E1:E2)')).toBe(2);
    expect(valueOf('=DMAX(A1:C4,3,E1:E2)')).toBe(95);
    expect(valueOf('=DMIN(A1:C4,"Age",D1:D2)')).toBe(30);
    expect(valueOf('=DVAR(A1:C4,"Score",E1:E2)')).toBeCloseTo(12.5, 11);
    expect(valueOf('=DGET(A1:C4,"Score",D1:D2)')).toBe(90);
    expect(valueOf('=DGET(A1:C4,"Score",E1:E2)')).toBe('#NUM!');
  });

  it('reports empty selections and unknown fields like Excel', () => {
    expect(valueOf('=DGET(A1:C4,"Score",F1:F2)')).toBe('#VALUE!');
    expect(valueOf('=DAVERAGE(A1:C4,"Score",F1:F2)')).toBe('#DIV/0!');
    expect(valueOf('=DSUM(A1:C4,"Missing",D1:D2)')).toBe('#VALUE!');
    expect(valueOf('=DCOUNT(A1:C4,"Score",D1:D1)')).toBe('#VALUE!');
    expect(valueOf('=DSTDEV(A1:C4,"Score",D1:D2)')).toBe('#DIV/0!');
  });
});

describe('sprint 2.5 regular-expression functions', () => {
  it('tests, extracts, and replaces with Excel return modes', () => {
    expect(valueOf('=REGEXTEST("abc123","\\d+")')).toBe(true);
    expect(valueOf('=REGEXTEST("ABC","abc")')).toBe(false);
    expect(valueOf('=REGEXTEST("ABC","abc",1)')).toBe(true);
    expect(valueOf('=REGEXEXTRACT("abc123def456","\\d+")')).toBe('123');
    expect(grid('=REGEXEXTRACT("abc123def456","\\d+",1)')).toEqual([[123], [456]].map(row => row.map(value => String(value))));
    expect(grid('=REGEXEXTRACT("abc123","(\\d)(\\d+)",2)')).toEqual([['1'], ['23']]);
    expect(valueOf('=REGEXEXTRACT("abc","\\d+")')).toBe('#N/A');
    expect(valueOf('=REGEXREPLACE("abc123","(\\d+)","[$1]")')).toBe('abc[123]');
    expect(valueOf('=REGEXREPLACE("a1b2","\\d","X",1)')).toBe('aXb2');
    expect(valueOf('=REGEXREPLACE("a1b2","\\d","X",-1)')).toBe('a1bX');
    expect(valueOf('=REGEXREPLACE("a1b2","\\d","X")')).toBe('aXbX');
    expect(valueOf('=REGEXTEST("a","(")')).toBe('#VALUE!');
  });
});

describe('sprint 2.5 extended text functions', () => {
  it('encodes URLs, writes Thai baht text, and converts width forms', () => {
    expect(valueOf('=ENCODEURL("a b&c/d?~")')).toBe('a%20b%26c%2Fd%3F%7E');
    expect(valueOf('=BAHTTEXT(1234.56)')).toBe('หนึ่งพันสองร้อยสามสิบสี่บาทห้าสิบหกสตางค์');
    expect(valueOf('=BAHTTEXT(-1.5)')).toBe('ลบหนึ่งบาทห้าสิบสตางค์');
    expect(valueOf('=ASC("ＡＢＣ１２３")')).toBe('ABC123');
    expect(valueOf('=DBCS("ABC")')).toBe('ＡＢＣ');
    expect(valueOf('=JIS("ｱｲｳ")')).toBe('アイウ');
    expect(valueOf('=DBCS("ｶﾞ")')).toBe('ガ');
  });

  it('uses documented double-byte positions and lengths', () => {
    expect(valueOf('=LENB("日本")')).toBe(4);
    expect(valueOf('=LEFTB("日本abc",3)')).toBe('日');
    expect(valueOf('=RIGHTB("abc日本",3)')).toBe('本');
    expect(valueOf('=MIDB("日本abc",3,2)')).toBe('本');
    expect(valueOf('=FINDB("b","日本abc")')).toBe(6);
    expect(valueOf('=SEARCHB("B","日本abc")')).toBe(6);
    expect(valueOf('=REPLACEB("日本abc",3,2,"X")')).toBe('日Xabc');
    expect(valueOf('=LEFTB("abc",-1)')).toBe('#VALUE!');
  });
});

describe('sprint 2.5 workbook information functions', () => {
  it('reports cell metadata and constants', () => {
    expect(valueOf('=CELL("address",A2)')).toBe('$A$2');
    expect(valueOf('=CELL("contents",A2)')).toBe('Alice');
    expect(valueOf('=CELL("type",A2)')).toBe('l');
    expect(valueOf('=CELL("type",B2)')).toBe('v');
    expect(valueOf('=CELL("type",Z9)')).toBe('b');
    expect(valueOf('=CELL("prefix",A2)')).toBe("'");
    expect(valueOf('=CELL("format",B2)')).toBe('G');
    expect(valueOf('=CELL("filename",B2)')).toBe('');
    expect(grid('=CELL("width",B2)')).toEqual([[8, true]]);
    expect(valueOf('=CELL("bogus",B2)')).toBe('#VALUE!');
    expect(valueOf('=INFO("numfile")')).toBe(1);
    expect(valueOf('=INFO("recalc")')).toBe('Automatic');
    expect(valueOf('=INFO("memavail")')).toBe('#N/A');
  });

  it('reports sheet numbers and counts across sheets', () => {
    expect(valueOf('=SHEET()', 2)).toBe(1);
    expect(valueOf('=SHEETS()', 2)).toBe(2);
    expect(valueOf("=SHEET('Data Sheet'!A1)", 2)).toBe(2);
    expect(valueOf("=SHEETS('Data Sheet'!A1)", 2)).toBe(1);
    expect(valueOf('=SHEET("Data Sheet")', 2)).toBe(2);
    expect(valueOf('=SHEET("Nope")', 2)).toBe('#N/A');
  });
});

describe('sprint 2.5 legacy compatibility aliases', () => {
  it('delegates to the modern statistical functions', () => {
    expect(valueOf('=NORMDIST(1,0,1,TRUE)')).toBe(valueOf('=NORM.DIST(1,0,1,TRUE)'));
    expect(valueOf('=NORMINV(0.5,0,1)')).toBe(valueOf('=NORM.INV(0.5,0,1)'));
    expect(valueOf('=STDEV(1,2,3)')).toBe(valueOf('=STDEV.S(1,2,3)'));
    expect(valueOf('=STDEVP(1,2,3)')).toBe(valueOf('=STDEV.P(1,2,3)'));
    expect(valueOf('=PERCENTILE({1,2,3,4},0.5)')).toBe(valueOf('=PERCENTILE.INC({1,2,3,4},0.5)'));
    expect(valueOf('=FORECAST(4,{2,4,6},{1,2,3})')).toBe(valueOf('=FORECAST.LINEAR(4,{2,4,6},{1,2,3})'));
    expect(valueOf('=TDIST(2,3,1)')).toBe(valueOf('=T.DIST.RT(2,3)'));
    expect(valueOf('=TDIST(2,3,2)')).toBe(valueOf('=T.DIST.2T(2,3)'));
    expect(valueOf('=TDIST(2,3,3)')).toBe('#NUM!');
  });
});

describe('sprint 2.5 OOXML prefixes', () => {
  const prefixed = ['ENCODEURL', 'SHEET', 'SHEETS', 'REGEXTEST', 'REGEXEXTRACT', 'REGEXREPLACE'];
  const bare = ['DAVERAGE', 'DSUM', 'BAHTTEXT', 'ASC', 'DBCS', 'JIS', 'PHONETIC', 'FINDB', 'LENB', 'CELL', 'INFO', 'NORMDIST'];

  it('matches the saved xlsx prefix split', () => {
    for (const name of prefixed) expect(addXlfnPrefixes(`${name}(1)`)).toBe(`_xlfn.${name}(1)`);
    for (const name of bare) expect(addXlfnPrefixes(`${name}(1)`)).toBe(`${name}(1)`);
    const names = [...prefixed, ...bare];
    expect(stripXlfnPrefixes(names.map(name => addXlfnPrefixes(`${name}(1)`)).join('+')))
      .toBe(names.map(name => `${name}(1)`).join('+'));
  });
});
