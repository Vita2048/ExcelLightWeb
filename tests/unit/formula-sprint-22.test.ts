import { describe, expect, it } from 'vitest';
import { calculateNative } from '../../src/calculation/native-calculator';
import { emptySheet, ownDto, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts } from '../../src/persistence/bounded-zip';
import { addXlfnPrefixes, stripXlfnPrefixes } from '../../src/persistence/xlsx/xlsx-formulas';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

function formula(id: string, row: number, column: number, source: string): CellDocument {
  return { id, row, column, content: { kind: 'formula', source } };
}

function evalEng(source: string, locale = 'en-US'): string | number | boolean {
  const doc = ownDto({
    id: 'sprint-22-eng',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [{ ...emptySheet('one', 'Sheet1'), cells: [formula('fx', 1, 20, source)] }],
    names: [],
  } satisfies WorkbookDocument);
  const result = calculateNative(doc, { locale });
  const cache = result.updates.find(item => item.target.column === 20)?.cache;
  if (!cache) return 'missing';
  return cache.value;
}

describe('sprint 2.2 engineering OOXML prefixes', () => {
  it('prefixes the 2013 bitwise and precise error functions and leaves Analysis ToolPak names bare', () => {
    expect(addXlfnPrefixes('BITAND(1,1)+BITOR(1,1)+BITXOR(1,1)+BITLSHIFT(1,1)+BITRSHIFT(4,1)+ERF.PRECISE(1)+ERFC.PRECISE(1)'))
      .toBe('_xlfn.BITAND(1,1)+_xlfn.BITOR(1,1)+_xlfn.BITXOR(1,1)+_xlfn.BITLSHIFT(1,1)+_xlfn.BITRSHIFT(4,1)+_xlfn.ERF.PRECISE(1)+_xlfn.ERFC.PRECISE(1)');
    expect(addXlfnPrefixes('BIN2DEC("1")+COMPLEX(1,1)+BESSELJ(1,0)+CONVERT(1,"m","ft")+DELTA(1,1)+ERF(1)+GESTEP(1)+IMSUM(1,1)'))
      .toBe('BIN2DEC("1")+COMPLEX(1,1)+BESSELJ(1,0)+CONVERT(1,"m","ft")+DELTA(1,1)+ERF(1)+GESTEP(1)+IMSUM(1,1)');
    expect(stripXlfnPrefixes('_xlfn.BITAND(1,1)+_xlfn.ERF.PRECISE(1)')).toBe('BITAND(1,1)+ERF.PRECISE(1)');
  });

  it('round-trips _xlfn.BITAND and a bare BESSELJ formula through xlsx', async () => {
    const doc = ownDto({
      id: 'xlfn-22',
      formatVersion: 1,
      dateSystem: '1900',
      sheets: [{
        ...emptySheet('one', 'Sheet1'),
        cells: [
          formula('bit', 1, 1, '=BITAND(1,1)'),
          formula('bessel', 1, 2, '=BESSELJ(1,0)'),
          formula('erf', 1, 3, '=ERF.PRECISE(1)'),
        ],
      }],
      names: [],
    } satisfies WorkbookDocument);
    const exported = await writeXlsx(doc);
    const parts = await readProbeParts(exported.blob);
    const xml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml'));
    expect(xml).toContain('_xlfn.BITAND(');
    expect(xml).toContain('_xlfn.ERF.PRECISE(');
    expect(xml).not.toContain('_xlfn.BESSELJ(');
    let nextId = 0;
    const imported = await importXlsx(exported.blob, { makeId: () => `id-${++nextId}` });
    const sources = imported.document.sheets[0]?.cells.map(cell => cell.content.kind === 'formula' ? cell.content.source : '');
    expect(sources).toContain('=BITAND(1,1)');
    expect(sources).toContain('=BESSELJ(1,0)');
    expect(sources).toContain('=ERF.PRECISE(1)');
  });

  it('prefixes the 8 Excel-2013 complex trig functions and fixes complex/base/blank/Bessel review defects', () => {
    const trig = ['IMCOSH', 'IMCOT', 'IMCSC', 'IMCSCH', 'IMSEC', 'IMSECH', 'IMSINH', 'IMTAN'];
    for (const name of trig) expect(addXlfnPrefixes(`${name}("1+i")`)).toBe(`_xlfn.${name}("1+i")`);

    expect(evalEng('=IMREAL(COMPLEX(1.5,2.5))', 'de-DE')).toBe(1.5);
    expect(evalEng('=DEC2BIN(-1,8)')).toBe('1111111111');
    expect(evalEng('=DEC2HEX(-1,4)')).toBe('FFFFFFFFFF');
    expect(evalEng('=DEC2BIN(A1)')).toBe('0');
    expect(evalEng('=BITAND(A1,5)')).toBe(0);
    expect(evalEng('=COMPLEX(A1,2)')).toBe('2i');
    expect(evalEng('=DELTA(A1)')).toBe(1);
    expect(evalEng('=CONVERT(A1,"m","ft")')).toBe(0);
    expect(evalEng('=IMARGUMENT(0)')).toBe('#DIV/0!');
    expect(evalEng('=IMDIV("3+4i","1+2j")')).toBe('#VALUE!');
    expect(evalEng('=IMDIV("1e200+1e200i","1e200+1e200i")')).toBe('1');
    expect(evalEng('=BESSELK(20,0)') as number).toBeGreaterThan(0);
    expect(evalEng('=BESSELJ(45,0)') as number).toBeCloseTo(0.115818670673, 6);
    expect(evalEng('=BESSELY(40,0)') as number).toBeCloseTo(0.125936417058, 6);
    expect(Number.isFinite(evalEng('=BESSELK(5,180)') as number)).toBe(true);
  });
});
