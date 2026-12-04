import { describe, expect, it } from 'vitest';
import { calculateNative } from '../../src/calculation/native-calculator';
import { emptySheet, ownDto, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { addXlfnPrefixes, stripXlfnPrefixes } from '../../src/persistence/xlsx/xlsx-formulas';

function formula(id: string, row: number, column: number, source: string): CellDocument {
  return { id, row, column, content: { kind: 'formula', source } };
}

function number(id: string, row: number, column: number, value: number): CellDocument {
  return { id, row, column, content: { kind: 'number', value } };
}

function workbook(cells: CellDocument[]): WorkbookDocument {
  return ownDto({
    id: 'sprint-23',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [{ ...emptySheet('one', 'Sheet1'), cells }],
    names: [],
  });
}

function valueOf(source: string, inputs: CellDocument[] = []): number | string {
  const result = calculateNative(workbook([...inputs, formula('test', 1, 20, source)]));
  const update = result.updates.find(item => item.target.column === 20);
  const cache = update?.cache;
  if (!cache) return 'missing';
  if (cache.kind === 'error') return cache.value;
  if (cache.kind === 'number') return cache.value;
  return `${cache.kind}:${String(cache.value)}`;
}

describe('sprint 2.3 statistical functions', () => {
  const series = [1, 2, 3, 4, 5, 6].map((value, index) => number(`a${index}`, index + 1, 1, value));
  const doubled = [2, 4, 6, 8, 10, 12].map((value, index) => number(`b${index}`, index + 1, 2, value));

  it('evaluates closed-form distributions', () => {
    expect(valueOf('=NORM.S.DIST(0,TRUE)')).toBeCloseTo(0.5, 12);
    expect(valueOf('=NORM.S.INV(0.975)')).toBeCloseTo(1.95996398454005, 8);
    expect(valueOf('=GAMMA(5)')).toBe(24);
    expect(valueOf('=BINOM.DIST(2,4,0.5,FALSE)')).toBeCloseTo(0.375, 12);
    expect(valueOf('=POISSON.DIST(0,1,TRUE)')).toBeCloseTo(Math.exp(-1), 12);
    expect(valueOf('=PHI(0)')).toBeCloseTo(1 / Math.sqrt(2 * Math.PI), 12);
    expect(valueOf('=NORM.DIST(1,0,-1,TRUE)')).toBe('#NUM!');
    expect(valueOf('=GAMMALN(1)')).toBeCloseTo(0, 12);
    expect(valueOf('=BINOM.INV(4,0.5,0.5)')).toBe(2);
  });

  it('evaluates descriptive statistics and a straight-line fit', () => {
    expect(valueOf('=AVEDEV(1,2,3)')).toBeCloseTo(2 / 3, 12);
    expect(valueOf('=GEOMEAN(1,4)')).toBeCloseTo(2, 12);
    expect(valueOf('=HARMEAN(1,4)')).toBeCloseTo(1.6, 12);
    expect(valueOf('=FISHER(0.5)')).toBeCloseTo(0.5 * Math.log(3), 12);
    expect(valueOf('=STANDARDIZE(10,5,2)')).toBeCloseTo(2.5, 12);
    expect(valueOf('=AVERAGEA(1,TRUE)', [])).toBe(1);
    const slope = valueOf('=INDEX(LINEST(B1:B6,A1:A6),1)', [...series, ...doubled]);
    const intercept = valueOf('=INDEX(LINEST(B1:B6,A1:A6),2)', [...series, ...doubled]);
    expect(slope).toBeCloseTo(2, 10);
    expect(intercept).toBeCloseTo(0, 10);
    expect(valueOf('=INDEX(TREND(B1:B6,A1:A6,A1),1)', [...series, ...doubled])).toBeCloseTo(2, 10);
    expect(valueOf('=STEYX(1,2)')).toBe('#DIV/0!');
  });

  it('forecasts and reports ETS statistics with the Excel AAA candidate parameters', () => {
    const timeline = Array.from({ length: 12 }, (_, index) => number(`t${index}`, index + 1, 1, index + 1));
    const values = [10, 20, 30, 40, 12, 22, 32, 42, 14, 24, 34, 44]
      .map((value, index) => number(`v${index}`, index + 1, 9, value));
    const noisy = [10, 22, 31, 39, 13, 21, 35, 41, 15, 26, 33, 45]
      .map((value, index) => number(`n${index}`, index + 1, 11, value));
    expect(valueOf('=FORECAST.ETS.SEASONALITY(I1:I12,A1:A12)', [...timeline, ...values])).toBe(4);
    expect(valueOf('=FORECAST.ETS(13,I1:I12,A1:A12,4)', [...timeline, ...values])).toBeCloseTo(16, 4);
    expect(valueOf('=FORECAST.ETS(14,I1:I12,A1:A12,0)', [...timeline, ...values]))
      .toBeCloseTo(36.849211053318015, 4);
    expect(valueOf('=FORECAST.ETS.STAT(I1:I12,A1:A12,1,4)', [...timeline, ...values])).toBeCloseTo(0.751, 8);
    expect(valueOf('=FORECAST.ETS.STAT(I1:I12,A1:A12,2,4)', [...timeline, ...values])).toBeCloseTo(0.001, 8);
    expect(valueOf('=FORECAST.ETS.STAT(I1:I12,A1:A12,6,4)', [...timeline, ...values])).toBe(0);
    expect(valueOf('=FORECAST.ETS.CONFINT(13,I1:I12,A1:A12,0.95,4)', [...timeline, ...values])).toBe(0);
    expect(valueOf('=FORECAST.ETS.STAT(K1:K12,A1:A12,1,4)', [...timeline, ...noisy])).toBeCloseTo(0.126, 8);
    expect(valueOf('=FORECAST.ETS.STAT(K1:K12,A1:A12,6,4)', [...timeline, ...noisy]))
      .toBeCloseTo(1.749013687092885, 8);
    expect(valueOf('=FORECAST.ETS.STAT(K1:K12,A1:A12,7,4)', [...timeline, ...noisy]))
      .toBeCloseTo(2.0819497250884709, 8);
  });

  it('matches the _xlfn. split Excel writes for every sprint 2.3 name', () => {
    const prefixed = [
      'NORM.DIST', 'NORM.INV', 'NORM.S.DIST', 'NORM.S.INV', 'T.DIST', 'T.DIST.2T', 'T.DIST.RT', 'T.INV',
      'T.INV.2T', 'CHISQ.DIST', 'CHISQ.DIST.RT', 'CHISQ.INV', 'CHISQ.INV.RT', 'F.DIST', 'F.DIST.RT', 'F.INV',
      'F.INV.RT', 'BETA.DIST', 'BETA.INV', 'GAMMA', 'GAMMA.DIST', 'GAMMA.INV', 'GAMMALN.PRECISE', 'GAUSS', 'PHI',
      'EXPON.DIST', 'WEIBULL.DIST', 'LOGNORM.DIST', 'LOGNORM.INV', 'BINOM.DIST', 'BINOM.DIST.RANGE', 'BINOM.INV',
      'NEGBINOM.DIST', 'HYPGEOM.DIST', 'POISSON.DIST', 'Z.TEST', 'T.TEST', 'CHISQ.TEST', 'F.TEST',
      'CONFIDENCE.NORM', 'CONFIDENCE.T', 'SKEW.P', 'MODE.MULT', 'PERCENTRANK.INC', 'PERCENTRANK.EXC',
      'COVARIANCE.P', 'FORECAST.ETS', 'FORECAST.ETS.CONFINT', 'FORECAST.ETS.SEASONALITY', 'FORECAST.ETS.STAT',
    ];
    const bare = [
      'GAMMALN', 'AVEDEV', 'DEVSQ', 'GEOMEAN', 'HARMEAN', 'TRIMMEAN', 'KURT', 'SKEW', 'FISHER', 'FISHERINV',
      'STANDARDIZE', 'PROB', 'FREQUENCY', 'PEARSON', 'RSQ', 'STEYX', 'AVERAGEA', 'MAXA', 'MINA', 'STDEVA',
      'STDEVPA', 'VARA', 'VARPA', 'LINEST', 'LOGEST', 'TREND', 'GROWTH',
    ];
    for (const name of prefixed) expect(addXlfnPrefixes(`${name}(1)`)).toBe(`_xlfn.${name}(1)`);
    for (const name of bare) expect(addXlfnPrefixes(`${name}(1)`)).toBe(`${name}(1)`);
    expect(stripXlfnPrefixes(prefixed.map(name => `_xlfn.${name}(1)`).join('+')))
      .toBe(prefixed.map(name => `${name}(1)`).join('+'));
  });

  it('prefixes the post-2007 statistical names and leaves legacy names bare', () => {
    expect(addXlfnPrefixes('NORM.DIST(1,0,1,TRUE)+T.TEST(A1,B1,2,2)+FORECAST.ETS(1,A1,B1)+GAMMA(1)+SKEW.P(1,2,3)'))
      .toBe('_xlfn.NORM.DIST(1,0,1,TRUE)+_xlfn.T.TEST(A1,B1,2,2)+_xlfn.FORECAST.ETS(1,A1,B1)+_xlfn.GAMMA(1)+_xlfn.SKEW.P(1,2,3)');
    expect(addXlfnPrefixes('LINEST(A1,B1)+GAMMALN(1)+FREQUENCY(A1,B1)+PEARSON(A1,B1)+GROWTH(A1)'))
      .toBe('LINEST(A1,B1)+GAMMALN(1)+FREQUENCY(A1,B1)+PEARSON(A1,B1)+GROWTH(A1)');
    expect(stripXlfnPrefixes('_xlfn.NORM.S.INV(0.5)+_xlfn.FORECAST.ETS.STAT(A1,B1,1)')).toBe('NORM.S.INV(0.5)+FORECAST.ETS.STAT(A1,B1,1)');
  });

  it('fixes distribution tails/endpoints, descriptive stats, regression, and ETS review defects', () => {
    expect(valueOf('=BETA.DIST(0,1,1,FALSE)')).toBe(1);
    expect(valueOf('=BETA.DIST(1,2,1,FALSE)')).toBe(2);
    expect(valueOf('=NEGBINOM.DIST(0,1,1,FALSE)')).toBe(1);
    expect(valueOf('=POISSON.DIST(2,0,TRUE)')).toBe(1);
    expect(valueOf('=NORM.S.DIST(-8.5,TRUE)') as number).toBeCloseTo(9.47953482220325e-18, 28);
    expect(valueOf('=T.INV.2T(1,10)')).toBe(0);
    expect(valueOf('=CHISQ.INV.RT(1,5)')).toBe(0);
    expect(valueOf('=F.INV.RT(1,5,10)')).toBe(0);
    expect(valueOf('=T.INV(1e-12,1)') as number).toBeCloseTo(-3.1830988618e11, -2);

    expect(valueOf('=PROB({1,2},{0.2,0.3},1)')).toBe('#NUM!');
    expect(valueOf('=FISHERINV(400)')).toBe(1);
    expect(valueOf('=GEOMEAN(1,"abc")')).toBe('#VALUE!');
    expect(valueOf('=CONFIDENCE.T(0.05,1,0.5)')).toBe('#NUM!');
    expect(valueOf('=CONFIDENCE.T(0.05,1,1)')).toBe('#DIV/0!');
    expect(valueOf('=PERCENTRANK.INC({1,1,1,5},1)')).toBe(0);
    expect(valueOf('=PERCENTRANK.EXC({1,2,2,2,5},2)')).toBeCloseTo(0.333, 3);
    expect(valueOf('=PERCENTRANK.INC({7},7)')).toBe(1);

    const freq = calculateNative(workbook([formula('test', 1, 20, '=FREQUENCY({5,15,25,35},{30,10,20})')]));
    const spill = freq.updates[0]?.spill?.cells.map(c => c?.value);
    expect(spill).toEqual([1, 1, 1, 1]);

    expect(valueOf('=INDEX(LINEST({1e14,2e14,3e14},{1,2,3}),1)') as number).toBeCloseTo(1e14, -4);
    expect(valueOf('=LINEST({2,"bad",6},{1,2,3})')).toBe('#VALUE!');
    expect(valueOf('=INDEX(TREND({2;4;6},{1;2;3},{7,8,9}),1,3)')).toBeCloseTo(18, 10);
    expect(valueOf('=FORECAST.ETS.STAT({10,20,30,40},{1,2,3,4},1,10)')).toBe('#NUM!');
    expect(valueOf('=FORECAST.ETS.CONFINT(5,{10,20,30,40},{1,2,3,4},0)')).toBe(0);
    expect(valueOf('=FORECAST.ETS.CONFINT(5,{10,20,30,40},{1,2,3,4},-0.1)')).toBe('#NUM!');
  });
});
