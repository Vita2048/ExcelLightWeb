import { describe, expect, it } from 'vitest';
import { calculateNative } from '../../src/calculation/native-calculator';
import { emptySheet, ownDto, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { addXlfnPrefixes, stripXlfnPrefixes } from '../../src/persistence/xlsx/xlsx-formulas';

function formula(id: string, row: number, column: number, source: string): CellDocument {
  return { id, row, column, content: { kind: 'formula', source } };
}

function workbook(cells: CellDocument[]): WorkbookDocument {
  return ownDto({
    id: 'sprint-24',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [{ ...emptySheet('one', 'Sheet1'), cells }],
    names: [],
  });
}

function valueOf(source: string): number | string {
  const result = calculateNative(workbook([formula('test', 1, 20, source)]));
  const cache = result.updates.find(item => item.target.column === 20)?.cache;
  if (!cache) return 'missing';
  if (cache.kind === 'error') return cache.value;
  if (cache.kind === 'number') return cache.value;
  return `${cache.kind}:${String(cache.value)}`;
}

const allNames = [
  'SYD', 'VDB', 'AMORDEGRC', 'AMORLINC', 'MIRR', 'FVSCHEDULE', 'PDURATION', 'RRI', 'ISPMT',
  'CUMIPMT', 'CUMPRINC', 'EFFECT', 'NOMINAL', 'DOLLARDE', 'DOLLARFR',
  'ACCRINT', 'ACCRINTM', 'DISC', 'DURATION', 'MDURATION', 'INTRATE', 'PRICE', 'PRICEDISC',
  'PRICEMAT', 'ODDFPRICE', 'ODDFYIELD', 'ODDLPRICE', 'ODDLYIELD', 'RECEIVED',
  'TBILLEQ', 'TBILLPRICE', 'TBILLYIELD', 'YIELD', 'YIELDDISC', 'YIELDMAT',
  'COUPDAYBS', 'COUPDAYS', 'COUPDAYSNC', 'COUPNCD', 'COUPNUM', 'COUPPCD',
];
const prefixed = ['PDURATION', 'RRI'];
const bare = allNames.filter(name => !prefixed.includes(name));

describe('sprint 2.4 extended financial functions', () => {
  it('evaluates depreciation, rates, and cumulative payments', () => {
    expect(valueOf('=SYD(10000,1000,5,1)')).toBe(3000);
    expect(valueOf('=VDB(2400,300,10,0,0.875,1.5)')).toBeCloseTo(315, 11);
    expect(valueOf('=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)')).toBe(776);
    expect(valueOf('=AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)')).toBeCloseTo(360, 11);
    expect(valueOf('=MIRR({-1000,300,400,500},0.1,0.12)')).toBeCloseTo(0.098156692446315308, 10);
    expect(valueOf('=EFFECT(0.1,12)')).toBeCloseTo(0.1047130674412968, 11);
    expect(valueOf('=NOMINAL(0.1047130674412968,12)')).toBeCloseTo(0.1, 11);
    expect(valueOf('=DOLLARDE(1.02,16)')).toBeCloseTo(1.125, 11);
    expect(valueOf('=DOLLARFR(1.125,16)')).toBeCloseTo(1.02, 11);
    expect(valueOf('=ISPMT(0.1,1,4,1000)')).toBeCloseTo(-75, 11);
    expect(valueOf('=CUMIPMT(0.1/12,60,10000,1,12,0)')).toBeCloseTo(-926.9641688300146, 10);
    expect(valueOf('=CUMPRINC(0.1/12,60,10000,1,12,0)')).toBeCloseTo(-1622.6811965221784, 10);
    // A blank argument is zero; only a missing trailing argument takes the optional default.
    expect(valueOf('=SYD(,1000,5,1)')).toBeCloseTo(-333.3333333333333, 10);
    expect(valueOf('=VDB(10000,1000,5,0,1,,TRUE)')).toBe(0);
    expect(valueOf('=ACCRINTM(DATE(2008,1,1),DATE(2008,7,1),0.1,)')).toBeCloseTo(50, 11);
  });

  it('evaluates coupons, prices, yields, and accrued interest', () => {
    expect(valueOf('=ACCRINT(DATE(2008,1,1),DATE(2008,7,1),DATE(2008,4,1),0.1,1000,2,0)')).toBeCloseTo(25, 11);
    expect(valueOf('=ACCRINTM(DATE(2008,1,1),DATE(2008,7,1),0.1,1000,0)')).toBeCloseTo(50, 11);
    expect(valueOf('=PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)'))
      .toBeCloseTo(94.634361621322128, 10);
    expect(valueOf('=YIELD(DATE(2008,2,15),DATE(2016,11,15),0.0575,95.04287,100,2,0)'))
      .toBeCloseTo(0.065000006880731431, 9);
    expect(valueOf('=TBILLPRICE(DATE(2008,3,31),DATE(2008,6,1),0.09)')).toBeCloseTo(98.45, 11);
    expect(valueOf('=TBILLYIELD(DATE(2008,3,31),DATE(2008,6,1),98.45)')).toBeCloseTo(0.09141696292534264, 11);
    expect(valueOf('=COUPDAYS(DATE(2011,3,15),DATE(2015,8,31),2,1)')).toBe(181);
    expect(valueOf('=COUPDAYS(DATE(2011,3,15),DATE(2015,8,31),2,3)')).toBeCloseTo(182.5, 11);
    expect(valueOf('=COUPNUM(DATE(2011,1,25),DATE(2011,11,15),2,1)')).toBe(2);
    expect(valueOf('=COUPPCD(DATE(2011,1,25),DATE(2011,11,15),2,1)')).toBe(40497);
    expect(valueOf('=COUPNCD(DATE(2011,1,25),DATE(2011,11,15),2,1)')).toBe(40678);
  });

  it('reports invalid arguments as the Excel errors', () => {
    expect(valueOf('=VDB(10000,1000,5,2.5,5.5)')).toBe('#NUM!');
    expect(valueOf('=DOLLARDE(1.02,0)')).toBe('#DIV/0!');
    expect(valueOf('=ACCRINT(DATE(2008,1,1),DATE(2008,7,1),DATE(2008,4,1),0.1,1000,3)')).toBe('#NUM!');
    expect(valueOf('=PRICE(DATE(2018,2,15),DATE(2017,11,15),0.0575,0.065,100,2,0)')).toBe('#NUM!');
    expect(valueOf('=MIRR({100,200,300},0.1,0.1)')).toBe('#DIV/0!');
  });

  it('matches the _xlfn. split Excel writes for every sprint 2.4 name', () => {
    for (const name of prefixed) expect(addXlfnPrefixes(`${name}(1)`)).toBe(`_xlfn.${name}(1)`);
    for (const name of bare) expect(addXlfnPrefixes(`${name}(1)`)).toBe(`${name}(1)`);
    const combined = allNames.map(name => `${name}(1)`).join('+');
    expect(stripXlfnPrefixes(allNames.map(name => addXlfnPrefixes(`${name}(1)`)).join('+'))).toBe(combined);
  });

  it('fixes pre-1900 dates, truncation/bounds, YIELD convergence, MIRR/VDB/CUMIPMT/RRI/ACCRINT/ODDF review defects', () => {
    expect(valueOf('=COUPPCD(DATE(1900,1,15),DATE(1900,6,15),2)')).toBe(0);
    expect(valueOf('=COUPDAYS(1,1e15,2)')).toBe('#NUM!');
    expect(valueOf('=COUPDAYBS(40000.5,40500.5,2,1)')).toBe(40000 - (valueOf('=COUPPCD(40000,40500,2,1)') as number));
    expect(valueOf('=DISC(40000.5,40000.6,98,100,2)')).toBe('#NUM!');
    expect(valueOf('=YIELD(DATE(2020,1,1),DATE(2021,1,1),0.05,1e25,100,2,0)')).toBe('#NUM!');
    expect(valueOf('=ACCRINT(DATE(2008,1,1),DATE(2008,7,1),DATE(2008,10,1),0.1,1000,2,0,FALSE)')).toBeCloseTo(25, 11);
    expect(valueOf('=MIRR({-100,-200,-300},0.1,0.12)')).toBe('#DIV/0!');
    expect(valueOf('=MIRR({-100,-50,200},-1,0.1)')).toBe('#DIV/0!');
    expect(valueOf('=VDB(100,500,5,0,1)')).toBe(0);
    expect(valueOf('=CUMIPMT(0.1/12,60,10000,1.5,12.9,0)')).toBeCloseTo(-926.9641688300146, 10);
    expect(valueOf('=ODDFPRICE(DATE(2008,10,15),DATE(2010,3,1),DATE(2008,10,15),DATE(2009,3,1),0.05,0.06,100,2,0)'))
      .not.toBe('#NUM!');
    expect(valueOf('=RRI(2,-100,-200)')).toBe('#NUM!');
    expect(valueOf('=ACCRINTM(DATE(2008,1,1),DATE(2008,7,1),0.1)')).toBeCloseTo(50, 11);
  });
});
