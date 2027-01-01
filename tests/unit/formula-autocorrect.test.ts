import { describe, expect, it } from 'vitest';
import { analyzeFormulaCorrection } from '../../src/core/formula-autocorrect';

describe('analyzeFormulaCorrection (Excel parity)', () => {
  it('returns undefined for already-valid formulas, plain numbers, and plain text', () => {
    expect(analyzeFormulaCorrection('=SUM(A1:A5)')).toBeUndefined();
    expect(analyzeFormulaCorrection('=A1+B1')).toBeUndefined();
    expect(analyzeFormulaCorrection('=IF(A1>0,"Yes","No")')).toBeUndefined();
    expect(analyzeFormulaCorrection('+5')).toBeUndefined();
    expect(analyzeFormulaCorrection('-3.14')).toBeUndefined();
    expect(analyzeFormulaCorrection('hello')).toBeUndefined();
    expect(analyzeFormulaCorrection('')).toBeUndefined();
  });

  it('silently closes a single missing trailing parenthesis', () => {
    expect(analyzeFormulaCorrection('=SUM(A1')).toEqual({
      corrected: '=SUM(A1)',
      silent: true,
    });
    expect(analyzeFormulaCorrection('=AVERAGE(A1:A10')).toEqual({
      corrected: '=AVERAGE(A1:A10)',
      silent: true,
    });
  });

  it('prompts when multiple trailing parentheses are missing', () => {
    expect(analyzeFormulaCorrection('=IF(A1>0,SUM(B1:B5')).toEqual({
      corrected: '=IF(A1>0,SUM(B1:B5))',
      silent: false,
    });
  });

  it('silently normalizes leading @, +, and - formula shorthands', () => {
    expect(analyzeFormulaCorrection('@SUM(A1:A5)')).toEqual({
      corrected: '=SUM(A1:A5)',
      silent: true,
    });
    expect(analyzeFormulaCorrection('+SUM(A1:A5)')).toEqual({
      corrected: '=SUM(A1:A5)',
      silent: true,
    });
    expect(analyzeFormulaCorrection('+A1+B1')).toEqual({
      corrected: '=A1+B1',
      silent: true,
    });
    expect(analyzeFormulaCorrection('-SUM(A1:A5)')).toEqual({
      corrected: '=-SUM(A1:A5)',
      silent: true,
    });
  });

  it('prompts to fix common Excel formula typos', () => {
    expect(analyzeFormulaCorrection('=SUM(A1:A5))')).toEqual({
      corrected: '=SUM(A1:A5)',
      silent: false,
    });
    expect(analyzeFormulaCorrection('=IF(A1>0,"Yes')).toEqual({
      corrected: '=IF(A1>0,"Yes")',
      silent: false,
    });
    expect(analyzeFormulaCorrection('=2(A1+B1)')).toEqual({
      corrected: '=2*(A1+B1)',
      silent: false,
    });
    expect(analyzeFormulaCorrection('=(A1+1)(B1+1)')).toEqual({
      corrected: '=(A1+1)*(B1+1)',
      silent: false,
    });
    expect(analyzeFormulaCorrection('=A1=>B1')).toEqual({
      corrected: '=A1>=B1',
      silent: false,
    });
    expect(analyzeFormulaCorrection('=A1=<B1')).toEqual({
      corrected: '=A1<=B1',
      silent: false,
    });
    expect(analyzeFormulaCorrection('=A1><B1')).toEqual({
      corrected: '=A1<>B1',
      silent: false,
    });
    // Note: Excel & parseFormula accept unary + in =A1++B1 as valid syntax.
    expect(analyzeFormulaCorrection('=A1++B1')).toBeUndefined();
    expect(analyzeFormulaCorrection('=A1**B1')).toEqual({
      corrected: '=A1*B1',
      silent: false,
    });
    expect(analyzeFormulaCorrection('=A1//B1')).toEqual({
      corrected: '=A1/B1',
      silent: false,
    });
    expect(analyzeFormulaCorrection('=SUM(A1+)')).toEqual({
      corrected: '=SUM(A1)',
      silent: false,
    });
    expect(analyzeFormulaCorrection('=A1+B1+')).toEqual({
      corrected: '=A1+B1',
      silent: false,
    });
  });

  it('preserves quoted string literals containing operator-like characters', () => {
    expect(analyzeFormulaCorrection('=IF(A1>0,"a=>b++c",A2')).toEqual({
      corrected: '=IF(A1>0,"a=>b++c",A2)',
      silent: true,
    });
  });
});
