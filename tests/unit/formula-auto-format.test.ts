import { describe, expect, it } from 'vitest';
import { commitValidatedCellEdit } from '../../src/application/data-validation-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { formatNumber } from '../../src/core/formats/cell-format';
import { inferFormulaNumberFormat } from '../../src/core/formats/formula-auto-format';
import { findCell, newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function makeSession(mutate?: (doc: WorkbookDocument, makeId: () => string) => WorkbookDocument) {
  const makeId = makeGuidFactory();
  const base = newWorkbook(makeId);
  const doc = mutate ? mutate(base, makeId) : base;
  const session = new WorkbookSession(doc, { makeId });
  return { session, makeId, sheetId: doc.sheets[0]!.id };
}

describe('formula auto-format inference and edit integration', () => {
  it('infers date, datetime, time, currency, percentage, arithmetic, branch, and reference formats', () => {
    const { session, sheetId } = makeSession((doc, makeId) => {
      const sheet = doc.sheets[0]!;
      const cells: CellDocument[] = [
        { id: makeId(), row: 1, column: 1, content: { kind: 'number', value: 46000 }, style: { numberFormat: 'yyyy-mm-dd' } },
        { id: makeId(), row: 1, column: 2, content: { kind: 'number', value: 1200 }, style: { numberFormat: '0.00' } },
      ];
      return {
        ...doc,
        sheets: [{ ...sheet, cells }],
      };
    });

    const doc = session.active;

    const todayFmt = inferFormulaNumberFormat(doc, sheetId, '=TODAY()', 'en-US');
    expect(todayFmt).toBe('M/d/yyyy');
    expect(formatNumber(46000, todayFmt).text).not.toBe('46000');

    expect(inferFormulaNumberFormat(doc, sheetId, '=NOW()', 'en-US')).toBe('M/d/yyyy h:mm');
    expect(inferFormulaNumberFormat(doc, sheetId, '=DATE(2026,12,2)', 'en-US')).toBe('M/d/yyyy');
    expect(inferFormulaNumberFormat(doc, sheetId, '=TIME(14,30,0)', 'en-US')).toBe('h:mm:ss AM/PM');
    expect(inferFormulaNumberFormat(doc, sheetId, '=TODAY()+7', 'en-US')).toBe('M/d/yyyy');
    expect(inferFormulaNumberFormat(doc, sheetId, '=TODAY()-A1', 'en-US')).toBeUndefined();
    expect(inferFormulaNumberFormat(doc, sheetId, '=PMT(0.05/12,12,-1000)', 'en-US')).toBe('$#,##0.00');
    expect(inferFormulaNumberFormat(doc, sheetId, '=IRR(B1:B5)', 'en-US')).toBe('0.00%');
    expect(inferFormulaNumberFormat(doc, sheetId, '=IF(A1>0, TODAY(), "")', 'en-US')).toBe('M/d/yyyy');
    expect(inferFormulaNumberFormat(doc, sheetId, '=A1', 'en-US')).toBeUndefined();
  });

  it('applies inferred format in commitValidatedCellEdit for General cells and preserves explicit formats', () => {
    const { session, makeId, sheetId } = makeSession((doc, idGen) => {
      const sheet = doc.sheets[0]!;
      const cells: CellDocument[] = [
        {
          id: idGen(),
          row: 1,
          column: 2,
          content: { kind: 'blank' },
          style: { numberFormat: 'yyyy-mm-dd', bold: true },
        },
        {
          id: idGen(),
          row: 2,
          column: 1,
          content: { kind: 'blank' },
          style: { bold: true },
        },
      ];
      return {
        ...doc,
        sheets: [{ ...sheet, cells }],
      };
    });

    // General cell A1 gets auto-formatted when =TODAY() is committed
    const res1 = commitValidatedCellEdit(
      session.capture(),
      { sheetId, row: 1, column: 1 },
      '=TODAY()',
      makeId,
      { locale: 'en-US' },
    );
    expect(res1.ok).toBe(true);
    if (res1.ok) session.execute(res1.command);
    const a1 = findCell(session.active.sheets[0]!, { row: 1, column: 1 });
    expect(a1?.style?.numberFormat).toBe('M/d/yyyy');

    // Cell A2 with inherited/existing bold but General numberFormat preserves bold + gets date format
    const res2 = commitValidatedCellEdit(
      session.capture(),
      { sheetId, row: 2, column: 1 },
      '=DATE(2026,12,2)',
      makeId,
      { locale: 'en-US' },
    );
    expect(res2.ok).toBe(true);
    if (res2.ok) session.execute(res2.command);
    const a2 = findCell(session.active.sheets[0]!, { row: 2, column: 1 });
    expect(a2?.style?.bold).toBe(true);
    expect(a2?.style?.numberFormat).toBe('M/d/yyyy');

    // Explicit format on B1 ('yyyy-mm-dd') is not overwritten
    const res3 = commitValidatedCellEdit(
      session.capture(),
      { sheetId, row: 1, column: 2 },
      '=TODAY()',
      makeId,
      { locale: 'en-US' },
    );
    expect(res3.ok).toBe(true);
    if (res3.ok) session.execute(res3.command);
    const b1 = findCell(session.active.sheets[0]!, { row: 1, column: 2 });
    expect(b1?.style?.numberFormat).toBe('yyyy-mm-dd');
    expect(b1?.style?.bold).toBe(true);
  });
});
