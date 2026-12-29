import { describe, expect, it } from 'vitest';
import { coalesceCoordsToAreas, resolveGoToSpecial } from '../../src/application/go-to-special';
import { newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';

function makeDoc(): { doc: WorkbookDocument; sheetId: string } {
  let n = 0;
  const makeId = () => `gts-${++n}`;
  const base = newWorkbook(makeId);
  const sheet = base.sheets[0]!;
  const cells: CellDocument[] = [
    { id: 'c1', row: 1, column: 1, content: { kind: 'number', value: 10 } },
    { id: 'c2', row: 1, column: 2, content: { kind: 'text', value: 'hello' } },
    { id: 'c3', row: 1, column: 3, content: { kind: 'boolean', value: true } },
    { id: 'c4', row: 2, column: 1, content: { kind: 'formula', source: '=A1*2' }, cache: { kind: 'number', value: 20 } },
    { id: 'c5', row: 2, column: 2, content: { kind: 'formula', source: '=1/0' }, cache: { kind: 'error', value: '#DIV/0!' } },
    { id: 'c6', row: 2, column: 3, content: { kind: 'python', blockId: 'py1', source: '42' } },
    { id: 'c7', row: 3, column: 1, content: { kind: 'number', value: 10 } },
    { id: 'c8', row: 3, column: 2, content: { kind: 'number', value: 99 } },
  ];
  const doc: WorkbookDocument = {
    ...base,
    sheets: [{
      ...sheet,
      cells,
      rows: [{ index: 2, hidden: true }],
      comments: [{ row: 1, column: 1, author: 'User', text: 'Note' }],
      conditionalFormats: [{
        id: 'cf1',
        kind: 'cellIs',
        operator: 'greaterThan',
        formula1: '5',
        priority: 1,
        stopIfTrue: false,
        dxf: { fillRgb: 'FF0000' },
        appliesTo: [{ row: 1, column: 1, rows: 1, columns: 2 }],
      }],
      dataValidations: [{
        id: 'dv1',
        type: 'whole',
        operator: 'between',
        formula1: '1',
        formula2: '100',
        sqref: [{ row: 3, column: 1, rows: 1, columns: 2 }],
        allowBlank: true,
        showDropDown: true,
        showInputMessage: false,
        showErrorMessage: true,
        errorStyle: 'stop',
      }],
    }],
  };
  return { doc, sheetId: sheet.id };
}

describe('Go To Special resolver', () => {
  it('coalesces adjacent coordinates into minimal rectangles', () => {
    expect(coalesceCoordsToAreas([
      { row: 1, column: 1 }, { row: 1, column: 2 },
      { row: 2, column: 1 }, { row: 2, column: 2 },
      { row: 4, column: 3 },
    ])).toEqual([
      { top: 1, left: 1, bottom: 2, right: 2 },
      { top: 4, left: 3, bottom: 4, right: 3 },
    ]);
  });

  it('matches worksheet = formulas only (excluding Python cells) and filters by value type', () => {
    const { doc, sheetId } = makeDoc();
    const single = { anchor: { row: 1, column: 1 }, areas: [{ top: 1, left: 1, bottom: 1, right: 1 }] };
    const allFormulas = resolveGoToSpecial(doc, sheetId, single, { kind: 'formulas' });
    expect(allFormulas).toEqual({ kind: 'cells', areas: [{ top: 2, left: 1, bottom: 2, right: 2 }] });

    const errorFormulas = resolveGoToSpecial(doc, sheetId, single, {
      kind: 'formulas',
      valueFlags: { numbers: false, text: false, logicals: false, errors: true },
    });
    expect(errorFormulas).toEqual({ kind: 'cells', areas: [{ top: 2, left: 2, bottom: 2, right: 2 }] });
  });

  it('selects comments, constants, blanks, lastCell, visibleCells, conditionalFormats, dataValidation, and row differences', () => {
    const { doc, sheetId } = makeDoc();
    const single = { anchor: { row: 1, column: 1 }, areas: [{ top: 1, left: 1, bottom: 1, right: 1 }] };

    expect(resolveGoToSpecial(doc, sheetId, single, { kind: 'comments' }))
      .toEqual({ kind: 'cells', areas: [{ top: 1, left: 1, bottom: 1, right: 1 }] });

    expect(resolveGoToSpecial(doc, sheetId, single, {
      kind: 'constants',
      valueFlags: { numbers: false, text: true, logicals: false, errors: false },
    })).toEqual({ kind: 'cells', areas: [{ top: 1, left: 2, bottom: 1, right: 2 }] });

    expect(resolveGoToSpecial(doc, sheetId, single, { kind: 'blanks' }))
      .toEqual({ kind: 'cells', areas: [{ top: 3, left: 3, bottom: 3, right: 3 }] });

    expect(resolveGoToSpecial(doc, sheetId, single, { kind: 'lastCell' }))
      .toEqual({ kind: 'cells', areas: [{ top: 3, left: 3, bottom: 3, right: 3 }], anchor: { row: 3, column: 3 } });

    expect(resolveGoToSpecial(doc, sheetId, {
      anchor: { row: 1, column: 1 },
      areas: [{ top: 1, left: 1, bottom: 3, right: 1 }],
    }, { kind: 'visibleCells' })).toEqual({
      kind: 'cells',
      areas: [
        { top: 1, left: 1, bottom: 1, right: 1 },
        { top: 3, left: 1, bottom: 3, right: 1 },
      ],
    });

    expect(resolveGoToSpecial(doc, sheetId, single, { kind: 'conditionalFormats' }))
      .toEqual({ kind: 'cells', areas: [{ top: 1, left: 1, bottom: 1, right: 2 }] });

    expect(resolveGoToSpecial(doc, sheetId, single, { kind: 'dataValidation' }))
      .toEqual({ kind: 'cells', areas: [{ top: 3, left: 1, bottom: 3, right: 2 }] });

    expect(resolveGoToSpecial(doc, sheetId, {
      anchor: { row: 3, column: 1 },
      areas: [{ top: 3, left: 1, bottom: 3, right: 2 }],
    }, { kind: 'rowDifferences' })).toEqual({
      kind: 'cells',
      areas: [{ top: 3, left: 2, bottom: 3, right: 2 }],
    });

    expect(resolveGoToSpecial(doc, sheetId, single, { kind: 'objects' }))
      .toEqual({ kind: 'none' });
  });

  it('finds direct precedents and dependents', () => {
    const { doc, sheetId } = makeDoc();
    expect(resolveGoToSpecial(doc, sheetId, {
      anchor: { row: 2, column: 1 },
      areas: [{ top: 2, left: 1, bottom: 2, right: 1 }],
    }, { kind: 'precedents', traceScope: 'direct' })).toEqual({
      kind: 'cells',
      areas: [{ top: 1, left: 1, bottom: 1, right: 1 }],
    });

    expect(resolveGoToSpecial(doc, sheetId, {
      anchor: { row: 1, column: 1 },
      areas: [{ top: 1, left: 1, bottom: 1, right: 1 }],
    }, { kind: 'dependents', traceScope: 'direct' })).toEqual({
      kind: 'cells',
      areas: [{ top: 2, left: 1, bottom: 2, right: 1 }],
    });
  });
});
