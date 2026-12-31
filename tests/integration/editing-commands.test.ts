import { describe, expect, it } from 'vitest';
import {
  autoSum, captureClipboard, clear, clipboardText, editorEntryText, fill, inferEntryNumberFormat, parseEntry, pasteBlock, pasteText, type EditRange,
} from '../../src/application/editing-commands';
import { commitValidatedCellEdit } from '../../src/application/data-validation-commands';
import { addConditionalFormatRule } from '../../src/application/conditional-format-commands';
import { setCellComment } from '../../src/application/comment-commands';
import { setDataValidation } from '../../src/application/data-validation-commands';
import { setHyperlink } from '../../src/application/hyperlink-commands';
import { createPivotTable } from '../../src/application/pivot-commands';
import { changeDimensions } from '../../src/application/structure-commands';
import { createTable } from '../../src/application/table-commands';
import { WorkbookSession, type CellEdit } from '../../src/application/workbook-session';
import { calculateNative } from '../../src/calculation/native-calculator';
import { findCommentAt } from '../../src/core/comment';
import { findHyperlinkAt } from '../../src/core/hyperlink';
import { copyReferences } from '../../src/core/formula-references';
import { documentLimits, emptySheet, findCell, findReferencedCell, type WorkbookDocument } from '../../src/core/workbook';

function workbook(document?: WorkbookDocument) {
  let n = 0;
  const a = emptySheet('input', 'Inputs');
  const b = emptySheet('other', "O'Brien");
  const session = new WorkbookSession(document ?? { id: 'book', formatVersion: 1, dateSystem: '1900', sheets: [a, b], names: [] },
    { makeId: () => 'generated-' + ++n });
  const range = (row: number, column: number, rows = 1, columns = 1, sheetId = a.id): EditRange =>
    ({ sheetId, row, column, rows, columns });
  const at = (row: number, column: number, sheetId = a.id) => ({ sheetId, row, column });
  const find = (row: number, column: number, sheetId = a.id) => findReferencedCell(session.active, at(row, column, sheetId));
  const set = (...edits: CellEdit[]) => session.execute({ kind: 'set-cells', edits });
  function calculate() {
    const { document: _document, kind: _kind, ...basis } = session.beginNativeCalculation('test');
    session.tryCommitNativeCalculation({ ...basis, kind: 'native-calculated', updates: calculateNative(session.active).updates });
  }
  return { session, range, at, find, set, calculate, makeId: () => 'cell-' + ++n };
}
const text = (value: string) => ({ kind: 'text', value }) as const;
const number = (value: number) => ({ kind: 'number', value }) as const;
const formula = (source: string) => ({ kind: 'formula', source }) as const;
const blank = { kind: 'blank' } as const;
const style = { bold: true, fillRgb: 'FFEE00' };

it('keeps a pending cut valid through a cache-only commit and rejects it after an authored edit and undo', () => {
  const { session, range, at, set, calculate, find, makeId } = workbook();
  set({ target: at(1, 1), content: formula('=2+3') });
  const basis = session.capture();
  const cut = captureClipboard(basis, range(1, 1), true);
  calculate();
  expect(session.isCurrent(basis)).toBe(false);
  expect(session.isCurrentAuthored(basis)).toBe(true);
  expect(find(1, 1)?.cache).toEqual(number(5));
  expect(() => pasteBlock(session.capture(), range(2, 1), cut, 'all', makeId)).not.toThrow();
  set({ target: at(1, 2), content: number(7) });
  expect(session.undo()).toBe(true);
  expect(session.sourceFingerprint).toBe(basis.sourceFingerprint);
  expect(session.isCurrentAuthored(basis)).toBe(false);
  expect(() => pasteBlock(session.capture(), range(2, 1), cut, 'all', makeId)).toThrow(/Cut source changed/);
});

describe('S06 typed entry and TSV', () => {
  it('parses finite numbers, Booleans, raw formulas, text styles and deferred Python entries', () => {
    expect(parseEntry('')).toEqual(blank);
    expect(parseEntry('  +01.25e2 ')).toEqual(number(125));
    expect(parseEntry(' False ')).toEqual({ kind: 'boolean', value: false });
    expect(parseEntry('1e999')).toEqual(text('1e999'));
    expect(parseEntry(' 007 ', { numberFormat: '@' })).toEqual(text(' 007 '));
    expect(parseEntry('=1+2')).toEqual(formula('=1+2'));
    expect(parseEntry('=PY()', { numberFormat: '@' })).toEqual(text('=PY()'));
    expect(() => parseEntry('=Py()')).toThrow(/identity/);
  });

  it('parses parenthesized negative numbers, dates/times in General cells, and leading apostrophe text prefixes', () => {
    // B3: parenthesized negative numbers
    expect(parseEntry('(5)', undefined, 'en-US')).toEqual(number(-5));
    expect(inferEntryNumberFormat('(5)', undefined, undefined, 'en-US')).toBeUndefined();
    expect(parseEntry('(1,234)', undefined, 'en-US')).toEqual(number(-1234));
    expect(inferEntryNumberFormat('(1,234)', undefined, undefined, 'en-US')).toBe('#,##0');
    expect(parseEntry('(1,234.50)', undefined, 'en-US')).toEqual(number(-1234.5));
    expect(inferEntryNumberFormat('(1,234.50)', undefined, undefined, 'en-US')).toBe('#,##0.00');
    expect(parseEntry('(-5)', undefined, 'en-US')).toEqual(text('(-5)'));
    expect(parseEntry('(+5)', undefined, 'en-US')).toEqual(text('(+5)'));
    expect(parseEntry('(1,5)', undefined, 'en-US')).toEqual(text('(1,5)'));

    // B2: dates & times in General cells
    expect(parseEntry('1/2/2026', undefined, 'en-US').kind).toBe('number');
    expect(inferEntryNumberFormat('1/2/2026', undefined, undefined, 'en-US')).toBe('m/d/yyyy');
    expect(parseEntry('1/2', undefined, 'en-US').kind).toBe('number');
    expect(inferEntryNumberFormat('1/2', undefined, undefined, 'en-US')).toBe('d-mmm');
    expect(parseEntry('Jan 5', undefined, 'en-US').kind).toBe('number');
    expect(parseEntry('5-Jan-2026', undefined, 'en-US').kind).toBe('number');
    expect(parseEntry('2026-01-15', undefined, 'en-US').kind).toBe('number');
    expect(parseEntry('12:30', undefined, 'en-US')).toEqual(number(12.5 / 24));
    expect(inferEntryNumberFormat('12:30', undefined, undefined, 'en-US')).toBe('h:mm');
    expect(parseEntry('1,5', undefined, 'en-US')).toEqual(text('1,5'));

    // B4: leading apostrophe text prefix (quotePrefix)
    const { session: s, at, find, makeId } = workbook();
    const res1 = commitValidatedCellEdit(s.capture(), at(1, 1), "'007", makeId, { locale: 'en-US' });
    expect(res1.ok).toBe(true);
    if (res1.ok) s.execute(res1.command);
    expect(find(1, 1)?.content).toEqual(text('007'));
    expect(find(1, 1)?.style?.quotePrefix).toBe(true);
    expect(editorEntryText(find(1, 1), 'en-US')).toBe("'007");

    const res2 = commitValidatedCellEdit(s.capture(), at(1, 2), "''x", makeId, { locale: 'en-US' });
    expect(res2.ok).toBe(true);
    if (res2.ok) s.execute(res2.command);
    expect(find(1, 2)?.content).toEqual(text("'x"));
    expect(find(1, 2)?.style?.quotePrefix).toBe(true);
    expect(editorEntryText(find(1, 2), 'en-US')).toBe("''x");

    // Re-editing without leading apostrophe clears quotePrefix
    const res3 = commitValidatedCellEdit(s.capture(), at(1, 1), 'abc', makeId, { locale: 'en-US' });
    expect(res3.ok).toBe(true);
    if (res3.ok) s.execute(res3.command);
    expect(find(1, 1)?.content).toEqual(text('abc'));
    expect(find(1, 1)?.style?.quotePrefix).toBeUndefined();

    // Text format '@' preserves literal apostrophe
    expect(parseEntry("'007", { numberFormat: '@' })).toEqual(text("'007"));

    // System separators (en-US): grouped thousands number 1,112 parses as number
    expect(parseEntry('1,112', undefined, 'en-US', { makeId, numberSeparators: { decimal: '.', group: ',' } }))
      .toEqual(number(1112));
  });

  it('preserves blank, empty text, leading zeros, quotes and multiline fields through TSV', () => {
    const { session: s, range, find, makeId } = workbook();
    const tsv = '\t""\t"001"\r\n1\t"a\tb"\t"line\n""two"""';
    s.execute(pasteText(s.capture(), range(1, 1), tsv + '\r\n', 'all', 'en-US', makeId));
    expect(find(1, 1)).toBeUndefined();
    expect(find(1, 2)?.content).toEqual(text(''));
    expect(find(1, 3)?.content).toEqual(text('001'));
    expect(find(2, 3)?.content).toEqual(text('line\n"two"'));
    expect(clipboardText(captureClipboard(s.capture(), range(1, 1, 2, 3), false))).toBe(tsv);
    expect(s.undoCount).toBe(1);
    expect(s.undo()).toBe(true);
    expect(s.active.sheets[0]?.cells).toHaveLength(0);
  });

  it('rejects ragged, malformed, out-of-bounds, oversized and invalid-last-cell batches atomically', () => {
    const { session: s, range, makeId } = workbook();
    const before = s.capture();
    for (const [target, value] of [
      [range(1, 1), '1\t2\n3'], [range(1, 1), '"bad'], [range(1, 1), '"x"junk'],
      [range(documentLimits.rows, documentLimits.columns), '1\t2'], [range(1, 1), '1\t='], [range(1, 1), 'x'.repeat(4 * 1024 * 1024 + 1)],
      [range(1, 1, 2, 3), '1\t2'],
    ] as const) {
      expect(() => s.execute(pasteText(before, target, value, 'all', 'en-US', makeId))).toThrow();
      expect(s.capture()).toBe(before);
      expect(s.undoCount).toBe(0);
    }
  });

  it('keeps formula-looking external text inert in Values and pastes formulas and constants in Formulas', () => {
    const { session: s, range, find, makeId } = workbook();
    s.execute(pasteText(s.capture(), range(1, 1), '=1+2\t"001"', 'values', 'en-US', makeId));
    expect(find(1, 1)?.content).toEqual(text('=1+2'));
    s.execute(pasteText(s.capture(), range(1, 1), '=4\t"=5"', 'formulas', 'en-US', makeId));
    expect(find(1, 1)?.content).toEqual(formula('=4'));
    expect(find(1, 2)?.content).toEqual(text('=5'));
  });
});

describe('S06 clipboard transactions and references', () => {
  it('rewrites reference tokens and source spans without changing functions, literals or names', () => {
    expect(copyReferences('=LOG10(A1)+SUM(\'Other sheet\'!A1:A2)+$B1+C$2+$D$3+"A1"+Data_1', 2, 3))
      .toBe('=LOG10(D3)+SUM(\'Other sheet\'!D3:D4)+$B3+F$2+$D$3+"A1"+Data_1');
    expect(copyReferences('=SUM(A1:B2)+A:A+$1:$2', -1, 1)).toBe('=SUM(#REF!)+B:B+$1:$2');
    expect(copyReferences('=SUM(Sheet1:Sheet2!A1)+SUM(A1#)+@Sales[Col]', 1, 0))
      .toBe('=SUM(Sheet1:Sheet2!A2)+SUM(A2#)+@Sales[Col]');
    expect(() => copyReferences('=SUM(', 1, 0)).toThrow(/malformed/);
    expect(() => copyReferences('=SUM([1]Sheet1!A1)', 1, 0)).toThrow(/unsupported/);
    expect(() => copyReferences("='[Book.xlsx]Sheet1'!A1", 1, 0)).toThrow(/unsupported/);
  });

  it('copies snapshot styles with new identity and supports values and formulas separately', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    set({ target: at(1, 1), content: number(2) },
      { target: at(2, 1), content: formula('=A1+$A$1'), style, preserveStyle: false },
      { target: at(2, 2), content: text('kept text') });
    calculate();
    const frozen = captureClipboard(s.capture(), range(2, 1, 1, 2), false);
    const single = captureClipboard(s.capture(), range(2, 1), false);
    const sourceId = find(2, 1)?.id;
    s.execute(pasteBlock(s.capture(), range(3, 2), frozen, 'all', makeId));
    const copy = find(3, 2)!;
    expect(copy).toMatchObject({ content: formula('=B2+$A$1'), style });
    expect(copy.id).not.toBe(sourceId);
    set({ target: at(4, 1), content: text('prior'), style: { italic: true }, preserveStyle: false });
    s.execute(pasteBlock(s.capture(), range(4, 1), single, 'values', makeId));
    expect(find(4, 1)).toMatchObject({ content: number(4), style: { italic: true } });
    s.execute(pasteBlock(s.capture(), range(4, 1), frozen, 'formulas', makeId));
    expect(find(4, 1)).toMatchObject({ content: formula('=A3+$A$1'), style: { italic: true } });
    expect(find(4, 2)?.content).toEqual(text('kept text'));
    set({ target: at(4, 2), content: formula('=1/0') });
    calculate();
    const invalid = captureClipboard(s.capture(), range(4, 2), false);
    expect(() => pasteBlock(s.capture(), range(5, 1), invalid, 'values', makeId)).toThrow(/valid scalar/);
  });

  it('moves overlapping cells and dependent absolute references in one undo and evaluates partial range unions', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    set(...[1, 2, 3].map((n, i) => ({ target: at(10, i + 1), content: number(n) })),
      { target: at(11, 1), content: formula('=A10+$B$10') },
      { target: at(11, 2), content: formula('=SUM(A10:C10)') });
    calculate();
    const before = s.capture();
    const cut = captureClipboard(before, range(10, 1, 1, 2), true);
    expect(find(10, 1)?.content).toEqual(number(1));
    s.execute(pasteBlock(s.capture(), range(10, 2), cut, 'all', makeId));
    expect(find(10, 1)).toBeUndefined();
    expect(find(10, 2)?.id).toBe(cut.cells[0]?.id);
    expect(find(10, 3)?.id).toBe(cut.cells[1]?.id);
    expect(find(11, 1)?.content).toEqual(formula('=B10+$C$10'));
    expect(find(11, 2)?.content).toEqual(formula('=SUM((C10,B10:C10))'));
    calculate();
    expect(find(11, 1)?.cache).toEqual(number(3));
    expect(find(11, 2)?.cache).toEqual(number(5));
    expect(s.undoCount).toBe(2);
    expect(s.undo()).toBe(true);
    expect(s.active).toEqual(before.document);
  });

  it('transfers cross-sheet relationships and name identities and rejects stale or non-All cuts', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    set({ target: at(1, 1), content: number(3) }, { target: at(2, 1), content: formula('=A1*2') },
      { target: at(2, 2, 'other'), content: formula('=Inputs!A2') });
    s.execute({ kind: 'set-cells', edits: [], names: [{ id: 'name', name: 'MovedCell', area: range(2, 1) }] });
    const cut = captureClipboard(s.capture(), range(2, 1), true);
    expect(() => pasteBlock(s.capture(), range(1, 1, 1, 1, 'other'), cut, 'values', makeId)).toThrow(/not All/);
    s.execute(pasteBlock(s.capture(), range(1, 1, 1, 1, 'other'), cut, 'all', makeId));
    calculate();
    expect(find(1, 1, 'other')).toMatchObject({ id: cut.cells[0]?.id, content: formula("='Inputs'!A1*2"), cache: number(6) });
    expect(find(2, 2, 'other')?.content).toEqual(formula("='O''Brien'!A1"));
    expect(s.active.names[0]).toMatchObject({ id: 'name', area: { sheetId: 'other', row: 1 } });
    expect(() => pasteBlock(s.capture(), range(3, 1), cut, 'all', makeId)).toThrow(/Cut source changed/);
  });

  it('copies a whole merge and rejects partial overwrite without modifying the earlier merge', () => {
    const { session: s, range, at, set, find, makeId } = workbook();
    set({ target: at(1, 1), content: number(8) });
    s.execute({ kind: 'set-cells', edits: [], merges: [{ sheetId: 'input', ranges: [{ row: 1, column: 1, rows: 1, columns: 2 }] }] });
    const merged = captureClipboard(s.capture(), range(1, 2), false);
    expect(merged.range).toEqual(range(1, 1, 1, 2));
    s.execute(pasteBlock(s.capture(), range(2, 1), merged, 'all', makeId));
    expect(find(2, 1)?.content).toEqual(number(8));
    expect(s.active.sheets[0]?.merges).toHaveLength(2);
    const before = s.capture();
    expect(() => pasteBlock(before, range(2, 2), merged, 'all', makeId)).toThrow(/complete merged area/);
    expect(s.capture()).toBe(before);
    expect(() => fill(before, range(1, 1, 2, 2), 'down', makeId)).toThrow(/Unmerge/);
  });
});

describe('S06 Fill, Clear and AutoSum', () => {
  it.each([
    ['down', 2, 1, 4, 1, '=D5+$B$2+C$4+$D7'],
    ['up', 4, 1, 2, 1, '=D1+$B$2+C$4+$D3'],
    ['right', 2, 1, 2, 3, '=F3+$B$2+E$4+$D5'],
    ['left', 2, 3, 2, 1, '=B3+$B$2+A$4+$D5'],
  ] as const)('fills %s from the correct edge with one undo and exact redo', (direction, sr, sc, tr, tc, expected) => {
    const { session: s, range, at, find, set, makeId } = workbook();
    const vertical = direction === 'up' || direction === 'down';
    set({ target: at(sr, sc), content: formula('=D3+$B$2+C$4+$D5'), style, preserveStyle: false },
      { target: at(sr + +!vertical, sc + +vertical), content: blank, style, preserveStyle: false },
      { target: at(tr + +!vertical, tc + +vertical), content: number(9) });
    const before = s.capture();
    s.execute(fill(before, range(2, 1, 3, 3), direction, makeId));
    expect(find(tr, tc)).toMatchObject({ content: formula(expected), style });
    expect(find(tr + +!vertical, tc + +vertical)).toMatchObject({ content: blank, style });
    expect(s.undoCount).toBe(2);
    const after = s.active;
    expect(s.undo() && s.active).toEqual(before.document);
    expect(s.redo() && s.active).toEqual(after);
  });

  it('evaluates filled formulas and AutoSum variants and recalculates after undo without adding history', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    set({ target: at(1, 1), content: number(4) }, { target: at(2, 1), content: number(6) },
      { target: at(1, 2), content: formula('=A1*2') });
    s.execute(fill(s.capture(), range(1, 2, 2), 'down', makeId));
    calculate();
    expect(find(2, 2)?.cache).toEqual(number(12));
    for (const [aggregate, value] of [['SUM', 20], ['AVERAGE', 10], ['COUNT', 2], ['MIN', 8], ['MAX', 12]] as const) {
      const result = autoSum(s.capture(), range(1, 2, 3), aggregate);
      expect(result.target).toEqual(at(3, 2));
      s.execute(result.command);
      calculate();
      expect(find(3, 2)).toMatchObject({ content: formula('=' + aggregate + '(B1:B2)'), cache: number(value) });
      expect(s.undoCount).toBe(3);
      s.undo();
      calculate();
      expect(find(3, 2)).toBeUndefined();
    }
    expect(autoSum(s.capture(), range(3, 1), 'SUM').command.edits[0]?.content).toEqual(formula('=SUM(A1:A2)'));
    expect(() => autoSum(s.capture(), range(1, 1, 2, 2), 'SUM')).toThrow(/one row or column/);
  });

  it('clears disjoint areas, preserves layout and removes mirrored borders while preserving adjacent content', () => {
    const { session: s, range, at, find, set } = workbook();
    set({ target: at(1, 1), content: number(8), style, preserveStyle: false },
      { target: at(1, 2), content: formula('=A1*2'), style, preserveStyle: false },
      { target: at(2, 2), content: number(2), style: { ...style, borderDetails: { top: { style: 'thin' }, right: { style: 'thick' } } }, preserveStyle: false },
      { target: at(3, 1), content: text('outside') });
    const before = s.capture();
    s.execute(clear(before, [range(1, 1), range(1, 2)], 'contents'));
    expect(find(1, 1)).toMatchObject({ style, content: blank });
    expect(find(1, 2)).toMatchObject({ style, content: blank });
    s.undo();
    s.execute(clear(s.capture(), [range(1, 2)], 'formats'));
    expect(find(1, 2)?.content).toEqual(formula('=A1*2'));
    expect(find(1, 2)?.style).toBeUndefined();
    expect(find(2, 2)).toMatchObject({ content: number(2), style: { borderDetails: { right: { style: 'thick' } } } });
    expect(find(2, 2)?.style?.borderDetails?.top).toBeUndefined();
    s.undo();
    s.execute(clear(s.capture(), [range(1, 2)], 'all'));
    expect(find(1, 2)).toBeUndefined();
    expect(find(3, 1)?.content).toEqual(text('outside'));
    expect(s.undo() && s.active).toEqual(before.document);
  });

  it('tiles copied formulas, styles, CF, DV, and TSV across exact-multiple selections and rejects non-multiples or cut tiling', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    set(
      { target: at(1, 1), content: number(10) },
      { target: at(2, 1), content: number(20) },
      { target: at(3, 1), content: number(30) },
      { target: at(4, 1), content: number(40) },
      { target: at(5, 1), content: number(50) },
      { target: at(1, 2), content: formula('=A1+$A$1'), style, preserveStyle: false },
    );
    const sheetId = s.active.sheets[0]!.id;
    s.execute(addConditionalFormatRule(s.capture(), sheetId, {
      kind: 'cellIs',
      operator: 'greaterThan',
      formula1: '10',
      appliesTo: [{ row: 1, column: 2, rows: 1, columns: 1 }],
      dxf: { fillRgb: 'FF0000' },
    }, makeId));
    s.execute(setDataValidation(s.capture(), sheetId, [{ row: 1, column: 2, rows: 1, columns: 1 }], {
      type: 'whole',
      operator: 'greaterThan',
      formula1: '0',
    }, makeId));

    const beforeCopy = s.capture();
    const single = captureClipboard(beforeCopy, range(1, 2), false);
    // 1x1 copy into 5x1 vertical range
    s.execute(pasteBlock(s.capture(), range(2, 2, 4, 1), single, 'all', makeId));
    calculate();
    expect(find(2, 2)).toMatchObject({ content: formula('=A2+$A$1'), style, cache: number(30) });
    expect(find(3, 2)).toMatchObject({ content: formula('=A3+$A$1'), style, cache: number(40) });
    expect(find(4, 2)).toMatchObject({ content: formula('=A4+$A$1'), style, cache: number(50) });
    expect(find(5, 2)).toMatchObject({ content: formula('=A5+$A$1'), style, cache: number(60) });
    expect(s.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toEqual([
      { row: 1, column: 2, rows: 1, columns: 1 },
      { row: 2, column: 2, rows: 4, columns: 1 },
    ]);
    expect(s.active.sheets[0]!.dataValidations![0]!.sqref).toEqual([
      { row: 1, column: 2, rows: 1, columns: 1 },
      { row: 2, column: 2, rows: 4, columns: 1 },
    ]);

    // 1x1 copy into 1x3 horizontal and 2x2 rectangular ranges
    s.execute(pasteBlock(s.capture(), range(1, 3, 1, 3), single, 'formulas', makeId));
    expect(find(1, 3)?.content).toEqual(formula('=B1+$A$1'));
    expect(find(1, 4)?.content).toEqual(formula('=C1+$A$1'));
    expect(find(1, 5)?.content).toEqual(formula('=D1+$A$1'));

    s.execute(pasteBlock(s.capture(), range(3, 3, 2, 2), single, 'all', makeId));
    expect(find(3, 3)?.content).toEqual(formula('=B3+$A$1'));
    expect(find(3, 4)?.content).toEqual(formula('=C3+$A$1'));
    expect(find(4, 3)?.content).toEqual(formula('=B4+$A$1'));
    expect(find(4, 4)?.content).toEqual(formula('=C4+$A$1'));

    // Atomic undo restores beforeCopy after undoing the three pastes
    expect(s.undo() && s.undo() && s.undo()).toBe(true);
    expect(s.active).toEqual(beforeCopy.document);
    expect(s.redo() && s.active.sheets[0]!.dataValidations![0]!.sqref).toEqual([
      { row: 1, column: 2, rows: 1, columns: 1 },
      { row: 2, column: 2, rows: 4, columns: 1 },
    ]);

    // 2x1 copy into 4x2 exact multiple
    const twoByOne = captureClipboard(s.capture(), range(1, 1, 2, 1), false);
    s.execute(pasteBlock(s.capture(), range(7, 1, 4, 2), twoByOne, 'all', makeId));
    expect(find(7, 1)?.content).toEqual(number(10));
    expect(find(8, 1)?.content).toEqual(number(20));
    expect(find(9, 2)?.content).toEqual(number(10));
    expect(find(10, 2)?.content).toEqual(number(20));

    // Rejects non-multiple copy and rejects cut tiling
    expect(() => pasteBlock(s.capture(), range(12, 1, 3, 1), twoByOne, 'all', makeId)).toThrow(/clipboard dimensions/);
    const cutSingle = captureClipboard(s.capture(), range(1, 2), true);
    expect(() => pasteBlock(s.capture(), range(2, 2, 3, 1), cutSingle, 'all', makeId)).toThrow(/clipboard dimensions/);

    // TSV pasteText tiles 1x1 into multi-cell selection
    s.execute(pasteText(s.capture(), range(14, 1, 2, 2), '=A1*2', 'all', 'en-US', makeId));
    expect(find(14, 1)?.content).toEqual(formula('=A1*2'));
    expect(find(15, 2)?.content).toEqual(formula('=A1*2'));
  });
});

describe('Sprint 1.3 Paste Special', () => {
  it('supports formats, allExceptBorders, formulasAndNumberFormats, valuesAndNumberFormats, comments, validation, and columnWidths with atomic Undo/Redo', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    const sheetId = s.active.sheets[0]!.id;
    const richStyle = {
      bold: true,
      fillRgb: '334455',
      numberFormat: '$#,##0.00',
      borders: 'tblr',
      borderDetails: { top: { style: 'thin' }, bottom: { style: 'medium' }, left: { style: 'thin' }, right: { style: 'thin' } },
    };
    set(
      { target: at(1, 1), content: number(10) },
      { target: at(1, 2), content: formula('=A1*2.5'), style: richStyle, preserveStyle: false },
      { target: at(1, 3), content: number(42), style: { italic: true, numberFormat: '0.0%' }, preserveStyle: false },
    );
    s.execute(setCellComment(s.capture(), sheetId, { row: 1, column: 2 }, { author: 'Tester', text: 'Formula note' }));
    s.execute(setDataValidation(s.capture(), sheetId, [{ row: 1, column: 2, rows: 1, columns: 1 }], {
      type: 'decimal',
      operator: 'greaterThan',
      formula1: '0',
    }, makeId));
    s.execute(addConditionalFormatRule(s.capture(), sheetId, {
      kind: 'cellIs',
      operator: 'greaterThan',
      formula1: '5',
      appliesTo: [{ row: 1, column: 2, rows: 1, columns: 1 }],
      dxf: { fillRgb: '112233' },
    }, makeId));
    s.execute(changeDimensions(s.capture(), sheetId, 'column', [{ index: 2, size: 156 }]));
    calculate();

    const clip = captureClipboard(s.capture(), range(1, 2, 1, 2), false);

    // 1. Formats only: keeps destination values, copies style & CF, skips comments/DV
    set({ target: at(3, 2), content: number(99), style: { italic: true }, preserveStyle: false });
    s.execute(pasteBlock(s.capture(), range(3, 2), clip, 'formats', makeId));
    expect(find(3, 2)).toMatchObject({ content: number(99), style: richStyle });
    expect(find(3, 3)).toMatchObject({ style: { italic: true, numberFormat: '0.0%' } });
    expect(findCommentAt(s.active.sheets[0]!, { row: 3, column: 2 })).toBeUndefined();
    expect(s.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toEqual([
      { row: 1, column: 2, rows: 1, columns: 1 },
      { row: 3, column: 2, rows: 1, columns: 1 },
    ]);

    // 2. All except borders: copies content, fill, bold, numberFormat, comments, DV, but strips borders/borderDetails
    s.execute(pasteBlock(s.capture(), range(4, 2), clip, 'allExceptBorders', makeId));
    expect(find(4, 2)?.content).toEqual(formula('=A4*2.5'));
    expect(find(4, 2)?.style).toEqual({ bold: true, fillRgb: '334455', numberFormat: '$#,##0.00' });
    expect(findCommentAt(s.active.sheets[0]!, { row: 4, column: 2 })?.text).toBe('Formula note');

    // 3. Formulas and number formats: copies formulas/constants and numberFormat while keeping destination fill/italic
    set({ target: at(5, 2), content: number(1), style: { fillRgb: 'AABBCC', italic: true, numberFormat: '0' }, preserveStyle: false });
    s.execute(pasteBlock(s.capture(), range(5, 2), clip, 'formulasAndNumberFormats', makeId));
    expect(find(5, 2)).toMatchObject({
      content: formula('=A5*2.5'),
      style: { fillRgb: 'AABBCC', italic: true, numberFormat: '$#,##0.00' },
    });
    expect(find(5, 3)).toMatchObject({
      content: number(42),
      style: { numberFormat: '0.0%' },
    });

    // 4. Values and number formats: copies evaluated scalar cache and numberFormat while keeping destination fill/italic
    set({ target: at(6, 2), content: number(1), style: { fillRgb: '111111', italic: true }, preserveStyle: false });
    s.execute(pasteBlock(s.capture(), range(6, 2), clip, 'valuesAndNumberFormats', makeId));
    expect(find(6, 2)).toMatchObject({
      content: number(25),
      style: { fillRgb: '111111', italic: true, numberFormat: '$#,##0.00' },
    });

    // 5. Comments only: keeps destination value/style, adds comment
    set({ target: at(7, 2), content: text('keep me'), style: { bold: true }, preserveStyle: false });
    s.execute(pasteBlock(s.capture(), range(7, 2), clip, 'comments', makeId));
    expect(find(7, 2)).toMatchObject({ content: text('keep me'), style: { bold: true } });
    expect(findCommentAt(s.active.sheets[0]!, { row: 7, column: 2 })?.text).toBe('Formula note');

    // 6. Validation only: keeps destination value/style, copies validation sqref
    set({ target: at(8, 2), content: number(5) });
    s.execute(pasteBlock(s.capture(), range(8, 2), clip, 'validation', makeId));
    expect(find(8, 2)?.content).toEqual(number(5));
    expect(s.active.sheets[0]!.dataValidations![0]!.sqref).toContainEqual({ row: 8, column: 2, rows: 1, columns: 1 });

    // 7. Column widths: copies column widths and supports atomic Undo/Redo
    const beforeWidths = s.capture();
    s.execute(pasteBlock(beforeWidths, range(1, 5), clip, 'columnWidths', makeId));
    expect(s.active.sheets[0]!.columns.find(c => c.index === 5)?.size).toBe(156);
    expect(s.active.sheets[0]!.columns.find(c => c.index === 6)?.size).toBeUndefined();
    expect(s.undo()).toBe(true);
    expect(s.active.sheets[0]!.columns.find(c => c.index === 5)).toBeUndefined();
    expect(s.redo()).toBe(true);
    expect(s.active.sheets[0]!.columns.find(c => c.index === 5)?.size).toBe(156);
  });

  it('applies Add, Subtract, Multiply, and Divide operations across numbers, blanks, formulas, and division by zero', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    set(
      { target: at(1, 1), content: number(10) },
      { target: at(1, 2), content: number(0) },
      { target: at(1, 3), content: formula('=A1+5') },
      { target: at(1, 4), content: text('skip') },
      { target: at(2, 1), content: number(20) },
      { target: at(2, 2), content: number(5) },
      { target: at(2, 3), content: formula('=A2*2') },
      { target: at(2, 4), content: text('kept') },
      // Row 3 starts blank in A3, text in D3
      { target: at(3, 4), content: text('dest text') },
    );
    calculate();
    const src = captureClipboard(s.capture(), range(1, 1, 1, 4), false);

    // Add to row 2
    s.execute(pasteBlock(s.capture(), range(2, 1), src, { mode: 'values', operation: 'add' }, makeId));
    expect(find(2, 1)?.content).toEqual(number(30));
    expect(find(2, 2)?.content).toEqual(number(5));
    expect(find(2, 3)?.content).toEqual(formula('=(A2*2)+15'));
    expect(find(2, 4)?.content).toEqual(text('kept'));

    // Subtract from blank A3 -> 0 - 10 = -10; Multiply on row 2
    s.execute(pasteBlock(s.capture(), range(3, 1), src, { mode: 'values', operation: 'subtract' }, makeId));
    expect(find(3, 1)?.content).toEqual(number(-10));
    expect(find(3, 4)?.content).toEqual(text('dest text'));

    s.execute(pasteBlock(s.capture(), range(2, 1), src, { mode: 'formulas', operation: 'multiply' }, makeId));
    expect(find(2, 1)?.content).toEqual(number(300));
    expect(find(2, 2)?.content).toEqual(number(0));
    expect(find(2, 3)?.content).toEqual(formula('=((A2*2)+15)*(A2+5)'));
    expect(find(2, 4)?.content).toEqual(text('kept'));

    // Divide by zero writes =<val>/0 and evaluates to #DIV/0!
    s.execute(pasteBlock(s.capture(), range(2, 2), captureClipboard(s.capture(), range(1, 2), false), { mode: 'values', operation: 'divide' }, makeId));
    expect(find(2, 2)?.content).toEqual(formula('=0/0'));
    calculate();
    expect(find(2, 2)?.cache).toEqual({ kind: 'error', value: '#DIV/0!' });
  });

  it('respects Skip blanks and Transpose for values, relative formulas, merges, comments, hyperlinks, CF, and DV', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    const sheetId = s.active.sheets[0]!.id;
    set(
      { target: at(1, 1), content: number(1) },
      { target: at(1, 2), content: number(2) },
      { target: at(1, 3), content: formula('=A1*10') },
      { target: at(2, 1), content: number(4) },
      // (2,2) intentionally blank for Skip blanks check
      { target: at(2, 3), content: number(6) },
    );
    s.execute(setCellComment(s.capture(), sheetId, { row: 1, column: 3 }, { author: 'A', text: 'Note C1' }));
    s.execute(setHyperlink(s.capture(), sheetId, { row: 2, column: 1 }, { target: 'https://example.com/row2' }));
    s.execute(setDataValidation(s.capture(), sheetId, [{ row: 1, column: 2, rows: 1, columns: 2 }], {
      type: 'whole', operator: 'between', formula1: '1', formula2: '100',
    }, makeId));
    s.execute(addConditionalFormatRule(s.capture(), sheetId, {
      kind: 'cellIs', operator: 'greaterThan', formula1: '3',
      appliesTo: [{ row: 2, column: 1, rows: 1, columns: 1 }],
      dxf: { bold: true },
    }, makeId));
    calculate();

    const clip = captureClipboard(s.capture(), range(1, 1, 2, 3), false);

    // Pre-populate (5, 2) which corresponds to transposed blank (2, 2) -> row 5, col 2 (since start is (4,1): row 4+1, col 1+1)
    set({ target: at(5, 2), content: text('preserved') });
    s.execute(pasteBlock(s.capture(), range(4, 1), clip, { mode: 'all', skipBlanks: true, transpose: true }, makeId));

    // Transposed 2x3 -> 3x2 at (4,1)..(6,2)
    expect(find(4, 1)?.content).toEqual(number(1));
    expect(find(5, 1)?.content).toEqual(number(2));
    // C1 (=A1*10, at r=1,c=3) moves to (6,1), dr=+5, dc=-2 -> =#REF! since col 1-2 is out of bounds; let's test valid in-bounds shift next!
    expect(find(6, 1)?.content).toEqual(formula('=#REF!*10'));
    expect(find(4, 2)?.content).toEqual(number(4));
    expect(find(5, 2)?.content).toEqual(text('preserved'));
    expect(find(6, 2)?.content).toEqual(number(6));
    expect(findCommentAt(s.active.sheets[0]!, { row: 6, column: 1 })?.text).toBe('Note C1');
    expect(findHyperlinkAt(s.active.sheets[0]!, { row: 4, column: 2 })?.target).toBe('https://example.com/row2');
    expect(s.active.sheets[0]!.dataValidations![0]!.sqref).toContainEqual({ row: 5, column: 1, rows: 2, columns: 1 });
    expect(s.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toContainEqual({ row: 4, column: 2, rows: 1, columns: 1 });

    // Valid in-bounds transposed relative formula + merged range transpose
    set({ target: at(10, 5), content: number(7) }, { target: at(11, 5), content: number(9) }, { target: at(11, 6), content: formula('=E10+3') });
    s.execute({
      kind: 'set-cells',
      edits: [],
      merges: [{ sheetId, ranges: [{ row: 10, column: 5, rows: 1, columns: 2 }] }],
    });
    const mergeClip = captureClipboard(s.capture(), range(10, 5, 2, 2), false);
    s.execute(pasteBlock(s.capture(), range(12, 8), mergeClip, { mode: 'all', transpose: true }, makeId));
    // Merged cell (10,5)..(10,6) transposes to (12,8)..(13,8) (2 rows x 1 col), and =E10+3 at (11,6) transposes to (13,9)
    expect(s.active.sheets[0]!.merges).toContainEqual({ row: 12, column: 8, rows: 2, columns: 1 });
    expect(find(12, 8)?.content).toEqual(number(7));
    expect(find(12, 9)?.content).toEqual(number(9));
    expect(find(13, 9)?.content).toEqual(formula('=H12+3'));
  });

  it('enforces spill, PivotTable, Table-merge, and cut guards, and supports pasteText Paste Special', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    const sheetId = s.active.sheets[0]!.id;
    set(
      { target: at(1, 1), content: number(10) },
      { target: at(1, 2), content: number(20) },
      { target: at(2, 1), content: formula('=SEQUENCE(2,1,1,1)') },
      // Pivot source at D1:E3
      { target: at(1, 4), content: text('Category') },
      { target: at(1, 5), content: text('Amount') },
      { target: at(2, 4), content: text('A') },
      { target: at(2, 5), content: number(100) },
      { target: at(3, 4), content: text('B') },
      { target: at(3, 5), content: number(200) },
      // Table source at G1:H2
      { target: at(1, 7), content: text('Col1') },
      { target: at(1, 8), content: text('Col2') },
      { target: at(2, 7), content: number(1) },
      { target: at(2, 8), content: number(2) },
    );
    calculate();
    s.execute(createPivotTable(s.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 4, rows: 3, columns: 2 } },
      target: { sheetId, row: 5, column: 4 },
      rows: [{ fieldName: 'Category' }],
      values: [{ id: makeId(), fieldName: 'Amount', aggregation: 'sum' }],
    }, makeId));
    s.execute(createTable(s.capture(), {
      id: makeId(),
      name: 'Table_1',
      area: { sheetId, row: 1, column: 7, rows: 2, columns: 2 },
      isTable: true,
    }, true, makeId));

    const numClip = captureClipboard(s.capture(), range(1, 1), false);
    // Rejects pasting over formula spill child (3,1) and PivotTable (5,4)
    expect(() => pasteBlock(s.capture(), range(3, 1), numClip, 'values', makeId)).toThrow(/generated spill/);
    expect(() => pasteBlock(s.capture(), range(5, 4), numClip, 'values', makeId)).toThrow(/PivotTable/);

    // Rejects pasting a merge into an Excel Table
    set({ target: at(10, 1), content: number(5) });
    s.execute({ kind: 'set-cells', edits: [], merges: [{ sheetId, ranges: [{ row: 10, column: 1, rows: 1, columns: 2 }] }] });
    const mergedClip = captureClipboard(s.capture(), range(10, 1, 1, 2), false);
    expect(() => pasteBlock(s.capture(), range(2, 7), mergedClip, 'all', makeId)).toThrow(/Excel Table/);

    // Rejects cut with non-All options (operation / transpose / skipBlanks)
    const cutClip = captureClipboard(s.capture(), range(1, 1), true);
    expect(() => pasteBlock(s.capture(), range(12, 1), cutClip, { mode: 'all', operation: 'add' }, makeId)).toThrow(/not All/);
    expect(() => pasteBlock(s.capture(), range(12, 1), cutClip, { mode: 'all', transpose: true }, makeId)).toThrow(/not All/);

    // pasteText supports transpose, skipBlanks, and operation, and rejects rich-only modes
    set({ target: at(15, 1), content: number(100) }, { target: at(16, 1), content: number(200) });
    s.execute(pasteText(s.capture(), range(15, 1), '5\t\t10', { mode: 'values', operation: 'add', skipBlanks: true, transpose: true }, 'en-US', makeId));
    expect(find(15, 1)?.content).toEqual(number(105));
    expect(find(16, 1)?.content).toEqual(number(200));
    expect(find(17, 1)?.content).toEqual(number(10));
    expect(() => pasteText(s.capture(), range(15, 1), '5', 'formats', 'en-US', makeId)).toThrow(/in-workbook/);
    expect(() => pasteText(s.capture(), range(15, 1), '5', 'columnWidths', 'en-US', makeId)).toThrow(/in-workbook/);
    expect(() => pasteText(s.capture(), range(15, 1), '5', 'link', 'en-US', makeId)).toThrow(/Paste Link/);
  });

  it('captures row/column/table styles for Paste All, Paste Formats (including inside tables), All except borders, and Values & Source Formatting', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    const sheetId = s.active.sheets[0]!.id;

    // Row 1 axis style + Table at A5:B7
    s.execute({
      kind: 'structure',
      label: 'Row style',
      document: {
        ...s.active,
        sheets: s.active.sheets.map(sh => sh.id === sheetId
          ? { ...sh, rows: [{ index: 1, style: { fillRgb: '223344', bold: true, numberFormat: '0.00' } }] }
          : sh),
      },
    });
    set(
      { target: at(1, 1), content: number(12.5) },
      { target: at(1, 2), content: formula('=A1*2') },
      { target: at(5, 1), content: text('Header1') },
      { target: at(5, 2), content: text('Header2') },
      { target: at(6, 1), content: number(100) },
      { target: at(6, 2), content: number(200) },
      { target: at(7, 1), content: number(300) },
      { target: at(7, 2), content: number(400) },
    );
    calculate();
    s.execute(createTable(s.capture(), {
      id: makeId(),
      name: 'SalesTable',
      area: { sheetId, row: 5, column: 1, rows: 3, columns: 2 },
      isTable: true,
    }, true, makeId));

    // Copy row-styled A1:B1 and paste Values & Source Formatting at D1, and Formats inside table at B6
    const axisClip = captureClipboard(s.capture(), range(1, 1, 1, 2), false);
    s.execute(pasteBlock(s.capture(), range(2, 4, 1, 2), axisClip, 'valuesAndSourceFormatting', makeId));
    expect(find(2, 4)).toMatchObject({ content: number(12.5), style: { fillRgb: '223344', bold: true, numberFormat: '0.00' } });
    expect(find(2, 5)).toMatchObject({ content: number(25), style: { fillRgb: '223344', bold: true, numberFormat: '0.00' } });

    // Paste Formats from row-styled A1 into Table cell B6 (6,2)
    s.execute(pasteBlock(s.capture(), range(6, 2), captureClipboard(s.capture(), range(1, 1), false), 'formats', makeId));
    expect(find(6, 2)).toMatchObject({ content: number(200), style: { fillRgb: '223344', bold: true, numberFormat: '0.00' } });

    // Copy Table header cell A5 (Blue table header style) and Paste All + All except borders outside table
    const tableHeaderClip = captureClipboard(s.capture(), range(5, 1), false);
    s.execute(pasteBlock(s.capture(), range(10, 1), tableHeaderClip, 'all', makeId));
    expect(find(10, 1)).toMatchObject({ content: text('Header1'), style: { fillRgb: '4472C4', textRgb: 'FFFFFF', bold: true } });

    set({
      target: at(11, 1),
      content: text('keep-style-test'),
      style: { fillRgb: 'ABCDEF', borders: 'tblr', borderDetails: { top: { style: 'thick' } } },
      preserveStyle: false,
    });
    const borderedClip = captureClipboard(s.capture(), range(11, 1), false);
    s.execute(pasteBlock(s.capture(), range(12, 1), borderedClip, 'allExceptBorders', makeId));
    expect(find(12, 1)).toMatchObject({ content: text('keep-style-test'), style: { fillRgb: 'ABCDEF' } });
    expect(find(12, 1)?.style?.borders).toBeUndefined();
    expect(find(12, 1)?.style?.borderDetails).toBeUndefined();
  });

  it('supports Paste Link (same-sheet, cross-sheet, transpose, skipBlanks, tiling) and rejects cut/text Paste Link', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    set(
      { target: at(1, 1), content: number(10) },
      { target: at(1, 2), content: blank },
      { target: at(2, 1), content: number(20) },
      { target: at(2, 2), content: number(30) },
    );
    const clip = captureClipboard(s.capture(), range(1, 1, 2, 2), false);

    // Same-sheet Paste Link with skipBlanks + transpose at D1
    set({ target: at(2, 4), content: text('keep') });
    s.execute(pasteBlock(s.capture(), range(1, 4), clip, { mode: 'link', skipBlanks: true, transpose: true }, makeId));
    calculate();
    expect(find(1, 4)).toMatchObject({ content: formula('=A1'), cache: number(10) });
    expect(find(2, 4)?.content).toEqual(text('keep'));
    expect(find(1, 5)).toMatchObject({ content: formula('=A2'), cache: number(20) });
    expect(find(2, 5)).toMatchObject({ content: formula('=B2'), cache: number(30) });

    // Cross-sheet Paste Link onto "O'Brien" sheet
    const beforeCross = s.capture();
    s.execute(pasteBlock(beforeCross, range(1, 1, 1, 1, 'other'), captureClipboard(beforeCross, range(1, 1), false), 'link', makeId));
    calculate();
    expect(find(1, 1, 'other')).toMatchObject({ content: formula("='Inputs'!A1"), cache: number(10) });
    expect(s.undo()).toBe(true);
    expect(find(1, 1, 'other')).toBeUndefined();

    // Cut rejects Paste Link
    const cut = captureClipboard(s.capture(), range(1, 1), true);
    expect(() => pasteBlock(s.capture(), range(5, 1), cut, 'link', makeId)).toThrow(/not All/);
  });

  it('copies full and partial Dynamic Array spills and PivotTable ranges while guarding partial cuts', () => {
    const { session: s, range, at, find, set, calculate, makeId } = workbook();
    const sheetId = s.active.sheets[0]!.id;
    set(
      { target: at(1, 1), content: formula('=SEQUENCE(2,2,1,1)'), style: { bold: true } },
      // Pivot source at D1:E3
      { target: at(1, 4), content: text('Category') },
      { target: at(1, 5), content: text('Amount') },
      { target: at(2, 4), content: text('A') },
      { target: at(2, 5), content: number(100) },
      { target: at(3, 4), content: text('B') },
      { target: at(3, 5), content: number(200) },
    );
    calculate();
    s.execute(createPivotTable(s.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 4, rows: 3, columns: 2 } },
      target: { sheetId, row: 5, column: 4 },
      rows: [{ fieldName: 'Category' }],
      values: [{ id: makeId(), fieldName: 'Amount', aggregation: 'sum' }],
    }, makeId));

    // Copying full Dynamic Array spill A1:B2 serializes all values and pastes both Values and live Formulas cleanly
    const fullSpillClip = captureClipboard(s.capture(), range(1, 1, 2, 2), false);
    expect(clipboardText(fullSpillClip)).toBe('=SEQUENCE(2,2,1,1)\t2\r\n3\t4');

    s.execute(pasteBlock(s.capture(), range(10, 1), fullSpillClip, 'values', makeId));
    expect(find(10, 1)?.content).toEqual(number(1));
    expect(find(10, 2)?.content).toEqual(number(2));
    expect(find(11, 1)?.content).toEqual(number(3));
    expect(find(11, 2)?.content).toEqual(number(4));

    s.execute(pasteBlock(s.capture(), range(15, 1), fullSpillClip, 'all', makeId));
    calculate();
    expect(find(15, 1)).toMatchObject({ content: formula('=SEQUENCE(2,2,1,1)'), cache: number(1) });
    expect(find(15, 2)).toMatchObject({ spillKind: 'formula', content: number(2) });
    expect(find(16, 1)).toMatchObject({ spillKind: 'formula', content: number(3) });
    expect(find(16, 2)).toMatchObject({ spillKind: 'formula', content: number(4) });

    // Copying partial spill subset B1:B2 (without anchor A1) pastes spilled scalar values
    const partialSpillClip = captureClipboard(s.capture(), range(1, 2, 2, 1), false);
    expect(clipboardText(partialSpillClip)).toBe('2\r\n4');
    s.execute(pasteBlock(s.capture(), range(10, 4), partialSpillClip, 'all', makeId));
    expect(find(10, 4)?.content).toEqual(number(2));
    expect(find(11, 4)?.content).toEqual(number(4));

    // Partial spill cut is rejected; full spill cut moves anchor cleanly without editing spill children directly
    expect(() => captureClipboard(s.capture(), range(1, 2, 2, 1), true)).toThrow('Cannot cut part of a spilled range.');
    const fullSpillCut = captureClipboard(s.capture(), range(1, 1, 2, 2), true);
    s.execute(pasteBlock(s.capture(), range(20, 1), fullSpillCut, 'all', makeId));
    calculate();
    expect(find(1, 1)).toBeUndefined();
    expect(find(20, 1)).toMatchObject({ content: formula('=SEQUENCE(2,2,1,1)'), cache: number(1) });
    expect(find(21, 2)).toMatchObject({ spillKind: 'formula', content: number(4) });

    // Copying PivotTable cells succeeds while cutting them is rejected
    const pivotCopy = captureClipboard(s.capture(), range(5, 4, 4, 2), false);
    s.execute(pasteBlock(s.capture(), range(25, 1), pivotCopy, 'values', makeId));
    expect(find(25, 1)?.content).toEqual(text('Row Labels'));
    expect(() => captureClipboard(s.capture(), range(5, 4, 4, 2), true)).toThrow('Cannot cut part of a PivotTable.');
  });

  it('qualifies unqualified structured table references when copied outside the table or onto another sheet', () => {
    const { session: s, at, set, calculate, makeId } = workbook();
    const sheet1Id = s.active.sheets[0]!.id;
    const sheet2Id = s.active.sheets[1]!.id;

    set(
      { target: at(1, 1), content: text('Units') },
      { target: at(1, 2), content: text('Unit Price') },
      { target: at(1, 3), content: text('Discount') },
      { target: at(1, 4), content: text('Total') },
      { target: at(2, 1), content: number(4) },
      { target: at(2, 2), content: number(25) },
      { target: at(2, 3), content: number(0.1) },
      { target: at(2, 4), content: formula('=[@Units]*[@[Unit Price]]*(1-[@Discount])') },
    );
    s.execute(createTable(s.capture(), {
      id: makeId(),
      name: 'Orders',
      area: { sheetId: sheet1Id, row: 1, column: 1, rows: 2, columns: 4 },
      isTable: true,
    }, true, makeId));

    const clip = captureClipboard(s.capture(), { sheetId: sheet1Id, row: 2, column: 4, rows: 1, columns: 1 }, false);
    s.execute(pasteBlock(s.capture(), { sheetId: sheet2Id, row: 2, column: 1, rows: 1, columns: 1 }, clip, 'all', makeId));
    calculate();

    const pasted = findCell(s.active.sheets[1]!, { row: 2, column: 1 });
    expect(pasted?.content).toEqual(formula('=Orders[@Units]*Orders[@[Unit Price]]*(1-Orders[@Discount])'));
    expect(pasted?.cache).toEqual(number(90));
  });

  it('applies autoDecimalPlaces only to plain integers and leaves decimals, formulas, and @ text unchanged', () => {
    const mk = () => 'id-auto';
    expect(parseEntry('123', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: 2 })).toEqual(number(1.23));
    expect(parseEntry('-45', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: 2 })).toEqual(number(-0.45));
    expect(parseEntry('123', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: -2 })).toEqual(number(12300));
    expect(parseEntry('123', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: 0 })).toEqual(number(123));
    expect(parseEntry('12.3', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: 2 })).toEqual(number(12.3));
    expect(parseEntry('12.', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: 2 })).toEqual(number(12));
    expect(parseEntry('1e2', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: 2 })).toEqual(number(100));
    expect(parseEntry('=123', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: 2 })).toEqual(formula('=123'));
    expect(parseEntry('123', { numberFormat: '@' }, 'en-US', { makeId: mk, autoDecimalPlaces: 2 })).toEqual(text('123'));
  });

  it('parses and formats numbers using custom decimal and thousands separators', async () => {
    const { formatNumber, setNumberSeparatorOverride } = await import('../../src/core/formats/cell-format');
    const { editorEntryText } = await import('../../src/application/editing-commands');
    const mk = () => 'id-sep';
    const euSeps = { decimal: ',', group: '.' };

    expect(parseEntry('1.234,56', undefined, 'en-US', { makeId: mk, numberSeparators: euSeps })).toEqual(number(1234.56));
    expect(parseEntry('1.234', undefined, 'en-US', { makeId: mk, numberSeparators: euSeps })).toEqual(number(1234));
    expect(parseEntry('12,3', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: 2, numberSeparators: euSeps })).toEqual(number(12.3));
    expect(parseEntry('123', undefined, 'en-US', { makeId: mk, autoDecimalPlaces: 2, numberSeparators: euSeps })).toEqual(number(1.23));
    expect(parseEntry('1 234,5', undefined, 'en-US', { makeId: mk, numberSeparators: { decimal: ',', group: ' ' } })).toEqual(number(1234.5));
    expect(parseEntry('1 234,5', undefined, 'cs-CZ', { makeId: mk, numberSeparators: { decimal: ',', group: '\u00a0' } })).toEqual(number(1234.5));
    expect(parseEntry('1\u00a0234,5', undefined, 'cs-CZ', { makeId: mk, numberSeparators: { decimal: ',', group: ' ' } })).toEqual(number(1234.5));
    expect(parseEntry('1234.5', undefined, 'cs-CZ', { makeId: mk, numberSeparators: { decimal: ',', group: ' ' }, allowCanonicalDot: true })).toEqual(number(1234.5));
    expect(parseEntry('1.234', undefined, 'de-DE', { makeId: mk, numberSeparators: euSeps, allowCanonicalDot: true })).toEqual(number(1234));
    expect(editorEntryText({ id: 'c1', row: 1, column: 1, content: number(1234.5) }, 'en-US', undefined, euSeps)).toBe('1234,5');

    try {
      setNumberSeparatorOverride(euSeps);
      expect(formatNumber(1234.56).text).toBe('1234,56');
      expect(formatNumber(1234.56, '#,##0.00').text).toBe('1.234,56');
      // Explicit locale tag [$-409] still overrides the global separator setting
      expect(formatNumber(1234.56, '[$-409]#,##0.00').text).toBe('1,234.56');
    } finally {
      setNumberSeparatorOverride(undefined);
    }
    expect(formatNumber(1234.56, '#,##0.00').text).toBe('1,234.56');
  });

  it('parses currency and percentage entries (US and EU formats) and infers number formats on commit', async () => {
    const { commitValidatedCellEdit } = await import('../../src/application/data-validation-commands');
    const mk = () => 'id-curr';
    expect(parseEntry('$64,00', undefined, 'en-US', { makeId: mk })).toEqual(number(64));
    expect(parseEntry('$1 036,00', undefined, 'en-US', { makeId: mk })).toEqual(number(1036));
    expect(parseEntry('($50.25)', undefined, 'en-US', { makeId: mk })).toEqual(number(-50.25));
    expect(parseEntry('1 234,50 Kč', undefined, 'en-US', { makeId: mk })).toEqual(number(1234.5));
    expect(parseEntry('15%', undefined, 'en-US', { makeId: mk })).toEqual(number(0.15));
    expect(parseEntry('0%', undefined, 'en-US', { makeId: mk })).toEqual(number(0));
    expect(parseEntry('$64,00', { numberFormat: '@' }, 'en-US', { makeId: mk })).toEqual(text('$64,00'));

    const { session: s, at } = workbook();
    const res = commitValidatedCellEdit(s.capture(), at(1, 1), '$1 036,00', mk, { locale: 'en-US' });
    expect(res.ok).toBe(true);
    if (res.ok) {
      expect(res.command.edits[0]?.content).toEqual(number(1036));
      expect(res.command.edits[0]?.style?.numberFormat).toBe('$#,##0.00');
    }
  });

  it('evaluates SUBTOTAL with structured table references and defined names', async () => {
    const { changeTableDesign } = await import('../../src/application/table-commands');
    const { session: s, at, set, calculate, find, makeId } = workbook();
    const sheetId = s.active.sheets[0]!.id;
    set(
      { target: at(1, 1), content: text('Item') },
      { target: at(1, 2), content: text('Revenue') },
      { target: at(2, 1), content: text('A') },
      { target: at(2, 2), content: number(64) },
      { target: at(3, 1), content: text('B') },
      { target: at(3, 2), content: number(415.65) },
    );
    const tableId = makeId();
    s.execute(createTable(s.capture(), {
      id: tableId,
      name: 'Orders',
      area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 },
      isTable: true,
    }, true, makeId));
    s.execute(changeTableDesign(s.capture(), tableId, { totalRow: true }, makeId));
    set({ target: at(4, 2), content: formula('=SUBTOTAL(109,Orders[Revenue])') });
    calculate();
    expect(find(4, 2)?.cache).toEqual(number(479.65));
  });
});
