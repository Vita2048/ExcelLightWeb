import { describe, expect, it } from 'vitest';
import { commitValidatedCellEdit } from '../../src/application/data-validation-commands';
import { captureClipboard, pasteBlock, setCellRichText } from '../../src/application/editing-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { applyStyleToCellTextRange, updateCellTextPreservingRuns } from '../../src/core/rich-text';
import { findCell, newWorkbook } from '../../src/core/workbook';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('Rich text sub-range editing and paste', () => {
  it('commits a styled character range as text and keeps the edit undoable', () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    const target = { sheetId, row: 1, column: 1 };
    session.execute(setCellRichText(session.capture(), target, 'Hello', undefined));
    const runs = applyStyleToCellTextRange('Hello', undefined, 1, 4, { bold: true, textRgb: 'FF0000' });
    const edited = commitValidatedCellEdit(session.capture(), target, 'Hello', makeId, {
      replaceRichText: true,
      ...(runs ? { richText: runs } : {}),
    });
    expect(edited.ok).toBe(true);
    if (!edited.ok) return;
    session.execute(edited.command);
    const cell = findCell(session.active.sheets[0]!, target);
    expect(cell?.content).toEqual({ kind: 'text', value: 'Hello' });
    expect(cell?.richText).toEqual([
      { text: 'H' },
      { text: 'ell', style: { bold: true, textRgb: 'FF0000' } },
      { text: 'o' },
    ]);
    session.undo();
    expect(findCell(session.active.sheets[0]!, target)?.richText).toBeUndefined();
    session.redo();
    expect(findCell(session.active.sheets[0]!, target)?.richText?.[1]?.style?.bold).toBe(true);
  });

  it('stores a partially formatted number-like entry as text and drops runs when the edit becomes a formula', () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    const target = { sheetId, row: 1, column: 1 };
    const runs = applyStyleToCellTextRange('123', undefined, 0, 1, { italic: true });
    const asText = commitValidatedCellEdit(session.capture(), target, '123', makeId, {
      replaceRichText: true,
      ...(runs ? { richText: runs } : {}),
    });
    expect(asText.ok).toBe(true);
    if (!asText.ok) return;
    session.execute(asText.command);
    expect(findCell(session.active.sheets[0]!, target)?.content).toEqual({ kind: 'text', value: '123' });
    const typed = updateCellTextPreservingRuns('123', runs, '=1+2');
    const asFormula = commitValidatedCellEdit(session.capture(), target, '=1+2', makeId, {
      replaceRichText: true,
      ...(typed ? { richText: typed } : {}),
    });
    expect(asFormula.ok).toBe(true);
    if (!asFormula.ok) return;
    session.execute(asFormula.command);
    const cell = findCell(session.active.sheets[0]!, target);
    expect(cell?.content).toEqual({ kind: 'formula', source: '=1+2' });
    expect(cell?.richText).toBeUndefined();
  });

  it('keeps runs for Paste All and Paste Formulas and strips them for Paste Values', () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    const runs = applyStyleToCellTextRange('H2O', undefined, 1, 2, { script: 'subscript' });
    session.execute(setCellRichText(session.capture(), { sheetId, row: 1, column: 1 }, 'H2O', runs));
    const copied = captureClipboard(session.capture(), { sheetId, row: 1, column: 1, rows: 1, columns: 1 }, false);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 2, rows: 1, columns: 1 }, copied, 'all', makeId));
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 3, rows: 1, columns: 1 }, copied, 'formulas', makeId));
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 4, rows: 1, columns: 1 }, copied, 'values', makeId));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 2 })?.richText).toEqual(runs);
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 3 })?.richText).toEqual(runs);
    const values = findCell(session.active.sheets[0]!, { row: 1, column: 4 });
    expect(values?.content).toEqual({ kind: 'text', value: 'H2O' });
    expect(values?.richText).toBeUndefined();
  });
});
