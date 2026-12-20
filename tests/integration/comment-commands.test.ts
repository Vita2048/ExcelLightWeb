import { describe, expect, it } from 'vitest';
import {
  deleteComments,
  moveResizeComment,
  setAllCommentsVisibility,
  setCellComment,
  setCommentVisibility,
} from '../../src/application/comment-commands';
import { removeDuplicates, sortData } from '../../src/application/data-commands';
import { captureClipboard, clear, pasteBlock } from '../../src/application/editing-commands';
import { changeSheet, editAxis } from '../../src/application/structure-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { findCommentAt, isValidCommentGeometry } from '../../src/core/comment';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts } from '../../src/persistence/bounded-zip';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function makeSession() {
  const makeId = makeGuidFactory();
  const doc = newWorkbook(makeId);
  const session = new WorkbookSession(doc, { makeId });
  return { session, makeId, sheetId: doc.sheets[0]!.id };
}

describe('comment commands, worksheet semantics, and persistence', () => {
  it('supports insert, edit, visibility toggle, move/resize, delete, and atomic undo/redo', () => {
    const { session, sheetId } = makeSession();

    session.execute(setCellComment(session.capture(), sheetId, { row: 2, column: 2 }, {
      author: 'Vítězslav Vacek',
      text: 'Initial note',
    }));
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })).toEqual({
      row: 2,
      column: 2,
      author: 'Vítězslav Vacek',
      text: 'Initial note',
    });

    session.execute(setCommentVisibility(session.capture(), sheetId, { row: 2, column: 2 }, true)!);
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })?.visible).toBe(true);

    session.execute(setCellComment(session.capture(), sheetId, { row: 4, column: 4 }, {
      author: 'Vítězslav Vacek',
      text: 'Second note',
    }));
    // Row 2 is already visible and row 4 is hidden -> returns undefined when unchanged.
    expect(setAllCommentsVisibility(session.capture(), sheetId, true, { row: 4, column: 4 })).toBeUndefined();
    // Hiding all clears row 2's visible flag, then showing all except row 4 keeps row 2 visible and row 4 hidden.
    session.execute(setAllCommentsVisibility(session.capture(), sheetId, false)!);
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })?.visible).toBeUndefined();
    session.execute(setAllCommentsVisibility(session.capture(), sheetId, true, { row: 4, column: 4 })!);
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })?.visible).toBe(true);
    expect(findCommentAt(session.active.sheets[0]!, { row: 4, column: 4 })?.visible).toBeUndefined();

    session.execute(setAllCommentsVisibility(session.capture(), sheetId, false)!);
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })?.visible).toBeUndefined();
    expect(findCommentAt(session.active.sheets[0]!, { row: 4, column: 4 })?.visible).toBeUndefined();
    session.execute(deleteComments(session.capture(), sheetId, [{ row: 4, column: 4, rows: 1, columns: 1 }])!);

    session.execute(moveResizeComment(session.capture(), sheetId, { row: 2, column: 2 }, {
      offsetX: 40,
      offsetY: 12,
      width: 240,
      height: 120,
    })!);
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })).toMatchObject({
      offsetX: 40,
      offsetY: 12,
      width: 240,
      height: 120,
    });

    session.execute(setCellComment(session.capture(), sheetId, { row: 2, column: 2 }, {
      author: 'Vítězslav Vacek',
      text: 'Updated note',
    }));
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })?.text).toBe('Updated note');

    session.execute(deleteComments(session.capture(), sheetId, [{ row: 2, column: 2, rows: 1, columns: 1 }])!);
    expect(session.active.sheets[0]!.comments).toBeUndefined();

    expect(session.undo()).toBe(true);
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })?.text).toBe('Updated note');
    expect(session.undo()).toBe(true);
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })?.text).toBe('Initial note');
    expect(session.redo()).toBe(true);
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 2 })?.text).toBe('Updated note');
  });

  it('handles Clear Contents vs Clear Comments vs Clear All and Copy/Cut/Paste', () => {
    const { session, makeId, sheetId } = makeSession();
    session.execute({
      kind: 'set-cells',
      edits: [{ target: { sheetId, row: 1, column: 1 }, content: { kind: 'text', value: 'Revenue' } }],
    });
    session.execute(setCellComment(session.capture(), sheetId, { row: 1, column: 1 }, {
      author: 'Alice',
      text: 'Check Q4',
      visible: true,
    }));

    // Clear Contents keeps the comment.
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 1, rows: 1, columns: 1 }], 'contents'));
    expect(session.active.sheets[0]!.cells.length).toBe(0);
    expect(findCommentAt(session.active.sheets[0]!, { row: 1, column: 1 })?.text).toBe('Check Q4');

    // Copy & Paste All copies comment; Values leaves destination comment-free.
    const copied = captureClipboard(session.capture(), { sheetId, row: 1, column: 1, rows: 1, columns: 1 }, false);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 3, column: 3, rows: 1, columns: 1 }, copied, 'values', makeId));
    expect(findCommentAt(session.active.sheets[0]!, { row: 3, column: 3 })).toBeUndefined();

    session.execute(pasteBlock(session.capture(), { sheetId, row: 3, column: 3, rows: 1, columns: 1 }, copied, 'all', makeId));
    expect(findCommentAt(session.active.sheets[0]!, { row: 3, column: 3 })?.text).toBe('Check Q4');

    // Clear Comments removes only comments.
    session.execute({
      kind: 'set-cells',
      edits: [{ target: { sheetId, row: 3, column: 3 }, content: { kind: 'number', value: 42 } }],
    });
    session.execute(clear(session.capture(), [{ sheetId, row: 3, column: 3, rows: 1, columns: 1 }], 'comments'));
    expect(findCommentAt(session.active.sheets[0]!, { row: 3, column: 3 })).toBeUndefined();
    expect(session.active.sheets[0]!.cells.find(c => c.row === 3 && c.column === 3)?.content).toEqual({ kind: 'number', value: 42 });

    // Cut & Paste All moves comment from A1 to D4.
    const cut = captureClipboard(session.capture(), { sheetId, row: 1, column: 1, rows: 1, columns: 1 }, true);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 4, column: 4, rows: 1, columns: 1 }, cut, 'all', makeId));
    expect(findCommentAt(session.active.sheets[0]!, { row: 1, column: 1 })).toBeUndefined();
    expect(findCommentAt(session.active.sheets[0]!, { row: 4, column: 4 })?.text).toBe('Check Q4');

    // Clear All removes both cell and comment.
    session.execute(clear(session.capture(), [{ sheetId, row: 4, column: 4, rows: 1, columns: 1 }], 'all'));
    expect(findCommentAt(session.active.sheets[0]!, { row: 4, column: 4 })).toBeUndefined();
  });

  it('tracks comments across row/col insert/delete, sheet copy, sort, and remove duplicates', () => {
    const { session, makeId, sheetId } = makeSession();
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 30 } },
        { target: { sheetId, row: 2, column: 1 }, content: { kind: 'number', value: 10 } },
        { target: { sheetId, row: 3, column: 1 }, content: { kind: 'number', value: 10 } },
      ],
    });
    session.execute(setCellComment(session.capture(), sheetId, { row: 1, column: 1 }, { author: 'A', text: 'Note 30' }));
    session.execute(setCellComment(session.capture(), sheetId, { row: 2, column: 1 }, { author: 'A', text: 'Note 10' }));

    // Sort ascending -> 10 moves to row 1, 30 moves to row 3.
    session.execute(sortData(
      session.capture(),
      { sheetId, row: 1, column: 1, rows: 3, columns: 1 },
      1,
      false,
      true,
      false,
    ));
    expect(findCommentAt(session.active.sheets[0]!, { row: 1, column: 1 })?.text).toBe('Note 10');
    expect(findCommentAt(session.active.sheets[0]!, { row: 3, column: 1 })?.text).toBe('Note 30');

    // Remove duplicates removes duplicate row 2 (value 10), shifting row 3 (Note 30) to row 2.
    const dup = removeDuplicates(
      session.capture(),
      { sheetId, row: 1, column: 1, rows: 3, columns: 1 },
      [1],
      false,
    );
    if (dup.command) session.execute(dup.command);
    expect(findCommentAt(session.active.sheets[0]!, { row: 2, column: 1 })?.text).toBe('Note 30');

    // Insert row above row 2 shifts Note 30 to row 3.
    session.execute(editAxis(session.capture(), sheetId, { axis: 'row', start: 2, count: 1, delete: false }));
    expect(findCommentAt(session.active.sheets[0]!, { row: 3, column: 1 })?.text).toBe('Note 30');

    // Sheet copy preserves comments on the copied sheet.
    const copied = changeSheet(session.capture(), sheetId, { kind: 'place', before: '', copy: true }, makeId);
    session.execute(copied.command);
    expect(session.active.sheets.length).toBe(2);
    expect(findCommentAt(session.active.sheets[1]!, { row: 3, column: 1 })?.text).toBe('Note 30');
  });

  it('round-trips comments in native .exlt v1 and OOXML .xlsx packages', async () => {
    const { session, makeId, sheetId } = makeSession();
    session.execute({
      kind: 'set-cells',
      edits: [{ target: { sheetId, row: 2, column: 3 }, content: { kind: 'text', value: 'Hello' } }],
    });
    session.execute(setCellComment(session.capture(), sheetId, { row: 2, column: 3 }, {
      author: 'Vítězslav Vacek',
      text: 'Line 1\nLine 2',
      visible: true,
      offsetX: 28,
      offsetY: -4,
      width: 210,
      height: 110,
    }));
    session.execute(setCellComment(session.capture(), sheetId, { row: 6, column: 20 }, {
      author: 'Vítězslav Vacek',
      text: 'Positioned left of anchor',
      visible: true,
      offsetX: -500,
      offsetY: -50,
      width: 140,
      height: 80,
    }));
    session.execute(setCellComment(session.capture(), sheetId, { row: 5, column: 1 }, {
      author: '',
      text: 'Hidden anonymous comment',
    }));

    // .exlt v1 round-trip
    const exltBlob = await saveNativePackage(session.active);
    const loadedExlt: WorkbookDocument = await loadNativePackage(exltBlob);
    expect(loadedExlt.sheets[0]!.comments).toEqual(session.active.sheets[0]!.comments);

    // .xlsx export & import round-trip
    const { blob: xlsxBlob, report: exportReport } = await writeXlsx(session.active);
    expect(exportReport.has('comments')).toBe(false);
    const rawParts = await readProbeParts(xlsxBlob);
    const zip = new Map([...rawParts].map(([name, bytes]) => [name, new TextDecoder().decode(bytes)]));
    expect(zip.has('xl/comments1.xml')).toBe(true);
    expect(zip.has('xl/drawings/vmlDrawing1.vml')).toBe(true);
    expect(zip.get('xl/worksheets/sheet1.xml')).toContain('<legacyDrawing r:id="rId1"/>');

    const imported = await importXlsx(xlsxBlob, { makeId });
    expect(imported.report.has('comments')).toBe(false);
    expect(imported.report.has('drawings')).toBe(false);
    const importedSheet = imported.document.sheets[0]!;
    expect(findCommentAt(importedSheet, { row: 2, column: 3 })).toEqual({
      row: 2,
      column: 3,
      author: 'Vítězslav Vacek',
      text: 'Line 1\nLine 2',
      visible: true,
      offsetX: 28,
      offsetY: -4,
      width: 210,
      height: 110,
    });
    expect(findCommentAt(importedSheet, { row: 6, column: 20 })).toEqual({
      row: 6,
      column: 20,
      author: 'Vítězslav Vacek',
      text: 'Positioned left of anchor',
      visible: true,
      offsetX: -500,
      offsetY: -50,
      width: 140,
      height: 80,
    });
    expect(findCommentAt(importedSheet, { row: 5, column: 1 })).toEqual({
      row: 5,
      column: 1,
      author: '',
      text: 'Hidden anonymous comment',
    });
  });

  it('rounds VML comment geometry to valid integers on sheets with fractional row heights and column widths', async () => {
    const { readSheetComments } = await import('../../src/persistence/xlsx/xlsx-comments');
    const enc = new TextEncoder();
    const commentsBytes = enc.encode(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<authors><author>A</author></authors>' +
      '<commentList><comment ref="T6" authorId="0"><text><t>Note</t></text></comment></commentList>' +
      '</comments>',
    );
    const vmlBytes = enc.encode(
      '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
      '<v:shape id="_x0000_s1025" type="#_x0000_t202">' +
      '<x:ClientData ObjectType="Note">' +
      '<x:Anchor>13, 33, 2, 3, 15, 52, 5, 18</x:Anchor>' +
      '<x:Row>5</x:Row><x:Column>19</x:Column><x:Visible/>' +
      '</x:ClientData></v:shape></xml>',
    );
    const parsed = readSheetComments(commentsBytes, vmlBytes, {
      rows: [{ index: 3, size: 19.333 }, { index: 4, size: 22.667 }, { index: 5, size: 18.75 }],
      columns: [{ index: 14, size: 130.34375 }, { index: 15, size: 84.125 }, { index: 16, size: 91.5 }],
      merges: [],
    });
    expect(parsed).toHaveLength(1);
    const c = parsed[0]!;
    expect(Number.isInteger(c.width)).toBe(true);
    expect(Number.isInteger(c.height)).toBe(true);
    expect(Number.isInteger(c.offsetX)).toBe(true);
    expect(Number.isInteger(c.offsetY)).toBe(true);
    expect(isValidCommentGeometry(c)).toBe(true);
  });
});
