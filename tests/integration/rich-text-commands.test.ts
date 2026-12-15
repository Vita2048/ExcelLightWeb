import { describe, expect, it } from 'vitest';
import { BlobReader, BlobWriter, TextReader, TextWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import {
  captureClipboard,
  clear,
  fill,
  pasteBlock,
  setCellRichText,
} from '../../src/application/editing-commands';
import { captureFormatBrush, formatStyles, paintStyles } from '../../src/application/style-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import type { CellTextRun } from '../../src/core/rich-text';
import { findCell, newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { loadNativePackage, PackageException, saveNativePackage } from '../../src/persistence/native';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('Cell rich text commands, clipboard, formatting & .exlt persistence', () => {
  it('applies setCellRichText with Undo/Redo, whole-cell font propagation, Clear Formats, and Format Painter', () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    const runs: CellTextRun[] = [
      { text: 'Red ', style: { bold: true, textRgb: 'FF3333' } },
      { text: 'Blue', style: { italic: true, textRgb: '3399FF' } },
    ];
    session.execute(setCellRichText(session.capture(), { sheetId, row: 1, column: 1 }, 'Red Blue', runs));

    let a1 = findCell(session.active.sheets[0]!, { row: 1, column: 1 });
    expect(a1?.content).toEqual({ kind: 'text', value: 'Red Blue' });
    expect(a1?.richText).toEqual(runs);

    // Undo and Redo
    session.undo();
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 1 })).toBeUndefined();
    session.redo();
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 1 })?.richText).toEqual(runs);

    // Non-font format change (fillRgb) leaves runs untouched
    session.execute(formatStyles(session.capture(), [{ sheetId, row: 1, column: 1, rows: 1, columns: 1 }], { fillRgb: '223344' }));
    a1 = findCell(session.active.sheets[0]!, { row: 1, column: 1 });
    expect(a1?.style?.fillRgb).toBe('223344');
    expect(a1?.richText).toEqual(runs);

    // Whole-cell bold ON strips run bold override while preserving color and italic
    session.execute(formatStyles(session.capture(), [{ sheetId, row: 1, column: 1, rows: 1, columns: 1 }], { bold: true }));
    a1 = findCell(session.active.sheets[0]!, { row: 1, column: 1 });
    expect(a1?.style?.bold).toBe(true);
    expect(a1?.richText).toEqual([
      { text: 'Red ', style: { textRgb: 'FF3333' } },
      { text: 'Blue', style: { italic: true, textRgb: '3399FF' } },
    ]);

    // Format Painter from B1 (plain) onto A1 clears inline runs while keeping text
    session.execute({
      kind: 'set-cells',
      edits: [{ target: { sheetId, row: 1, column: 2 }, content: { kind: 'text', value: 'Plain' }, style: { italic: true }, preserveStyle: false }],
    });
    const brush = captureFormatBrush(session.capture(), { sheetId, row: 1, column: 2, rows: 1, columns: 1 });
    session.execute(paintStyles(session.capture(), { sheetId, row: 1, column: 1, rows: 1, columns: 1 }, brush));
    a1 = findCell(session.active.sheets[0]!, { row: 1, column: 1 });
    expect(a1?.content).toEqual({ kind: 'text', value: 'Red Blue' });
    expect(a1?.style?.italic).toBe(true);
    expect(a1?.richText).toBeUndefined();

    // Undo Format Painter restores runs; Clear Formats strips runs while keeping text
    session.undo();
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 1 })?.richText).toBeDefined();
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 1, rows: 1, columns: 1 }], 'formats'));
    a1 = findCell(session.active.sheets[0]!, { row: 1, column: 1 });
    expect(a1?.content).toEqual({ kind: 'text', value: 'Red Blue' });
    expect(a1?.style).toBeUndefined();
    expect(a1?.richText).toBeUndefined();
  });

  it('preserves runs on Copy/Paste All & Formulas and Fill, and strips runs on Paste Values', () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    const runs: CellTextRun[] = [
      { text: 'H', style: { bold: true } },
      { text: '2', style: { script: 'subscript' } },
      { text: 'O' },
    ];
    session.execute(setCellRichText(session.capture(), { sheetId, row: 1, column: 1 }, 'H2O', runs));

    const copied = captureClipboard(session.capture(), { sheetId, row: 1, column: 1, rows: 1, columns: 1 }, false);

    // Paste All preserves richText
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 2, rows: 1, columns: 1 }, copied, 'all', makeId));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 2 })?.richText).toEqual(runs);

    // Paste Formulas preserves richText
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 3, rows: 1, columns: 1 }, copied, 'formulas', makeId));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 3 })?.richText).toEqual(runs);

    // Paste Values strips richText
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 4, rows: 1, columns: 1 }, copied, 'values', makeId));
    const d1 = findCell(session.active.sheets[0]!, { row: 1, column: 4 });
    expect(d1?.content).toEqual({ kind: 'text', value: 'H2O' });
    expect(d1?.richText).toBeUndefined();

    // Fill Down preserves richText
    session.execute(fill(session.capture(), { sheetId, row: 1, column: 1, rows: 2, columns: 1 }, 'down', makeId));
    expect(findCell(session.active.sheets[0]!, { row: 2, column: 1 })?.richText).toEqual(runs);
  });

  it('round-trips cell richText losslessly in .exlt v1 and rejects malformed richText entries', async () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute({
      kind: 'set-cells',
      edits: [
        {
          target: { sheetId, row: 1, column: 1 },
          content: { kind: 'text', value: 'Bold Unbold' },
          style: { bold: true },
          preserveStyle: false,
          richText: [{ text: 'Bold ' }, { text: 'Unbold', style: { bold: false, textRgb: '3399FF', fontSize: 16 } }],
        },
      ],
    });

    const blob = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(blob);
    const loadedCell = findCell(loaded.sheets[0]!, { row: 1, column: 1 });
    expect(loadedCell?.style).toEqual({ bold: true });
    expect(loadedCell?.richText).toEqual([
      { text: 'Bold ' },
      { text: 'Unbold', style: { bold: false, textRgb: '3399FF', fontSize: 16 } },
    ]);

    // Tamper with sheet JSON to inject invalid unknown property on richText run
    const reader = new ZipReader(new BlobReader(blob));
    const entries = await reader.getEntries();
    const writer = new ZipWriter(new BlobWriter('application/zip'));
    for (const entry of entries) {
      if (entry.directory || !entry.getData) continue;
      let text = await entry.getData(new TextWriter());
      if (entry.filename.startsWith('sheets/')) {
        const json = JSON.parse(text) as { cells: Record<string, unknown>[] };
        json.cells[0]!.richText = [{ text: 'Bold Unbold', bogus: true }];
        text = JSON.stringify(json);
      }
      await writer.add(entry.filename, new TextReader(text));
    }
    await reader.close();
    const corruptBlob = await writer.close();

    await expect(loadNativePackage(corruptBlob)).rejects.toThrow(PackageException);
  });
});
