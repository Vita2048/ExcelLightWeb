import { BlobWriter, TextReader, ZipWriter } from '@zip.js/zip.js';
import { describe, expect, it } from 'vitest';
import { removeDuplicates, sortData } from '../../src/application/data-commands';
import { captureClipboard, clear, pasteBlock } from '../../src/application/editing-commands';
import { removeHyperlinks, setHyperlink, setHyperlinksRange } from '../../src/application/hyperlink-commands';
import { changeSheet, editAxis } from '../../src/application/structure-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import {
  defaultHyperlinkTextRgb,
  findHyperlinkAt,
  formatEmailTarget,
  formatInternalLocation,
  isValidHyperlinkTarget,
  parseEmailTarget,
  parseInternalLocation,
} from '../../src/core/hyperlink';
import { DocumentError, findCell, newWorkbook } from '../../src/core/workbook';
import { loadNativePackage, PackageException, saveNativePackage } from '../../src/persistence/native';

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

describe('hyperlink commands, URI validation, reference rewrites, and native .exlt persistence', () => {
  it('validates safe URI schemes and rejects unsafe schemes', () => {
    expect(isValidHyperlinkTarget('https://example.com/path?a=1#hash')).toBe(true);
    expect(isValidHyperlinkTarget('http://localhost:8080')).toBe(true);
    expect(isValidHyperlinkTarget('mailto:alice@example.com?subject=Hello%20World')).toBe(true);

    expect(isValidHyperlinkTarget('javascript:alert(1)')).toBe(false);
    expect(isValidHyperlinkTarget('JAVASCRIPT:alert(1)')).toBe(false);
    expect(isValidHyperlinkTarget('data:text/html,<script>alert(1)</script>')).toBe(false);
    expect(isValidHyperlinkTarget('vbscript:msgbox(1)')).toBe(false);
    expect(isValidHyperlinkTarget('file:///C:/Windows/System32/calc.exe')).toBe(false);
    expect(isValidHyperlinkTarget('blob:https://example.com/123')).toBe(false);
    expect(isValidHyperlinkTarget('https://')).toBe(false);
    expect(isValidHyperlinkTarget('example.com')).toBe(false);

    const formatted = formatEmailTarget('mailto:bob@example.com', 'Status Update');
    expect(formatted).toBe('mailto:bob@example.com?subject=Status%20Update');
    expect(parseEmailTarget(formatted)).toEqual({ email: 'bob@example.com', subject: 'Status Update' });
  });

  it('inserts, edits, removes, and undoes/redoes hyperlinks atomically while preserving formulas', () => {
    const { session, sheetId } = makeSession();

    // Blank cell gets fallback display text and default dark-mode link styling
    session.execute(setHyperlink(session.capture(), sheetId, { row: 1, column: 1 }, {
      target: 'https://example.com',
      tooltip: 'Visit Example',
      displayText: 'Example Site',
    }));
    const a1 = findCell(session.active.sheets[0]!, { row: 1, column: 1 });
    expect(a1?.content).toEqual({ kind: 'text', value: 'Example Site' });
    expect(a1?.style).toEqual({ underline: true, textRgb: defaultHyperlinkTextRgb });
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 1, column: 1 })).toEqual({
      row: 1,
      column: 1,
      target: 'https://example.com',
      tooltip: 'Visit Example',
    });

    // Rejects unsafe scheme without mutating session
    expect(() => setHyperlink(session.capture(), sheetId, { row: 2, column: 1 }, {
      target: 'javascript:alert(1)',
    })).toThrow(DocumentError);
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 2, column: 1 })).toBeUndefined();

    // Formula cell preserves formula when displayText is omitted
    session.execute({
      kind: 'set-cells',
      edits: [{ target: { sheetId, row: 2, column: 1 }, content: { kind: 'formula', source: '=1+1' } }],
    });
    session.execute(setHyperlink(session.capture(), sheetId, { row: 2, column: 1 }, {
      location: 'Sheet1!C5',
    }));
    const a2 = findCell(session.active.sheets[0]!, { row: 2, column: 1 });
    expect(a2?.content).toEqual({ kind: 'formula', source: '=1+1' });
    expect(a2?.style).toEqual({ underline: true, textRgb: defaultHyperlinkTextRgb });

    // Remove link strips default hyperlink style and removes link metadata
    session.execute(removeHyperlinks(session.capture(), sheetId, [{ row: 1, column: 1, rows: 1, columns: 1 }], { clearStyle: true })!);
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 1, column: 1 })).toBeUndefined();
    const a1Cleared = findCell(session.active.sheets[0]!, { row: 1, column: 1 });
    expect(a1Cleared?.content).toEqual({ kind: 'text', value: 'Example Site' });
    expect(a1Cleared?.style).toBeUndefined();

    expect(session.undo()).toBe(true);
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 1, column: 1 })?.target).toBe('https://example.com');
    expect(session.redo()).toBe(true);
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 1, column: 1 })).toBeUndefined();
  });

  it('applies Clear Contents, Clear Formats, Clear Hyperlinks, Clear All, and Copy/Cut/Paste tiling', () => {
    const { session, makeId, sheetId } = makeSession();

    session.execute(setHyperlinksRange(session.capture(), sheetId, [{ row: 1, column: 1, rows: 1, columns: 2 }], {
      target: 'https://example.com/a',
      displayText: 'Docs',
    }));

    // Clear Contents preserves hyperlink and style
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 1, rows: 1, columns: 1 }], 'contents'));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 1 })?.content).toEqual({ kind: 'blank' });
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 1, column: 1 })?.target).toBe('https://example.com/a');

    // Clear Formats clears visual link style into {} override while keeping hyperlink active
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 2, rows: 1, columns: 1 }], 'formats'));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 2 })?.style).toEqual({});
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 1, column: 2 })?.target).toBe('https://example.com/a');

    // Clear Hyperlinks removes hyperlink metadata while keeping formatting/content
    session.execute(setHyperlink(session.capture(), sheetId, { row: 2, column: 1 }, {
      target: 'https://example.com/b',
      displayText: 'KeepFormat',
    }));
    session.execute(clear(session.capture(), [{ sheetId, row: 2, column: 1, rows: 1, columns: 1 }], 'hyperlinks'));
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 2, column: 1 })).toBeUndefined();
    expect(findCell(session.active.sheets[0]!, { row: 2, column: 1 })?.style).toEqual({
      underline: true,
      textRgb: defaultHyperlinkTextRgb,
    });

    // Copy + tiled Paste duplicates hyperlinks
    const copied = captureClipboard(session.capture(), { sheetId, row: 1, column: 2, rows: 1, columns: 1 }, false);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 4, column: 1, rows: 2, columns: 1 }, copied, 'all', makeId));
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 4, column: 1 })?.target).toBe('https://example.com/a');
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 5, column: 1 })?.target).toBe('https://example.com/a');

    // Cut + Paste moves hyperlink
    const cut = captureClipboard(session.capture(), { sheetId, row: 4, column: 1, rows: 1, columns: 1 }, true);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 6, column: 3, rows: 1, columns: 1 }, cut, 'all', makeId));
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 4, column: 1 })).toBeUndefined();
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 6, column: 3 })?.target).toBe('https://example.com/a');

    // Clear All removes hyperlink, content, and formatting
    session.execute(clear(session.capture(), [{ sheetId, row: 6, column: 3, rows: 1, columns: 1 }], 'all'));
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 6, column: 3 })).toBeUndefined();
    expect(findCell(session.active.sheets[0]!, { row: 6, column: 3 })).toBeUndefined();
  });

  it('rewrites coordinates and internal locations on axis edits, sheet rename/copy/delete, sort, and Remove Duplicates', () => {
    const { session, makeId, sheetId } = makeSession();
    const added = changeSheet(session.capture(), sheetId, { kind: 'add', after: true }, makeId);
    session.execute(added.command);
    const sheet2Id = added.active;

    session.execute(setHyperlink(session.capture(), sheetId, { row: 3, column: 2 }, {
      location: 'Sheet2!B4',
      displayText: 'Jump',
    }));
    session.execute(setHyperlink(session.capture(), sheet2Id, { row: 4, column: 2 }, {
      location: 'Sheet2!B4',
      displayText: 'Self',
    }));

    // Insert row above row 4 on Sheet2 -> shifts Sheet2 B4 -> B5 and updates Sheet1's location reference
    session.execute(editAxis(session.capture(), sheet2Id, { axis: 'row', start: 2, count: 1, delete: false }));
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 3, column: 2 })?.location).toBe('Sheet2!B5');
    expect(findHyperlinkAt(session.active.sheets[1]!, { row: 5, column: 2 })?.location).toBe('Sheet2!B5');

    // Rename Sheet2 -> 'Order Summary' (requires quoting)
    const renamed = changeSheet(session.capture(), sheet2Id, { kind: 'rename', name: 'Order Summary' }, makeId);
    session.execute(renamed.command);
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 3, column: 2 })?.location).toBe("'Order Summary'!B5");

    const parsed = parseInternalLocation(session.active, sheetId, "'Order Summary'!B5");
    expect(parsed).toEqual({
      sheetId: sheet2Id,
      extent: { row: 5, column: 2, rows: 1, columns: 1 },
    });

    // Copy Sheet2 preserves hyperlinks and updates self-sheet location
    const copied = changeSheet(session.capture(), sheet2Id, { kind: 'place', before: '', copy: true }, makeId);
    session.execute(copied.command);
    const copySheet = session.active.sheets.find(s => s.id === copied.active)!;
    expect(findHyperlinkAt(copySheet, { row: 5, column: 2 })?.location).toBe(formatInternalLocation(copySheet.name, 'B5'));

    // Sort and Remove Duplicates remap hyperlinks on Sheet1
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 10, column: 1 }, content: { kind: 'number', value: 20 } },
        { target: { sheetId, row: 11, column: 1 }, content: { kind: 'number', value: 10 } },
        { target: { sheetId, row: 12, column: 1 }, content: { kind: 'number', value: 10 } },
      ],
    });
    session.execute(setHyperlink(session.capture(), sheetId, { row: 10, column: 1 }, { target: 'https://twenty.example' }));
    session.execute(setHyperlink(session.capture(), sheetId, { row: 11, column: 1 }, { target: 'https://ten.example' }));
    session.execute(sortData(session.capture(), { sheetId, row: 10, column: 1, rows: 3, columns: 1 }, 1, false, true, false));
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 10, column: 1 })?.target).toBe('https://ten.example');
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 12, column: 1 })?.target).toBe('https://twenty.example');

    const dedup = removeDuplicates(session.capture(), { sheetId, row: 10, column: 1, rows: 3, columns: 1 }, [1], false);
    if (dedup.command) session.execute(dedup.command);
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 10, column: 1 })?.target).toBe('https://ten.example');
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 11, column: 1 })?.target).toBe('https://twenty.example');
  });

  it('round-trips hyperlinks in native .exlt v1 and rejects hostile schemes on load', async () => {
    const { session, sheetId } = makeSession();
    session.execute(setHyperlink(session.capture(), sheetId, { row: 1, column: 1 }, {
      target: 'https://example.com',
      tooltip: 'Home',
      displayText: 'Home',
    }));
    session.execute(setHyperlink(session.capture(), sheetId, { row: 2, column: 1 }, {
      location: 'Sheet1!D10',
      displayText: 'Jump',
    }));

    const blob = await saveNativePackage(session.active);
    const reloaded = await loadNativePackage(blob);
    expect(reloaded.sheets[0]!.hyperlinks).toEqual(session.active.sheets[0]!.hyperlinks);

    // Build a hostile .exlt with javascript: URI and verify loadNativePackage rejects it
    const writer = new ZipWriter(new BlobWriter('application/octet-stream'), { useWebWorkers: false });
    await writer.add('manifest.json', new TextReader(JSON.stringify({ formatVersion: 1, application: 'ExcelLight' })));
    await writer.add('workbook.json', new TextReader(JSON.stringify({
      workbookId: session.active.id,
      dateSystem: '1900',
      sheets: [{ sheetId, name: 'Sheet1' }],
      names: [],
    })));
    await writer.add(`sheets/${sheetId}.json`, new TextReader(JSON.stringify({
      sheetId,
      name: 'Sheet1',
      cells: [],
      rows: [],
      columns: [],
      merges: [],
      freeze: { rows: 0, columns: 0 },
      hyperlinks: [{ row: 1, column: 1, target: 'javascript:alert(1)' }],
    })));
    const badBlob = await writer.close();
    await expect(loadNativePackage(badBlob)).rejects.toThrow(PackageException);
  });

  it('updates default cell display text when editing a hyperlink target, while preserving custom text', () => {
    const { session, sheetId } = makeSession();

    // Cell D1 created without custom display text gets the link target as cell value
    session.execute(setHyperlink(session.capture(), sheetId, { row: 1, column: 4 }, {
      target: 'https://old.example.com',
    }));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 4 })?.content).toEqual({
      kind: 'text',
      value: 'https://old.example.com',
    });

    // Editing target without displayText updates cell value from old target to new target
    session.execute(setHyperlink(session.capture(), sheetId, { row: 1, column: 4 }, {
      target: 'https://new.example.com',
    }));
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 1, column: 4 })?.target).toBe('https://new.example.com');
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 4 })?.content).toEqual({
      kind: 'text',
      value: 'https://new.example.com',
    });

    // Editing and passing empty displayText falls back to the new target/location
    session.execute(setHyperlink(session.capture(), sheetId, { row: 1, column: 4 }, {
      target: 'mailto:alice@example.com?subject=Hi',
      displayText: '',
    }));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 4 })?.content).toEqual({
      kind: 'text',
      value: 'mailto:alice@example.com?subject=Hi',
    });

    // Cell E1 with custom text preserves custom text when link target is edited without displayText
    session.execute(setHyperlink(session.capture(), sheetId, { row: 1, column: 5 }, {
      target: 'https://custom-one.example',
      displayText: 'Custom Label',
    }));
    session.execute(setHyperlink(session.capture(), sheetId, { row: 1, column: 5 }, {
      target: 'https://custom-two.example',
    }));
    expect(findHyperlinkAt(session.active.sheets[0]!, { row: 1, column: 5 })?.target).toBe('https://custom-two.example');
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 5 })?.content).toEqual({
      kind: 'text',
      value: 'Custom Label',
    });

    // Range edit updates default-text cell (D1) while keeping custom-text cell (E1)
    session.execute(setHyperlinksRange(session.capture(), sheetId, [{ row: 1, column: 4, rows: 1, columns: 2 }], {
      location: 'Sheet1!Z9',
    }));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 4 })?.content).toEqual({
      kind: 'text',
      value: 'Sheet1!Z9',
    });
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 5 })?.content).toEqual({
      kind: 'text',
      value: 'Custom Label',
    });
  });
});
