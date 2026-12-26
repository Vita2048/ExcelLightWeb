import { describe, expect, it } from 'vitest';
import { BlobReader, BlobWriter, TextReader, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { sortData } from '../../src/application/data-commands';
import {
  clearDataValidation,
  commitValidatedCellEdit,
  setDataValidation,
  updateDataValidationRule,
  validatePendingCellEdit,
} from '../../src/application/data-validation-commands';
import { captureClipboard, clear, fill, pasteBlock } from '../../src/application/editing-commands';
import { changeSheet, editAxis } from '../../src/application/structure-commands';
import { createTable, renameTable } from '../../src/application/table-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { findDataValidationAt } from '../../src/core/data-validation';
import { newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { PackageException } from '../../src/persistence/native/package-exception';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function makeSession(buildCells: (makeId: () => string) => readonly CellDocument[] = () => []) {
  const makeId = makeGuidFactory();
  const base = newWorkbook(makeId);
  const sheet = base.sheets[0]!;
  const doc: WorkbookDocument = {
    ...base,
    sheets: [{ ...sheet, cells: buildCells(makeId) }],
  };
  const session = new WorkbookSession(doc, { makeId });
  return { session, makeId, sheetId: sheet.id };
}

async function patchSheetJsonInPackage(
  pkg: Blob,
  sheetId: string,
  mutate: (sheetObj: Record<string, unknown>) => void,
): Promise<Blob> {
  const reader = new ZipReader(new BlobReader(pkg), { useWebWorkers: false });
  const writer = new ZipWriter(new BlobWriter('application/zip'), { useWebWorkers: false });
  try {
    for await (const entry of reader.getEntriesGenerator()) {
      if (entry.directory) continue;
      const chunks: Uint8Array[] = [];
      await entry.getData(new WritableStream<Uint8Array>({ write(chunk) { chunks.push(chunk); } }));
      const total = chunks.reduce((sum, c) => sum + c.byteLength, 0);
      const buf = new Uint8Array(total);
      let off = 0;
      for (const c of chunks) { buf.set(c, off); off += c.byteLength; }
      if (entry.filename === `sheets/${sheetId}.json`) {
        const parsed = JSON.parse(new TextDecoder().decode(buf)) as Record<string, unknown>;
        mutate(parsed);
        await writer.add(entry.filename, new TextReader(JSON.stringify(parsed, null, 2)));
      } else {
        await writer.add(entry.filename, new TextReader(new TextDecoder().decode(buf)));
      }
    }
  } finally {
    await reader.close();
  }
  return await writer.close();
}

describe('data validation commands, edit enforcement, rewrites & .exlt v1 persistence', () => {
  it('sets, subtracts overlaps, updates matching rules, clears, and supports atomic undo/redo', () => {
    const { session, makeId, sheetId } = makeSession();

    // Set rule on A1:B4
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 1, column: 1, rows: 4, columns: 2 }], {
      type: 'whole', operator: 'between', formula1: '1', formula2: '10',
    }, makeId));
    expect(session.active.sheets[0]!.dataValidations).toHaveLength(1);
    const firstId = session.active.sheets[0]!.dataValidations![0]!.id;

    // Set overlapping rule on A2:A3 -> splits/subtracts prior rule
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 2, column: 1, rows: 2, columns: 1 }], {
      type: 'list', formula1: '"Yes,No"',
    }, makeId));
    expect(session.active.sheets[0]!.dataValidations).toHaveLength(2);
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 2, column: 1 })?.type).toBe('list');
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 1, column: 1 })?.id).toBe(firstId);

    // Add another rule with identical list settings at D1, then update both via applyToMatching
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 1, column: 4, rows: 1, columns: 1 }], {
      type: 'list', formula1: '"Yes,No"',
    }, makeId));
    const listRuleId = findDataValidationAt(session.active.sheets[0]!, { row: 2, column: 1 })!.id;
    session.execute(updateDataValidationRule(session.capture(), sheetId, listRuleId, { formula1: '"Yes,No,Maybe"' }, true));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 2, column: 1 })?.formula1).toBe('"Yes,No,Maybe"');
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 1, column: 4 })?.formula1).toBe('"Yes,No,Maybe"');

    // Clear range D1 only, then undo
    session.execute(clearDataValidation(session.capture(), sheetId, { ranges: [{ row: 1, column: 4, rows: 1, columns: 1 }] }));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 1, column: 4 })).toBeUndefined();
    expect(session.undo()).toBe(true);
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 1, column: 4 })?.formula1).toBe('"Yes,No,Maybe"');

    // Clear entire sheet
    session.execute(clearDataValidation(session.capture(), sheetId, 'sheet'));
    expect(session.active.sheets[0]!.dataValidations).toBeUndefined();
    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.dataValidations).toHaveLength(3);
  });

  it('enforces stop, warning, and information alerts on cell edits', () => {
    const { session, makeId, sheetId } = makeSession();

    // Stop rule on A1
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 1, column: 1, rows: 1, columns: 1 }], {
      type: 'whole', operator: 'between', formula1: '1', formula2: '5', errorStyle: 'stop',
      errorTitle: 'Bad Count', errorMessage: 'Enter 1..5',
    }, makeId));
    // Warning rule on A2
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 2, column: 1, rows: 1, columns: 1 }], {
      type: 'whole', operator: 'between', formula1: '1', formula2: '5', errorStyle: 'warning',
    }, makeId));
    // Information rule on A3 (with showErrorMessage: false on A4)
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 3, column: 1, rows: 1, columns: 1 }], {
      type: 'list', formula1: '"Open,Closed"', errorStyle: 'information',
    }, makeId));
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 4, column: 1, rows: 1, columns: 1 }], {
      type: 'whole', operator: 'equal', formula1: '1', showErrorMessage: false,
    }, makeId));

    // Stop rejects even with confirmWarning: true
    const stopBad = commitValidatedCellEdit(session.capture(), { sheetId, row: 1, column: 1 }, '9', makeId, { confirmWarning: true });
    expect(stopBad.ok).toBe(false);
    if (!stopBad.ok) {
      expect(stopBad.violation.errorStyle).toBe('stop');
      expect(stopBad.violation.title).toBe('Bad Count');
      expect(stopBad.violation.message).toBe('Enter 1..5');
    }
    const stopGood = commitValidatedCellEdit(session.capture(), { sheetId, row: 1, column: 1 }, '3', makeId);
    expect(stopGood.ok).toBe(true);
    if (stopGood.ok) session.execute(stopGood.command);

    // Warning blocks initially, commits when confirmed
    const warnPending = validatePendingCellEdit(session.active, sheetId, { row: 2, column: 1 }, '9');
    expect(warnPending.allowed).toBe(false);
    const warnConfirmed = commitValidatedCellEdit(session.capture(), { sheetId, row: 2, column: 1 }, '9', makeId, { confirmWarning: true });
    expect(warnConfirmed.ok).toBe(true);
    if (warnConfirmed.ok) session.execute(warnConfirmed.command);

    // Information blocks initially, commits when confirmed
    const infoFirst = commitValidatedCellEdit(session.capture(), { sheetId, row: 3, column: 1 }, 'Pending', makeId);
    expect(infoFirst.ok).toBe(false);
    const infoConfirmed = commitValidatedCellEdit(session.capture(), { sheetId, row: 3, column: 1 }, 'Pending', makeId, { confirmWarning: true });
    expect(infoConfirmed.ok).toBe(true);

    // showErrorMessage: false permits entry silently
    const silent = commitValidatedCellEdit(session.capture(), { sheetId, row: 4, column: 1 }, '999', makeId);
    expect(silent.ok).toBe(true);
  });

  it('preserves validations on Clear Contents/Formats, removes on Clear All, and propagates across Paste, Fill, Sort, Sheet, Axis & Table edits', async () => {
    const { session, makeId, sheetId } = makeSession(id => [
      { id: id(), row: 1, column: 1, content: { kind: 'text', value: 'Name' } },
      { id: id(), row: 1, column: 2, content: { kind: 'text', value: 'Score' } },
      { id: id(), row: 2, column: 1, content: { kind: 'text', value: 'B' } },
      { id: id(), row: 2, column: 2, content: { kind: 'number', value: 20 } },
      { id: id(), row: 3, column: 1, content: { kind: 'text', value: 'A' } },
      { id: id(), row: 3, column: 2, content: { kind: 'number', value: 10 } },
    ]);

    session.execute(createTable(session.capture(), {
      id: makeId(),
      name: 'Scores',
      area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 },
      isTable: true,
      design: { style: 'TableStyleMedium2', headerRow: true, totalRow: false },
      headerLabels: ['Name', 'Score'],
    }, true, makeId));
    const tableId = session.active.names[0]!.id;

    // Add validation on B2 (whole) and D1 (list using Scores[Name])
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 2, column: 2, rows: 1, columns: 1 }], {
      type: 'whole', operator: 'between', formula1: '1', formula2: '100',
    }, makeId));
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 1, column: 4, rows: 1, columns: 1 }], {
      type: 'list', formula1: '=Scores[Name]', allowBlank: false, showDropDown: true,
      showInputMessage: true, inputTitle: 'Pick', inputMessage: 'Choose name',
      showErrorMessage: true, errorStyle: 'warning', errorTitle: 'Oops', errorMessage: 'Invalid',
      imeMode: 'off',
    }, makeId));

    // Clear Contents & Clear Formats keep rules; Clear All removes rules
    session.execute(clear(session.capture(), [{ sheetId, row: 2, column: 2, rows: 1, columns: 1 }], 'contents'));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 2, column: 2 })).toBeDefined();
    session.execute(clear(session.capture(), [{ sheetId, row: 2, column: 2, rows: 1, columns: 1 }], 'formats'));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 2, column: 2 })).toBeDefined();

    // Fill down B2 -> B2:B3 extends validation to B3
    session.execute(fill(session.capture(), { sheetId, row: 2, column: 2, rows: 2, columns: 1 }, 'down', makeId));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 3, column: 2 })?.type).toBe('whole');

    // Rename table updates list formula
    session.execute(renameTable(session.capture(), tableId, 'Grades'));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 1, column: 4 })?.formula1).toBe('=Grades[Name]');

    // Copy/Paste D1 -> F1
    const clip = captureClipboard(session.capture(), { sheetId, row: 1, column: 4, rows: 1, columns: 1 }, false);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 6, rows: 1, columns: 1 }, clip, 'all', makeId));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 1, column: 6 })?.formula1).toBe('=Grades[Name]');

    // Clear All on F1 removes it there
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 6, rows: 1, columns: 1 }], 'all'));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 1, column: 6 })).toBeUndefined();

    // Axis insert row shifts D1? D1 is row 1, inserting at row 1 shifts to row 2
    session.execute(editAxis(session.capture(), sheetId, { axis: 'row', start: 1, count: 1, delete: false }));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 2, column: 4 })?.formula1).toBe('=Grades[Name]');
    expect(session.undo()).toBe(true);

    // Sort table rows moves B2/B3 cleanly
    session.execute(sortData(session.capture(), { sheetId, row: 2, column: 1, rows: 2, columns: 2 }, 1, false, true, false));
    expect(findDataValidationAt(session.active.sheets[0]!, { row: 2, column: 2 })?.type).toBe('whole');

    // Sheet copy & rename
    session.execute(changeSheet(session.capture(), sheetId, { kind: 'place', before: '', copy: true }, makeId).command);
    expect(session.active.sheets).toHaveLength(2);
    expect(findDataValidationAt(session.active.sheets[1]!, { row: 1, column: 4 })?.formula1).toBe('=Grades[Name]');
    const copyId = session.active.sheets[1]!.id;
    session.execute(changeSheet(session.capture(), copyId, { kind: 'rename', name: 'Backup' }, makeId).command);
    expect(session.active.sheets[1]!.name).toBe('Backup');

    // .exlt v1 round-trip
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded).toEqual(session.active);

    // Malformed .exlt dataValidations rejection
    const badUnknown = await patchSheetJsonInPackage(saved, sheetId, obj => {
      const list = obj.dataValidations as Record<string, unknown>[];
      list[0]!.unknownField = 123;
    });
    await expect(loadNativePackage(badUnknown)).rejects.toThrow(PackageException);

    const badType = await patchSheetJsonInPackage(saved, sheetId, obj => {
      const list = obj.dataValidations as Record<string, unknown>[];
      list[0]!.type = 'invalidType';
    });
    await expect(loadNativePackage(badType)).rejects.toThrow(PackageException);
  });

  it('stores the raw source value when a list item shown through a custom format is picked', async () => {
    const { resolveValidationListEntries } = await import('../../src/calculation/data-validation');
    const { session, makeId, sheetId } = makeSession(id => [1, 2, 3, 4].map((value, i) => ({
      id: id(), row: i + 1, column: 1, content: { kind: 'number' as const, value }, style: { numberFormat: 'P#' },
    })));
    session.execute(setDataValidation(session.capture(), sheetId, [{ row: 1, column: 3, rows: 1, columns: 1 }],
      { type: 'list', formula1: '=$A$1:$A$4', allowBlank: true, showDropDown: true }, makeId));
    session.execute({ kind: 'set-cells', edits: [{ target: { sheetId, row: 1, column: 3 }, content: { kind: 'blank' },
      style: { numberFormat: 'P#' }, preserveStyle: false }] });
    const basis = session.capture();
    const rule = findDataValidationAt(basis.document.sheets[0]!, { row: 1, column: 3 })!;
    const entries = resolveValidationListEntries(basis.document, sheetId, { row: 1, column: 3 }, rule);
    expect(entries.map(entry => entry.display)).toEqual(['P1', 'P2', 'P3', 'P4']);
    const picked = commitValidatedCellEdit(basis, { sheetId, row: 1, column: 3 }, entries[2]!.raw, makeId);
    expect(picked.ok).toBe(true);
    if (!picked.ok) return;
    session.execute(picked.command);
    const cell = session.active.sheets[0]!.cells.find(item => item.row === 1 && item.column === 3)!;
    expect(cell.content).toEqual({ kind: 'number', value: 3 });
    expect(cell.style?.numberFormat).toBe('P#');
  });
});
