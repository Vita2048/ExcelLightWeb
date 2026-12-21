import { describe, expect, it } from 'vitest';
import { proposeMerge } from '../../src/application/alignment-commands';
import { setCellComment } from '../../src/application/comment-commands';
import { updateChart, deleteChart } from '../../src/application/chart-commands';
import { setFilter, sortDataMulti } from '../../src/application/data-commands';
import { insertShape, deleteDrawing } from '../../src/application/drawing-commands';
import { commitValidatedCellEdit } from '../../src/application/data-validation-commands';
import { clear, fill } from '../../src/application/editing-commands';
import { setHyperlink } from '../../src/application/hyperlink-commands';
import {
  addProtectedRange,
  deleteProtectedRange,
  protectSheet,
  protectWorkbook,
  querySelectionProtection,
  setProtectedRanges,
  unprotectSheet,
  unprotectWorkbook,
  updateProtectedRange,
} from '../../src/application/protection-commands';
import { changeDimensions, changeSheet, editAxis } from '../../src/application/structure-commands';
import { formatStyles } from '../../src/application/style-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { defaultSheetProtectionOptions } from '../../src/core/protection';
import { newWorkbook } from '../../src/core/workbook';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';

let idCounter = 1;
const makeId = () => `10000000-0000-4000-8000-${String(idCounter++).padStart(12, '0')}`;

describe('protection commands and enforcement', () => {
  it('protects and unprotects sheets with optional password and supports atomic undo/redo', () => {
    const session = new WorkbookSession(newWorkbook(makeId), { makeId });
    const sheetId = session.active.sheets[0]!.id;

    session.execute(protectSheet(session.capture(), sheetId, { selectLockedCells: true, selectUnlockedCells: true }, 'abc'));
    expect(session.active.sheets[0]!.protection?.enabled).toBe(true);
    expect(session.active.sheets[0]!.protection?.password?.algorithm).toBe('SHA-512');

    expect(() => unprotectSheet(session.capture(), sheetId, 'wrong')).toThrow(/password/i);
    expect(() => unprotectSheet(session.capture(), sheetId, '')).toThrow(/password/i);

    session.execute(unprotectSheet(session.capture(), sheetId, 'abc'));
    expect(session.active.sheets[0]!.protection).toBeUndefined();

    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.protection?.enabled).toBe(true);
    expect(session.redo()).toBe(true);
    expect(session.active.sheets[0]!.protection).toBeUndefined();
  });

  it('protects and unprotects workbook structure and blocks sheet operations', () => {
    const session = new WorkbookSession(newWorkbook(makeId), { makeId });
    const sheetId = session.active.sheets[0]!.id;

    session.execute(protectWorkbook(session.capture(), 'bookpw'));
    expect(session.active.protection?.lockStructure).toBe(true);
    expect(session.isDirty).toBe(true);

    expect(() => changeSheet(session.capture(), sheetId, { kind: 'add', after: true }, makeId)).toThrow(/protected/i);
    expect(() => changeSheet(session.capture(), sheetId, { kind: 'rename', name: 'Renamed' }, makeId)).toThrow(/protected/i);
    expect(() => unprotectWorkbook(session.capture(), 'bad')).toThrow(/password/i);

    session.execute(unprotectWorkbook(session.capture(), 'bookpw'));
    expect(session.active.protection).toBeUndefined();
    const added = changeSheet(session.capture(), sheetId, { kind: 'add', after: true }, makeId);
    expect(added.command.label).toBe('Insert Sheet');
  });

  it('enforces locked cells and granular permissions across commands', () => {
    const session = new WorkbookSession(newWorkbook(makeId), { makeId });
    const sheetId = session.active.sheets[0]!.id;

    // Unlock B2 and hide formula on C2 before protecting.
    session.execute(formatStyles(session.capture(), [{ sheetId, row: 2, column: 2, rows: 1, columns: 1 }], {}, undefined, {}, {}, { locked: false }));
    session.execute(formatStyles(session.capture(), [{ sheetId, row: 2, column: 3, rows: 1, columns: 1 }], {}, undefined, {}, {}, { hidden: true }));

    expect(querySelectionProtection(session.active.sheets[0]!, [{ sheetId, row: 2, column: 2, rows: 1, columns: 1 }]))
      .toEqual({ locked: false, hidden: false });
    expect(querySelectionProtection(session.active.sheets[0]!, [{ sheetId, row: 2, column: 2, rows: 1, columns: 2 }]))
      .toEqual({ locked: 'mixed', hidden: 'mixed' });

    // Protect with default permissions (all false except select).
    session.execute(protectSheet(session.capture(), sheetId, defaultSheetProtectionOptions()));

    // Locked cell A1 cannot be edited, cleared, filled, or merged.
    expect(() => commitValidatedCellEdit(session.capture(), { sheetId, row: 1, column: 1 }, 'hello', makeId)).toThrow(/protected/i);
    expect(() => clear(session.capture(), [{ sheetId, row: 1, column: 1, rows: 1, columns: 1 }], 'contents')).toThrow(/protected/i);
    expect(() => fill(session.capture(), { sheetId, row: 1, column: 1, rows: 2, columns: 1 }, 'down', makeId)).toThrow(/protected/i);
    expect(() => proposeMerge(session.capture(), { sheetId, row: 1, column: 1, rows: 1, columns: 2 }, 'cells', makeId)).toThrow(/protected/i);

    // Unlocked cell B2 CAN be edited.
    const edit = commitValidatedCellEdit(session.capture(), { sheetId, row: 2, column: 2 }, '42', makeId);
    expect(edit.ok).toBe(true);
    if (edit.ok) session.execute(edit.command);

    // Disallowed permissions are rejected.
    expect(() => formatStyles(session.capture(), [{ sheetId, row: 2, column: 2, rows: 1, columns: 1 }], { bold: true })).toThrow(/protected/i);
    expect(() => editAxis(session.capture(), sheetId, { axis: 'row', start: 2, count: 1, delete: false })).toThrow(/protected/i);
    expect(() => changeDimensions(session.capture(), sheetId, 'column', [{ index: 1, size: 120 }])).toThrow(/protected/i);
    expect(() => setFilter(session.capture(), sheetId, { row: 1, column: 1, rows: 3, columns: 2, criteria: [] })).toThrow(/protected/i);
    expect(() => sortDataMulti(session.capture(), { sheetId, row: 1, column: 1, rows: 3, columns: 2 }, [{ column: 1, on: 'values', ascending: true }], false, false)).toThrow(/protected/i);
    expect(() => setHyperlink(session.capture(), sheetId, { row: 2, column: 2 }, { target: 'https://example.com' })).toThrow(/protected/i);
    expect(() => setCellComment(session.capture(), sheetId, { row: 2, column: 2 }, { author: 'Test', text: 'Note' })).toThrow(/protected/i);
  });

  it('round-trips WorkbookProtection, SheetProtection, and cell locked/hidden flags in .exlt v1', async () => {
    const session = new WorkbookSession(newWorkbook(makeId), { makeId });
    const sheetId = session.active.sheets[0]!.id;

    session.execute(formatStyles(session.capture(), [{ sheetId, row: 2, column: 2, rows: 1, columns: 1 }], {}, undefined, {}, {}, { locked: false, hidden: true }));
    session.execute(protectSheet(
      session.capture(),
      sheetId,
      { ...defaultSheetProtectionOptions(), formatCells: true, autoFilter: true, sort: true },
      'sheet-secret',
    ));
    session.execute(protectWorkbook(session.capture(), 'book-secret'));

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);

    expect(loaded.protection?.lockStructure).toBe(true);
    expect(loaded.protection?.password?.algorithm).toBe('SHA-512');
    expect(loaded.sheets[0]!.protection?.enabled).toBe(true);
    expect(loaded.sheets[0]!.protection?.formatCells).toBe(true);
    expect(loaded.sheets[0]!.protection?.autoFilter).toBe(true);
    expect(loaded.sheets[0]!.protection?.sort).toBe(true);
    expect(loaded.sheets[0]!.protection?.deleteRows).toBe(false);
    const cellB2 = loaded.sheets[0]!.cells.find(c => c.row === 2 && c.column === 2);
    expect(cellB2?.style?.locked).toBe(false);
    expect(cellB2?.style?.hidden).toBe(true);
  });

  it('preserves formula spill ownership and cached values when toggling protection flags on spilled cells', () => {
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const anchorId = makeId();
    const withSpill = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        cells: [
          {
            id: anchorId,
            row: 1,
            column: 1,
            content: { kind: 'formula' as const, source: '=TAKE(A1:B3, 2)' },
            cache: { kind: 'number' as const, value: 10 },
            spillExtent: { rows: 2, columns: 2 },
          },
          {
            id: makeId(),
            row: 1,
            column: 2,
            content: { kind: 'blank' as const },
            spillOwner: anchorId,
            spillKind: 'formula' as const,
            cache: { kind: 'number' as const, value: 20 },
          },
          {
            id: makeId(),
            row: 2,
            column: 1,
            content: { kind: 'blank' as const },
            spillOwner: anchorId,
            spillKind: 'formula' as const,
            cache: { kind: 'number' as const, value: 30 },
          },
          {
            id: makeId(),
            row: 2,
            column: 2,
            content: { kind: 'blank' as const },
            spillOwner: anchorId,
            spillKind: 'formula' as const,
            cache: { kind: 'number' as const, value: 40 },
          },
        ],
      }],
    };
    const session = new WorkbookSession(withSpill, { makeId });

    // Apply hidden=true + locked=true to spilled column B1:B2
    session.execute(formatStyles(
      session.capture(),
      [{ sheetId, row: 1, column: 2, rows: 2, columns: 1 }],
      {},
      undefined,
      {},
      {},
      { locked: true, hidden: true },
    ));

    const b1 = session.active.sheets[0]!.cells.find(c => c.row === 1 && c.column === 2);
    const b2 = session.active.sheets[0]!.cells.find(c => c.row === 2 && c.column === 2);
    expect(b1?.spillOwner).toBe(anchorId);
    expect(b1?.spillKind).toBe('formula');
    expect(b1?.cache).toEqual({ kind: 'number', value: 20 });
    expect(b1?.style?.hidden).toBe(true);
    expect(b2?.spillOwner).toBe(anchorId);
    expect(b2?.cache).toEqual({ kind: 'number', value: 40 });
    expect(b2?.style?.hidden).toBe(true);

    // Clearing hidden back to false must still keep the spilled child cells and caches intact.
    session.execute(formatStyles(
      session.capture(),
      [{ sheetId, row: 1, column: 2, rows: 2, columns: 1 }],
      {},
      undefined,
      {},
      {},
      { hidden: false },
    ));
    const b1After = session.active.sheets[0]!.cells.find(c => c.row === 1 && c.column === 2);
    expect(b1After?.spillOwner).toBe(anchorId);
    expect(b1After?.cache).toEqual({ kind: 'number', value: 20 });
    expect(b1After?.style).toBeUndefined();
  });

  it('allows editing a formula spill child (detaching spillOwner) while keeping Python spill children read-only', () => {
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const formulaAnchorId = makeId();
    const pyAnchorId = makeId();
    const session = new WorkbookSession({
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        cells: [
          {
            id: formulaAnchorId,
            row: 1,
            column: 1,
            content: { kind: 'formula', source: '=SEQUENCE(2,1)' },
            cache: { kind: 'number', value: 1 },
            spillExtent: { rows: 2, columns: 1 },
          },
          {
            id: makeId(),
            row: 2,
            column: 1,
            content: { kind: 'blank' },
            spillOwner: formulaAnchorId,
            spillKind: 'formula',
            cache: { kind: 'number', value: 2 },
          },
          {
            id: pyAnchorId,
            row: 1,
            column: 3,
            content: {
              kind: 'python',
              blockId: pyAnchorId,
              source: '1',
              block: {
                id: pyAnchorId,
                source: '1',
                bindings: [],
                hasResult: true,
                spillActive: true,
                lastValue: { kind: 'text', value: 'py-anchor' },
                lastTable: {
                  rows: 2,
                  columns: 1,
                  cells: [{ kind: 'text', value: 'py-anchor' }, { kind: 'text', value: 'py-child' }],
                  notices: [],
                },
              },
            },
          },
          {
            id: makeId(),
            row: 2,
            column: 3,
            content: { kind: 'text', value: 'py-child' },
            spillOwner: pyAnchorId,
            spillKind: 'python',
          },
        ],
      }],
    }, { makeId });

    // Editing a formula spill child succeeds and detaches spillOwner/spillKind.
    session.execute({
      kind: 'set-cells',
      label: 'Edit spill child',
      edits: [{ target: { sheetId, row: 2, column: 1 }, content: { kind: 'number', value: 99 } }],
    });
    const edited = session.active.sheets[0]!.cells.find(c => c.row === 2 && c.column === 1);
    expect(edited?.content).toEqual({ kind: 'number', value: 99 });
    expect(edited?.spillOwner).toBeUndefined();
    expect(edited?.spillKind).toBeUndefined();

    // Python spill child remains read-only.
    expect(() => session.execute({
      kind: 'set-cells',
      label: 'Edit python child',
      edits: [{ target: { sheetId, row: 2, column: 3 }, content: { kind: 'number', value: 7 } }],
    })).toThrow(/Python anchor/i);
  });

  it('enforces exact Excel Use AutoFilter semantics and blocks all drawing/chart mutations when objects=false', () => {
    const session = new WorkbookSession(newWorkbook(makeId), { makeId });
    const sheetId = session.active.sheets[0]!.id;
    const filter = { row: 1, column: 1, rows: 3, columns: 2, criteria: [] };

    // Protect with autoFilter: true and NO existing filter -> turning filter ON is blocked!
    session.execute(protectSheet(session.capture(), sheetId, { ...defaultSheetProtectionOptions(), autoFilter: true, objects: false }));
    expect(() => setFilter(session.capture(), sheetId, filter)).toThrow(/protected/i);

    // Unprotect, enable filter, then re-protect with autoFilter: true -> updating criteria works, removing filter is blocked!
    session.execute(unprotectSheet(session.capture(), sheetId));
    session.execute(setFilter(session.capture(), sheetId, filter));
    session.execute(protectSheet(session.capture(), sheetId, { ...defaultSheetProtectionOptions(), autoFilter: true, objects: false }));
    expect(() => setFilter(session.capture(), sheetId, null)).toThrow(/protected/i);
    const updatedFilter = setFilter(session.capture(), sheetId, { ...filter, criteria: [{ column: 1, allowed: ['A'] }] });
    expect(updatedFilter.label).toBe('Filter');

    // Objects permission false blocks inserting shapes/drawings
    expect(() => insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 1, column: 1, offsetX: 0, offsetY: 0, width: 100, height: 60 },
    }, makeId)).toThrow(/protected/i);

    // Unprotect, insert a shape, re-protect with objects: false -> deleting/updating blocked!
    session.execute(unprotectSheet(session.capture(), sheetId));
    const shapeCmd = insertShape(session.capture(), {
      preset: 'rect',
      placement: { sheetId, row: 1, column: 1, offsetX: 0, offsetY: 0, width: 100, height: 60 },
    }, makeId);
    session.execute(shapeCmd);
    const shapeId = session.active.drawings![0]!.id;
    session.execute(protectSheet(session.capture(), sheetId, { ...defaultSheetProtectionOptions(), objects: false }));
    expect(() => deleteDrawing(session.capture(), shapeId)).toThrow(/protected/i);
    expect(() => updateChart(session.capture(), 'missing-chart', { name: 'X' })).toThrow();
    expect(() => deleteChart(session.capture(), 'missing-chart')).toThrow();
  });

  it('manages Allow Edit Ranges, session unlock state, edit gating, and .exlt v1 round-trip', async () => {
    const session = new WorkbookSession(newWorkbook(makeId), { makeId });
    const sheetId = session.active.sheets[0]!.id;
    const salt = new Uint8Array(16).fill(11);

    // Add passwordless and password-protected ranges
    session.execute(addProtectedRange(
      session.capture(),
      sheetId,
      { title: 'Open', sqref: [{ row: 1, column: 1, rows: 2, columns: 1 }] },
      makeId,
    ));
    session.execute(addProtectedRange(
      session.capture(),
      sheetId,
      { title: 'Secret', sqref: [{ row: 1, column: 2, rows: 2, columns: 1 }], password: 'pw!' },
      makeId,
      salt,
    ));
    const secretId = session.active.sheets[0]!.protectedRanges![1]!.id;
    expect(session.active.sheets[0]!.protectedRanges).toHaveLength(2);

    // Update range title and password
    session.execute(updateProtectedRange(
      session.capture(),
      sheetId,
      secretId,
      { title: 'SecretArea' },
    ));
    expect(session.active.sheets[0]!.protectedRanges![1]!.title).toBe('SecretArea');

    // Protect sheet -> modifying protectedRanges is now blocked
    session.execute(protectSheet(session.capture(), sheetId, defaultSheetProtectionOptions()));
    expect(() => addProtectedRange(
      session.capture(),
      sheetId,
      { title: 'Blocked', sqref: [{ row: 3, column: 1, rows: 1, columns: 1 }] },
      makeId,
    )).toThrow(/protected/i);
    expect(() => deleteProtectedRange(session.capture(), sheetId, secretId)).toThrow(/protected/i);
    expect(() => setProtectedRanges(session.capture(), sheetId, [])).toThrow(/protected/i);

    // Passwordless range is immediately editable
    expect(() => commitValidatedCellEdit(
      session.capture(),
      { sheetId, row: 1, column: 1 },
      'ok',
      makeId,
    )).not.toThrow();

    // Password-protected range rejects before unlock
    expect(() => commitValidatedCellEdit(
      session.capture(),
      { sheetId, row: 1, column: 2 },
      'nope',
      makeId,
    )).toThrow(/protected/i);

    // Unlocking is session-scoped: does NOT advance authoredRevision, undoCount, or dirty
    const beforeUnlock = session.capture();
    const beforeUndo = session.undoCount;
    const beforeDirty = session.isDirty;
    expect(() => session.unlockProtectedRange(sheetId, secretId, 'wrong')).toThrow(/not correct/i);
    expect(session.unlockProtectedRange(sheetId, secretId, 'pw!')).toBe(true);
    const afterUnlock = session.capture();
    expect(afterUnlock.authoredRevision).toBe(beforeUnlock.authoredRevision);
    expect(session.undoCount).toBe(beforeUndo);
    expect(session.isDirty).toBe(beforeDirty);

    // Password-unlocked range now accepts edits
    expect(() => commitValidatedCellEdit(
      afterUnlock,
      { sheetId, row: 1, column: 2 },
      'unlocked',
      makeId,
    )).not.toThrow();

    // Locked cell outside all Allow Edit Ranges remains blocked
    expect(() => commitValidatedCellEdit(
      afterUnlock,
      { sheetId, row: 1, column: 3 },
      'blocked',
      makeId,
    )).toThrow(/protected/i);

    // .exlt v1 persistence preserves protectedRanges losslessly
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.sheets[0]!.protectedRanges).toHaveLength(2);
    expect(loaded.sheets[0]!.protectedRanges![0]!.title).toBe('Open');
    expect(loaded.sheets[0]!.protectedRanges![1]!.title).toBe('SecretArea');
    expect(loaded.sheets[0]!.protectedRanges![1]!.password?.algorithm).toBe('SHA-512');

    // Unprotecting clears session unlocks
    session.execute(unprotectSheet(session.capture(), sheetId));
    expect(session.isProtectedRangeUnlocked(sheetId, secretId)).toBe(false);
    session.execute(deleteProtectedRange(session.capture(), sheetId, secretId));
    expect(session.active.sheets[0]!.protectedRanges).toHaveLength(1);
    session.undo();
    expect(session.active.sheets[0]!.protectedRanges).toHaveLength(2);
  });
});
