import { describe, expect, it } from 'vitest';
import { WorkbookSession } from '../../src/application/workbook-session';
import { captureClipboard, commitCseArrayFormula, parseEntry, pasteBlock } from '../../src/application/editing-commands';
import { applyGoalSeek, clearDataTable, createDataTable, validateGoalSeekInputs } from '../../src/application/what-if-commands';
import { calculateNative } from '../../src/calculation/native-calculator';
import { DATA_TABLE_INVALID_INPUT_MESSAGE, DATA_TABLE_PARTIAL_EDIT_MESSAGE } from '../../src/core/what-if';
import { applyFormulaSpillUpdates } from '../../src/core/python-spills';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native';
import { newWorkbook } from '../../src/core/workbook';
import { editAxis } from '../../src/application/structure-commands';
import { defaultSheetProtectionOptions } from '../../src/core/protection';

function makeSession() {
  const makeId = () => crypto.randomUUID();
  const session = new WorkbookSession(newWorkbook(makeId), { makeId });
  return { session, makeId };
}

function seedTwoVarTable(session: WorkbookSession) {
  const sheetId = session.active.sheets[0]!.id;
  session.execute({
    kind: 'set-cells',
    label: 'Seed',
    edits: [
      { target: { sheetId, row: 1, column: 4 }, content: { kind: 'number', value: 1 } }, // D1
      { target: { sheetId, row: 1, column: 5 }, content: { kind: 'number', value: 1 } }, // E1
      { target: { sheetId, row: 3, column: 1 }, content: { kind: 'formula', source: '=D1*E1' } }, // A3
      { target: { sheetId, row: 3, column: 2 }, content: { kind: 'number', value: 2 } }, // B3
      { target: { sheetId, row: 3, column: 3 }, content: { kind: 'number', value: 3 } }, // C3
      { target: { sheetId, row: 4, column: 1 }, content: { kind: 'number', value: 4 } }, // A4
      { target: { sheetId, row: 5, column: 1 }, content: { kind: 'number', value: 5 } }, // A5
    ],
  });
  return sheetId;
}

describe('What-If Data Table commands and persistence', () => {
  it('creates, calculates, undoes, redoes, and clears a data table', () => {
    const { session, makeId } = makeSession();
    const sheetId = seedTwoVarTable(session);

    const cmd = createDataTable(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 3 }, 'D1', '$E$1');
    expect(session.execute(cmd).changed).toBe(true);

    const anchor = session.active.sheets[0]!.cells.find(c => c.row === 4 && c.column === 2);
    expect(anchor?.content).toEqual({
      kind: 'formula',
      source: '=TABLE(D1,E1)',
      arrayExtent: { rows: 2, columns: 2 },
    });

    const calc = calculateNative(session.active);
    const updated = applyFormulaSpillUpdates(session.active, calc.updates, makeId);
    const valAt = (row: number, col: number) => {
      const cell = updated.sheets[0]!.cells.find(c => c.row === row && c.column === col);
      return cell?.cache ?? cell?.content;
    };
    expect(valAt(4, 2)).toEqual({ kind: 'number', value: 8 });
    expect(valAt(5, 3)).toEqual({ kind: 'number', value: 15 });

    // Undo / redo
    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.cells.find(c => c.row === 4 && c.column === 2)).toBeUndefined();
    expect(session.redo()).toBe(true);
    expect(session.active.sheets[0]!.cells.find(c => c.row === 4 && c.column === 2)?.content.kind).toBe('formula');

    // Clear entire data table
    const clearCmd = clearDataTable(session.capture(), { sheetId, row: 5, column: 3 });
    expect(session.execute(clearCmd).changed).toBe(true);
    expect(session.active.sheets[0]!.cells.find(c => c.row === 4 && c.column === 2)).toBeUndefined();
  });

  it('rejects manual =TABLE(...) entry and CSE array creation', () => {
    const { session } = makeSession();
    const sheetId = session.active.sheets[0]!.id;
    expect(() => parseEntry('=TABLE(D1,E1)')).toThrow(/Use Data/i);
    expect(() => commitCseArrayFormula(session.capture(), { sheetId, row: 4, column: 2, rows: 2, columns: 2 }, '=TABLE(D1,E1)'))
      .toThrow(/Use Data/i);
  });

  it('rejects invalid input references and partial edits/structure shifts', () => {
    const { session } = makeSession();
    const sheetId = seedTwoVarTable(session);

    expect(() => createDataTable(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 3 }, '', ''))
      .toThrow(DATA_TABLE_INVALID_INPUT_MESSAGE);
    expect(() => createDataTable(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 3 }, 'OtherSheet!D1', 'E1'))
      .toThrow(DATA_TABLE_INVALID_INPUT_MESSAGE);
    expect(() => createDataTable(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 3 }, 'B4', 'E1'))
      .toThrow(DATA_TABLE_INVALID_INPUT_MESSAGE);

    session.execute(createDataTable(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 3 }, 'D1', 'E1'));

    expect(() => session.execute({
      kind: 'set-cells',
      label: 'Partial Edit',
      edits: [{ target: { sheetId, row: 5, column: 3 }, content: { kind: 'number', value: 999 } }],
    })).toThrow(DATA_TABLE_PARTIAL_EDIT_MESSAGE);

    expect(() => editAxis(session.capture(), sheetId, {
      axis: 'row',
      start: 4,
      count: 1,
      delete: true,
      lane: [2, 2],
    })).toThrow(DATA_TABLE_PARTIAL_EDIT_MESSAGE);
  });

  it('pastes cached values when copying a data table area', () => {
    const { session, makeId } = makeSession();
    const sheetId = seedTwoVarTable(session);
    session.execute(createDataTable(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 3 }, 'D1', 'E1'));

    const calc = calculateNative(session.active);
    session.tryCommitNativeCalculation({
      ...session.beginNativeCalculation('test'),
      kind: 'native-calculated',
      updates: calc.updates,
    });
    const basis = session.capture();
    const block = captureClipboard(basis, { sheetId, row: 4, column: 2, rows: 2, columns: 2 }, false);
    const pasteCmd = pasteBlock(basis, { sheetId, row: 10, column: 2, rows: 2, columns: 2 }, block, 'all', makeId);
    session.execute(pasteCmd);

    expect(session.active.sheets[0]!.cells.find(c => c.row === 10 && c.column === 2)?.content).toEqual({ kind: 'number', value: 8 });
    expect(session.active.sheets[0]!.cells.find(c => c.row === 11 && c.column === 3)?.content).toEqual({ kind: 'number', value: 15 });
  });

  it('enforces sheet protection when creating a data table', () => {
    const { session } = makeSession();
    const sheetId = seedTwoVarTable(session);
    const b = session.capture();
    const protectedDoc = {
      ...b.document,
      sheets: b.document.sheets.map(s => s.id === sheetId ? { ...s, protection: { ...defaultSheetProtectionOptions(), enabled: true as const } } : s),
    };
    session.tryAdopt(b, protectedDoc, false);
    expect(() => createDataTable(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 3 }, 'D1', 'E1'))
      .toThrow(/protected/i);
  });

  it('round-trips a data table and calculationMode in .exlt v1', async () => {
    const { session } = makeSession();
    const sheetId = seedTwoVarTable(session);
    session.execute(createDataTable(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 3 }, 'D1', 'E1'));
    const doc = { ...session.active, calculationMode: 'automaticNoTable' as const };
    const blob = await saveNativePackage(doc, { verify: false });
    const loaded = await loadNativePackage(blob);
    expect(loaded.calculationMode).toBe('automaticNoTable');
    const anchor = loaded.sheets[0]!.cells.find(c => c.row === 4 && c.column === 2);
    expect(anchor?.content).toEqual({
      kind: 'formula',
      source: '=TABLE(D1,E1)',
      arrayExtent: { rows: 2, columns: 2 },
    });
  });

  it('validates and applies Goal Seek with undo/redo and protection', () => {
    const { session } = makeSession();
    const sheetId = session.active.sheets[0]!.id;
    session.execute({
      kind: 'set-cells',
      label: 'Seed Goal Seek',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 2 } },
        { target: { sheetId, row: 1, column: 2 }, content: { kind: 'formula', source: '=A1*A1' } },
      ],
    });

    const valid = validateGoalSeekInputs(session.capture(), sheetId, 'B1', '25', 'A1');
    expect(valid.targetValue).toBe(25);
    expect(valid.setCellAddress).toBe('B1');
    expect(valid.changingCellAddress).toBe('A1');

    expect(() => validateGoalSeekInputs(session.capture(), sheetId, 'A1', '25', 'B1')).toThrow(/must contain a formula/i);
    expect(() => validateGoalSeekInputs(session.capture(), sheetId, 'B1', 'abc', 'A1')).toThrow(/must enter a number/i);
    expect(() => validateGoalSeekInputs(session.capture(), sheetId, 'B1', '25', 'B1')).toThrow(/must contain a value/i);
    expect(() => validateGoalSeekInputs(session.capture(), sheetId, 'Other!B1', '25', 'A1')).toThrow(/not valid/i);

    const cmd = applyGoalSeek(session.capture(), valid.changingCell, 5);
    expect(session.execute(cmd).changed).toBe(true);
    expect(session.active.sheets[0]!.cells.find(c => c.row === 1 && c.column === 1)?.content).toEqual({ kind: 'number', value: 5 });

    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.cells.find(c => c.row === 1 && c.column === 1)?.content).toEqual({ kind: 'number', value: 2 });
    expect(session.redo()).toBe(true);
    expect(session.active.sheets[0]!.cells.find(c => c.row === 1 && c.column === 1)?.content).toEqual({ kind: 'number', value: 5 });

    const b = session.capture();
    session.tryAdopt(b, {
      ...b.document,
      sheets: b.document.sheets.map(s => s.id === sheetId ? { ...s, protection: { ...defaultSheetProtectionOptions(), enabled: true as const } } : s),
    }, false);
    expect(() => validateGoalSeekInputs(session.capture(), sheetId, 'B1', '25', 'A1')).toThrow(/protected/i);
  });
});
