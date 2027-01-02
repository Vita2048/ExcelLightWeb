import { describe, expect, it } from 'vitest';
import {
  addScenario, createScenarioSummary, deleteScenario, editScenario,
  inferScenarioResultCells, mergeScenarios, showScenario,
} from '../../src/application/what-if-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { defaultSheetProtectionOptions } from '../../src/core/protection';
import { newWorkbook } from '../../src/core/workbook';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native';

function makeSession() {
  const makeId = () => crypto.randomUUID();
  const session = new WorkbookSession(newWorkbook(makeId), { makeId });
  return { session, makeId };
}

describe('Scenario Manager commands and .exlt persistence', () => {
  it('adds, edits, shows, deletes scenarios with undo/redo and unique names', () => {
    const { session, makeId } = makeSession();
    const sheetId = session.active.sheets[0]!.id;

    session.execute({
      kind: 'set-cells',
      label: 'Seed',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 100 } },
        { target: { sheetId, row: 2, column: 1 }, content: { kind: 'number', value: 5 } },
      ],
    });

    session.execute(addScenario(session.capture(), sheetId, {
      name: 'Base',
      changingCells: [{ row: 1, column: 1, rows: 2, columns: 1 }],
      values: [
        { row: 1, column: 1, value: '100' },
        { row: 2, column: 1, value: '5' },
      ],
      comment: 'Initial plan',
      locked: true,
      hidden: false,
    }, makeId));

    expect(() => addScenario(session.capture(), sheetId, {
      name: 'base',
      changingCells: [{ row: 1, column: 1, rows: 1, columns: 1 }],
      values: [{ row: 1, column: 1, value: '1' }],
    }, makeId)).toThrow(/already exists/i);

    const scId = session.active.sheets[0]!.scenarios![0]!.id;

    session.execute(editScenario(session.capture(), sheetId, scId, {
      name: 'Best',
      changingCells: [{ row: 1, column: 1, rows: 2, columns: 1 }],
      values: [
        { row: 1, column: 1, value: '250' },
        { row: 2, column: 1, value: '10' },
      ],
      comment: 'Upside case',
      locked: true,
      hidden: true,
    }));
    expect(session.active.sheets[0]!.scenarios![0]!.name).toBe('Best');

    // Show updates changing cells atomically and supports undo
    session.execute(showScenario(session.capture(), sheetId, scId, makeId));
    expect(session.active.sheets[0]!.cells.find(c => c.row === 1 && c.column === 1)?.content).toEqual({ kind: 'number', value: 250 });
    expect(session.active.sheets[0]!.cells.find(c => c.row === 2 && c.column === 1)?.content).toEqual({ kind: 'number', value: 10 });
    expect(session.active.sheets[0]!.scenarioCurrent).toBe(0);
    expect(session.active.sheets[0]!.scenarioShow).toBe(0);

    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.cells.find(c => c.row === 1 && c.column === 1)?.content).toEqual({ kind: 'number', value: 100 });
    expect(session.redo()).toBe(true);
    expect(session.active.sheets[0]!.cells.find(c => c.row === 1 && c.column === 1)?.content).toEqual({ kind: 'number', value: 250 });

    // Delete removes scenario and clears pointers
    session.execute(deleteScenario(session.capture(), sheetId, scId));
    expect(session.active.sheets[0]!.scenarios).toBeUndefined();
    expect(session.active.sheets[0]!.scenarioCurrent).toBeUndefined();
  });

  it('enforces locked scenarios while sheet is protected and round-trips .exlt v1', async () => {
    const { session, makeId } = makeSession();
    const sheetId = session.active.sheets[0]!.id;

    session.execute(addScenario(session.capture(), sheetId, {
      name: 'LockedCase',
      changingCells: [{ row: 1, column: 1, rows: 1, columns: 1 }],
      values: [{ row: 1, column: 1, value: '42' }],
      locked: true,
      hidden: true,
    }, makeId));

    const scId = session.active.sheets[0]!.scenarios![0]!.id;

    // Round-trip .exlt v1
    const blob = await saveNativePackage(session.active, { verify: false });
    const loaded = await loadNativePackage(blob);
    expect(loaded.sheets[0]!.scenarios).toHaveLength(1);
    expect(loaded.sheets[0]!.scenarios![0]!.name).toBe('LockedCase');
    expect(loaded.sheets[0]!.scenarios![0]!.hidden).toBe(true);

    // Protect sheet and verify edit/delete rejection
    const b = session.capture();
    session.tryAdopt(b, {
      ...b.document,
      sheets: b.document.sheets.map(s => s.id === sheetId ? { ...s, protection: { ...defaultSheetProtectionOptions(), enabled: true as const } } : s),
    }, false);
    expect(() => editScenario(session.capture(), sheetId, scId, {
      name: 'LockedCase',
      changingCells: [{ row: 1, column: 1, rows: 1, columns: 1 }],
      values: [{ row: 1, column: 1, value: '99' }],
    })).toThrow(/locked/i);
    expect(() => deleteScenario(session.capture(), sheetId, scId)).toThrow(/locked/i);
  });

  it('merges scenarios with name disambiguation and creates Summary and PivotTable reports', () => {
    const { session, makeId } = makeSession();
    const sheetId = session.active.sheets[0]!.id;

    session.execute({
      kind: 'set-cells',
      label: 'Seed model',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 100 } }, // A1
        { target: { sheetId, row: 1, column: 2 }, content: { kind: 'number', value: 0.05 }, style: { numberFormat: '0%' }, preserveStyle: false }, // B1
        { target: { sheetId, row: 1, column: 3 }, content: { kind: 'formula', source: '=A1*(1+B1)' }, style: { numberFormat: '$#,##0' }, preserveStyle: false }, // C1
        { target: { sheetId, row: 2, column: 3 }, content: { kind: 'formula', source: '=C1*2' }, style: { numberFormat: '$#,##0' }, preserveStyle: false }, // C2 (terminal)
      ],
    });
    session.execute(addScenario(session.capture(), sheetId, {
      name: 'Base',
      changingCells: [{ row: 1, column: 1, rows: 1, columns: 2 }],
      values: [
        { row: 1, column: 1, value: '100' },
        { row: 1, column: 2, value: '0.05' },
      ],
      comment: 'Base assumptions',
      user: 'Analyst',
    }, makeId));

    // inferScenarioResultCells selects terminal dependent C2 (skipping intermediate C1)
    const inferred = inferScenarioResultCells(session.active, sheetId);
    expect(inferred).toEqual([{ row: 2, column: 3, rows: 1, columns: 1 }]);

    // Merge another "Base" + "Best" (disambiguates to "Base (2)")
    const merged = mergeScenarios(session.capture(), sheetId, [
      {
        id: 'ext-1',
        name: 'Base',
        changingCells: [{ row: 1, column: 1, rows: 1, columns: 2 }],
        values: [
          { row: 1, column: 1, value: '200' },
          { row: 1, column: 2, value: '0.1' },
        ],
      },
      {
        id: 'ext-2',
        name: 'Best',
        changingCells: [{ row: 1, column: 1, rows: 1, columns: 2 }],
        values: [
          { row: 1, column: 1, value: '250' },
          { row: 1, column: 2, value: '0.12' },
        ],
      },
    ], makeId);
    expect(merged.mergedCount).toBe(2);
    session.execute(merged.command);
    expect(session.active.sheets[0]!.scenarios!.map(s => s.name)).toEqual(['Base', 'Base (2)', 'Best']);

    // Scenario Summary report
    const summary = createScenarioSummary(
      session.capture(),
      sheetId,
      [{ row: 1, column: 3, rows: 1, columns: 1 }],
      'summary',
      makeId,
    );
    session.execute(summary.command);
    const summarySheet = session.active.sheets.find(s => s.id === summary.sheetId)!;
    expect(summarySheet.name).toBe('Scenario Summary');
    const nums = summarySheet.cells
      .filter(c => c.content.kind === 'number')
      .map(c => (c.content as { value: number }).value);
    expect(nums.some(n => Math.abs(n - 105) < 1e-9)).toBe(true);
    expect(nums.some(n => Math.abs(n - 220) < 1e-9)).toBe(true);
    expect(nums.some(n => Math.abs(n - 280) < 1e-9)).toBe(true);

    // Excel AutoFormat palette, number format preservation, and outline grouping
    expect(summarySheet.cells.find(c => c.row === 2 && c.column === 2)?.style?.fillRgb).toBe('800080');
    expect(summarySheet.cells.find(c => c.row === 2 && c.column === 2)?.style?.textRgb).toBe('FFFFFF');
    expect(summarySheet.cells.find(c => c.row === 5 && c.column === 2)?.style?.fillRgb).toBe('C0C0C0');
    expect(summarySheet.cells.find(c => c.row === 5 && c.column === 2)?.style?.textRgb).toBe('000080');
    // Changing cell B1 (row 7) preserves '0%' and highlights scenario columns gray
    expect(summarySheet.cells.find(c => c.row === 7 && c.column === 4)?.style?.numberFormat).toBe('0%');
    expect(summarySheet.cells.find(c => c.row === 7 && c.column === 5)?.style?.fillRgb).toBe('C0C0C0');
    expect(summarySheet.cells.find(c => c.row === 7 && c.column === 5)?.style?.numberFormat).toBe('0%');
    // Result cell C1 (row 9) preserves '$#,##0'
    expect(summarySheet.cells.find(c => c.row === 9 && c.column === 4)?.style?.numberFormat).toBe('$#,##0');
    // Collapsed comment row 4 and outline grouping on rows/columns
    expect(summarySheet.cells.find(c => c.row === 4 && c.column === 5)?.content).toEqual({ kind: 'text', value: 'Base assumptions' });
    expect(summarySheet.rows.find(r => r.index === 4)).toMatchObject({ hidden: true, outlineLevel: 1 });
    expect(summarySheet.rows.find(r => r.index === 6)).toMatchObject({ outlineLevel: 1 });
    expect(summarySheet.rows.find(r => r.index === 9)).toMatchObject({ outlineLevel: 1 });
    expect(summarySheet.columns.find(c => c.index === 4)).toMatchObject({ outlineLevel: 1 });
    expect(summarySheet.columns.find(c => c.index === 7)).toMatchObject({ outlineLevel: 1 });
    expect(summarySheet.outline).toEqual({ summaryBelow: false, summaryRight: true });

    // Undo removes Scenario Summary sheet
    expect(session.undo()).toBe(true);
    expect(session.active.sheets.some(s => s.id === summary.sheetId)).toBe(false);

    // Scenario PivotTable report anchored at A1 with hidden backing columns and no grand totals
    const pivotReport = createScenarioSummary(
      session.capture(),
      sheetId,
      [{ row: 1, column: 3, rows: 1, columns: 1 }],
      'pivot',
      makeId,
    );
    session.execute(pivotReport.command);
    const pivotSheet = session.active.sheets.find(s => s.id === pivotReport.sheetId)!;
    expect(pivotSheet.name).toBe('Scenario PivotTable');
    const pivot = session.active.pivots?.find(p => p.target.sheetId === pivotReport.sheetId);
    expect(pivot).toBeDefined();
    expect(pivot!.target).toEqual({ sheetId: pivotReport.sheetId, row: 1, column: 1 });
    expect(pivot!.filters).toEqual([{ fieldName: '$A$1,$B$1 by' }]);
    expect(pivot!.grandTotals).toEqual({ rows: false, columns: false });
    expect(pivotSheet.columns.some(c => c.index === 27 && c.hidden === true)).toBe(true);
    expect(pivotSheet.cells.find(c => c.row === 1 && c.column === 1)?.content).toEqual({ kind: 'text', value: '$A$1,$B$1 by' });

    // Workbook structure protection blocks summary creation
    const b = session.capture();
    session.tryAdopt(b, { ...b.document, protection: { lockStructure: true } }, false);
    expect(() => createScenarioSummary(session.capture(), sheetId, [], 'summary', makeId)).toThrow(/protected/i);
  });
});
