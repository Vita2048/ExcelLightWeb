import { describe, expect, it } from 'vitest';
import { sortData } from '../../src/application/data-commands';
import { captureClipboard, clear, fill, pasteBlock } from '../../src/application/editing-commands';
import {
  clearSparklines,
  createSparklineGroup,
  editSingleSparklineData,
  editSparklineGroupData,
  groupSparklines,
  pairSparklineDataAndLocations,
  ungroupSparklines,
  updateSparklineGroup,
} from '../../src/application/sparkline-commands';
import { changeSheet, editAxis } from '../../src/application/structure-commands';
import { createTable, renameTable } from '../../src/application/table-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { findSparklineAt, type SparklineGroup } from '../../src/core/sparkline';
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

describe('sparkline commands, rewrites & .exlt v1 persistence', () => {
  it('pairs 1D/2D data ranges with 1D locations and rejects invalid multi-axis locations', () => {
    const { session, sheetId } = makeSession();
    const doc = session.active;

    // 2x3 data paired with 2x1 vertical location -> row slices
    expect(pairSparklineDataAndLocations(doc, sheetId, 'A1:C2', { row: 1, column: 5, rows: 2, columns: 1 })).toEqual([
      { location: { row: 1, column: 5 }, formula: 'A1:C1' },
      { location: { row: 2, column: 5 }, formula: 'A2:C2' },
    ]);

    // 2x3 data paired with 1x3 horizontal location -> column slices
    expect(pairSparklineDataAndLocations(doc, sheetId, 'A1:C2', { row: 4, column: 1, rows: 1, columns: 3 })).toEqual([
      { location: { row: 4, column: 1 }, formula: 'A1:A2' },
      { location: { row: 4, column: 2 }, formula: 'B1:B2' },
      { location: { row: 4, column: 3 }, formula: 'C1:C2' },
    ]);

    // 2D location rejected
    expect(() => pairSparklineDataAndLocations(doc, sheetId, 'A1:C2', { row: 1, column: 5, rows: 2, columns: 2 }))
      .toThrow(/single row or a single column/i);

    // Mismatched dimensions rejected
    expect(() => pairSparklineDataAndLocations(doc, sheetId, 'A1:C2', { row: 1, column: 5, rows: 4, columns: 1 }))
      .toThrow(/matching row or column/i);
  });

  it('supports create, update, edit-data, group, ungroup, clear, and undo/redo', () => {
    const { session, makeId, sheetId } = makeSession();
    const items = pairSparklineDataAndLocations(session.active, sheetId, 'A1:C2', { row: 1, column: 5, rows: 2, columns: 1 });

    session.execute(createSparklineGroup(session.capture(), sheetId, {
      type: 'line',
      sparklines: items,
      markers: true,
    }, makeId));
    expect(session.active.sheets[0]!.sparklineGroups).toHaveLength(1);
    const gId = session.active.sheets[0]!.sparklineGroups![0]!.id;

    session.execute(updateSparklineGroup(session.capture(), sheetId, gId, {
      type: 'column',
      high: true,
      dateAxis: true,
      dateAxisRange: '=A10:C10',
    }));
    expect(session.active.sheets[0]!.sparklineGroups![0]!.type).toBe('column');
    expect(session.active.sheets[0]!.sparklineGroups![0]!.dateAxisRange).toBe('A10:C10');

    // Clear dateAxisRange with undefined
    session.execute(updateSparklineGroup(session.capture(), sheetId, gId, {
      dateAxis: false,
      dateAxisRange: undefined,
    }));
    expect(session.active.sheets[0]!.sparklineGroups![0]!.dateAxisRange).toBeUndefined();

    // Edit single sparkline data
    session.execute(editSingleSparklineData(session.capture(), sheetId, { row: 2, column: 5 }, '=B2:D2'));
    expect(findSparklineAt(session.active.sheets[0]!, { row: 2, column: 5 })?.item.formula).toBe('B2:D2');

    // Ungroup both sparklines into 2 groups
    session.execute(ungroupSparklines(session.capture(), sheetId, [{ row: 1, column: 5, rows: 2, columns: 1 }], makeId));
    expect(session.active.sheets[0]!.sparklineGroups).toHaveLength(2);

    // Group back together
    session.execute(groupSparklines(session.capture(), sheetId, [{ row: 1, column: 5, rows: 2, columns: 1 }], makeId));
    expect(session.active.sheets[0]!.sparklineGroups).toHaveLength(1);
    const mergedId = session.active.sheets[0]!.sparklineGroups![0]!.id;

    // Edit group data to a 3-row location
    session.execute(editSparklineGroupData(session.capture(), sheetId, mergedId, 'A1:C3', { row: 1, column: 6, rows: 3, columns: 1 }));
    expect(session.active.sheets[0]!.sparklineGroups![0]!.sparklines).toHaveLength(3);

    // Clear single sparkline vs clear group
    session.execute(clearSparklines(session.capture(), sheetId, [{ row: 1, column: 6, rows: 1, columns: 1 }], 'selected'));
    expect(session.active.sheets[0]!.sparklineGroups![0]!.sparklines).toHaveLength(2);
    session.execute(clearSparklines(session.capture(), sheetId, [{ row: 2, column: 6, rows: 1, columns: 1 }], 'groups'));
    expect(session.active.sheets[0]!.sparklineGroups).toBeUndefined();

    // Undo restores group
    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.sparklineGroups![0]!.sparklines).toHaveLength(2);
    expect(session.redo()).toBe(true);
    expect(session.active.sheets[0]!.sparklineGroups).toBeUndefined();
  });

  it('preserves sparklines on Clear Contents/Formats, removes on Clear All, and rewrites on Fill, Copy/Cut/Paste, and Sort', () => {
    const { session, makeId, sheetId } = makeSession(id => [
      { id: id(), row: 1, column: 1, content: { kind: 'number', value: 30 } },
      { id: id(), row: 2, column: 1, content: { kind: 'number', value: 10 } },
      { id: id(), row: 3, column: 1, content: { kind: 'number', value: 20 } },
    ]);

    session.execute(createSparklineGroup(session.capture(), sheetId, {
      type: 'line',
      sparklines: [
        { location: { row: 1, column: 5 }, formula: 'A1:D1' },
        { location: { row: 2, column: 5 }, formula: 'A2:D2' },
        { location: { row: 3, column: 5 }, formula: 'A3:D3' },
      ],
    }, makeId));

    // Sort A1:E3 by col 1 ascending: row2(10)->1, row3(20)->2, row1(30)->3
    session.execute(sortData(session.capture(), { sheetId, row: 1, column: 1, rows: 3, columns: 5 }, 1, false, false, false));
    expect(findSparklineAt(session.active.sheets[0]!, { row: 1, column: 5 })?.item.formula).toBe('A1:D1');
    expect(findSparklineAt(session.active.sheets[0]!, { row: 3, column: 5 })?.item.formula).toBe('A3:D3');

    // Clear Contents & Clear Formats keep sparklines
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 5, rows: 1, columns: 1 }], 'contents'));
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 5, rows: 1, columns: 1 }], 'formats'));
    expect(findSparklineAt(session.active.sheets[0]!, { row: 1, column: 5 })).toBeDefined();

    // Clear All removes sparklines
    session.execute(clear(session.capture(), [{ sheetId, row: 2, column: 5, rows: 2, columns: 1 }], 'all'));
    expect(findSparklineAt(session.active.sheets[0]!, { row: 2, column: 5 })).toBeUndefined();
    expect(findSparklineAt(session.active.sheets[0]!, { row: 3, column: 5 })).toBeUndefined();

    // Fill down from E1 to E1:E3
    session.execute(fill(session.capture(), { sheetId, row: 1, column: 5, rows: 3, columns: 1 }, 'down', makeId));
    expect(findSparklineAt(session.active.sheets[0]!, { row: 2, column: 5 })?.item.formula).toBe('A2:D2');
    expect(findSparklineAt(session.active.sheets[0]!, { row: 3, column: 5 })?.item.formula).toBe('A3:D3');

    // Copy E1 -> F1 shifts column refs by +1
    const copyBlock = captureClipboard(session.capture(), { sheetId, row: 1, column: 5, rows: 1, columns: 1 }, false);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 6, rows: 1, columns: 1 }, copyBlock, 'all', makeId));
    expect(findSparklineAt(session.active.sheets[0]!, { row: 1, column: 6 })?.item.formula).toBe('B1:E1');

    // Cut F1 -> G1 moves sparkline without shifting external ref B1:E1
    const cutBlock = captureClipboard(session.capture(), { sheetId, row: 1, column: 6, rows: 1, columns: 1 }, true);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 1, column: 7, rows: 1, columns: 1 }, cutBlock, 'all', makeId));
    expect(findSparklineAt(session.active.sheets[0]!, { row: 1, column: 6 })).toBeUndefined();
    expect(findSparklineAt(session.active.sheets[0]!, { row: 1, column: 7 })?.item.formula).toBe('B1:E1');
  });

  it('rewrites sparklines on row/column edits, sheet add/copy/rename/delete, and table renames', () => {
    const { session, makeId, sheetId } = makeSession(id => [
      { id: id(), row: 1, column: 1, content: { kind: 'text', value: 'Val' } },
      { id: id(), row: 2, column: 1, content: { kind: 'number', value: 10 } },
    ]);

    const addSheet = changeSheet(session.capture(), sheetId, { kind: 'add', after: true }, makeId);
    session.execute(addSheet.command);
    const sheet2Id = addSheet.active;

    // Create table on Sheet1 and sparkline referencing Sheet2 and table
    const tableId = makeId();
    session.execute(createTable(session.capture(), {
      id: tableId,
      name: 'SalesTbl',
      area: { sheetId, row: 1, column: 1, rows: 2, columns: 1 },
    }, true, makeId));
    session.execute(createSparklineGroup(session.capture(), sheetId, {
      type: 'column',
      sparklines: [
        { location: { row: 1, column: 5 }, formula: 'Sheet2!A1:C1' },
        { location: { row: 2, column: 5 }, formula: 'SalesTbl[Val]' },
      ],
    }, makeId));

    // Rename table -> rewrites sparkline formula
    session.execute(renameTable(session.capture(), tableId, 'RevenueTbl'));
    expect(findSparklineAt(session.active.sheets[0]!, { row: 2, column: 5 })?.item.formula).toBe('RevenueTbl[Val]');

    // Insert column at 2 on Sheet1 -> location col 5 -> 6
    session.execute(editAxis(session.capture(), sheetId, { axis: 'column', start: 2, count: 1, delete: false }));
    expect(findSparklineAt(session.active.sheets[0]!, { row: 1, column: 6 })?.item.formula).toBe('Sheet2!A1:C1');

    // Rename Sheet2 -> Inputs
    session.execute(changeSheet(session.capture(), sheet2Id, { kind: 'rename', name: 'Inputs' }, makeId).command);
    expect(findSparklineAt(session.active.sheets[0]!, { row: 1, column: 6 })?.item.formula).toBe("'Inputs'!A1:C1");

    // Copy Sheet1 -> fresh sparkline group ID
    const copyRes = changeSheet(session.capture(), sheetId, { kind: 'place', before: '', copy: true }, makeId);
    session.execute(copyRes.command);
    const copiedSheet = session.active.sheets.find(s => s.id === copyRes.active)!;
    expect(copiedSheet.sparklineGroups![0]!.id).not.toBe(session.active.sheets[0]!.sparklineGroups![0]!.id);

    // Delete Inputs -> #REF!
    session.execute(changeSheet(session.capture(), sheet2Id, { kind: 'delete' }, makeId).command);
    expect(findSparklineAt(session.active.sheets[0]!, { row: 1, column: 6 })?.item.formula).toBe('#REF!');
  });

  it('round-trips sparklineGroups losslessly in .exlt v1 and rejects malformed payloads', async () => {
    const { session, makeId, sheetId } = makeSession();
    const group: Omit<SparklineGroup, 'id'> = {
      type: 'line',
      sparklines: [
        { location: { row: 1, column: 5 }, formula: 'A1:D1' },
        { location: { row: 2, column: 5 }, formula: 'A2:D2' },
      ],
      stylePreset: 'accent2-dark',
      lineWeight: 2.25,
      displayEmptyCellsAs: 'zero',
      displayHidden: true,
      rightToLeft: true,
      displayXAxis: true,
      markers: true,
      high: true,
      low: true,
      first: true,
      last: true,
      negative: true,
      dateAxis: true,
      dateAxisRange: 'A10:D10',
      minAxisType: 'custom',
      maxAxisType: 'group',
      manualMin: -5.5,
      colors: {
        series: '4472C4',
        negative: 'FF0000',
        axis: 'BFBFBF',
      },
    };
    session.execute(createSparklineGroup(session.capture(), sheetId, group, makeId));

    const blob = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(blob);
    expect(loaded.sheets[0]!.sparklineGroups).toEqual(session.active.sheets[0]!.sparklineGroups);

    // Verify invalid sparklineGroups rejection via native JSON manipulation
    const { BlobReader, BlobWriter, TextReader, TextWriter, ZipReader, ZipWriter } = await import('@zip.js/zip.js');
    const reader = new ZipReader(new BlobReader(blob));
    const entries = await reader.getEntries();
    const writer = new ZipWriter(new BlobWriter('application/zip'));
    for (const entry of entries) {
      if (entry.directory) continue;
      let text = await entry.getData!(new TextWriter());
      if (entry.filename.startsWith('sheets/')) {
        const parsed = JSON.parse(text) as { sparklineGroups?: Array<Record<string, unknown>> };
        parsed.sparklineGroups![0]!.unexpectedField = 123;
        text = JSON.stringify(parsed);
      }
      await writer.add(entry.filename, new TextReader(text));
    }
    await reader.close();
    const corrupted = await writer.close();
    await expect(loadNativePackage(corrupted)).rejects.toThrow(PackageException);
  });
});
