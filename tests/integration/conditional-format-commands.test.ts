import { describe, expect, it } from 'vitest';
import {
  addConditionalFormatRule,
  clearConditionalFormatRules,
  deleteConditionalFormatRule,
  formatAppliesToRanges,
  parseAppliesToRanges,
  reorderConditionalFormatRules,
  replaceWorkbookConditionalFormatRules,
  updateConditionalFormatRule,
} from '../../src/application/conditional-format-commands';
import { sortData } from '../../src/application/data-commands';
import { captureClipboard, clear, fill, pasteBlock } from '../../src/application/editing-commands';
import { changeSheet, editAxis } from '../../src/application/structure-commands';
import { createTable, renameTable } from '../../src/application/table-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import {
  defaultIconSetThresholds,
  type ConditionalFormatRule,
} from '../../src/core/conditional-format';
import { newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';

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

const dxf = { fillRgb: 'FFEB9C', bold: true } as const;

describe('conditional formatting commands, structural rewrites & .exlt persistence', () => {
  it('supports atomic add, update, reorder, delete, clear, and undo/redo', () => {
    const { session, makeId, sheetId } = makeSession();

    session.execute(addConditionalFormatRule(session.capture(), sheetId, {
      kind: 'cellIs',
      operator: 'greaterThan',
      formula1: '10',
      appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }],
      dxf: { ...dxf, italic: false },
    }, makeId));
    const r1 = session.active.sheets[0]!.conditionalFormats![0]!;
    expect(r1.priority).toBe(1);
    expect((r1 as Extract<ConditionalFormatRule, { kind: 'cellIs' }>).dxf).toEqual(dxf);

    session.execute(addConditionalFormatRule(session.capture(), sheetId, {
      kind: 'duplicateUnique',
      mode: 'duplicate',
      appliesTo: [{ row: 1, column: 1, rows: 5, columns: 2 }],
      dxf: { fillRgb: 'FFC7CE' },
    }, makeId));
    const rulesAfterAdd2 = session.active.sheets[0]!.conditionalFormats!;
    expect(rulesAfterAdd2).toHaveLength(2);
    const r2 = rulesAfterAdd2[0]!;
    expect(r2.priority).toBe(1);
    expect(rulesAfterAdd2[1]!.id).toBe(r1.id);
    expect(rulesAfterAdd2[1]!.priority).toBe(2);

    session.execute(reorderConditionalFormatRules(session.capture(), sheetId, [r1.id, r2.id]));
    expect(session.active.sheets[0]!.conditionalFormats!.map(r => [r.id, r.priority])).toEqual([
      [r1.id, 1],
      [r2.id, 2],
    ]);

    session.execute(updateConditionalFormatRule(session.capture(), sheetId, r1.id, { stopIfTrue: true }));
    expect(session.active.sheets[0]!.conditionalFormats![0]!.stopIfTrue).toBe(true);

    // Clear center cell A2: splits A1:B5 cleanly while keeping rule
    session.execute(clearConditionalFormatRules(session.capture(), sheetId, {
      ranges: [{ row: 2, column: 1, rows: 1, columns: 1 }],
    }));
    expect(session.active.sheets[0]!.conditionalFormats![0]!.appliesTo.length).toBeGreaterThan(1);

    // Undo clear -> restored single rect
    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toEqual([{ row: 1, column: 1, rows: 5, columns: 2 }]);

    // Redo clear, then delete r1, then clear sheet
    expect(session.redo()).toBe(true);
    session.execute(deleteConditionalFormatRule(session.capture(), sheetId, r1.id));
    expect(session.active.sheets[0]!.conditionalFormats).toHaveLength(1);

    session.execute(clearConditionalFormatRules(session.capture(), sheetId, 'sheet'));
    expect(session.active.sheets[0]!.conditionalFormats).toBeUndefined();
  });

  it('rewrites CF rules across copy/cut/paste, fill, clear formats vs clear contents, and sort', () => {
    const { session, makeId, sheetId } = makeSession(id => [
      { id: id(), row: 1, column: 1, content: { kind: 'number', value: 30 } },
      { id: id(), row: 2, column: 1, content: { kind: 'number', value: 10 } },
      { id: id(), row: 3, column: 1, content: { kind: 'number', value: 20 } },
    ]);

    session.execute(addConditionalFormatRule(session.capture(), sheetId, {
      kind: 'formula',
      formula: '=A1>15',
      appliesTo: [{ row: 1, column: 1, rows: 2, columns: 1 }], // A1:A2 (partial slice of A1:A3)
      dxf,
    }, makeId));

    // Sort A1:A3 ascending -> row 2 (10) -> row 1, row 3 (20) -> row 2, row 1 (30) -> row 3
    // Original A1:A2 rows {1, 2} map to {1, 3}
    session.execute(sortData(session.capture(), { sheetId, row: 1, column: 1, rows: 3, columns: 1 }, 1, false, true, false));
    expect(session.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toEqual([
      { row: 1, column: 1, rows: 1, columns: 1 },
      { row: 3, column: 1, rows: 1, columns: 1 },
    ]);

    // Clear contents keeps CF rules
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 1, rows: 1, columns: 1 }], 'contents'));
    expect(session.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toHaveLength(2);

    // Clear formats removes CF from A1
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 1, rows: 1, columns: 1 }], 'formats'));
    expect(session.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toEqual([
      { row: 3, column: 1, rows: 1, columns: 1 },
    ]);

    // Fill down from A3 to A3:A5 extends appliesTo to A3:A5
    session.execute(fill(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 1 }, 'down', makeId));
    expect(session.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toEqual([
      { row: 3, column: 1, rows: 3, columns: 1 },
    ]);

    // Copy A3:A5 to C3:C5 extends appliesTo; cut A3:A5 to E3:E5 moves it
    const copyBlock = captureClipboard(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 1 }, false);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 3, column: 3, rows: 1, columns: 1 }, copyBlock, 'all', makeId));
    expect(session.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toEqual([
      { row: 3, column: 1, rows: 3, columns: 1 },
      { row: 3, column: 3, rows: 3, columns: 1 },
    ]);

    const cutBlock = captureClipboard(session.capture(), { sheetId, row: 3, column: 1, rows: 3, columns: 1 }, true);
    session.execute(pasteBlock(session.capture(), { sheetId, row: 3, column: 5, rows: 1, columns: 1 }, cutBlock, 'all', makeId));
    expect(session.active.sheets[0]!.conditionalFormats![0]!.appliesTo).toEqual([
      { row: 3, column: 3, rows: 3, columns: 1 },
      { row: 3, column: 5, rows: 3, columns: 1 },
    ]);
  });

  it('rewrites CF rules across row/col insert-delete, sheet rename/copy/delete, and table rename', () => {
    const { session, makeId, sheetId } = makeSession(id => [
      { id: id(), row: 1, column: 1, content: { kind: 'text', value: 'Amount' } },
      { id: id(), row: 2, column: 1, content: { kind: 'number', value: 100 } },
    ]);
    session.execute(createTable(session.capture(), {
      id: makeId(),
      name: 'Sales',
      area: { sheetId, row: 1, column: 1, rows: 2, columns: 1 },
      isTable: true,
    }, true, makeId));

    // Add Sheet2
    const added = changeSheet(session.capture(), sheetId, { kind: 'add', after: true }, makeId);
    session.execute(added.command);
    const sheet2Id = added.active;

    // On Sheet2, add CF rule referencing Sheet1 and Sales table
    session.execute(addConditionalFormatRule(session.capture(), sheet2Id, {
      kind: 'formula',
      formula: '=A1>Sheet1!$A$2',
      appliesTo: [{ row: 1, column: 1, rows: 3, columns: 1 }],
      dxf,
    }, makeId));
    session.execute(addConditionalFormatRule(session.capture(), sheet2Id, {
      kind: 'cellIs',
      operator: 'greaterThan',
      formula1: '=SUM(Sales[Amount])',
      appliesTo: [{ row: 1, column: 2, rows: 2, columns: 1 }],
      dxf,
    }, makeId));

    // Rename Sheet1 -> Data
    session.execute(changeSheet(session.capture(), sheetId, { kind: 'rename', name: 'Data' }, makeId).command);
    expect((session.active.sheets[1]!.conditionalFormats![1] as Extract<ConditionalFormatRule, { kind: 'formula' }>).formula)
      .toBe("=A1>'Data'!$A$2");

    // Insert row at row 1 on Data -> shifts 'Data'!$A$2 to 'Data'!$A$3
    session.execute(editAxis(session.capture(), sheetId, { axis: 'row', start: 1, count: 1, delete: false }));
    expect((session.active.sheets[1]!.conditionalFormats![1] as Extract<ConditionalFormatRule, { kind: 'formula' }>).formula)
      .toBe("=A1>'Data'!$A$3");

    // Rename table Sales -> Revenue
    const tableId = session.active.names[0]!.id;
    session.execute(renameTable(session.capture(), tableId, 'Revenue'));
    expect((session.active.sheets[1]!.conditionalFormats![0] as Extract<ConditionalFormatRule, { kind: 'cellIs' }>).formula1)
      .toBe('=SUM(Revenue[Amount])');

    // Copy Sheet2 -> new sheet gets fresh rule IDs
    const copyRes = changeSheet(session.capture(), sheet2Id, { kind: 'place', before: '', copy: true }, makeId);
    session.execute(copyRes.command);
    const copiedSheet = session.active.sheets.find(s => s.id === copyRes.active)!;
    expect(copiedSheet.conditionalFormats).toHaveLength(2);
    expect(copiedSheet.conditionalFormats![0]!.id).not.toBe(session.active.sheets[1]!.conditionalFormats![0]!.id);

    // Delete Data sheet -> 'Data'!$A$3 becomes #REF!
    session.execute(changeSheet(session.capture(), sheetId, { kind: 'delete' }, makeId).command);
    const sheet2AfterDelete = session.active.sheets.find(s => s.id === sheet2Id)!;
    expect((sheet2AfterDelete.conditionalFormats![1] as Extract<ConditionalFormatRule, { kind: 'formula' }>).formula)
      .toBe('=A1>#REF!');
  });

  it('round-trips all 10 CF rule kinds losslessly through .exlt v1 and rejects malformed CF JSON', async () => {
    const { session, makeId, sheetId } = makeSession();
    const area = [{ row: 1, column: 1, rows: 10, columns: 3 }];
    const inputs = [
      { kind: 'cellIs' as const, operator: 'between' as const, formula1: '10', formula2: '20', appliesTo: area, dxf, stopIfTrue: true },
      { kind: 'text' as const, operator: 'containsText' as const, text: 'abc', appliesTo: area, dxf },
      { kind: 'dateOccurring' as const, timePeriod: 'last7Days' as const, appliesTo: area, dxf },
      { kind: 'duplicateUnique' as const, mode: 'unique' as const, appliesTo: area, dxf },
      { kind: 'topBottom' as const, rank: 5, bottom: true, percent: false, appliesTo: area, dxf },
      { kind: 'aboveAverage' as const, above: false, equalAverage: true, stdDev: 1, appliesTo: area, dxf },
      { kind: 'formula' as const, formula: '=A1>0', appliesTo: area, dxf },
      {
        kind: 'colorScale' as const,
        appliesTo: area,
        stops: [
          { type: 'min' as const, color: 'F8696B' },
          { type: 'percentile' as const, value: '50', color: 'FFEB84' },
          { type: 'max' as const, color: '63BE7B' },
        ] as const,
      },
      {
        kind: 'dataBar' as const,
        appliesTo: area,
        min: { type: 'autoMin' as const },
        max: { type: 'autoMax' as const },
        color: '638EC6',
        fillType: 'gradient' as const,
        borderColor: '335588',
        negativeColor: 'FF0000',
        negativeBorderColor: '990000',
        axisPosition: 'midpoint' as const,
        axisColor: 'FFFFFF',
        direction: 'leftToRight' as const,
        showValue: false,
      },
      {
        kind: 'iconSet' as const,
        appliesTo: area,
        iconSet: '4TrafficLights' as const,
        thresholds: defaultIconSetThresholds('4TrafficLights'),
        reverse: true,
        showIconOnly: true,
      },
    ];
    for (const rule of inputs) {
      session.execute(addConditionalFormatRule(session.capture(), sheetId, rule, makeId));
    }

    const blob = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(blob);
    expect(loaded.sheets[0]!.conditionalFormats).toEqual(session.active.sheets[0]!.conditionalFormats);

    // Tamper with sheet JSON inside zip to confirm strict rejection
    const { ZipReader, BlobReader, ZipWriter, BlobWriter, TextReader, TextWriter } = await import('@zip.js/zip.js');
    const reader = new ZipReader(new BlobReader(blob), { useWebWorkers: false });
    const entries = await reader.getEntries();
    const writer = new ZipWriter(new BlobWriter('application/zip'), { useWebWorkers: false });
    for (const entry of entries) {
      if (entry.directory) continue;
      const text = await entry.getData(new TextWriter());
      if (entry.filename.startsWith('sheets/')) {
        const parsed = JSON.parse(text);
        parsed.conditionalFormats[0].unknownField = true;
        await writer.add(entry.filename, new TextReader(JSON.stringify(parsed)));
      } else {
        await writer.add(entry.filename, new TextReader(text));
      }
    }
    await reader.close();
    const tampered = await writer.close();
    await expect(loadNativePackage(tampered)).rejects.toThrow(/Unexpected property unknownField/);
  });

  it('commits multi-sheet Manage Rules updates atomically with undo/redo and parses/formats Applies to ranges', () => {
    const { session, makeId, sheetId } = makeSession();
    const added = changeSheet(session.capture(), sheetId, { kind: 'add', after: true }, makeId);
    session.execute(added.command);
    const summaryId = added.active;
    session.execute(changeSheet(session.capture(), summaryId, { kind: 'rename', name: 'Summary' }, makeId).command);

    expect(formatAppliesToRanges([
      { row: 1, column: 1, rows: 1, columns: 1 },
      { row: 2, column: 3, rows: 4, columns: 2 },
    ])).toBe('=$A$1, $C$2:$D$5');

    const parsed = parseAppliesToRanges(session.active, sheetId, '=$A$1, Sheet1!$C$2:$D$5');
    expect(parsed).toEqual([
      { row: 1, column: 1, rows: 1, columns: 1 },
      { row: 2, column: 3, rows: 4, columns: 2 },
    ]);
    expect(() => parseAppliesToRanges(session.active, sheetId, '')).toThrow(/at least one range/);
    expect(() => parseAppliesToRanges(session.active, sheetId, 'Summary!$A$1')).toThrow(/must point to/);
    expect(() => parseAppliesToRanges(session.active, sheetId, '=SUM($A$1)')).toThrow(/valid A1 range/);

    const r1: ConditionalFormatRule = {
      id: makeId(),
      priority: 1,
      stopIfTrue: true,
      appliesTo: parsed,
      kind: 'formula',
      formula: '=A1>10',
      dxf,
    };
    const r2: ConditionalFormatRule = {
      id: makeId(),
      priority: 1,
      appliesTo: [{ row: 1, column: 1, rows: 5, columns: 1 }],
      kind: 'duplicateUnique',
      mode: 'duplicate',
      dxf,
    };
    session.execute(replaceWorkbookConditionalFormatRules(session.capture(), new Map([
      [sheetId, [r1]],
      [summaryId, [r2]],
    ])));
    expect(session.active.sheets.find(s => s.id === sheetId)!.conditionalFormats).toEqual([r1]);
    expect(session.active.sheets.find(s => s.id === summaryId)!.conditionalFormats).toEqual([r2]);

    session.undo();
    expect(session.active.sheets.find(s => s.id === sheetId)!.conditionalFormats).toBeUndefined();
    expect(session.active.sheets.find(s => s.id === summaryId)!.conditionalFormats).toBeUndefined();
    session.redo();
    expect(session.active.sheets.find(s => s.id === sheetId)!.conditionalFormats).toHaveLength(1);
    expect(session.active.sheets.find(s => s.id === summaryId)!.conditionalFormats).toHaveLength(1);
  });
});
