import { describe, expect, it } from 'vitest';
import { applyBorderPreset } from '../../src/application/border-commands';
import {
  applySubtotals, autoOutline, clearOutline, collapseOutlineToLevel, detectDefaultSubtotalGroupByColumn,
  detectSubtotalRange, groupAxis, inspectSubtotalsInRange, removeSubtotals, removeSubtotalsAndSort,
  setOutlineSettings, showHideDetailAtSelection, sortCollapsedSubtotalGroups, toggleOutlineGroup, ungroupAxis,
} from '../../src/application/outline-commands';
import { changeDimensions } from '../../src/application/structure-commands';
import { formatStyles } from '../../src/application/style-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { calculateNative } from '../../src/calculation/native-calculator';
import { computeOutlineGroups, maxOutlineLevel } from '../../src/core/outline';
import { documentLimits, findCell, newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function cell(row: number, column: number, content: CellDocument['content'], style?: CellDocument['style']): CellDocument {
  return { id: `00000000-0000-4000-8000-${String(row * 100 + column).padStart(12, '0')}`, row, column, content, ...(style && { style }) };
}

function makeSession(cells: readonly CellDocument[] = []) {
  const makeId = makeIds();
  const base = newWorkbook(makeId);
  const sheet = base.sheets[0]!;
  const session = new WorkbookSession({ ...base, sheets: [{ ...sheet, cells }] }, { makeId });
  return { session, makeId, sheetId: sheet.id };
}

describe('outline & subtotal commands', () => {
  it('groups, caps at level 7, collapses/expands nested groups, ungroups, and supports atomic undo/redo', () => {
    const { session, sheetId } = makeSession();

    // Group rows 2..5 -> level 1
    session.execute(groupAxis(session.capture(), sheetId, 'row', [{ start: 2, end: 5 }])!);
    // Group rows 4..5 -> level 2
    session.execute(groupAxis(session.capture(), sheetId, 'row', [{ start: 4, end: 5 }])!);
    // Group columns 2..3 -> level 1
    session.execute(groupAxis(session.capture(), sheetId, 'column', [{ start: 2, end: 3 }])!);

    let sheet = session.active.sheets[0]!;
    expect(sheet.rows.filter(r => r.outlineLevel).map(r => [r.index, r.outlineLevel])).toEqual([
      [2, 1], [3, 1], [4, 2], [5, 2],
    ]);
    expect(sheet.columns.filter(c => c.outlineLevel).map(c => [c.index, c.outlineLevel])).toEqual([
      [2, 1], [3, 1],
    ]);

    let rowGroups = computeOutlineGroups(sheet.rows, true, documentLimits.rows);
    expect(rowGroups).toEqual([
      { level: 1, start: 2, end: 5, summaryIndex: 6, collapsed: false },
      { level: 2, start: 4, end: 5, summaryIndex: 6, collapsed: false },
    ]);

    // Collapse inner level-2 group (rows 4..5)
    session.execute(toggleOutlineGroup(session.capture(), sheetId, 'row', rowGroups[1]!)!);
    sheet = session.active.sheets[0]!;
    expect(sheet.rows.find(r => r.index === 4)?.hidden).toBe(true);
    expect(sheet.rows.find(r => r.index === 5)?.hidden).toBe(true);
    expect(sheet.rows.find(r => r.index === 2)?.hidden).toBeUndefined();

    // Collapse outer level-1 group (rows 2..5), then expand outer group -> inner level-2 stays hidden
    rowGroups = computeOutlineGroups(sheet.rows, true, documentLimits.rows);
    session.execute(toggleOutlineGroup(session.capture(), sheetId, 'row', rowGroups[0]!, false)!);
    sheet = session.active.sheets[0]!;
    expect(sheet.rows.find(r => r.index === 2)?.hidden).toBe(true);
    expect(sheet.rows.find(r => r.index === 4)?.hidden).toBe(true);

    rowGroups = computeOutlineGroups(sheet.rows, true, documentLimits.rows);
    session.execute(toggleOutlineGroup(session.capture(), sheetId, 'row', rowGroups[0]!, true)!);
    sheet = session.active.sheets[0]!;
    expect(sheet.rows.find(r => r.index === 2)?.hidden).toBeUndefined();
    expect(sheet.rows.find(r => r.index === 3)?.hidden).toBeUndefined();
    expect(sheet.rows.find(r => r.index === 4)?.hidden).toBe(true);
    expect(sheet.rows.find(r => r.index === 5)?.hidden).toBe(true);

    // Show Detail at row 4 expands inner group
    session.execute(showHideDetailAtSelection(session.capture(), sheetId, { row: 4, column: 1 }, true)!);
    sheet = session.active.sheets[0]!;
    expect(sheet.rows.find(r => r.index === 4)?.hidden).toBeUndefined();

    // Collapse to level 1 hides all level 1+ rows; level 3 expands all
    session.execute(collapseOutlineToLevel(session.capture(), sheetId, 'row', 1)!);
    expect(session.active.sheets[0]!.rows.filter(r => r.hidden).map(r => r.index)).toEqual([2, 3, 4, 5]);
    session.execute(collapseOutlineToLevel(session.capture(), sheetId, 'row', 3)!);
    expect(session.active.sheets[0]!.rows.filter(r => r.hidden)).toEqual([]);

    // Cap at level 7
    for (let i = 0; i < 10; i++) {
      const cmd = groupAxis(session.capture(), sheetId, 'row', [{ start: 4, end: 5 }]);
      if (cmd) session.execute(cmd);
    }
    expect(maxOutlineLevel(session.active.sheets[0]!.rows)).toBe(7);

    // Ungroup rows 4..5 once, then Clear Outline
    session.execute(ungroupAxis(session.capture(), sheetId, 'row', [{ start: 4, end: 5 }])!);
    expect(maxOutlineLevel(session.active.sheets[0]!.rows)).toBe(6);

    session.execute(clearOutline(session.capture(), sheetId)!);
    expect(maxOutlineLevel(session.active.sheets[0]!.rows)).toBe(0);
    expect(maxOutlineLevel(session.active.sheets[0]!.columns)).toBe(0);

    // Undo restores outline
    session.undo();
    expect(maxOutlineLevel(session.active.sheets[0]!.rows)).toBe(6);
  });

  it('preserves outlineLevel and collapsed across style, border, and dimension changes', () => {
    const { session, sheetId } = makeSession();
    session.execute(groupAxis(session.capture(), sheetId, 'row', [{ start: 2, end: 3 }])!);
    const group = computeOutlineGroups(session.active.sheets[0]!.rows, true, documentLimits.rows)[0]!;
    session.execute(toggleOutlineGroup(session.capture(), sheetId, 'row', group, false)!);

    // Format row 2 and apply border on row 4 (summary row with collapsed: true)
    session.execute(formatStyles(
      session.capture(),
      [{ sheetId, row: 2, column: 1, rows: 1, columns: documentLimits.columns }],
      { bold: true },
    ));
    session.execute(applyBorderPreset(
      session.capture(),
      { sheetId, row: 4, column: 1, rows: 1, columns: documentLimits.columns },
      'bottom',
      { style: 'thin' },
    ));
    session.execute(changeDimensions(session.capture(), sheetId, 'row', [{ index: 2, size: 40 }]));

    const sheet = session.active.sheets[0]!;
    expect(sheet.rows.find(r => r.index === 2)?.outlineLevel).toBe(1);
    expect(sheet.rows.find(r => r.index === 2)?.hidden).toBe(true);
    expect(sheet.rows.find(r => r.index === 2)?.size).toBe(40);
    expect(sheet.rows.find(r => r.index === 4)?.collapsed).toBe(true);
  });

  it('applies Subtotals (summaryBelow=true & false), evaluates SUBTOTAL formulas accurately, and removes all cleanly', () => {
    const { session, makeId, sheetId } = makeSession([
      cell(1, 1, { kind: 'text', value: 'Region' }),
      cell(1, 2, { kind: 'text', value: 'Sales' }),
      cell(2, 1, { kind: 'text', value: 'East' }),
      cell(2, 2, { kind: 'number', value: 10 }),
      cell(3, 1, { kind: 'text', value: 'East' }),
      cell(3, 2, { kind: 'number', value: 20 }),
      cell(4, 1, { kind: 'text', value: 'West' }),
      cell(4, 2, { kind: 'number', value: 50 }),
    ]);

    const detected = detectSubtotalRange(session.active.sheets[0]!, { row: 2, column: 1 })!;
    expect(detected).toEqual({ row: 1, column: 1, rows: 4, columns: 2 });

    session.execute(applySubtotals(session.capture(), sheetId, {
      range: detected,
      groupByColumn: 1,
      functionCode: 9,
      subtotalColumns: [2],
      replaceCurrent: true,
      summaryBelow: true,
    }, makeId));

    const updatesBelow = calculateNative(session.active).updates;
    const sheet = session.active.sheets[0]!;
    expect(findCell(sheet, { row: 4, column: 1 })?.content).toEqual({ kind: 'text', value: 'East Total' });
    expect(updatesBelow.find(u => u.target.row === 4 && u.target.column === 2)?.cache).toEqual({ kind: 'number', value: 30 });
    expect(findCell(sheet, { row: 6, column: 1 })?.content).toEqual({ kind: 'text', value: 'West Total' });
    expect(updatesBelow.find(u => u.target.row === 6 && u.target.column === 2)?.cache).toEqual({ kind: 'number', value: 50 });
    expect(findCell(sheet, { row: 7, column: 1 })?.content).toEqual({ kind: 'text', value: 'Grand Total' });
    expect(updatesBelow.find(u => u.target.row === 7 && u.target.column === 2)?.cache).toEqual({ kind: 'number', value: 80 });
    expect(sheet.rows.filter(r => r.outlineLevel).map(r => [r.index, r.outlineLevel])).toEqual([
      [2, 2], [3, 2], [4, 1], [5, 2], [6, 1],
    ]);

    // Replace with summaryBelow: false (summary above)
    const fullRange = detectSubtotalRange(session.active.sheets[0]!, { row: 1, column: 1 })!;
    session.execute(applySubtotals(session.capture(), sheetId, {
      range: fullRange,
      groupByColumn: 1,
      functionCode: 9,
      subtotalColumns: [2],
      replaceCurrent: true,
      summaryBelow: false,
    }, makeId));

    const updatesAbove = calculateNative(session.active).updates;
    const aboveSheet = session.active.sheets[0]!;
    expect(aboveSheet.outline?.summaryBelow).toBe(false);
    expect(findCell(aboveSheet, { row: 2, column: 1 })?.content).toEqual({ kind: 'text', value: 'Grand Total' });
    expect(updatesAbove.find(u => u.target.row === 2 && u.target.column === 2)?.cache).toEqual({ kind: 'number', value: 80 });
    expect(findCell(aboveSheet, { row: 3, column: 1 })?.content).toEqual({ kind: 'text', value: 'East Total' });
    expect(updatesAbove.find(u => u.target.row === 3 && u.target.column === 2)?.cache).toEqual({ kind: 'number', value: 30 });

    // Remove All restores original 4-row data block
    const currentRange = detectSubtotalRange(session.active.sheets[0]!, { row: 1, column: 1 })!;
    session.execute(removeSubtotals(session.capture(), sheetId, currentRange)!);
    const cleaned = session.active.sheets[0]!;
    expect(cleaned.cells.map(c => [c.row, c.column])).toEqual([
      [1, 1], [1, 2], [2, 1], [2, 2], [3, 1], [3, 2], [4, 1], [4, 2],
    ]);
    expect(maxOutlineLevel(cleaned.rows)).toBe(0);
  });

  it('round-trips outline levels, collapsed flags, and sheet outline settings in native .exlt v1', async () => {
    const { session, sheetId } = makeSession([cell(1, 1, { kind: 'text', value: 'Header' })]);
    session.execute(setOutlineSettings(session.capture(), sheetId, { summaryBelow: false, summaryRight: false })!);
    session.execute(groupAxis(session.capture(), sheetId, 'row', [{ start: 2, end: 4 }])!);
    session.execute(groupAxis(session.capture(), sheetId, 'column', [{ start: 2, end: 3 }])!);
    const rowGroup = computeOutlineGroups(session.active.sheets[0]!.rows, false, documentLimits.rows)[0]!;
    session.execute(toggleOutlineGroup(session.capture(), sheetId, 'row', rowGroup, false)!);

    const saved = await saveNativePackage(session.active);
    const loaded: WorkbookDocument = await loadNativePackage(saved);
    const loadedSheet = loaded.sheets[0]!;

    expect(loadedSheet.outline).toEqual({ summaryBelow: false, summaryRight: false });
    expect(loadedSheet.rows.find(r => r.index === 1)?.collapsed).toBe(true);
    expect(loadedSheet.rows.filter(r => r.outlineLevel).map(r => [r.index, r.outlineLevel, r.hidden])).toEqual([
      [2, 1, true], [3, 1, true], [4, 1, true],
    ]);
    expect(loadedSheet.columns.filter(c => c.outlineLevel).map(c => [c.index, c.outlineLevel])).toEqual([
      [2, 1], [3, 1],
    ]);
  });

  it('autoOutline detects nested summary formulas across rows and columns', () => {
    const { session, sheetId } = makeSession([
      cell(1, 1, { kind: 'text', value: 'Item' }),
      cell(1, 2, { kind: 'text', value: 'Q1' }),
      cell(1, 3, { kind: 'text', value: 'Q2' }),
      cell(1, 4, { kind: 'text', value: 'Total' }),
      cell(2, 1, { kind: 'text', value: 'A' }),
      cell(2, 2, { kind: 'number', value: 10 }),
      cell(2, 3, { kind: 'number', value: 15 }),
      cell(2, 4, { kind: 'formula', source: '=B2+C2' }),
      cell(3, 1, { kind: 'text', value: 'B' }),
      cell(3, 2, { kind: 'number', value: 20 }),
      cell(3, 3, { kind: 'number', value: 25 }),
      cell(3, 4, { kind: 'formula', source: '=SUM(B3:C3)' }),
      cell(4, 1, { kind: 'text', value: 'Sub' }),
      cell(4, 2, { kind: 'formula', source: '=SUM(B2:B3)' }),
      cell(4, 3, { kind: 'formula', source: '=SUM(C2:C3)' }),
      cell(5, 1, { kind: 'text', value: 'C' }),
      cell(5, 2, { kind: 'number', value: 30 }),
      cell(6, 1, { kind: 'text', value: 'Grand' }),
      cell(6, 2, { kind: 'formula', source: '=SUM(B2:B5)' }),
    ]);

    const cmd = autoOutline(session.capture(), sheetId);
    expect(cmd).toBeDefined();
    session.execute(cmd!);

    const sheet = session.active.sheets[0]!;
    expect(sheet.rows.filter(r => r.outlineLevel).map(r => [r.index, r.outlineLevel])).toEqual([
      [2, 2], [3, 2], [4, 1], [5, 1],
    ]);
    expect(sheet.columns.filter(c => c.outlineLevel).map(c => [c.index, c.outlineLevel])).toEqual([
      [2, 1], [3, 1],
    ]);
  });

  it('inherits detail column number format, font, and alignment on Subtotal and Grand Total rows without light-mode textRgb/fillRgb (and skips number format for Count)', () => {
    const labelStyle = { fontFamily: 'Georgia', fontSize: 12, textRgb: '000000', fillRgb: 'D9E1F2', alignment: 'left', verticalAlignment: 'center' } as const;
    const amountStyle = { numberFormat: '$#,##0.00', fontFamily: 'Georgia', fontSize: 12, textRgb: '112233', fillRgb: 'D9E1F2', alignment: 'right', verticalAlignment: 'center' } as const;
    const { session, makeId, sheetId } = makeSession([
      cell(1, 1, { kind: 'text', value: 'Region' }),
      cell(1, 2, { kind: 'text', value: 'Sales' }),
      cell(2, 1, { kind: 'text', value: 'East' }, labelStyle),
      cell(2, 2, { kind: 'number', value: 1250 }, amountStyle),
      cell(3, 1, { kind: 'text', value: 'West' }, labelStyle),
      cell(3, 2, { kind: 'number', value: 750 }, amountStyle),
    ]);

    const sumCmd = applySubtotals(session.capture(), sheetId, {
      range: { row: 1, column: 1, rows: 3, columns: 2 },
      groupByColumn: 1,
      functionCode: 9,
      subtotalColumns: [2],
      replaceCurrent: true,
      summaryBelow: true,
    }, makeId);
    session.execute(sumCmd);

    const sumSheet = session.active.sheets[0]!;
    // Row 3: East Total; Row 5: West Total; Row 6: Grand Total
    expect(findCell(sumSheet, { row: 3, column: 1 })?.style).toEqual({
      fontFamily: 'Georgia', fontSize: 12, alignment: 'left', verticalAlignment: 'center', bold: true,
    });
    expect(findCell(sumSheet, { row: 3, column: 2 })?.style).toEqual({
      numberFormat: '$#,##0.00', fontFamily: 'Georgia', fontSize: 12, alignment: 'right', verticalAlignment: 'center', bold: true,
    });
    expect(findCell(sumSheet, { row: 6, column: 1 })?.style?.textRgb).toBeUndefined();
    expect(findCell(sumSheet, { row: 6, column: 1 })?.style?.fillRgb).toBeUndefined();
    expect(findCell(sumSheet, { row: 6, column: 2 })?.style).toEqual({
      numberFormat: '$#,##0.00', fontFamily: 'Georgia', fontSize: 12, alignment: 'right', verticalAlignment: 'center', bold: true,
    });

    // Count (3) and Count Numbers (2) must NOT inherit currency numberFormat.
    const countCmd = applySubtotals(session.capture(), sheetId, {
      range: { row: 1, column: 1, rows: 5, columns: 2 },
      groupByColumn: 1,
      functionCode: 3,
      subtotalColumns: [2],
      replaceCurrent: true,
      summaryBelow: true,
    }, makeId);
    session.execute(countCmd);

    const countSheet = session.active.sheets[0]!;
    expect(findCell(countSheet, { row: 3, column: 2 })?.style).toEqual({
      fontFamily: 'Georgia',
      fontSize: 12,
      alignment: 'right',
      verticalAlignment: 'center',
      bold: true,
    });
    expect(findCell(countSheet, { row: 6, column: 2 })?.style?.numberFormat).toBeUndefined();
  });

  it('detectDefaultSubtotalGroupByColumn picks sorted column or first contiguous grouped column before falling back to column 1', () => {
    // 1. Orders-like table: Order ID unique, Date unsorted, Region contiguous groups -> picks Region (col 3)
    const groupedSession = makeSession([
      cell(1, 1, { kind: 'text', value: 'Order ID' }),
      cell(1, 2, { kind: 'text', value: 'Date' }),
      cell(1, 3, { kind: 'text', value: 'Region' }),
      cell(1, 4, { kind: 'text', value: 'Revenue' }),
      cell(2, 1, { kind: 'text', value: 'SO-1005' }),
      cell(2, 2, { kind: 'text', value: '17-Jan' }),
      cell(2, 3, { kind: 'text', value: 'East' }),
      cell(2, 4, { kind: 'number', value: 100 }),
      cell(3, 1, { kind: 'text', value: 'SO-1010' }),
      cell(3, 2, { kind: 'text', value: '22-Jan' }),
      cell(3, 3, { kind: 'text', value: 'East' }),
      cell(3, 4, { kind: 'number', value: 200 }),
      cell(4, 1, { kind: 'text', value: 'SO-1008' }),
      cell(4, 2, { kind: 'text', value: '06-Jan' }),
      cell(4, 3, { kind: 'text', value: 'North' }),
      cell(4, 4, { kind: 'number', value: 300 }),
      cell(5, 1, { kind: 'text', value: 'SO-1011' }),
      cell(5, 2, { kind: 'text', value: '22-Jan' }),
      cell(5, 3, { kind: 'text', value: 'North' }),
      cell(5, 4, { kind: 'number', value: 400 }),
    ]);
    expect(detectDefaultSubtotalGroupByColumn(
      groupedSession.session.active.sheets[0]!,
      { row: 1, column: 1, rows: 5, columns: 4 },
    )).toBe(3);

    // 2. Recorded sheet.sortState takes priority when inside the subtotal range.
    const baseSheet = groupedSession.session.active.sheets[0]!;
    expect(detectDefaultSubtotalGroupByColumn(
      {
        ...baseSheet,
        sortState: {
          range: { row: 1, column: 1, rows: 5, columns: 4 },
          header: true,
          caseSensitive: false,
          levels: [{ column: 4, on: 'values', ascending: false }],
        },
      },
      { row: 1, column: 1, rows: 5, columns: 4 },
    )).toBe(4);

    // 3. No grouped/sorted column -> falls back to the first column in the range.
    const ungroupedSession = makeSession([
      cell(1, 1, { kind: 'text', value: 'Order ID' }),
      cell(1, 2, { kind: 'text', value: 'Region' }),
      cell(2, 1, { kind: 'text', value: 'SO-1' }),
      cell(2, 2, { kind: 'text', value: 'East' }),
      cell(3, 1, { kind: 'text', value: 'SO-2' }),
      cell(3, 2, { kind: 'text', value: 'West' }),
    ]);
    expect(detectDefaultSubtotalGroupByColumn(
      ungroupedSession.session.active.sheets[0]!,
      { row: 1, column: 1, rows: 3, columns: 2 },
    )).toBe(1);
  });

  it('inspects expanded/collapsed subtotals, removes subtotals on confirmed sort, and sorts collapsed subtotaled groups', () => {
    const { session, makeId, sheetId } = makeSession([
      cell(1, 1, { kind: 'text', value: 'Region' }),
      cell(1, 2, { kind: 'text', value: 'Units' }),
      cell(2, 1, { kind: 'text', value: 'East' }),
      cell(2, 2, { kind: 'number', value: 30 }),
      cell(3, 1, { kind: 'text', value: 'East' }),
      cell(3, 2, { kind: 'number', value: 10 }),
      cell(4, 1, { kind: 'text', value: 'West' }),
      cell(4, 2, { kind: 'number', value: 5 }),
    ]);

    expect(inspectSubtotalsInRange(
      session.active.sheets[0]!,
      { row: 1, column: 1, rows: 4, columns: 2 },
      true,
    )).toEqual({ hasSubtotals: false, hasVisibleDetailRows: false });

    session.execute(applySubtotals(session.capture(), sheetId, {
      range: { row: 1, column: 1, rows: 4, columns: 2 },
      groupByColumn: 1,
      functionCode: 9,
      subtotalColumns: [2],
      replaceCurrent: true,
      summaryBelow: true,
    }, makeId));

    // Expanded subtotals -> both flags true.
    expect(inspectSubtotalsInRange(
      session.active.sheets[0]!,
      { row: 1, column: 1, rows: 7, columns: 2 },
      true,
    )).toEqual({ hasSubtotals: true, hasVisibleDetailRows: true });

    // Calculate caches so SUBTOTAL values are populated on summary rows.
    const req = session.beginNativeCalculation('test');
    const calc = calculateNative(req.document);
    expect(session.tryCommitNativeCalculation({
      kind: 'native-calculated',
      protocolVersion: req.protocolVersion,
      requestId: req.requestId,
      sessionId: req.sessionId,
      revision: req.revision,
      generation: req.generation,
      sourceFingerprint: req.sourceFingerprint,
      runtimeFingerprint: req.runtimeFingerprint,
      updates: calc.updates,
    })).toBe(true);

    // 1. Collapsed level 2 -> hasSubtotals=true, hasVisibleDetailRows=false -> sort groups by Units ascending (West 5 before East 40).
    session.execute(collapseOutlineToLevel(session.capture(), sheetId, 'row', 2)!);
    expect(inspectSubtotalsInRange(
      session.active.sheets[0]!,
      { row: 1, column: 1, rows: 7, columns: 2 },
      true,
    )).toEqual({ hasSubtotals: true, hasVisibleDetailRows: false });

    session.execute(sortCollapsedSubtotalGroups(
      session.capture(),
      sheetId,
      { row: 1, column: 1, rows: 7, columns: 2 },
      [{ column: 2, on: 'values', ascending: true }],
      true,
      false,
    ));

    const collapsedSorted = session.active.sheets[0]!;
    expect(findCell(collapsedSorted, { row: 2, column: 1 })?.content).toEqual({ kind: 'text', value: 'West' });
    expect(findCell(collapsedSorted, { row: 3, column: 1 })?.content).toEqual({ kind: 'text', value: 'West Total' });
    expect(findCell(collapsedSorted, { row: 3, column: 2 })?.content).toEqual({ kind: 'formula', source: '=SUBTOTAL(9,B2:B2)' });
    expect(findCell(collapsedSorted, { row: 4, column: 2 })?.content).toEqual({ kind: 'number', value: 30 });
    expect(findCell(collapsedSorted, { row: 6, column: 1 })?.content).toEqual({ kind: 'text', value: 'East Total' });
    expect(findCell(collapsedSorted, { row: 6, column: 2 })?.content).toEqual({ kind: 'formula', source: '=SUBTOTAL(9,B4:B5)' });
    expect(findCell(collapsedSorted, { row: 7, column: 1 })?.content).toEqual({ kind: 'text', value: 'Grand Total' });
    // Detail rows stay hidden while group summary rows stay visible.
    expect(collapsedSorted.rows.find(r => r.index === 2)?.hidden).toBe(true);
    expect(collapsedSorted.rows.find(r => r.index === 3)?.hidden).not.toBe(true);

    // Undo restores original East-first group order; removeSubtotalsAndSort strips subtotals + sorts details.
    session.undo();
    session.execute(removeSubtotalsAndSort(
      session.capture(),
      sheetId,
      { row: 1, column: 1, rows: 7, columns: 2 },
      [{ column: 2, on: 'values', ascending: true }],
      true,
      false,
    ));
    const strippedSorted = session.active.sheets[0]!;
    expect(strippedSorted.rows.some(r => (r.outlineLevel ?? 0) > 0)).toBe(false);
    expect([2, 3, 4].map(r => findCell(strippedSorted, { row: r, column: 2 })?.content)).toEqual([
      { kind: 'number', value: 5 },
      { kind: 'number', value: 10 },
      { kind: 'number', value: 30 },
    ]);
    // Single-step undo restores subtotals and original order cleanly.
    session.undo();
    expect(findCell(session.active.sheets[0]!, { row: 4, column: 1 })?.content).toEqual({ kind: 'text', value: 'East Total' });
  });
});
