import { describe, expect, it } from 'vitest';
import { createPivotTable } from '../../src/application/pivot-commands';
import {
  deleteCustomTimelineStyle,
  deleteTimeline,
  insertTimelines,
  reorderTimeline,
  saveCustomTimelineStyle,
  setDefaultTimelineStyle,
  setPivotFilterConnections,
  setTimelineRange,
  updateTimeline,
} from '../../src/application/timeline-commands';
import { insertSlicers, updateSlicer } from '../../src/application/slicer-commands';
import {
  groupFloatingObjects,
  pasteFloatingObjects,
  reorderFloatingObjects,
  ungroupFloatingObjects,
  updateFloatingPlacements,
} from '../../src/application/floating-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { detectPivotDateFields, extractTimelineDateBounds, formatPivotItemLabel } from '../../src/calculation/pivot-engine';
import { findCell, newWorkbook, type CellDocument } from '../../src/core/workbook';
import type { CustomTimelineStyle } from '../../src/core/timeline';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';

function makeGuidFactory(prefix = '0') {
  let n = 0;
  const p = prefix.padStart(4, '0').slice(0, 4);
  return () => `00000000-${p}-4000-8000-${String(++n).padStart(12, '0')}`;
}

function makeDatePivotSession() {
  const makeId = makeGuidFactory('1000');
  const base = newWorkbook(makeId);
  const sheet = base.sheets[0]!;
  const sheetId = sheet.id;

  const rows: (readonly (string | number)[])[] = [
    ['Date', 'Region', 'Amount'],
    ['2025-01-10', 'East', 100],
    ['2025-02-14', 'East', 200],
    ['2025-03-20', 'West', 300],
    ['2025-04-05', 'West', 400],
  ];

  const cells: CellDocument[] = [];
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r]!.length; c++) {
      const value = rows[r]![c]!;
      cells.push({
        id: makeId(),
        row: r + 1,
        column: c + 1,
        content: typeof value === 'number'
          ? { kind: 'number', value }
          : { kind: 'text', value },
      });
    }
  }

  const seeded = {
    ...base,
    sheets: [{ ...sheet, cells }],
  };
  const session = new WorkbookSession(seeded, { makeId });

  const pivotCmd = createPivotTable(
    session.capture(),
    {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 5, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Amount', aggregation: 'sum' }],
    },
    makeId,
  );
  session.execute(pivotCmd);
  const pivotId = session.capture().document.pivots![0]!.id;
  return { session, sheetId, pivotId, makeId };
}

function getGrandTotal(session: WorkbookSession, sheetId: string): number | undefined {
  const sheet = session.capture().document.sheets.find(s => s.id === sheetId)!;
  let maxRow: number | undefined;
  for (const cell of sheet.cells) {
    if (cell.spillKind === 'pivot' && cell.content.kind === 'number' && cell.column === 6) {
      if (maxRow === undefined || cell.row > maxRow) maxRow = cell.row;
    }
  }
  if (maxRow === undefined) return undefined;
  const cell = findCell(sheet, { row: maxRow, column: 6 });
  return cell?.content.kind === 'number' ? cell.content.value : undefined;
}

describe('Timeline commands, filtering, styles, grouping, and persistence', () => {
  it('detects date fields and filters PivotTable records by timeline range with undo/redo', () => {
    const { session, sheetId, pivotId, makeId } = makeDatePivotSession();
    const doc = session.capture().document;
    const pivot = doc.pivots!.find(p => p.id === pivotId)!;

    expect(detectPivotDateFields(doc, pivot)).toEqual(['Date']);
    expect(getGrandTotal(session, sheetId)).toBe(1000);

    const ins = insertTimelines(session.capture(), pivotId, ['Date'], makeId);
    session.execute(ins.command);
    const timelineId = ins.timelineIds[0]!;
    expect(session.capture().document.timelines).toHaveLength(1);

    const bounds = extractTimelineDateBounds(session.capture().document, [pivotId], 'Date');
    expect(bounds?.minDate).toBe('2025-01-10');
    expect(bounds?.maxDate).toBe('2025-04-05');
    expect(bounds?.populatedDates.size).toBe(4);

    // Filter to Jan-Feb 2025 -> 100 + 200 = 300
    session.execute(setTimelineRange(session.capture(), timelineId, '2025-01-01', '2025-02-28', makeId));
    expect(getGrandTotal(session, sheetId)).toBe(300);

    // Delete filtered timeline -> PivotTable returns to 1000
    session.execute(deleteTimeline(session.capture(), timelineId, makeId));
    expect(session.capture().document.timelines).toBeUndefined();
    expect(getGrandTotal(session, sheetId)).toBe(1000);

    // Undo delete -> timeline restored and PivotTable filtered back to 300
    session.undo();
    expect(session.capture().document.timelines).toHaveLength(1);
    expect(getGrandTotal(session, sheetId)).toBe(300);
  });

  it('supports updating level/show flags, custom styles, default style, and filter connections', () => {
    const { session, pivotId, makeId } = makeDatePivotSession();
    const sIns = insertSlicers(session.capture(), pivotId, ['Region'], makeId);
    session.execute(sIns.command);
    const tIns = insertTimelines(session.capture(), pivotId, ['Date'], makeId);
    session.execute(tIns.command);
    const slicerId = sIns.slicerIds[0]!;
    const timelineId = tIns.timelineIds[0]!;

    session.execute(updateTimeline(session.capture(), timelineId, {
      level: 'quarters',
      caption: 'Order Date',
      showHeader: false,
      showScrollbar: false,
      showSelectionLabel: true,
      showTimeLevel: false,
    }, makeId));
    const tl = session.capture().document.timelines!.find(t => t.id === timelineId)!;
    expect(tl.level).toBe('quarters');
    expect(tl.caption).toBe('Order Date');
    expect(tl.showHeader).toBe(false);
    expect(tl.showScrollbar).toBe(false);
    expect(tl.showTimeLevel).toBe(false);

    const custom: CustomTimelineStyle = {
      id: 'CustomTimelineStyle_Slate',
      name: 'Slate',
      elements: {
        wholeTimeline: { fillRgb: '182028', borderRgb: '4E79A7' },
        selectedTimeBlock: { fillRgb: '4E79A7' },
      },
    };
    session.execute(saveCustomTimelineStyle(session.capture(), custom, {
      applyToTimelineId: timelineId,
      setAsDefault: true,
    }));
    expect(session.capture().document.defaultTimelineStyle).toBe(custom.id);
    expect(session.capture().document.timelines![0]!.style).toBe(custom.id);

    session.execute(deleteCustomTimelineStyle(session.capture(), custom.id));
    expect(session.capture().document.timelines![0]!.style).toBe('TimeSlicerStyleLight1');
    expect(session.capture().document.defaultTimelineStyle).toBeUndefined();

    session.execute(setDefaultTimelineStyle(session.capture(), 'TimeSlicerStyleDark2'));
    expect(session.capture().document.defaultTimelineStyle).toBe('TimeSlicerStyleDark2');

    // Disconnect timeline via Filter Connections
    session.execute(setPivotFilterConnections(session.capture(), pivotId, [slicerId], [], makeId));
    expect(session.capture().document.timelines![0]!.pivotIds).toEqual([]);
    expect(session.capture().document.slicers![0]!.pivotIds).toEqual([pivotId]);
  });

  it('groups, ungroups, and reorders a Slicer and Timeline together', () => {
    const { session, sheetId, pivotId, makeId } = makeDatePivotSession();
    const sIns = insertSlicers(session.capture(), pivotId, ['Region'], makeId);
    session.execute(sIns.command);
    const tIns = insertTimelines(session.capture(), pivotId, ['Date'], makeId);
    session.execute(tIns.command);
    const slicerId = sIns.slicerIds[0]!;
    const timelineId = tIns.timelineIds[0]!;

    session.execute(groupFloatingObjects(
      session.capture(),
      sheetId,
      [{ kind: 'slicer', id: slicerId }, { kind: 'timeline', id: timelineId }],
      makeId,
    ));
    const g1 = session.capture().document.slicers![0]!.groupId;
    const g2 = session.capture().document.timelines![0]!.groupId;
    expect(g1).toBeDefined();
    expect(g1).toBe(g2);

    session.execute(reorderTimeline(session.capture(), timelineId, 'bringToFront'));
    expect(session.capture().document.timelines![0]!.zIndex).toBeGreaterThan(
      session.capture().document.slicers![0]!.zIndex ?? 0,
    );

    session.execute(updateFloatingPlacements(session.capture(), sheetId, {
      slicers: [{ id: slicerId, patch: { offsetX: 25, offsetY: 15 } }],
      timelines: [{ id: timelineId, patch: { offsetX: 25, offsetY: 15 } }],
    }, 'Move Objects'));
    expect(session.capture().document.slicers![0]!.anchor.offsetX).toBe(25);
    expect(session.capture().document.timelines![0]!.anchor.offsetX).toBe(25);

    session.execute(reorderFloatingObjects(
      session.capture(),
      sheetId,
      [{ kind: 'slicer', id: slicerId }, { kind: 'timeline', id: timelineId }],
      'sendToBack',
    ));

    session.execute(ungroupFloatingObjects(session.capture(), sheetId, [g1!]));
    expect(session.capture().document.slicers![0]!.groupId).toBeUndefined();
    expect(session.capture().document.timelines![0]!.groupId).toBeUndefined();

    // Paste duplicated Slicer + Timeline via pasteFloatingObjects
    const pasted = pasteFloatingObjects(
      session.capture(),
      sheetId,
      {
        drawings: [],
        media: [],
        charts: [],
        inkStrokes: [],
        slicers: [session.capture().document.slicers![0]!],
        timelines: [session.capture().document.timelines![0]!],
      },
      makeId,
    );
    session.execute(pasted.command);
    expect(pasted.createdSlicerIds).toHaveLength(1);
    expect(pasted.createdTimelineIds).toHaveLength(1);
    expect(session.capture().document.slicers).toHaveLength(2);
    expect(session.capture().document.timelines).toHaveLength(2);
  });

  it('round-trips timelines and custom timeline styles through native .exlt v1', async () => {
    const { session, pivotId, makeId } = makeDatePivotSession();
    const tIns = insertTimelines(session.capture(), pivotId, ['Date'], makeId);
    session.execute(tIns.command);
    const timelineId = tIns.timelineIds[0]!;
    session.execute(setTimelineRange(session.capture(), timelineId, '2025-02-01', '2025-03-31', makeId));
    const custom: CustomTimelineStyle = {
      id: 'CustomTimelineStyle_RT',
      name: 'RoundTrip',
      elements: { header: { textRgb: 'FFAA00', bold: true } },
    };
    session.execute(saveCustomTimelineStyle(session.capture(), custom, {
      applyToTimelineId: timelineId,
      setAsDefault: true,
    }));

    const blob = await saveNativePackage(session.capture().document);
    const loaded = await loadNativePackage(blob);
    expect(loaded.defaultTimelineStyle).toBe(custom.id);
    expect(loaded.customTimelineStyles).toHaveLength(1);
    expect(loaded.timelines).toHaveLength(1);
    expect(loaded.timelines![0]).toMatchObject({
      caption: 'Date',
      fieldName: 'Date',
      level: 'months',
      startDate: '2025-02-01',
      endDate: '2025-03-31',
      style: custom.id,
    });
  });

  it('round-trips timelines through OOXML .xlsx export and import', async () => {
    const { session, pivotId, makeId } = makeDatePivotSession();
    const tIns = insertTimelines(session.capture(), pivotId, ['Date'], makeId);
    session.execute(tIns.command);
    const timelineId = tIns.timelineIds[0]!;
    session.execute(updateTimeline(session.capture(), timelineId, {
      level: 'quarters',
      style: 'TimeSlicerStyleDark3',
      showHeader: true,
      showScrollbar: false,
    }, makeId));
    session.execute(setTimelineRange(session.capture(), timelineId, '2025-01-01', '2025-03-31', makeId));

    const exported = await writeXlsx(session.capture().document);
    const imported = await importXlsx(exported.blob, { makeId: makeGuidFactory('3000') });
    expect(imported.document.timelines).toHaveLength(1);
    expect(imported.document.timelines![0]).toMatchObject({
      caption: 'Date',
      fieldName: 'Date',
      level: 'quarters',
      style: 'TimeSlicerStyleDark3',
      startDate: '2025-01-01',
      endDate: '2025-03-31',
      showHeader: true,
      showScrollbar: false,
    });
  });

  it('imports grouped Slicer, Timeline, and Shape from c:\\Temp\\SalesDashboard.xlsx with shared groupId', async () => {
    const { readFileSync, existsSync } = await import('node:fs');
    const filePath = 'c:\\Temp\\SalesDashboard.xlsx';
    if (!existsSync(filePath)) return;
    const bytes = readFileSync(filePath);
    const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const imported = await importXlsx(blob, { makeId: makeGuidFactory('4000') });

    const slicers = imported.document.slicers ?? [];
    const timelines = imported.document.timelines ?? [];
    const drawings = imported.document.drawings ?? [];

    const date1 = slicers.find(s => s.name === 'Date_1');
    const date2 = slicers.find(s => s.name === 'Date_2');
    const tlDate = timelines.find(t => t.name === 'Date');
    const arrow = drawings.find(d => d.name.includes('Arrow'));

    expect(date1).toBeDefined();
    expect(date2).toBeDefined();
    expect(tlDate).toBeDefined();
    expect(arrow).toBeDefined();

    // Ungrouped Date 1 has non-zero column offset from anchor
    expect(date1!.groupId).toBeUndefined();
    expect(date1!.anchor.column).toBeGreaterThan(40);
    expect(date1!.anchor.offsetX).toBeGreaterThan(0);

    // Date 2 (Slicer), Date (Timeline), and Arrow (Shape) share the exact same groupId
    expect(date2!.groupId).toBeDefined();
    expect(tlDate!.groupId).toBe(date2!.groupId);
    expect(arrow!.groupId).toBe(date2!.groupId);

    // Timeline inclusive selection matches Excel XML (2026-01-01 to 2026-07-31)
    expect(tlDate!.startDate).toBe('2026-01-01');
    expect(tlDate!.endDate).toBe('2026-07-31');

    // All 121 Date slicer items are marked s="1" in Excel XML => unfiltered (selectedItems omitted)
    expect(date1!.selectedItems).toBeUndefined();
    expect(date2!.selectedItems).toBeUndefined();

    // Date serial formats properly as a date label instead of raw serial 46023
    expect(formatPivotItemLabel(46023, 'yyyy-mm-dd')).toBe('2026-01-01');

    // PivotTable has populated data rows (not empty!)
    const pivot = imported.document.pivots![0]!;
    const pivotSheet = imported.document.sheets.find(s => s.id === pivot.target.sheetId)!;
    const pivotNumbers = pivotSheet.cells.filter(c => c.spillKind === 'pivot' && c.content.kind === 'number');
    expect(pivotNumbers.length).toBeGreaterThan(0);
  });

  it('exports c:\\Temp\\SalesDashboard.xlsx with Excel-valid OOXML timeline and pivot parts', async () => {
    const { readFileSync, existsSync } = await import('node:fs');
    const { BlobReader, TextWriter, ZipReader } = await import('@zip.js/zip.js');
    const filePath = 'c:\\Temp\\SalesDashboard.xlsx';
    if (!existsSync(filePath)) return;

    const bytes = readFileSync(filePath);
    const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const imported = await importXlsx(blob, { makeId: makeGuidFactory('5000') });
    const exported = await writeXlsx(imported.document);

    const reader = new ZipReader(new BlobReader(exported.blob), { useWebWorkers: false });
    const entries = await reader.getEntries();
    const readXml = async (name: string): Promise<string> => {
      const entry = entries.find(e => e.filename === name);
      if (!entry || entry.directory) throw new Error(`Missing zip entry: ${name}`);
      return entry.getData(new TextWriter());
    };

    const workbookXml = await readXml('xl/workbook.xml');
    expect(workbookXml).toContain('uri="{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}"');
    expect(workbookXml).toContain('uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}"');
    expect(workbookXml).toContain('<x14:slicerCaches>');
    expect(workbookXml).not.toContain('{9260A510-F301-46a8-8635-F512D64BE5F5}');

    const sheet3Xml = await readXml('xl/worksheets/sheet3.xml');
    const sheet3RelsXml = await readXml('xl/worksheets/_rels/sheet3.xml.rels');
    expect(sheet3Xml).toContain('uri="{7E03D99C-DC04-49d9-9315-930204A7B6E9}"');
    expect(sheet3Xml).toContain('uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}"');
    expect(sheet3Xml).toContain('<x14:slicerList>');
    const tlRefMatch = /<x15:timelineRef r:id="([^"]+)"\/>/u.exec(sheet3Xml);
    expect(tlRefMatch).not.toBeNull();
    expect(sheet3RelsXml).toContain(`Id="${tlRefMatch![1]}"`);
    const slRefMatch = /<x14:slicer r:id="([^"]+)"\/>/u.exec(sheet3Xml);
    expect(slRefMatch).not.toBeNull();
    expect(sheet3RelsXml).toContain(`Id="${slRefMatch![1]}"`);

    const slicer1Xml = await readXml('xl/slicers/slicer1.xml');
    expect(slicer1Xml).toContain('<slicers ');
    const slicerCache1Xml = await readXml('xl/slicerCaches/slicerCache1.xml');
    expect(slicerCache1Xml).toContain('<slicerCacheDefinition ');
    expect(slicerCache1Xml).toContain('pivotCacheId="1"');
    expect(slicerCache1Xml).toContain('<items count="121">');

    const tlCacheXml = await readXml('xl/timelineCaches/timelineCacheDefinition1.xml');
    expect(tlCacheXml).toContain('<bounds startDate="2026-01-01T00:00:00" endDate="2027-01-01T00:00:00"/>');

    const cacheDefXml = await readXml('xl/pivotCache/pivotCacheDefinition1.xml');
    expect(cacheDefXml).toContain('<groupItems ');
    expect(cacheDefXml).toContain('<d v="');
    expect(cacheDefXml).toContain('<fieldGroup par="10"/>');
    expect(cacheDefXml).toContain('<x14:pivotCacheDefinition pivotCacheId="1"/>');

    const pivotTableXml = await readXml('xl/pivotTables/pivotTable1.xml');
    expect(pivotTableXml).toContain('<colItems ');
    expect(pivotTableXml).toMatch(/<pivotField axis="axisCol" showAll="0"><items count="\d+">/u);
    expect(pivotTableXml).toContain('<filter fld="1" type="dateBetween"');
    expect(pivotTableXml).toContain('<x15:pivotFilter useWholeDay="1"/>');
    expect(pivotTableXml.indexOf('<pivotTableStyleInfo')).toBeGreaterThan(-1);
    expect(pivotTableXml.indexOf('<pivotTableStyleInfo')).toBeLessThan(pivotTableXml.indexOf('<filters '));

    const drawing2Xml = await readXml('xl/drawings/drawing2.xml');
    expect(drawing2Xml).toContain('<xdr:grpSp>');
    expect(drawing2Xml).toContain('<mc:AlternateContent');
    expect(drawing2Xml).toContain('<sle:slicer ');
    expect(drawing2Xml).toContain('<tsle:timeslicer ');
    expect(drawing2Xml).not.toContain('<!-- to:');

    const chart2Xml = await readXml('xl/charts/chart2.xml');
    expect(chart2Xml).toContain('<c:formatCode>mmm</c:formatCode>');
    expect(chart2Xml).toContain('<c:numFmt formatCode="mmm" sourceLinked="1"/>');

    await reader.close();

    // Clean re-import preserves PivotTable, Slicers, Timeline, and shared groupId across Slicer + Timeline + Shape
    const reimported = await importXlsx(exported.blob, { makeId: makeGuidFactory('6000') });
    expect(reimported.document.pivots?.length ?? 0).toBeGreaterThanOrEqual(1);
    expect(reimported.document.slicers?.length ?? 0).toBe(2);
    expect(reimported.document.timelines?.length ?? 0).toBeGreaterThanOrEqual(1);
    const reDate2 = reimported.document.slicers!.find(s => s.name === 'Date_2');
    const reTl = reimported.document.timelines!.find(t => t.name === 'Date');
    const reArrow = (reimported.document.drawings ?? []).find(d => d.name.includes('Arrow'));
    expect(reDate2?.groupId).toBeDefined();
    expect(reTl?.groupId).toBe(reDate2?.groupId);
    expect(reArrow?.groupId).toBe(reDate2?.groupId);
  });

  it('sorts slicer items with Use Custom Lists and persists useCustomLists in .exlt and .xlsx', async () => {
    const { comparePivotLabels } = await import('../../src/calculation/pivot-engine');
    const months = ['Apr', 'Jan', 'Mar', 'Feb'];
    expect([...months].sort((a, b) => comparePivotLabels(a, b, true))).toEqual(['Jan', 'Feb', 'Mar', 'Apr']);
    expect([...months].sort((a, b) => comparePivotLabels(a, b, false))).toEqual(['Apr', 'Feb', 'Jan', 'Mar']);

    const customList = [['Low', 'Medium', 'High']];
    expect(['High', 'Low', 'Medium'].sort((a, b) => comparePivotLabels(a, b, true, customList))).toEqual(['Low', 'Medium', 'High']);
    expect(['High', 'Low', 'Medium'].sort((a, b) => comparePivotLabels(a, b, false, customList))).toEqual(['High', 'Low', 'Medium']);

    const { session, pivotId, makeId } = makeDatePivotSession();
    const sIns = insertSlicers(session.capture(), pivotId, ['Region'], makeId);
    session.execute(sIns.command);
    const slicerId = sIns.slicerIds[0]!;
    session.execute(updateSlicer(session.capture(), slicerId, { useCustomLists: false }, makeId));
    expect(session.capture().document.slicers![0]!.useCustomLists).toBe(false);

    // .exlt round-trip
    const exltBlob = await saveNativePackage(session.capture().document);
    const reloaded = await loadNativePackage(exltBlob);
    expect(reloaded.slicers![0]!.useCustomLists).toBe(false);

    // .xlsx round-trip
    const { BlobReader, TextWriter, ZipReader } = await import('@zip.js/zip.js');
    const exported = await writeXlsx(session.capture().document);
    const reader = new ZipReader(new BlobReader(exported.blob), { useWebWorkers: false });
    const entries = await reader.getEntries();
    const scEntry = entries.find(e => e.filename === 'xl/slicerCaches/slicerCache1.xml');
    expect(scEntry).toBeDefined();
    if (!scEntry || scEntry.directory) throw new Error('Missing slicerCache1.xml');
    const scXml = await scEntry.getData(new TextWriter());
    await reader.close();
    expect(scXml).toContain('customListSort="0"');

    const reimported = await importXlsx(exported.blob, { makeId: makeGuidFactory('7000') });
    expect(reimported.document.slicers![0]!.useCustomLists).toBe(false);
  });

  it('fills header background styles with no gaps across multi-level column PivotTable headers when timeline filters', async () => {
    const { readFileSync, existsSync } = await import('node:fs');
    const filePath = 'c:\\Temp\\SalesDashboard.xlsx';
    if (!existsSync(filePath)) return;

    const bytes = readFileSync(filePath);
    const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const imported = await importXlsx(blob, { makeId: makeGuidFactory('8000') });
    const makeId = makeGuidFactory('9000');
    const session = new WorkbookSession(imported.document, { makeId });
    const timeline = session.capture().document.timelines![0]!;

    session.execute(setTimelineRange(session.capture(), timeline.id, '2026-01-01', '2026-02-28', makeId));
    const doc = session.capture().document;
    const pivot = doc.pivots![0]!;
    const sheet = doc.sheets.find(s => s.id === pivot.target.sheetId)!;
    const extent = pivot.extent!;
    const headerRowCount = Math.max(1, pivot.columns.length) + 1;

    for (let r = extent.row; r < extent.row + headerRowCount; r++) {
      for (let c = extent.column; c < extent.column + extent.columns; c++) {
        const cell = findCell(sheet, { row: r, column: c });
        expect(cell?.spillKind, `expected pivot cell at (${r}, ${c})`).toBe('pivot');
        expect(cell?.style?.fillRgb, `expected header fill at (${r}, ${c})`).toBeDefined();
      }
    }
  });

  it('emits expand/collapse toggle buttons on grouped column headers and collapses/expands them', async () => {
    const { readFileSync, existsSync } = await import('node:fs');
    const { computePivotOverlays } = await import('../../src/calculation/pivot-engine');
    const { togglePivotCollapse } = await import('../../src/application/pivot-commands');
    const filePath = 'c:\\Temp\\SalesDashboard.xlsx';
    if (!existsSync(filePath)) return;

    const bytes = readFileSync(filePath);
    const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const imported = await importXlsx(blob, { makeId: makeGuidFactory('a000') });
    const makeId = makeGuidFactory('b000');
    const session = new WorkbookSession(imported.document, { makeId });

    const initialDoc = session.capture().document;
    const pivot0 = initialDoc.pivots![0]!;
    const expandedWidth = pivot0.extent!.columns;
    const overlays0 = computePivotOverlays(initialDoc, pivot0.target.sheetId);
    const colToggles0 = overlays0[0]!.toggles;
    const czechia0 = colToggles0.find(t => t.label === 'Czechia');
    expect(czechia0).toBeDefined();
    expect(czechia0!.collapsed).toBe(false);
    const pivotSheet0 = initialDoc.sheets.find(s => s.id === pivot0.target.sheetId)!;
    const czechiaCell = findCell(pivotSheet0, { row: czechia0!.row, column: czechia0!.column });
    expect(czechiaCell?.style?.alignment).toBe('left');
    expect(czechiaCell?.style?.indent).toBe(1);
    for (const region of ['Czechia', 'France', 'Germany', 'Netherlands', 'Spain']) {
      expect(colToggles0.some(t => t.label === region && !t.collapsed), `expected toggle for ${region}`).toBe(true);
    }

    // Collapse Czechia
    session.execute(togglePivotCollapse(session.capture(), pivot0.id, czechia0!.key, makeId));
    const collapsedDoc = session.capture().document;
    const collapsedPivot = collapsedDoc.pivots![0]!;
    expect(collapsedPivot.extent!.columns).toBeLessThan(expandedWidth);
    const czechia1 = computePivotOverlays(collapsedDoc, collapsedPivot.target.sheetId)[0]!.toggles.find(t => t.label === 'Czechia');
    expect(czechia1?.collapsed).toBe(true);

    // Expand Czechia back
    session.execute(togglePivotCollapse(session.capture(), collapsedPivot.id, czechia1!.key, makeId));
    const reExpandedDoc = session.capture().document;
    const reExpandedPivot = reExpandedDoc.pivots![0]!;
    expect(reExpandedPivot.extent!.columns).toBe(expandedWidth);
    const czechia2 = computePivotOverlays(reExpandedDoc, reExpandedPivot.target.sheetId)[0]!.toggles.find(t => t.label === 'Czechia');
    expect(czechia2?.collapsed).toBe(false);
  });

  it('imports slicer selection accurately from multi-cache workbook Basic-Pivot-Table-In-Excel.xlsx', async () => {
    const { readFileSync, existsSync } = await import('node:fs');
    const filePath = 'c:\\Temp\\Excel tests\\Basic-Pivot-Table-In-Excel.xlsx';
    if (!existsSync(filePath)) return;

    const bytes = readFileSync(filePath);
    const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const imported = await importXlsx(blob, { makeId: makeGuidFactory('c000') });

    const ex1Pivot2Sheet = imported.document.sheets.find(s => s.name === 'Ex 1 Pivot 2')!;
    expect(ex1Pivot2Sheet).toBeDefined();
    const productSlicer = (imported.document.slicers ?? []).find(s => s.sheetId === ex1Pivot2Sheet.id);
    expect(productSlicer).toBeDefined();
    expect(productSlicer!.selectedItems).toEqual(['Potato Chips']);

    // Filtered PivotTable Grand Total matches Excel's rounded $1,652 (not unfiltered $33,576)
    const grandTotals = ex1Pivot2Sheet.cells
      .filter(c => c.spillKind === 'pivot' && c.content.kind === 'number')
      .map(c => (c.content.kind === 'number' ? c.content.value : 0));
    expect(grandTotals.some(v => Math.round(v) === 1652)).toBe(true);
  });
});
