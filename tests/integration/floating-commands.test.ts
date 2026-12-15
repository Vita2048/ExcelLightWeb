import { describe, expect, it } from 'vitest';
import { createChart } from '../../src/application/chart-commands';
import { insertShape } from '../../src/application/drawing-commands';
import {
  canRotateFloatingSelection,
  capabilitiesForKind,
  deleteFloatingObjects,
  groupFloatingObjects,
  pasteFloatingObjects,
  reorderFloatingObjects,
  ungroupFloatingObjects,
  type FloatingObjectRef,
} from '../../src/application/floating-commands';
import { addInkStroke } from '../../src/application/ink-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { newWorkbook } from '../../src/core/workbook';
import { sameAuthoredWorkbook } from '../../src/core/workbook-delta';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('unified floating object capabilities, grouping, paste/delete, and .exlt round-trip', () => {
  it('enforces Excel rotation capability rules across ungrouped and grouped selections', () => {
    expect(capabilitiesForKind('drawing').rotate).toBe(true);
    expect(capabilitiesForKind('ink').rotate).toBe(true);
    expect(capabilitiesForKind('chart').rotate).toBe(false);

    const chartOnly: FloatingObjectRef[] = [{ kind: 'chart', id: 'c1' }];
    const shapeAndInk: FloatingObjectRef[] = [{ kind: 'drawing', id: 'd1' }, { kind: 'ink', id: 'i1' }];
    const chartAndShape: FloatingObjectRef[] = [{ kind: 'chart', id: 'c1' }, { kind: 'drawing', id: 'd1' }];

    expect(canRotateFloatingSelection([], false)).toBe(false);
    expect(canRotateFloatingSelection(chartOnly, false)).toBe(false);
    expect(canRotateFloatingSelection(shapeAndInk, false)).toBe(true);
    expect(canRotateFloatingSelection(shapeAndInk, true)).toBe(true);
    expect(canRotateFloatingSelection(chartAndShape, false)).toBe(true);
    expect(canRotateFloatingSelection(chartAndShape, true)).toBe(false);
  });

  it('groups/ungroups Chart + Shape + Ink, coalesces z-order, and round-trips ChartDocument.groupId in .exlt v1', async () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(
      insertShape(session.capture(), {
        preset: 'ellipse',
        placement: { sheetId, row: 1, column: 1, offsetX: 5, offsetY: 5, width: 90, height: 60 },
      }, makeId),
    );
    const bgShape = session.active.drawings![0]!;

    session.execute(
      createChart(session.capture(), {
        source: { kind: 'range', formula: '=Sheet1!$A$1:$B$2' },
        placement: { sheetId, row: 3, column: 1, offsetX: 10, offsetY: 10, width: 320, height: 220 },
      }, makeId),
    );
    session.execute(
      insertShape(session.capture(), {
        preset: 'rect',
        placement: { sheetId, row: 3, column: 1, offsetX: 30, offsetY: 30, width: 100, height: 80 },
      }, makeId),
    );
    const stroke = addInkStroke(session, sheetId, {
      tool: 'pen',
      colorRgb: 'FF0000',
      width: 3,
      opacity: 1,
      points: [{ x: 20, y: 20 }, { x: 140, y: 60 }],
    }, makeId);

    const chart = session.active.charts![0]!;
    const shape = session.active.drawings![1]!;

    const refs: FloatingObjectRef[] = [
      { kind: 'chart', id: chart.id },
      { kind: 'drawing', id: shape.id },
      { kind: 'ink', id: stroke.id },
    ];
    session.execute(groupFloatingObjects(session.capture(), sheetId, refs, makeId));

    const groupedChart = session.active.charts!.find(c => c.id === chart.id)!;
    const groupedShape = session.active.drawings!.find(d => d.id === shape.id)!;
    const groupedStroke = session.active.sheets[0]!.inkStrokes!.find(s => s.id === stroke.id)!;
    expect(groupedChart.groupId).toBeDefined();
    expect(groupedShape.groupId).toBe(groupedChart.groupId);
    expect(groupedStroke.groupId).toBe(groupedChart.groupId);

    // .exlt v1 round-trip preserves ChartDocument.groupId
    const pkgBytes = await saveNativePackage(session.active);
    const reopened = await loadNativePackage(pkgBytes);
    expect(sameAuthoredWorkbook(reopened, session.active)).toBe(true);
    expect(reopened.charts![0]!.groupId).toBe(groupedChart.groupId);

    // Reorder group to back behind bgShape as one unit & undo
    session.execute(reorderFloatingObjects(session.capture(), sheetId, [{ kind: 'chart', id: chart.id }], 'sendToBack'));
    const bgZAfter = session.active.drawings!.find(d => d.id === bgShape.id)!.placement.zIndex!;
    expect(session.active.charts![0]!.placement.zIndex!).toBeLessThan(bgZAfter);
    expect(session.active.drawings!.find(d => d.id === shape.id)!.placement.zIndex!).toBeLessThan(bgZAfter);
    expect(session.active.sheets[0]!.inkStrokes![0]!.zIndex!).toBeLessThan(bgZAfter);
    expect(session.undo()).toBe(true);

    // Ungroup clears groupId across chart, shape, and ink
    session.execute(ungroupFloatingObjects(session.capture(), sheetId, [groupedChart.groupId!]));
    expect(session.active.charts![0]!.groupId).toBeUndefined();
    expect(session.active.drawings!.find(d => d.id === shape.id)!.groupId).toBeUndefined();
    expect(session.active.sheets[0]!.inkStrokes![0]!.groupId).toBeUndefined();
  });

  it('pastes and deletes mixed grouped Chart + Shape + Ink with fresh groupId, unique chart name, and atomic undo', () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(
      createChart(session.capture(), {
        source: { kind: 'range', formula: '=Sheet1!$A$1:$B$2' },
        placement: { sheetId, row: 2, column: 1, offsetX: 10, offsetY: 10, width: 320, height: 220 },
      }, makeId),
    );
    session.execute(
      insertShape(session.capture(), {
        preset: 'rect',
        placement: { sheetId, row: 2, column: 1, offsetX: 50, offsetY: 50, width: 100, height: 80 },
      }, makeId),
    );
    const stroke = addInkStroke(session, sheetId, {
      tool: 'pen',
      colorRgb: '00FF00',
      width: 3,
      opacity: 1,
      points: [{ x: 15, y: 15 }, { x: 95, y: 55 }],
    }, makeId);

    const c0 = session.active.charts![0]!;
    const s0 = session.active.drawings![0]!;
    const refs: FloatingObjectRef[] = [
      { kind: 'chart', id: c0.id },
      { kind: 'drawing', id: s0.id },
      { kind: 'ink', id: stroke.id },
    ];
    session.execute(groupFloatingObjects(session.capture(), sheetId, refs, makeId));
    const origGroupId = session.active.charts![0]!.groupId!;

    const paste = pasteFloatingObjects(
      session.capture(),
      sheetId,
      {
        drawings: session.active.drawings!,
        media: session.active.media ?? [],
        charts: session.active.charts!,
        inkStrokes: session.active.sheets[0]!.inkStrokes!,
      },
      makeId,
    );
    session.execute(paste.command);

    expect(paste.createdChartIds).toHaveLength(1);
    expect(paste.createdDrawingIds).toHaveLength(1);
    expect(paste.createdInkIds).toHaveLength(1);
    expect(session.active.charts).toHaveLength(2);
    expect(session.active.drawings).toHaveLength(2);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(2);

    const pastedChart = session.active.charts!.find(c => c.id === paste.createdChartIds[0])!;
    const pastedShape = session.active.drawings!.find(d => d.id === paste.createdDrawingIds[0])!;
    const pastedInk = session.active.sheets[0]!.inkStrokes!.find(s => s.id === paste.createdInkIds[0])!;
    expect(pastedChart.name).not.toBe(c0.name);
    expect(pastedChart.groupId).toBeDefined();
    expect(pastedChart.groupId).not.toBe(origGroupId);
    expect(pastedShape.groupId).toBe(pastedChart.groupId);
    expect(pastedInk.groupId).toBe(pastedChart.groupId);

    const pastedRefs: FloatingObjectRef[] = [
      { kind: 'chart', id: pastedChart.id },
      { kind: 'drawing', id: pastedShape.id },
      { kind: 'ink', id: pastedInk.id },
    ];
    session.execute(deleteFloatingObjects(session.capture(), sheetId, pastedRefs));
    expect(session.active.charts).toHaveLength(1);
    expect(session.active.drawings).toHaveLength(1);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(1);

    expect(session.undo()).toBe(true);
    expect(session.active.charts).toHaveLength(2);
    expect(session.active.drawings).toHaveLength(2);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(2);
  });
});
