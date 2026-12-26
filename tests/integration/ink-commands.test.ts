import { describe, expect, it } from 'vitest';
import { createChart, reorderChart, updateChart } from '../../src/application/chart-commands';
import {
  addInkStroke,
  clearSheetInk,
  clearWorkbookInk,
  duplicateInkStrokes,
  eraseInkStrokes,
  groupInkStrokes,
  pasteInkStrokes,
  reorderInkStrokes,
  ungroupInkStrokes,
  updateInkStrokes,
} from '../../src/application/ink-commands';
import { protectSheet } from '../../src/application/protection-commands';
import { changeSheet } from '../../src/application/structure-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { flipStrokeAboutCenter, rotateStrokeAboutCenter } from '../../src/core/ink';
import { sameAuthoredWorkbook } from '../../src/core/workbook-delta';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { inspectXlsxExport } from '../../src/persistence/xlsx/xlsx-export';
import { exchangeCodes } from '../../src/persistence/xlsx/xlsx-report';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('ink session commands, sheet copy/delete, .exlt round-trip, and XLSX report', () => {
  it('supports add, update, reorder, group/ungroup, duplicate, erase, clear, and undo/redo', () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    const s1 = addInkStroke(session, sheetId, {
      tool: 'pen',
      colorRgb: 'EF4444',
      width: 3,
      opacity: 1,
      points: [{ x: 20, y: 20 }, { x: 80, y: 20 }],
    }, makeId);
    const s2 = addInkStroke(session, sheetId, {
      tool: 'highlighter',
      colorRgb: 'FACC15',
      width: 14,
      opacity: 0.42,
      points: [{ x: 30, y: 50 }, { x: 90, y: 50 }],
    }, makeId);

    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(2);
    expect(s1.zIndex).toBe(1);
    expect(s2.zIndex).toBe(2);

    // Reorder: bring s1 to front
    expect(reorderInkStrokes(session, sheetId, [s1.id], 'bringToFront')).toBe(true);
    const reordered = session.active.sheets[0]!.inkStrokes!;
    expect(reordered.find(s => s.id === s1.id)!.zIndex).toBeGreaterThan(
      reordered.find(s => s.id === s2.id)!.zIndex!,
    );

    // Group and ungroup
    const groupId = groupInkStrokes(session, sheetId, [s1.id, s2.id], makeId);
    expect(groupId).toBeDefined();
    expect(session.active.sheets[0]!.inkStrokes!.every(s => s.groupId === groupId)).toBe(true);
    expect(ungroupInkStrokes(session, sheetId, [s1.id])).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes!.every(s => s.groupId === undefined)).toBe(true);

    // Update style & metadata
    expect(updateInkStrokes(session, sheetId, [{
      id: s1.id,
      patch: { colorRgb: '3B82F6', effect: 'galaxy', dash: 'dash', altText: 'Red arrow', decorative: true },
    }])).toBe(true);
    const updated1 = session.active.sheets[0]!.inkStrokes!.find(s => s.id === s1.id)!;
    expect(updated1.colorRgb).toBe('3B82F6');
    expect(updated1.effect).toBe('galaxy');
    expect(updated1.dash).toBe('dash');
    expect(updated1.altText).toBe('Red arrow');
    expect(updated1.decorative).toBe(true);

    // Duplicate & paste
    const dupes = duplicateInkStrokes(session, sheetId, [s1.id], makeId, 20, 20);
    expect(dupes).toHaveLength(1);
    expect(dupes[0]!.id).not.toBe(s1.id);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(3);

    const pasted = pasteInkStrokes(session, sheetId, [s2], makeId, 10, 10);
    expect(pasted).toHaveLength(1);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(4);

    // Erase & Undo
    expect(eraseInkStrokes(session, sheetId, [s2.id])).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(3);
    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(4);

    // Clear all & Undo/Redo
    expect(clearSheetInk(session, sheetId)).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes).toBeUndefined();
    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(4);
    expect(session.redo()).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes).toBeUndefined();
  });

  it('clones ink strokes on copySheet, drops them on deleteSheet, round-trips .exlt v1, and reports XLSX ink omission', async () => {
    const makeId = makeGuidFactory();
    const doc: WorkbookDocument = newWorkbook(makeId);
    const sheet1Id = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    const s1 = addInkStroke(session, sheet1Id, {
      tool: 'pen',
      colorRgb: '60A5FA',
      effect: 'galaxy',
      width: 3.5,
      opacity: 1,
      dash: 'roundDot',
      points: [{ x: 15, y: 25, pressure: 0.7 }, { x: 75, y: 95, pressure: 0.9 }],
    }, makeId);
    const s2 = addInkStroke(session, sheet1Id, {
      tool: 'pencil',
      colorRgb: '9CA3AF',
      width: 2,
      opacity: 0.85,
      points: [{ x: 35, y: 45 }, { x: 85, y: 65 }],
    }, makeId);
    groupInkStrokes(session, sheet1Id, [s1.id, s2.id], makeId);

    // Copy sheet
    const copyRes = changeSheet(session.capture(), sheet1Id, { kind: 'place', before: '', copy: true }, makeId);
    session.execute(copyRes.command);
    expect(session.active.sheets).toHaveLength(2);
    const copiedSheet = session.active.sheets[1]!;
    expect(copiedSheet.inkStrokes).toHaveLength(2);
    expect(copiedSheet.inkStrokes![0]!.id).not.toBe(s1.id);
    expect(copiedSheet.inkStrokes![0]!.groupId).toBeDefined();
    expect(copiedSheet.inkStrokes![0]!.groupId).toBe(copiedSheet.inkStrokes![1]!.groupId);
    expect(copiedSheet.inkStrokes![0]!.groupId).not.toBe(session.active.sheets[0]!.inkStrokes![0]!.groupId);

    // .exlt v1 round-trip
    const blob = await saveNativePackage(session.active);
    const reloaded = await loadNativePackage(blob);
    expect(sameAuthoredWorkbook(session.active, reloaded)).toBe(true);
    expect(reloaded.sheets[0]!.inkStrokes).toHaveLength(2);
    expect(reloaded.sheets[0]!.inkStrokes![0]!.effect).toBe('galaxy');
    expect(reloaded.sheets[0]!.inkStrokes![0]!.dash).toBe('roundDot');

    // XLSX export loss report
    const report = inspectXlsxExport(session.active);
    expect(report.has(exchangeCodes.ink)).toBe(true);

    // Delete copied sheet
    const delRes = changeSheet(session.capture(), copiedSheet.id, { kind: 'delete' }, makeId);
    session.execute(delRes.command);
    expect(session.active.sheets).toHaveLength(1);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(2);
  });

  it('unifies floating z-order between charts and ink strokes on add, sendToBack, and bringToFront', () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    // Create a chart first (zIndex = 1)
    session.execute(createChart(session.capture(), {
      chartType: 'clusteredColumn',
      source: { kind: 'range', formula: '=Sheet1!$A$1:$B$2' },
      placement: { sheetId, row: 1, column: 1, width: 320, height: 220 },
    }, makeId));
    const chartId = session.active.charts![0]!.id;
    expect(session.active.charts![0]!.placement.zIndex).toBe(1);

    // Draw an ink stroke -> starts above chart (zIndex = 2)
    const ink = addInkStroke(session, sheetId, {
      tool: 'pen',
      colorRgb: 'EF4444',
      width: 3,
      opacity: 1,
      points: [{ x: 30, y: 30 }, { x: 140, y: 90 }],
    }, makeId);
    expect(ink.zIndex).toBe(2);

    // Send ink to back -> ink moves strictly below chart
    expect(reorderInkStrokes(session, sheetId, [ink.id], 'sendToBack')).toBe(true);
    const inkAfterBack = session.active.sheets[0]!.inkStrokes![0]!;
    const chartAfterBack = session.active.charts![0]!;
    expect(inkAfterBack.zIndex).toBeLessThan(chartAfterBack.placement.zIndex!);

    // Bring ink to front -> ink moves strictly above chart
    expect(reorderInkStrokes(session, sheetId, [ink.id], 'bringToFront')).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes![0]!.zIndex).toBeGreaterThan(
      session.active.charts![0]!.placement.zIndex!,
    );

    // Bring chart to front -> chart moves strictly above ink
    session.execute(reorderChart(session.capture(), chartId, 'bringToFront'));
    expect(session.active.charts![0]!.placement.zIndex).toBeGreaterThan(
      session.active.sheets[0]!.inkStrokes![0]!.zIndex!,
    );
  });

  it('normalizes InkStroke.rotation, rotates/flips via shared helpers, and preserves rotation across .exlt v1 round-trip', async () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    const s1 = addInkStroke(session, sheetId, {
      tool: 'pen',
      colorRgb: '0070C0',
      width: 4,
      opacity: 1,
      points: [{ x: 20, y: 40 }, { x: 140, y: 40 }],
    }, makeId);
    const s2 = addInkStroke(session, sheetId, {
      tool: 'pen',
      colorRgb: 'EF4444',
      width: 4,
      opacity: 1,
      points: [{ x: 20, y: 120 }, { x: 140, y: 120 }],
    }, makeId);

    // Rotation update normalizes negative / wrap-around degrees and strips 0/null
    expect(updateInkStrokes(session, sheetId, [{ id: s1.id, patch: { rotation: -45 } }], 'Rotate Ink')).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes!.find(s => s.id === s1.id)!.rotation).toBe(315);
    expect(updateInkStrokes(session, sheetId, [{ id: s1.id, patch: { rotation: 405 } }], 'Rotate Ink')).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes!.find(s => s.id === s1.id)!.rotation).toBe(45);
    expect(updateInkStrokes(session, sheetId, [{ id: s1.id, patch: { rotation: 0 } }], 'Reset Rotation')).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes!.find(s => s.id === s1.id)!.rotation).toBeUndefined();

    // Shared rotateStrokeAboutCenter & flipStrokeAboutCenter helpers keep single-stroke points stationary while updating rotation
    const rotatedSingle = rotateStrokeAboutCenter(session.active.sheets[0]!.inkStrokes![0]!, 80, 40, 90);
    expect(rotatedSingle.points).toEqual(s1.points);
    expect(rotatedSingle.rotation).toBe(90);

    const flippedSingle = flipStrokeAboutCenter(
      { ...s1, rotation: 30 },
      80,
      40,
      'horizontal',
    );
    expect(flippedSingle.rotation).toBe(330);

    // Multi-stroke orbit + rotation
    const orbited = rotateStrokeAboutCenter(s2, 80, 80, 90);
    expect(orbited.rotation).toBe(90);
    expect(orbited.points).not.toEqual(s2.points);

    expect(updateInkStrokes(session, sheetId, [{ id: s1.id, patch: { rotation: 75 } }], 'Set Rotation')).toBe(true);
    session.execute(createChart(session.capture(), {
      chartType: 'clusteredColumn',
      source: { kind: 'range', formula: '=Sheet1!$A$1:$B$2' },
      placement: { sheetId, row: 1, column: 1, width: 320, height: 220 },
    }, makeId));
    const chartId = session.active.charts![0]!.id;
    session.execute(updateChart(session.capture(), chartId, { altText: 'Monthly revenue trend', decorative: true }));
    expect(session.active.charts![0]!.altText).toBe('Monthly revenue trend');
    expect(session.active.charts![0]!.decorative).toBe(true);

    const bytes = await saveNativePackage(session.active);
    const reloaded = await loadNativePackage(bytes);
    expect(sameAuthoredWorkbook(reloaded, session.active)).toBe(true);
    expect(reloaded.sheets[0]!.inkStrokes!.find(s => s.id === s1.id)!.rotation).toBe(75);
    expect(reloaded.charts![0]!.altText).toBe('Monthly revenue trend');
    expect(reloaded.charts![0]!.decorative).toBe(true);
  });

  it('clears ink across all sheets atomically with clearWorkbookInk and respects sheet object protection', () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const sheet1Id = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    // Returns false when no ink exists anywhere
    expect(clearWorkbookInk(session)).toBe(false);

    // Add a second sheet and draw ink on both sheets
    const copyRes = changeSheet(session.capture(), sheet1Id, { kind: 'place', before: '', copy: true }, makeId);
    session.execute(copyRes.command);
    const sheet2Id = session.active.sheets[1]!.id;

    addInkStroke(session, sheet1Id, {
      tool: 'pen',
      colorRgb: 'EF4444',
      width: 3,
      opacity: 1,
      points: [{ x: 10, y: 10 }, { x: 50, y: 50 }],
    }, makeId);
    addInkStroke(session, sheet2Id, {
      tool: 'highlighter',
      colorRgb: '00FF00',
      width: 12,
      opacity: 0.4,
      points: [{ x: 20, y: 20 }, { x: 80, y: 20 }],
    }, makeId);

    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(1);
    expect(session.active.sheets[1]!.inkStrokes).toHaveLength(1);

    // Atomic clear across both sheets with single undo/redo step
    expect(clearWorkbookInk(session)).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes).toBeUndefined();
    expect(session.active.sheets[1]!.inkStrokes).toBeUndefined();

    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(1);
    expect(session.active.sheets[1]!.inkStrokes).toHaveLength(1);

    expect(session.redo()).toBe(true);
    expect(session.active.sheets[0]!.inkStrokes).toBeUndefined();
    expect(session.active.sheets[1]!.inkStrokes).toBeUndefined();

    expect(session.undo()).toBe(true);

    // Reject atomically if any sheet with ink blocks object editing
    session.execute(protectSheet(session.capture(), sheet2Id, { objects: false }));
    expect(() => clearWorkbookInk(session)).toThrow();
    expect(session.active.sheets[0]!.inkStrokes).toHaveLength(1);
    expect(session.active.sheets[1]!.inkStrokes).toHaveLength(1);
  });
});
