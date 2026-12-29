import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { insertShape, reorderDrawing } from '../../src/application/drawing-commands';
import { createPivotTable } from '../../src/application/pivot-commands';
import {
  deleteCustomSlicerStyle,
  deleteSlicer,
  insertSlicers,
  reorderSlicer,
  saveCustomSlicerStyle,
  setSlicerSelection,
  updateSlicer,
} from '../../src/application/slicer-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-9000-${String(++n).padStart(12, '0')}`;
}

function buildWorkbook() {
  const makeId = makeGuidFactory();
  const base = newWorkbook(makeId);
  const sheetId = base.sheets[0]!.id;
  const rows: (readonly (string | number)[])[] = [
    ['Region', 'Product', 'Sales'],
    ['East', 'Alpha', 100],
    ['East', 'Beta', 200],
    ['West', 'Alpha', 50],
    ['West', 'Beta', 150],
  ];
  const cells: CellDocument[] = rows.flatMap((row, r) => row.map((v, c) => ({
    id: makeId(),
    row: r + 1,
    column: c + 1,
    content: typeof v === 'number' ? { kind: 'number' as const, value: v } : { kind: 'text' as const, value: v },
  })));
  const doc: WorkbookDocument = {
    ...base,
    sheets: [{ ...base.sheets[0]!, cells }],
  };
  return { doc, makeId, sheetId };
}

describe('slicer commands and .exlt persistence', () => {
  it('inserts, filters connected PivotTable even when sliced field is not on any axis, updates, round-trips, and deletes', async () => {
    const { doc, makeId, sheetId } = buildWorkbook();
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 5, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    const grandTotalValue = () => {
      const sheet = session.active.sheets[0]!;
      const gtRow = sheet.cells.find(c => c.spillOwner === pivotId && c.content.kind === 'text' && c.content.value === 'Grand Total')?.row;
      const cell = sheet.cells.find(c => c.spillOwner === pivotId && c.row === gtRow && c.content.kind === 'number');
      return cell?.content.kind === 'number' ? cell.content.value : undefined;
    };
    expect(grandTotalValue()).toBe(500);

    // Insert slicer for Product (NOT on rows/columns/filters)
    const inserted = insertSlicers(session.capture(), pivotId, ['Product'], makeId);
    session.execute(inserted.command);
    const slicerId = inserted.slicerIds[0]!;
    expect(session.active.slicers).toHaveLength(1);
    expect(session.active.slicers![0]!.fieldName).toBe('Product');

    // Filter to Alpha only => East(100) + West(50) = 150
    session.execute(setSlicerSelection(session.capture(), slicerId, ['Alpha'], makeId));
    expect(grandTotalValue()).toBe(150);

    // Update caption, columns, style (Dark), settings, and sortOrder
    session.execute(updateSlicer(session.capture(), slicerId, {
      caption: 'Item',
      columns: 2,
      style: 'SlicerStyleDark6',
      showHeader: false,
      sortOrder: 'desc',
      buttonHeight: 32,
    }, makeId));
    expect(session.active.slicers![0]!.caption).toBe('Item');
    expect(session.active.slicers![0]!.columns).toBe(2);
    expect(session.active.slicers![0]!.style).toBe('SlicerStyleDark6');
    expect(session.active.slicers![0]!.showHeader).toBe(false);
    expect(session.active.slicers![0]!.sortOrder).toBe('desc');
    expect(session.active.slicers![0]!.buttonHeight).toBe(32);

    // .exlt v1 round-trip
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.slicers).toHaveLength(1);
    expect(loaded.slicers![0]!.selectedItems).toEqual(['Alpha']);
    expect(loaded.slicers![0]!.caption).toBe('Item');
    expect(loaded.slicers![0]!.style).toBe('SlicerStyleDark6');
    expect(loaded.slicers![0]!.showHeader).toBe(false);
    expect(loaded.slicers![0]!.sortOrder).toBe('desc');
    expect(loaded.slicers![0]!.buttonHeight).toBe(32);

    // Delete slicer restores unfiltered Grand Total (500)
    session.execute(deleteSlicer(session.capture(), slicerId, makeId));
    expect(session.active.slicers).toBeUndefined();
    expect(grandTotalValue()).toBe(500);

    // Undo restores slicer and filter (150)
    session.undo();
    expect(session.active.slicers).toHaveLength(1);
    expect(grandTotalValue()).toBe(150);
  });

  it('creates, persists, applies default, deletes, and undoes custom slicer styles', async () => {
    const { doc, makeId, sheetId } = buildWorkbook();
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 5, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;
    const inserted = insertSlicers(session.capture(), pivotId, ['Product'], makeId);
    session.execute(inserted.command);
    const slicerId = inserted.slicerIds[0]!;

    const customStyle = {
      id: 'CustomSlicerStyle_Brand_1' as const,
      name: 'Brand Style',
      elements: {
        wholeSlicer: { fillRgb: '18202C', borderRgb: '4F81BD' },
        header: { fillRgb: '253858', textRgb: 'FFFFFF', bold: true },
        selectedItemWithData: { fillRgb: '00B050', textRgb: 'FFFFFF' },
      },
    };
    session.execute(saveCustomSlicerStyle(session.capture(), customStyle, true, slicerId));
    expect(session.active.customSlicerStyles).toEqual([customStyle]);
    expect(session.active.defaultSlicerStyle).toBe('CustomSlicerStyle_Brand_1');
    expect(session.active.slicers![0]!.style).toBe('CustomSlicerStyle_Brand_1');

    // Newly inserted slicer inherits defaultSlicerStyle
    const inserted2 = insertSlicers(session.capture(), pivotId, ['Region'], makeId);
    session.execute(inserted2.command);
    expect(session.active.slicers![1]!.style).toBe('CustomSlicerStyle_Brand_1');

    // .exlt v1 round-trip
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.customSlicerStyles).toEqual([customStyle]);
    expect(loaded.defaultSlicerStyle).toBe('CustomSlicerStyle_Brand_1');
    expect(loaded.slicers![0]!.style).toBe('CustomSlicerStyle_Brand_1');

    // Delete resets slicers using the style and clears defaultSlicerStyle
    session.execute(deleteCustomSlicerStyle(session.capture(), 'CustomSlicerStyle_Brand_1'));
    expect(session.active.customSlicerStyles).toBeUndefined();
    expect(session.active.defaultSlicerStyle).toBeUndefined();
    expect(session.active.slicers![0]!.style).toBe('SlicerStyleLight1');
    expect(session.active.slicers![1]!.style).toBe('SlicerStyleLight1');

    // Undo restores custom style and default
    session.undo();
    expect(session.active.customSlicerStyles).toEqual([customStyle]);
    expect(session.active.defaultSlicerStyle).toBe('CustomSlicerStyle_Brand_1');
    expect(session.active.slicers![0]!.style).toBe('CustomSlicerStyle_Brand_1');
  });

  it('shares a unified z-order between shapes and slicers on the same sheet', () => {
    const { doc, sheetId, makeId } = buildWorkbook();
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 5, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: 'v1', fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    // Insert a shape overlapping the slicer position
    const shapeCmd = insertShape(session.capture(), {
      preset: 'rect',
      placement: {
        sheetId,
        row: 1,
        column: 7,
        offsetX: 0,
        offsetY: 0,
        width: 185,
        height: 220,
      },
    }, makeId);
    session.execute(shapeCmd);
    const shapeId = session.active.drawings![0]!.id;

    // Insert a slicer overlapping that shape
    const inserted = insertSlicers(session.capture(), pivotId, ['Product'], makeId);
    session.execute(inserted.command);
    const slicerId = inserted.slicerIds[0]!;
    session.execute(updateSlicer(session.capture(), slicerId, {
      anchor: { row: 1, column: 7, offsetX: 0, offsetY: 0, width: 185, height: 220 },
    }, makeId));

    // Shape starts behind slicer
    const getZ = () => ({
      shape: session.active.drawings!.find(d => d.id === shapeId)!.placement.zIndex ?? 0,
      slicer: session.active.slicers!.find(s => s.id === slicerId)!.zIndex ?? 0,
    });
    expect(getZ().shape).toBeLessThan(getZ().slicer);

    // Bring shape forward -> moves in front of slicer
    session.execute(reorderDrawing(session.capture(), shapeId, 'bringForward'));
    expect(getZ().shape).toBeGreaterThan(getZ().slicer);

    // Send shape backward -> moves behind slicer
    session.execute(reorderDrawing(session.capture(), shapeId, 'sendBackward'));
    expect(getZ().shape).toBeLessThan(getZ().slicer);

    // Bring shape to front -> in front of slicer
    session.execute(reorderDrawing(session.capture(), shapeId, 'bringToFront'));
    expect(getZ().shape).toBeGreaterThan(getZ().slicer);

    // Bring slicer to front -> slicer moves back in front of shape
    session.execute(reorderSlicer(session.capture(), slicerId, 'bringToFront'));
    expect(getZ().slicer).toBeGreaterThan(getZ().shape);

    // Send slicer to back -> slicer moves behind shape
    session.execute(reorderSlicer(session.capture(), slicerId, 'sendToBack'));
    expect(getZ().slicer).toBeLessThan(getZ().shape);
  });

  it('preserves pivot style colors cleanly across slicer filtering in SalesDashboard.exlt', async () => {
    const raw = readFileSync(resolve('docs/showcase/SalesDashboard.exlt'));
    const loaded = await loadNativePackage(new Blob([raw], { type: 'application/zip' }));
    const makeId = makeGuidFactory();
    const session = new WorkbookSession(loaded, { makeId });
    const pivot = session.active.pivots![0]!;
    const pivotId = pivot.id;
    const targetSheetId = pivot.target.sheetId;

    const captureStyles = () => {
      const sheet = session.active.sheets.find(s => s.id === targetSheetId)!;
      const map = new Map<string, CellDocument['style']>();
      for (const cell of sheet.cells) {
        if (cell.spillOwner === pivotId && cell.spillKind === 'pivot') {
          map.set(`${cell.row}:${cell.column}`, cell.style);
        }
      }
      return map;
    };

    const initialStyles = captureStyles();
    expect(initialStyles.size).toBeGreaterThan(0);

    const inserted = insertSlicers(session.capture(), pivotId, ['Region'], makeId);
    session.execute(inserted.command);
    const slicerId = inserted.slicerIds[0]!;

    session.execute(setSlicerSelection(session.capture(), slicerId, ['Czechia'], makeId));
    expect(session.active.pivots![0]!.formatOverrides).toBeUndefined();

    session.execute(setSlicerSelection(session.capture(), slicerId, ['France', 'Germany'], makeId));
    expect(session.active.pivots![0]!.formatOverrides).toBeUndefined();

    session.execute(setSlicerSelection(session.capture(), slicerId, undefined, makeId));
    expect(session.active.pivots![0]!.formatOverrides).toBeUndefined();

    const clearedStyles = captureStyles();
    expect(clearedStyles.size).toBe(initialStyles.size);
    for (const [key, expectedStyle] of initialStyles) {
      expect(clearedStyles.get(key), `style mismatch at ${key}`).toEqual(expectedStyle);
    }
  });

  it('preserves explicit manual cell formatting across slicer filter and clear without corrupting other cells', () => {
    const { doc, makeId, sheetId } = buildWorkbook();
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 5, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    const sheet = session.active.sheets[0]!;
    const eastRow = sheet.cells.find(
      c => c.spillOwner === pivotId && c.content.kind === 'text' && c.content.value === 'East',
    )!.row;
    const manualCells = sheet.cells.map(c => (
      c.row === eastRow && c.column === 6
        ? { ...c, style: { ...c.style, fillRgb: 'FFFF00' } }
        : c
    ));
    const manualSession = new WorkbookSession({ ...session.active, sheets: [{ ...sheet, cells: manualCells }] }, { makeId });

    const inserted = insertSlicers(manualSession.capture(), pivotId, ['Product'], makeId);
    manualSession.execute(inserted.command);
    const slicerId = inserted.slicerIds[0]!;

    manualSession.execute(setSlicerSelection(manualSession.capture(), slicerId, ['Alpha'], makeId));
    const overrides = manualSession.active.pivots![0]!.formatOverrides;
    expect(overrides).toBeDefined();
    expect(Object.keys(overrides!)).toHaveLength(1);
    const eastAfterFilter = manualSession.active.sheets[0]!.cells.find(c => c.row === eastRow && c.column === 6);
    expect(eastAfterFilter?.style?.fillRgb).toBe('FFFF00');

    manualSession.execute(setSlicerSelection(manualSession.capture(), slicerId, undefined, makeId));
    expect(Object.keys(manualSession.active.pivots![0]!.formatOverrides!)).toHaveLength(1);
    const eastAfterClear = manualSession.active.sheets[0]!.cells.find(c => c.row === eastRow && c.column === 6);
    expect(eastAfterClear?.style?.fillRgb).toBe('FFFF00');
  });
});
