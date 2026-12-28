import { describe, expect, it } from 'vitest';
import { createPivotTable } from '../../src/application/pivot-commands';
import { deleteSlicer, insertSlicers, setSlicerSelection, updateSlicer } from '../../src/application/slicer-commands';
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
});
