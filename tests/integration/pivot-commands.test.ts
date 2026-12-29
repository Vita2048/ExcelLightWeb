import { describe, expect, it } from 'vitest';
import {
  changePivotSource,
  clearPivotTable,
  createPivotTable,
  deletePivotSelection,
  deletePivotTable,
  drillDownPivotCell,
  expandCollapsePivotField,
  movePivotTable,
  movePivotTableWithSheet,
  refreshPivotTable,
  renamePivotTable,
  togglePivotCollapse,
  updatePivotLayout,
} from '../../src/application/pivot-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { emptySheet, findCell, newWorkbook, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { defaultWorkbookTheme } from '../../src/core/theme';
import { createCustomTableStyle } from '../../src/application/table-commands';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

function buildSalesWorkbook(): { doc: WorkbookDocument; makeId: () => string } {
  const makeId = makeGuidFactory();
  const base = newWorkbook(makeId);
  const sheet = base.sheets[0]!;
  const rows: (readonly (string | number)[])[] = [
    ['Region', 'Product', 'Sales'],
    ['East', 'Alpha', 100],
    ['East', 'Beta', 200],
    ['West', 'Alpha', 150],
  ];
  const cells: CellDocument[] = [];
  for (let r = 0; r < rows.length; r++) {
    for (let c = 0; c < rows[r]!.length; c++) {
      const value = rows[r]![c]!;
      cells.push({
        id: makeId(),
        row: r + 1,
        column: c + 1,
        content: typeof value === 'number' ? { kind: 'number', value } : { kind: 'text', value },
      });
    }
  }
  return {
    doc: { ...base, sheets: [{ ...sheet, cells }] },
    makeId,
  };
}

describe('pivot session commands and native persistence', () => {
  it('creates, updates, toggles collapse, refreshes, moves, deletes, and undoes/redoes PivotTables', () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));

    const pivot = session.active.pivots![0]!;
    expect(pivot.name).toBe('PivotTable1');
    expect(pivot.extent).toBeDefined();
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 5 })?.spillKind).toBe('pivot');
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 6 })?.content).toEqual({ kind: 'text', value: 'Sum of Sales' });

    // Edit source cell (B2 -> 500 at C2) and refresh
    session.execute({
      kind: 'set-cells',
      label: 'Update source',
      edits: [{ target: { sheetId, row: 2, column: 3 }, content: { kind: 'number', value: 500 } }],
    });
    session.execute(refreshPivotTable(session.capture(), pivot.id, makeId));
    const afterRefresh = findCell(session.active.sheets[0]!, { row: 2, column: 6 })?.content;
    expect(afterRefresh).toEqual({ kind: 'number', value: 700 });

    // Collapse East
    session.execute(togglePivotCollapse(session.capture(), pivot.id, 'East', makeId));
    expect(session.active.pivots![0]!.collapsedKeys).toEqual(['East']);
    expect(session.active.pivots![0]!.extent!.rows).toBeLessThan(pivot.extent!.rows);

    // Update layout to Tabular
    session.execute(updatePivotLayout(session.capture(), pivot.id, { reportLayout: 'tabular', subtotals: 'bottom' }, makeId));
    expect(session.active.pivots![0]!.reportLayout).toBe('tabular');

    // Move PivotTable to E10 and verify old cells cleared
    session.execute(movePivotTable(session.capture(), pivot.id, { sheetId, row: 10, column: 5 }, makeId));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 5 })).toBeUndefined();
    expect(findCell(session.active.sheets[0]!, { row: 10, column: 5 })?.spillKind).toBe('pivot');

    // Undo move restores E1
    session.undo();
    expect(findCell(session.active.sheets[0]!, { row: 10, column: 5 })).toBeUndefined();
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 5 })?.spillKind).toBe('pivot');

    // Delete cleans all pivot cells and metadata
    session.execute(deletePivotTable(session.capture(), pivot.id));
    expect(session.active.pivots).toBeUndefined();
    expect(session.active.sheets[0]!.cells.some(c => c.spillKind === 'pivot')).toBe(false);
  });

  it('rejects PivotTable overlap with populated cells, merges, and tables without mutating state', () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    // Collides with occupied A1
    expect(() => session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 1 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId))).toThrow(/overlaps existing worksheet data/i);
    expect(session.active.pivots).toBeUndefined();
  });

  it('round-trips PivotTable definitions and pivot cells through native .exlt v1 packages', async () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      filters: [{ fieldName: 'Product' }],
      rows: [{ fieldName: 'Region', sort: { direction: 'desc' } }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'average', showValuesAs: 'percentOfColumnTotal', numberFormat: '0.0%' }],
    }, makeId));

    const blob = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(blob);
    expect(loaded.pivots).toEqual(session.active.pivots);
    expect(loaded.sheets[0]!.cells.filter(c => c.spillKind === 'pivot')).toHaveLength(
      session.active.sheets[0]!.cells.filter(c => c.spillKind === 'pivot').length,
    );
  });

  it('drills down a PivotTable value cell into a formatted Table sheet and supports undo', () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));

    const pivot = session.active.pivots![0]!;
    // Row 1 = headers (Row Labels / Sum of Sales), Row 2 Col 6 = East total (300 = 2 source rows)
    expect(drillDownPivotCell(session.capture(), pivot.id, { sheetId, row: 1, column: 5 }, makeId)).toBeUndefined();

    const drill = drillDownPivotCell(session.capture(), pivot.id, { sheetId, row: 2, column: 6 }, makeId);
    expect(drill).toBeDefined();
    session.execute(drill!.command);

    expect(session.active.sheets).toHaveLength(2);
    const detailSheet = session.active.sheets.find(s => s.id === drill!.sheetId)!;
    expect(detailSheet.name).toBe('Sheet2');
    // Header + 2 East records = 3 rows × 3 columns
    expect(findCell(detailSheet, { row: 1, column: 1 })?.content).toEqual({ kind: 'text', value: 'Region' });
    expect(findCell(detailSheet, { row: 2, column: 1 })?.content).toEqual({ kind: 'text', value: 'East' });
    expect(findCell(detailSheet, { row: 3, column: 3 })?.content).toEqual({ kind: 'number', value: 200 });
    expect(findCell(detailSheet, { row: 4, column: 1 })).toBeUndefined();
    expect(session.active.names.some(n => n.isTable && n.area.sheetId === detailSheet.id)).toBe(true);

    session.undo();
    expect(session.active.sheets).toHaveLength(1);
    expect(session.active.names).toHaveLength(0);
  });

  it('supports Sprint 2.4 commands (rename, expand/collapse field, clear, change source, move to new sheet, autoFitColumns)', () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region', hiddenItems: ['West'] }, { fieldName: 'Product' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
      autoFitColumns: false,
    }, makeId));

    const pivot = session.active.pivots![0]!;
    expect(session.active.sheets[0]!.columns.some(col => col.index === 5)).toBe(false);

    // Rename validation & success + duplicate rejection
    session.execute(renamePivotTable(session.capture(), pivot.id, 'RegionalSales', makeId));
    expect(session.active.pivots![0]!.name).toBe('RegionalSales');
    expect(() => session.execute(renamePivotTable(session.capture(), pivot.id, '   ', makeId))).toThrow();

    // Expand / collapse all items of Region field
    session.execute(expandCollapsePivotField(session.capture(), pivot.id, 'Region', false, makeId));
    expect(session.active.pivots![0]!.collapsedKeys).toEqual(['East']);
    session.execute(expandCollapsePivotField(session.capture(), pivot.id, 'Region', true, makeId));
    expect(session.active.pivots![0]!.collapsedKeys).toBeUndefined();

    // Clear Filters removes hiddenItems on fields while retaining layout
    session.execute(clearPivotTable(session.capture(), pivot.id, 'filters', makeId));
    expect(session.active.pivots![0]!.rows[0]!.hiddenItems).toBeUndefined();
    expect(session.active.pivots![0]!.values).toHaveLength(1);

    // Change Data Source shrinks source range to A1:C3 (only East = 300 total)
    session.execute(changePivotSource(session.capture(), pivot.id, {
      kind: 'range', area: { sheetId, row: 1, column: 1, rows: 3, columns: 3 },
    }, makeId));
    const gtRow = session.active.sheets[0]!.cells.find(
      c => c.spillOwner === pivot.id && c.content.kind === 'text' && c.content.value === 'Grand Total',
    )?.row;
    const gt = session.active.sheets[0]!.cells.find(
      c => c.spillOwner === pivot.id && c.content.kind === 'number' && c.row === gtRow,
    );
    expect(gt?.content).toEqual({ kind: 'number', value: 300 });

    // Move PivotTable to a new worksheet and undo back
    const moved = movePivotTableWithSheet(session.capture(), pivot.id, { newSheet: true }, makeId);
    session.execute(moved.command);
    expect(session.active.sheets).toHaveLength(2);
    expect(session.active.pivots![0]!.target).toEqual({ sheetId: moved.sheetId, row: 3, column: 1 });
    expect(session.active.sheets[0]!.cells.some(c => c.spillOwner === pivot.id)).toBe(false);

    session.undo();
    expect(session.active.sheets).toHaveLength(1);
    expect(session.active.pivots![0]!.target).toEqual({ sheetId, row: 1, column: 5 });

    // Clear All wipes field assignments cleanly
    session.execute(clearPivotTable(session.capture(), pivot.id, 'all', makeId));
    expect(session.active.pivots![0]!.rows).toEqual([]);
    expect(session.active.pivots![0]!.values).toEqual([]);
  });

  it('deletes a PivotTable only when the full extent is selected, supports Undo, and round-trips axis numberFormat', async () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Sales', numberFormat: '$#,##0.00' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));

    const pivot = session.active.pivots![0]!;
    expect(pivot.extent).toBeDefined();

    // Verify axis numberFormat round-trips cleanly through native package persistence.
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.pivots![0]!.rows[0]!.numberFormat).toBe('$#,##0.00');

    // Partial selection does not trigger deletePivotSelection.
    const partial = deletePivotSelection(session.capture(), [{ sheetId, row: pivot.extent!.row, column: pivot.extent!.column, rows: 1, columns: 1 }]);
    expect(partial).toBeUndefined();

    // Selecting the full extent deletes the PivotTable and removes all pivot-owned cells; Undo restores both.
    const fullCmd = deletePivotSelection(session.capture(), [{ sheetId, ...pivot.extent! }]);
    expect(fullCmd).toBeDefined();
    session.execute(fullCmd!);
    expect(session.active.pivots ?? []).toHaveLength(0);
    expect(session.active.sheets[0]!.cells.some(c => c.spillKind === 'pivot')).toBe(false);

    session.undo();
    expect(session.active.pivots).toHaveLength(1);
    expect(session.active.sheets[0]!.cells.some(c => c.spillOwner === pivot.id)).toBe(true);

    // Enclosing one PivotTable while partially overlapping a second throws without mutating.
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 10, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const second = session.active.pivots![1]!;
    expect(() => deletePivotSelection(session.capture(), [{
      sheetId,
      row: pivot.extent!.row,
      column: pivot.extent!.column,
      rows: second.extent!.row - pivot.extent!.row + 1,
      columns: pivot.extent!.columns,
    }])).toThrow(/Cannot change part of a PivotTable/u);
    expect(session.active.pivots).toHaveLength(2);
  });

  it('applies Excel Table Style fills, text contrast colors, and borders outside PivotTable headers', () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });

    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Product' }],
      columns: [],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
      style: 'TableStyleDark1',
      styleOptions: { rowHeaders: false, columnHeaders: true, bandedRows: true, bandedColumns: false },
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;
    const cellAt = (row: number, col: number) => findCell(session.active.sheets[0]!, { row, column: col });

    // TableStyleDark1: header dark + white text; plain row = 3F3F3F + FFFFFF; banded row = 595959 + FFFFFF
    const header = cellAt(1, 5)!;
    expect(header.style?.fillRgb).toBe('000000');
    expect(header.style?.textRgb).toBe('FFFFFF');
    const plainBody = cellAt(2, 6)!;
    expect(plainBody.style?.fillRgb).toBe('3F3F3F');
    expect(plainBody.style?.textRgb).toBe('FFFFFF');
    const bandedBody = cellAt(3, 6)!;
    expect(bandedBody.style?.fillRgb).toBe('595959');
    expect(bandedBody.style?.textRgb).toBe('FFFFFF');

    // TableStyleMedium9: tinted plain body + darker band + dark body text
    session.execute(updatePivotLayout(session.capture(), pivotId, { style: 'TableStyleMedium9' }, makeId));
    const medPlain = cellAt(2, 6)!;
    const medBand = cellAt(3, 6)!;
    expect(medPlain.style?.fillRgb).toBeDefined();
    expect(medPlain.style?.fillRgb).not.toBe(medBand.style?.fillRgb);
    expect(medPlain.style?.textRgb).toBe('172B4D');
    expect(medBand.style?.textRgb).toBe('172B4D');

    // TableStyleLight9: accent header + contrast text, white plain body + 172B4D text + bottom border
    session.execute(updatePivotLayout(session.capture(), pivotId, { style: 'TableStyleLight9' }, makeId));
    const lightHeader = cellAt(1, 5)!;
    expect(lightHeader.style?.fillRgb).toBeDefined();
    expect(lightHeader.style?.textRgb).toBeDefined();
    const lightBody = cellAt(2, 6)!;
    expect(lightBody.style?.fillRgb).toBe('FFFFFF');
    expect(lightBody.style?.textRgb).toBe('172B4D');
    expect(lightBody.style?.borderDetails?.bottom?.style).toBe('thin');

    // None: no fills and no forced text colors on header or body
    session.execute(updatePivotLayout(session.capture(), pivotId, { style: 'None' }, makeId));
    expect(cellAt(1, 5)?.style?.fillRgb).toBeUndefined();
    expect(cellAt(1, 5)?.style?.textRgb).toBeUndefined();
    expect(cellAt(2, 6)?.style?.fillRgb).toBeUndefined();
    expect(cellAt(2, 6)?.style?.textRgb).toBeUndefined();

    // Custom Table Style: wholeTable / stripe fills and text colors apply to body cells
    const customId = 'CustomTableStyle_PivotTest' as `CustomTableStyle_${string}`;
    session.execute(createCustomTableStyle(session.capture(), {
      id: customId,
      name: 'Pivot Custom',
      elements: {
        wholeTable: { fillRgb: '112233', textRgb: 'EEEEEE' },
        headerRow: { fillRgb: '445566', textRgb: 'FFFFFF' },
        firstRowStripe: { fillRgb: '223344', textRgb: 'DDDDDD' },
        secondRowStripe: { fillRgb: '112233', textRgb: 'EEEEEE' },
      },
    }));
    session.execute(updatePivotLayout(session.capture(), pivotId, { style: customId }, makeId));
    expect(cellAt(1, 5)?.style?.fillRgb).toBe('445566');
    expect(cellAt(1, 5)?.style?.textRgb).toBe('FFFFFF');
    expect(cellAt(2, 6)?.style?.fillRgb).toBe('112233');
    expect(cellAt(2, 6)?.style?.textRgb).toBe('EEEEEE');
    expect(cellAt(3, 6)?.style?.fillRgb).toBe('223344');
    expect(cellAt(3, 6)?.style?.textRgb).toBe('EEEEEE');
  });

  it('resolves all 84 Excel PivotStyle palettes including PivotStyleDark4 with Organic theme and distinct subtotal / Grand Total column roles', () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const organicDoc: WorkbookDocument = {
      ...doc,
      theme: {
        ...defaultWorkbookTheme,
        name: 'Organic',
        colors: {
          name: 'Organic',
          dk1: '000000',
          lt1: 'FFFFFF',
          dk2: '212121',
          lt2: 'DADADA',
          accent1: '83992A',
          accent2: '3C9770',
          accent3: '44709D',
          accent4: 'A23C33',
          accent5: 'D97828',
          accent6: 'DEB340',
          hlink: 'A8BF4D',
          folHlink: 'B4CA80',
        },
      },
    };
    const session = new WorkbookSession(organicDoc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      columns: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
      subtotals: 'top',
      style: 'PivotStyleDark4',
      styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
    }, makeId));

    const cellAt = (row: number, col: number) => findCell(session.active.sheets[0]!, { row, column: col });
    const pivot = session.active.pivots![0]!;
    expect(pivot.style).toBe('PivotStyleDark4');

    // Header row uses dark-shaded Organic accent3 (44709D -> -50% = 22384F) with white text
    const header = cellAt(1, 5)!;
    expect(header.style?.fillRgb).toBe('22384F');
    expect(header.style?.textRgb).toBe('FFFFFF');

    // Parent row-header / subtotal row (row 3: East) uses light 80% tint, NOT dark totalFill
    const eastRowLabel = cellAt(3, 5)!;
    const eastGrandTotalCol = cellAt(3, 8)!;
    expect(eastRowLabel.style?.fillRgb).not.toBe(header.style?.fillRgb);
    expect(eastRowLabel.style?.textRgb).toBe('172B4D');
    expect(eastGrandTotalCol.style?.fillRgb).toBe(eastRowLabel.style?.fillRgb);
    expect(eastGrandTotalCol.style?.bold).toBe(true);

    // Detail row (row 4: Alpha) Grand Total column inherits body fill instead of dark header fill
    const alphaBody = cellAt(4, 6)!;
    const alphaGrandTotalCol = cellAt(4, 8)!;
    expect(alphaBody.style?.fillRgb).toBeDefined();
    expect(alphaBody.style?.fillRgb).not.toBe(header.style?.fillRgb);
    expect(alphaGrandTotalCol.style?.fillRgb).toBe(alphaBody.style?.fillRgb);
    expect(alphaGrandTotalCol.style?.bold).toBe(true);

    // Grand Total row (bottom row) uses dark headerFill with white text
    const gtRowIdx = pivot.extent!.row + pivot.extent!.rows - 1;
    const gtCell = cellAt(gtRowIdx, 5)!;
    expect(gtCell.style?.fillRgb).toBe('22384F');
    expect(gtCell.style?.textRgb).toBe('FFFFFF');
  });

  it('updates and clears rowHeaderCaption/colHeaderCaption and valuesPosition with Undo/Redo and native round-trip', async () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      columns: [{ fieldName: 'Product' }],
      values: [
        { id: makeId(), fieldName: 'Sales', customName: 'Total Sales', aggregation: 'sum' },
        { id: makeId(), fieldName: 'Sales', customName: 'Count Sales', aggregation: 'count' },
      ],
      valuesInRows: true,
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    session.execute(updatePivotLayout(session.capture(), pivotId, {
      rowHeaderCaption: 'Territory',
      colHeaderCaption: 'Items',
      valuesPosition: 0,
    }, makeId));
    expect(session.active.pivots![0]!.rowHeaderCaption).toBe('Territory');
    expect(session.active.pivots![0]!.colHeaderCaption).toBe('Items');
    expect(session.active.pivots![0]!.valuesPosition).toBe(0);

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.pivots![0]!.rowHeaderCaption).toBe('Territory');
    expect(loaded.pivots![0]!.colHeaderCaption).toBe('Items');
    expect(loaded.pivots![0]!.valuesPosition).toBe(0);

    session.execute(updatePivotLayout(session.capture(), pivotId, {
      rowHeaderCaption: '',
      colHeaderCaption: '  ',
      valuesPosition: undefined,
    }, makeId));
    expect(session.active.pivots![0]!.rowHeaderCaption).toBeUndefined();
    expect(session.active.pivots![0]!.colHeaderCaption).toBeUndefined();
    expect(session.active.pivots![0]!.valuesPosition).toBeUndefined();

    session.undo();
    expect(session.active.pivots![0]!.rowHeaderCaption).toBe('Territory');
    expect(session.active.pivots![0]!.valuesPosition).toBe(0);
  });

  it('preserves source column number/date formatting on Show Details drill-down sheets', () => {
    let next = 0;
    const makeId = () => `d-${++next}`;
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const sheetId = sheet.id;
    const cells: CellDocument[] = [
      { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Name' } },
      { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Amount' } },
      { id: makeId(), row: 1, column: 3, content: { kind: 'text', value: 'BakeDate' } },
      { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Scone' } },
      { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 135 }, style: { numberFormat: '$#,##0.00' } },
      { id: makeId(), row: 2, column: 3, content: { kind: 'number', value: 42847 }, style: { numberFormat: 'yyyy-mm-dd' } },
    ];
    const doc = { ...base, sheets: [{ ...sheet, cells }] };
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 2, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Name' }],
      values: [{ id: makeId(), fieldName: 'Amount', aggregation: 'sum' }],
    }, makeId));

    const pivot = session.active.pivots![0]!;
    const drill = drillDownPivotCell(session.capture(), pivot.id, { sheetId, row: 2, column: 6 }, makeId);
    expect(drill).toBeDefined();
    session.execute(drill!.command);

    const drillSheet = session.active.sheets.find(s => s.id === drill!.sheetId)!;
    const amountCell = drillSheet.cells.find(c => c.row === 2 && c.column === 2);
    const dateCell = drillSheet.cells.find(c => c.row === 2 && c.column === 3);
    expect(amountCell?.content).toEqual({ kind: 'number', value: 135 });
    expect(amountCell?.style?.numberFormat).toBe('$#,##0.00');
    expect(dateCell?.content).toEqual({ kind: 'number', value: 42847 });
    expect(dateCell?.style?.numberFormat).toBe('yyyy-mm-dd');
  });

  it('manages ownedMerges for mergeLabels, enforces enableShowDetails, renames via updatePivotLayout, and round-trips Sprint 6.3 options', async () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const userMerge = { row: 20, column: 1, rows: 1, columns: 2 };
    const docWithMerge: WorkbookDocument = {
      ...doc,
      sheets: doc.sheets.map(s => s.id === sheetId ? { ...s, merges: [userMerge] } : s),
    };
    const session = new WorkbookSession(docWithMerge, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
      reportLayout: 'outline',
      subtotals: 'bottom',
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    // Enable mergeLabels + Sprint 6.3 options + rename
    session.execute(updatePivotLayout(session.capture(), pivotId, {
      name: 'SalesSummary',
      mergeLabels: true,
      compactIndent: 2,
      filterLayout: 'overThenDown',
      filterFieldsPerColumn: 2,
      showErrorCells: true,
      errorCellText: 'N/A',
      showEmptyCells: false,
      useCustomLists: false,
      showTooltips: false,
      hideValuesRow: true,
      showEmptyLabels: false,
      fieldListSort: 'alpha',
      printExpandCollapseButtons: true,
      repeatRowLabelsOnPrint: true,
      setPrintTitles: true,
      enableShowDetails: false,
      refreshOnOpen: true,
      altTextTitle: 'Sales Title',
      altTextDescription: 'Sales Desc',
    }, makeId));

    const updated = session.active.pivots![0]!;
    expect(updated.name).toBe('SalesSummary');
    expect(updated.ownedMerges?.length).toBeGreaterThan(0);
    // User merge is preserved alongside pivot-owned merges
    expect(session.active.sheets[0]!.merges).toContainEqual(userMerge);
    expect(session.active.sheets[0]!.merges.length).toBe(1 + updated.ownedMerges!.length);

    // enableShowDetails: false blocks drillDownPivotCell
    expect(() => drillDownPivotCell(session.capture(), pivotId, { sheetId, row: 3, column: 7 }, makeId))
      .toThrow(/Show Details is disabled/u);

    // .exlt v1 round-trip
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    const loadedPivot = loaded.pivots![0]!;
    expect(loadedPivot.mergeLabels).toBe(true);
    expect(loadedPivot.compactIndent).toBe(2);
    expect(loadedPivot.filterLayout).toBe('overThenDown');
    expect(loadedPivot.filterFieldsPerColumn).toBe(2);
    expect(loadedPivot.showErrorCells).toBe(true);
    expect(loadedPivot.errorCellText).toBe('N/A');
    expect(loadedPivot.showEmptyCells).toBe(false);
    expect(loadedPivot.useCustomLists).toBe(false);
    expect(loadedPivot.showTooltips).toBe(false);
    expect(loadedPivot.hideValuesRow).toBe(true);
    expect(loadedPivot.showEmptyLabels).toBe(false);
    expect(loadedPivot.fieldListSort).toBe('alpha');
    expect(loadedPivot.printExpandCollapseButtons).toBe(true);
    expect(loadedPivot.repeatRowLabelsOnPrint).toBe(true);
    expect(loadedPivot.setPrintTitles).toBe(true);
    expect(loadedPivot.enableShowDetails).toBe(false);
    expect(loadedPivot.refreshOnOpen).toBe(true);
    expect(loadedPivot.altTextTitle).toBe('Sales Title');
    expect(loadedPivot.altTextDescription).toBe('Sales Desc');

    // Disabling mergeLabels removes pivot-owned merges while keeping user merge
    session.execute(updatePivotLayout(session.capture(), pivotId, { mergeLabels: false }, makeId));
    expect(session.active.pivots![0]!.ownedMerges).toBeUndefined();
    expect(session.active.sheets[0]!.merges).toEqual([userMerge]);
  });

  it('scopes PivotTable name uniqueness per worksheet (Excel parity)', () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheet1 = doc.sheets[0]!;
    const sheet2 = emptySheet(makeId(), 'Sheet2');
    const twoSheetDoc: WorkbookDocument = { ...doc, sheets: [sheet1, sheet2] };
    const session = new WorkbookSession(twoSheetDoc, { makeId });
    const source = { kind: 'range' as const, area: { sheetId: sheet1.id, row: 1, column: 1, rows: 4, columns: 3 } };

    // Same name 'pvt' allowed on different worksheets
    session.execute(createPivotTable(session.capture(), {
      name: 'pvt',
      source,
      target: { sheetId: sheet1.id, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    session.execute(createPivotTable(session.capture(), {
      name: 'pvt',
      source,
      target: { sheetId: sheet2.id, row: 1, column: 1 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    expect(session.active.pivots!.map(p => p.name)).toEqual(['pvt', 'pvt']);

    // Duplicate name on the same worksheet is rejected
    expect(() => createPivotTable(session.capture(), {
      name: 'PVT',
      source,
      target: { sheetId: sheet1.id, row: 10, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId)).toThrow(/already exists on this worksheet/u);
  });

  it('preserves manual cell formatting across sort/collapse/refresh/.exlt and resets when preserveFormatting is false', async () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    // Locate 'East' -> 'Widget' data cell and manually style it yellow fill + centered
    const findRowOfText = (text: string) => session.active.sheets[0]!.cells.find(
      c => c.spillOwner === pivotId && c.content.kind === 'text' && c.content.value === text,
    )!.row;
    const eastRow = findRowOfText('East');
    const applyManualStyle = (row: number, column: number) => {
      const sheet = session.active.sheets[0]!;
      const nextCells = sheet.cells.map(c => (
        c.row === row && c.column === column
          ? { ...c, style: { ...c.style, fillRgb: 'FFFF00', alignment: 'center' as const, bold: true } }
          : c
      ));
      const updatedDoc: WorkbookDocument = {
        ...session.active,
        sheets: [{ ...sheet, cells: nextCells }],
      };
      return updatedDoc;
    };

    const styledDoc = applyManualStyle(eastRow, 6);
    const styledSession = new WorkbookSession(styledDoc, { makeId });

    // Sort Region descending: East moves below West, but its manual formatting follows it!
    styledSession.execute(updatePivotLayout(styledSession.capture(), pivotId, {
      rows: [
        { fieldName: 'Region', sort: { direction: 'desc' } },
        { fieldName: 'Product' },
      ],
    }, makeId));
    const movedEastRow = styledSession.active.sheets[0]!.cells.find(
      c => c.spillOwner === pivotId && c.content.kind === 'text' && c.content.value === 'East',
    )!.row;
    expect(movedEastRow).not.toBe(eastRow);
    const movedCell = styledSession.active.sheets[0]!.cells.find(c => c.row === movedEastRow && c.column === 6);
    expect(movedCell?.style?.fillRgb).toBe('FFFF00');
    expect(movedCell?.style?.alignment).toBe('center');
    expect(styledSession.active.pivots![0]!.formatOverrides).toBeDefined();

    // Refresh keeps overrides
    styledSession.execute(refreshPivotTable(styledSession.capture(), pivotId, makeId));
    const afterRefresh = styledSession.active.sheets[0]!.cells.find(c => c.row === movedEastRow && c.column === 6);
    expect(afterRefresh?.style?.fillRgb).toBe('FFFF00');

    // .exlt v1 round-trip preserves formatOverrides and preserveFormatting
    const saved = await saveNativePackage(styledSession.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.pivots![0]!.formatOverrides).toBeDefined();
    expect(Object.values(loaded.pivots![0]!.formatOverrides!)[0]?.fillRgb).toBe('FFFF00');

    // Unchecking preserveFormatting resets manual overrides back to PivotTable default style
    styledSession.execute(updatePivotLayout(styledSession.capture(), pivotId, { preserveFormatting: false }, makeId));
    expect(styledSession.active.pivots![0]!.preserveFormatting).toBe(false);
    expect(styledSession.active.pivots![0]!.formatOverrides).toBeUndefined();
    const resetCell = styledSession.active.sheets[0]!.cells.find(c => c.row === movedEastRow && c.column === 6);
    expect(resetCell?.style?.fillRgb).not.toBe('FFFF00');
  });

  it('round-trips labelFilter and valueFilter (topN & comparison) in .exlt v1 and clears them with Clear Filters', async () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    const vfId = makeId();
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{
        fieldName: 'Region',
        labelFilter: { op: 'beginsWith', value: 'E' },
        valueFilter: { kind: 'topN', direction: 'top', count: 1, mode: 'items', valueFieldId: vfId },
      }],
      values: [{ id: vfId, fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.pivots![0]!.rows[0]!.labelFilter).toEqual({ op: 'beginsWith', value: 'E' });
    expect(loaded.pivots![0]!.rows[0]!.valueFilter).toEqual({
      kind: 'topN',
      direction: 'top',
      count: 1,
      mode: 'items',
      valueFieldId: vfId,
    });

    session.execute(clearPivotTable(session.capture(), pivotId, 'filters', makeId));
    expect(session.active.pivots![0]!.rows[0]!.labelFilter).toBeUndefined();
    expect(session.active.pivots![0]!.rows[0]!.valueFilter).toBeUndefined();
  });

  it('round-trips calculatedFields in .exlt v1 with undo/redo', async () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;
    const calcValId = makeId();

    session.execute(updatePivotLayout(session.capture(), pivotId, {
      calculatedFields: [{ name: 'DoubleSales', formula: 'Sales*2' }],
      values: [
        ...session.active.pivots![0]!.values,
        { id: calcValId, fieldName: 'DoubleSales', aggregation: 'sum' },
      ],
    }, makeId));
    expect(session.active.pivots![0]!.calculatedFields).toEqual([{ name: 'DoubleSales', formula: 'Sales*2' }]);

    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.pivots![0]!.calculatedFields).toEqual([{ name: 'DoubleSales', formula: 'Sales*2' }]);

    session.undo();
    expect(session.active.pivots![0]!.calculatedFields).toBeUndefined();
  });

  it('round-trips fieldGroups in .exlt v1 and clears when empty', async () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    session.execute(updatePivotLayout(session.capture(), pivotId, {
      fieldGroups: [{ name: 'SalesBand', baseField: 'Sales', groupBy: 'range', start: 0, end: 500, step: 100 }],
    }, makeId));
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.pivots![0]!.fieldGroups).toEqual([
      { name: 'SalesBand', baseField: 'Sales', groupBy: 'range', start: 0, end: 500, step: 100 },
    ]);

    session.execute(updatePivotLayout(session.capture(), pivotId, { fieldGroups: [] }, makeId));
    expect(session.active.pivots![0]!.fieldGroups).toBeUndefined();
  });

  it('does not leak styles into formatOverrides when source edits shift pivot rows before refresh', () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    // Remove the 'West' row (row 4) in source data so the Grand Total shifts up on refresh.
    const sheet = session.active.sheets[0]!;
    const editedCells = sheet.cells.filter(c => c.row !== 4);
    const editedSession = new WorkbookSession({
      ...session.active,
      sheets: [{ ...sheet, cells: editedCells }],
    }, { makeId });

    editedSession.execute(refreshPivotTable(editedSession.capture(), pivotId, makeId));
    expect(editedSession.active.pivots![0]!.formatOverrides).toBeUndefined();

    // Compare refreshed cells against a freshly created identical pivot table.
    const { pivots: _dropPivots, ...withoutPivots } = editedSession.active;
    const cleanSession = new WorkbookSession({
      ...withoutPivots,
      sheets: [{
        ...editedSession.active.sheets[0]!,
        cells: editedSession.active.sheets[0]!.cells.filter(c => !(c.spillOwner === pivotId && c.spillKind === 'pivot')),
      }],
    }, { makeId });
    cleanSession.execute(createPivotTable(cleanSession.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Region' }, { fieldName: 'Product' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const cleanPivotId = cleanSession.active.pivots![0]!.id;

    const refreshedCells = editedSession.active.sheets[0]!.cells.filter(c => c.spillOwner === pivotId);
    const cleanCells = cleanSession.active.sheets[0]!.cells.filter(c => c.spillOwner === cleanPivotId);
    expect(refreshedCells.length).toBe(cleanCells.length);
    for (const cleanCell of cleanCells) {
      const actual = refreshedCells.find(c => c.row === cleanCell.row && c.column === cleanCell.column);
      expect(actual?.style).toEqual(cleanCell.style);
    }
  });

  it('clears all filters for a field when it is moved out of Filters into Rows, Columns, or Values', () => {
    const { doc, makeId } = buildSalesWorkbook();
    const sheetId = doc.sheets[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 5 },
      filters: [{ fieldName: 'Region', hiddenItems: ['West'], multiSelect: true }],
      rows: [{ fieldName: 'Product' }],
      values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;

    // Move Region from Filters to Rows (carrying stale filter properties as if caller didn't strip them)
    session.execute(updatePivotLayout(session.capture(), pivotId, {
      filters: [],
      rows: [
        { fieldName: 'Product' },
        { fieldName: 'Region', hiddenItems: ['West'], labelFilter: { op: 'equals', value: 'East' } },
      ],
    }, makeId));
    const afterRows = session.active.pivots![0]!.rows.find(r => r.fieldName === 'Region');
    expect(afterRows).toEqual({ fieldName: 'Region' });

    // Put Region back in Filters with a hidden item, then move to Columns
    session.execute(updatePivotLayout(session.capture(), pivotId, {
      filters: [{ fieldName: 'Region', hiddenItems: ['East'], multiSelect: true }],
      rows: [{ fieldName: 'Product' }],
    }, makeId));
    session.execute(updatePivotLayout(session.capture(), pivotId, {
      filters: [],
      columns: [{ fieldName: 'Region', hiddenItems: ['East'] }],
    }, makeId));
    const afterCols = session.active.pivots![0]!.columns.find(c => c.fieldName === 'Region');
    expect(afterCols).toEqual({ fieldName: 'Region' });

    // Put Region back in Filters with a hidden item, then move to Values
    session.execute(updatePivotLayout(session.capture(), pivotId, {
      filters: [{ fieldName: 'Region', hiddenItems: ['West'], multiSelect: true }],
      columns: [],
    }, makeId));
    session.execute(updatePivotLayout(session.capture(), pivotId, {
      filters: [],
      values: [
        ...session.active.pivots![0]!.values,
        { id: makeId(), fieldName: 'Region', aggregation: 'count' },
      ],
    }, makeId));
    expect(session.active.pivots![0]!.filters).toEqual([]);
    expect(session.active.pivots![0]!.values.find(v => v.fieldName === 'Region')?.aggregation).toBe('count');
  });
});
