import { readFile } from 'node:fs/promises';
import { describe, expect, it } from 'vitest';
import {
  buildHeaderFooterPresets,
  computeSheetPagination,
  defaultPageMargins,
  expandHeaderFooterText,
  formatMarginPresetDetail,
  formatPaperDimensions,
  getPaperSizeSpec,
  inchesToUnit,
  marginPresets,
  matchingMarginPreset,
  measurementUnitForLocale,
  normalizePageSetup,
  resolvePageSetup,
  unitToInches,
  type SheetPageSetup,
} from '../../src/core/page-setup';
import { emptySheet, newWorkbook, type SheetDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { loadNativePackage } from '../../src/persistence/native';
import { GridAxis, gridMetrics } from '../../src/grid/grid-geometry';
import { hitTestPageBreakHandle } from '../../src/grid/page-break-preview';

let seq = 0;
const makeId = () => `00000000-0000-4000-8000-${String(++seq).padStart(12, '0')}`;

function sheetWithCells(rows: number, columns: number, pageSetup?: SheetPageSetup): SheetDocument {
  const base = emptySheet(makeId(), 'Sheet1');
  const cells = [];
  for (let r = 1; r <= rows; r++) {
    cells.push({ id: makeId(), row: r, column: 1, content: { kind: 'number' as const, value: r } });
  }
  if (columns > 1) {
    cells.push({ id: makeId(), row: 1, column: columns, content: { kind: 'text' as const, value: 'end' } });
  }
  return { ...base, cells, ...(pageSetup ? { pageSetup } : {}) };
}

describe('page-setup core model', () => {
  it('resolves defaults and normalizes default-only setups to undefined', () => {
    const resolved = resolvePageSetup(undefined);
    expect(resolved.orientation).toBe('portrait');
    expect(resolved.paperSize).toBe('letter');
    expect(resolved.scaleMode).toEqual({ kind: 'percent', percent: 100 });
    expect(matchingMarginPreset(defaultPageMargins)).toBe('normal');

    expect(normalizePageSetup(undefined)).toBeUndefined();
    expect(normalizePageSetup({
      orientation: 'portrait',
      paperSize: 'letter',
      margins: defaultPageMargins,
      scaleMode: { kind: 'percent', percent: 100 },
      rowBreaks: [],
      colBreaks: [],
      sheetOptions: { printGridlines: false, pageOrder: 'downThenOver' },
    })).toBeUndefined();

    expect(normalizePageSetup({ orientation: 'landscape' })).toEqual({ orientation: 'landscape' });
    expect(normalizePageSetup({ scaleMode: { kind: 'fitTo', width: 0, height: 0 } })).toBeUndefined();
    expect(normalizePageSetup({ scaleMode: { kind: 'fitTo', width: 1, height: 0 } })).toEqual({
      scaleMode: { kind: 'fitTo', width: 1, height: 0 },
    });
  });

  it('matches margin presets accurately', () => {
    for (const preset of marginPresets) {
      expect(matchingMarginPreset(preset.margins)).toBe(preset.id);
    }
    expect(matchingMarginPreset({ ...defaultPageMargins, top: 0.42 })).toBeUndefined();
  });

  it('expands header/footer tokens', () => {
    const fixedDate = new Date(2026, 11, 20, 14, 30);
    const expanded = expandHeaderFooterText(
      '&[Tab] - &[File] | Page &[Page] of &[Pages] (&[Date] &[Time])',
      { page: 2, pages: 5, tabName: 'Budget', fileName: 'Q4', date: fixedDate },
    );
    expect(expanded).toContain('Budget - Q4 | Page 2 of 5');
    expect(expanded).not.toContain('&[');
  });
});

describe('computeSheetPagination', () => {
  it('handles empty sheets as a single 1x1 page flagged isEmpty and ignores page-break hit tests', () => {
    const sheet = emptySheet(makeId(), 'Empty');
    const result = computeSheetPagination(sheet);
    expect(result.isEmpty).toBe(true);
    expect(result.pages).toHaveLength(1);
    expect(result.printableArea).toEqual({ row: 1, column: 1, rows: 1, columns: 1 });
    expect(result.scale).toBe(1);
    const hit = hitTestPageBreakHandle(96, 26, {
      preview: {
        mode: 'pageBreakPreview',
        pagination: result,
        manualRowBreaks: new Set(),
        manualColBreaks: new Set(),
      },
      rowAxis: new GridAxis(100, gridMetrics.row, sheet.rows, 1),
      columnAxis: new GridAxis(100, gridMetrics.column, sheet.columns, 1),
      scrollX: 0,
      scrollY: 0,
      left: 0,
      top: 0,
      width: 800,
      height: 600,
      scale: 1,
      forced: false,
      fontFamily: 'Segoe UI',
    });
    expect(hit).toBeUndefined();
  });

  it('starts automatic print pagination at top-left A1 while preserving explicit printArea origin', () => {
    const singleCellSheet: SheetDocument = {
      ...emptySheet(makeId(), 'Single'),
      cells: [{ id: makeId(), row: 27, column: 9, content: { kind: 'number', value: 1 } }],
    };
    const auto = computeSheetPagination(singleCellSheet);
    expect(auto.isEmpty).toBeUndefined();
    expect(auto.printableArea).toEqual({ row: 1, column: 1, rows: 27, columns: 9 });

    const explicit = computeSheetPagination({
      ...singleCellSheet,
      pageSetup: { printArea: { row: 5, column: 3, rows: 6, columns: 4 } },
    });
    expect(explicit.isEmpty).toBeUndefined();
    expect(explicit.printableArea).toEqual({ row: 5, column: 3, rows: 6, columns: 4 });
  });

  it('switches printable area dimensions between portrait and landscape', () => {
    const sheet = sheetWithCells(50, 10);
    const portrait = computeSheetPagination(sheet);
    const landscape = computeSheetPagination({
      ...sheet,
      pageSetup: { orientation: 'landscape' },
    });
    expect(landscape.paperWidthPx).toBeGreaterThan(portrait.paperWidthPx);
    expect(landscape.paperHeightPx).toBeLessThan(portrait.paperHeightPx);
    expect(landscape.rowPageCount).toBeGreaterThanOrEqual(portrait.rowPageCount);
    expect(landscape.colPageCount).toBeLessThanOrEqual(portrait.colPageCount);
  });

  it('respects manual row/column breaks and print order', () => {
    const sheet = sheetWithCells(10, 4, {
      rowBreaks: [5],
      colBreaks: [3],
      sheetOptions: { pageOrder: 'downThenOver' },
    });
    const down = computeSheetPagination(sheet);
    expect(down.rowPageCount).toBe(2);
    expect(down.colPageCount).toBe(2);
    expect(down.pages).toHaveLength(4);
    expect(down.pages[1]!.extent.row).toBe(5);
    expect(down.pages[1]!.extent.column).toBe(1);

    const over = computeSheetPagination({
      ...sheet,
      pageSetup: { ...sheet.pageSetup, sheetOptions: { pageOrder: 'overThenDown' } },
    });
    expect(over.pages[1]!.extent.row).toBe(1);
    expect(over.pages[1]!.extent.column).toBe(3);
  });

  it('fits content to 1x1 page and clamps scale', () => {
    const sheet = sheetWithCells(80, 12, {
      scaleMode: { kind: 'fitTo', width: 1, height: 1 },
    });
    const result = computeSheetPagination(sheet);
    expect(result.scale).toBeLessThan(1);
    expect(result.scale).toBeGreaterThanOrEqual(0.1);
    expect(result.rowPageCount).toBeLessThanOrEqual(2);
    expect(result.colPageCount).toBe(1);
  });

  it('respects printArea, repeatTitles, and hidden rows', () => {
    const sheet: SheetDocument = {
      ...sheetWithCells(10, 5, {
        printArea: { row: 1, column: 1, rows: 6, columns: 3 },
        printTitles: { repeatRows: { start: 1, end: 1 }, repeatColumns: { start: 1, end: 1 } },
        rowBreaks: [4],
        colBreaks: [3],
      }),
      rows: [{ index: 2, hidden: true }],
    };
    const result = computeSheetPagination(sheet);
    expect(result.printableArea).toEqual({ row: 1, column: 1, rows: 6, columns: 3 });
    expect(result.pages[0]!.repeatRows).toBeUndefined();
    const secondRowPage = result.pages.find(p => p.rowPageIndex === 1);
    expect(secondRowPage?.repeatRows).toEqual({ start: 1, end: 1 });
    const secondColPage = result.pages.find(p => p.colPageIndex === 1);
    expect(secondColPage?.repeatColumns).toEqual({ start: 1, end: 1 });
  });
});

describe('validateWorkbook pageSetup checks', () => {
  function workbookWithSetup(pageSetup: unknown) {
    const wb = newWorkbook(makeId);
    return {
      ...wb,
      sheets: [{ ...wb.sheets[0]!, pageSetup: pageSetup as SheetPageSetup }],
    };
  }

  it('accepts valid page setup and rejects invalid bounds', () => {
    expect(() => validateWorkbook(workbookWithSetup({
      orientation: 'landscape',
      paperSize: 'a4',
      margins: marginPresets[2]!.margins,
      scaleMode: { kind: 'percent', percent: 85 },
      rowBreaks: [5, 10],
      colBreaks: [3],
    }))).not.toThrow();

    expect(() => validateWorkbook(workbookWithSetup({ scaleMode: { kind: 'percent', percent: 5 } }))).toThrow();
    expect(() => validateWorkbook(workbookWithSetup({ scaleMode: { kind: 'percent', percent: 450 } }))).toThrow();
    expect(() => validateWorkbook(workbookWithSetup({ rowBreaks: [1] }))).toThrow();
    expect(() => validateWorkbook(workbookWithSetup({ rowBreaks: [10, 5] }))).toThrow();
    expect(() => validateWorkbook(workbookWithSetup({
      margins: { ...defaultPageMargins, left: -1 },
    }))).toThrow();
    expect(() => validateWorkbook(workbookWithSetup({
      headerFooter: { oddHeader: { center: 'x'.repeat(256) } },
    }))).toThrow();
  });

  it('resolves regional measurement units and converts/formats values cleanly', () => {
    expect(measurementUnitForLocale('en-US')).toBe('in');
    expect(measurementUnitForLocale('cs-CZ')).toBe('cm');
    expect(measurementUnitForLocale('de-DE')).toBe('cm');
    expect(measurementUnitForLocale('en-GB')).toBe('cm');
    expect(measurementUnitForLocale('fr-FR')).toBe('cm');
    expect(measurementUnitForLocale(undefined)).toBe('in');
    // Metric timezone overrides English browser UI
    expect(measurementUnitForLocale('en-US', { timeZone: 'Europe/Prague' })).toBe('cm');
    expect(measurementUnitForLocale('en-US', { timeZone: 'America/New_York' })).toBe('in');
    expect(measurementUnitForLocale('en-US', { languages: ['en-US', 'cs-CZ'] })).toBe('cm');

    expect(inchesToUnit(1, 'cm')).toBe(2.54);
    expect(unitToInches(2.54, 'cm')).toBeCloseTo(1, 6);
    expect(inchesToUnit(0.75, 'in')).toBe(0.75);

    const a4 = getPaperSizeSpec('a4');
    expect(formatPaperDimensions(a4, 'cm', 'en-US')).toContain('cm');
    expect(formatPaperDimensions(a4, 'in', 'en-US')).toBe(a4.dimensionsLabel);
    expect(formatMarginPresetDetail(defaultPageMargins, 'cm', 'cs-CZ')).toContain('cm');
  });

  it('normalizes and validates extended PageSetup fields', () => {
    expect(normalizePageSetup({
      printQualityDpi: 600,
      headerFooter: { scaleWithDoc: true, alignWithMargins: true },
      sheetOptions: { draftQuality: false, printComments: 'none', cellErrorsAs: 'displayed' },
    })).toBeUndefined();

    const custom: SheetPageSetup = {
      printQualityDpi: 300,
      firstPageNumber: 5,
      headerFooter: { scaleWithDoc: false, alignWithMargins: false },
      sheetOptions: { draftQuality: true, printComments: 'atEnd', cellErrorsAs: 'dash' },
    };
    expect(normalizePageSetup(custom)).toEqual(custom);
    expect(() => validateWorkbook(workbookWithSetup(custom))).not.toThrow();

    expect(() => validateWorkbook(workbookWithSetup({ printQualityDpi: 10 }))).toThrow();
    expect(() => validateWorkbook(workbookWithSetup({ firstPageNumber: 0 }))).toThrow();
    expect(() => validateWorkbook(workbookWithSetup({ sheetOptions: { printComments: 'bogus' as 'none' } }))).toThrow();
    expect(() => validateWorkbook(workbookWithSetup({ sheetOptions: { cellErrorsAs: 'bogus' as 'displayed' } }))).toThrow();
  });

  it('expands &[Path] to empty string so raw tokens never appear in browser preview or print', () => {
    expect(
      expandHeaderFooterText('&[Path]&[File]', {
        page: 1,
        pages: 2,
        tabName: 'Sheet1',
        fileName: 'Budget.xlsx',
      }),
    ).toBe('Budget.xlsx');
  });

  it('builds Excel Header/Footer presets without path entries and uses account userName for author entries', () => {
    const fixedDate = new Date('2026-12-20T12:00:00Z');
    const dateText = fixedDate.toLocaleDateString();
    const presets = buildHeaderFooterPresets({
      sheetName: 'Pivot',
      fileName: 'Example workbook.xlsx',
      userName: 'Vítězslav Vacek',
      date: fixedDate,
    });
    expect(presets).toHaveLength(13);
    expect(presets.some(p => p.label.includes('\\') || p.label.includes('&[Path]'))).toBe(false);
    expect(presets[0]).toEqual({ label: '(none)', section: undefined });
    expect(presets[3]).toEqual({ label: 'Pivot', section: { center: '&[Tab]' } });
    expect(presets[5]).toEqual({ label: 'Example workbook.xlsx', section: { center: '&[File]' } });
    expect(presets[11]).toEqual({
      label: `Vítězslav Vacek; Page 1; ${dateText}`,
      section: { left: '&[Author]', center: 'Page &[Page]', right: '&[Date]' },
    });
    expect(presets[12]).toEqual({
      label: `Prepared by Vítězslav Vacek ${dateText}; Page 1`,
      section: { left: 'Prepared by &[Author] &[Date]', right: 'Page &[Page]' },
    });
    expect(
      expandHeaderFooterText('Prepared by &[Author] &[Date]', {
        page: 1,
        pages: 2,
        tabName: 'Pivot',
        userName: 'Alice Smith',
        date: fixedDate,
      }),
    ).toBe(`Prepared by Alice Smith ${dateText}`);
  });

  it('expands printableArea for overflowing text cells up to the nearest blocker so extra pages appear', () => {
    const base = emptySheet(makeId(), 'Orders');
    const longMail = 'mailto:vacekv@atlas.cz?subject=Something%20nice';
    const sheet: SheetDocument = {
      ...base,
      pageSetup: { paperSize: 'a4', orientation: 'portrait' },
      columns: [
        { index: 1, size: 100, hidden: false },
        { index: 2, size: 100, hidden: false },
        { index: 3, size: 100, hidden: false },
        { index: 4, size: 100, hidden: false },
        { index: 5, size: 120, hidden: false },
        { index: 6, size: 120, hidden: false },
        { index: 7, size: 80, hidden: false },
        { index: 8, size: 80, hidden: false },
        { index: 9, size: 80, hidden: false },
        { index: 10, size: 80, hidden: false },
        { index: 11, size: 80, hidden: false },
        { index: 12, size: 80, hidden: false },
        { index: 13, size: 80, hidden: false },
        { index: 14, size: 80, hidden: false },
      ],
      cells: [
        { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Order ID' } },
        { id: makeId(), row: 15, column: 13, content: { kind: 'text', value: longMail } },
      ],
    };
    const res = computeSheetPagination(sheet);
    expect(res.printableArea.column + res.printableArea.columns - 1).toBeGreaterThan(14);
    expect(res.colPageCount).toBeGreaterThanOrEqual(3);

    // A blocker cell in column 14 stops overflow expansion at column 13
    const blocked: SheetDocument = {
      ...sheet,
      cells: [
        ...sheet.cells,
        { id: makeId(), row: 15, column: 14, content: { kind: 'text', value: 'Stop' } },
      ],
    };
    const blockedRes = computeSheetPagination(blocked);
    expect(blockedRes.printableArea.column + blockedRes.printableArea.columns - 1).toBe(14);
  });

  it('supports millimeters and per-worksheet display options in normalizePageSetup and validateWorkbook', () => {
    expect(inchesToUnit(1, 'mm')).toBe(25.4);
    expect(unitToInches(25.4, 'mm')).toBeCloseTo(1, 6);
    const a4 = getPaperSizeSpec('a4');
    expect(formatPaperDimensions(a4, 'mm', 'en-US')).toContain('mm');

    expect(normalizePageSetup({
      showRowColHeaders: true,
      showFormulas: false,
      showGridlines: true,
    })).toBeUndefined();

    const custom = normalizePageSetup({
      showRowColHeaders: false,
      showFormulas: true,
      showGridlines: false,
      gridlineColor: 'ff3366',
    });
    expect(custom).toEqual({
      showRowColHeaders: false,
      showFormulas: true,
      showGridlines: false,
      gridlineColor: 'FF3366',
    });

    const wb = newWorkbook(makeId);
    expect(() => validateWorkbook({
      ...wb,
      sheets: [{ ...wb.sheets[0]!, pageSetup: custom! }],
    })).not.toThrow();
    expect(() => validateWorkbook({
      ...wb,
      sheets: [{ ...wb.sheets[0]!, pageSetup: { gridlineColor: 'nothex' } }],
    })).toThrow();
  });

  it('ignores blank font-only styled cells and hidden rows/columns when computing printableArea', () => {
    const base = emptySheet(makeId(), 'HiddenAndBlank');
    const sheet: SheetDocument = {
      ...base,
      columns: [{ index: 26, size: 96, hidden: true }],
      rows: [{ index: 40, size: 20, hidden: true }],
      cells: [
        { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Visible' } },
        {
          id: makeId(), row: 35, column: 22, content: { kind: 'blank' },
          style: { fontFamily: 'Aptos Narrow', textRgb: 'F2F4F8' },
        },
        { id: makeId(), row: 1, column: 26, content: { kind: 'text', value: 'HiddenListItem' } },
        { id: makeId(), row: 40, column: 1, content: { kind: 'text', value: 'HiddenRowItem' } },
      ],
    };
    const res = computeSheetPagination(sheet);
    expect(res.printableArea).toEqual({ row: 1, column: 1, rows: 1, columns: 1 });
    expect(res.pages).toHaveLength(1);
  });

  it('paginates the SalesDashboard showcase Dashboard sheet to 3 pages', async () => {
    const bytes = await readFile(new URL('../../docs/showcase/SalesDashboard.exlt', import.meta.url));
    const doc = await loadNativePackage(new Blob([bytes]));
    const dashboard = doc.sheets.find(s => s.name === 'Dashboard')!;
    const res = computeSheetPagination(dashboard, { workbook: doc });
    expect(res.rowPageCount).toBe(1);
    expect(res.colPageCount).toBe(3);
    expect(res.pages).toHaveLength(3);
  });

  it('applies PivotTable setPrintTitles on continuation pages unless overridden by sheet printTitles', () => {
    const base = emptySheet(makeId(), 'PivotPrint');
    const sheet: SheetDocument = {
      ...base,
      rows: Array.from({ length: 60 }, (_, idx) => ({ index: idx + 1, size: 22 })),
      cells: Array.from({ length: 60 }, (_, idx) => ({
        id: makeId(),
        row: idx + 1,
        column: 1,
        content: { kind: 'text' as const, value: `Row ${idx + 1}` },
      })),
    };
    const wbBase = newWorkbook(makeId);
    const pivot = {
      id: makeId(),
      name: 'Pivot1',
      source: { kind: 'range' as const, area: { sheetId: sheet.id, row: 1, column: 1, rows: 10, columns: 2 } },
      target: { sheetId: sheet.id, row: 1, column: 1 },
      extent: { row: 1, column: 1, rows: 60, columns: 3 },
      filters: [],
      rows: [{ fieldName: 'Category' }],
      columns: [],
      values: [
        { id: 'v1', fieldName: 'Sales', aggregation: 'sum' as const },
        { id: 'v2', fieldName: 'Profit', aggregation: 'sum' as const },
      ],
      reportLayout: 'compact' as const,
      subtotals: 'off' as const,
      grandTotals: { rows: true, columns: true },
      setPrintTitles: true,
      style: 'PivotStyleLight16' as const,
      styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
    };
    const wb = { ...wbBase, sheets: [sheet], pivots: [pivot] };
    const res = computeSheetPagination(sheet, { workbook: wb });
    expect(res.pages.length).toBeGreaterThan(1);
    expect(res.pages[1]?.repeatRows).toEqual({ start: 1, end: 2 });

    const overridden = computeSheetPagination(
      { ...sheet, pageSetup: { printTitles: { repeatRows: { start: 1, end: 1 } } } },
      { workbook: wb },
    );
    expect(overridden.pages[1]?.repeatRows).toEqual({ start: 1, end: 1 });

    // A short PivotTable ending at Row 8 must not repeat its headers onto Page 2 starting past Row 8
    const shortPivotWb = {
      ...wbBase,
      sheets: [sheet],
      pivots: [{ ...pivot, target: { sheetId: sheet.id, row: 3, column: 1 }, extent: { row: 3, column: 1, rows: 6, columns: 3 } }],
    };
    const shortRes = computeSheetPagination(sheet, { workbook: shortPivotWb });
    expect(shortRes.pages.length).toBeGreaterThan(1);
    expect(shortRes.pages[1]?.repeatRows).toBeUndefined();
  });

  it('paginates A4 Basic Pivot 1 geometry (A..G = 643 px, 53 rows at 14.4 pt) with A..G on Page 1 and 2 pages vertically', () => {
    const base = emptySheet(makeId(), 'Basic Pivot 1');
    const colWidths = [104, 90, 93, 64, 64, 136, 92]; // sum = 643 px <= A4 659.52 / 1.02 = 646.6 px
    const sheet: SheetDocument = {
      ...base,
      defaultRowHeight: 19.2, // 14.4 pt
      defaultColumnWidth: 64,
      pageSetup: { paperSize: 'a4' },
      columns: colWidths.map((size, idx) => ({ index: idx + 1, size })),
      cells: [
        { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'Row Labels' } },
        { id: makeId(), row: 53, column: 7, content: { kind: 'text', value: 'Grand Total' } },
      ],
    };
    const res = computeSheetPagination(sheet);
    expect(res.colPageCount).toBe(1);
    expect(res.rowPageCount).toBe(2);
    expect(res.pages).toHaveLength(2);
    expect(res.pages[0]?.extent).toEqual({ row: 1, column: 1, rows: 50, columns: 7 });
    expect(res.pages[1]?.extent).toEqual({ row: 51, column: 1, rows: 3, columns: 7 });
  });
});
