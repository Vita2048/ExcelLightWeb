import { describe, expect, it } from 'vitest';
import { movePageBreak } from '../../src/application/page-setup-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { computeSheetPagination, resolvePageSetup } from '../../src/core/page-setup';
import { newWorkbook, type CellDocument, type SheetDocument, type WorkbookDocument } from '../../src/core/workbook';
import {
  buildDrawingEffectImageDataUrl,
  buildPageAxisIndices,
  buildPictureEffectSvgDataUrl,
  buildPrintJobPages,
  buildShapeEffectSvgDataUrl,
  filterAndCollatePrintPages,
  resolveHeaderFooterForPage,
  resolvePrintInkColor,
  sanitizeStyleForPrint,
} from '../../src/features/page-layout/print-renderer';
import type { MediaAsset, PictureObject, ShapeObject } from '../../src/core/drawing';
import { computeDraggedPrintArea } from '../../src/grid/page-break-preview';

function makeWorkbookWithSheets(): WorkbookDocument {
  let n = 0;
  const base = newWorkbook(() => `id-${++n}`);
  const sheet1: SheetDocument = {
    ...base.sheets[0]!,
    name: 'Summary',
    cells: [
      { id: 'c1', row: 1, column: 1, content: { kind: 'text', value: 'A1' } } as CellDocument,
      { id: 'c2', row: 60, column: 10, content: { kind: 'number', value: 42 } } as CellDocument,
    ],
  };
  const sheet2: SheetDocument = {
    ...sheet1,
    id: 'sheet-2',
    name: 'HiddenTab',
    hidden: true,
    cells: [{ id: 'c3', row: 1, column: 1, content: { kind: 'text', value: 'Hidden' } } as CellDocument],
  };
  const sheet3: SheetDocument = {
    ...sheet1,
    id: 'sheet-3',
    name: 'Details',
    hidden: false,
    cells: [{ id: 'c4', row: 1, column: 1, content: { kind: 'text', value: 'Details' } } as CellDocument],
  };
  return { ...base, sheets: [sheet1, sheet2, sheet3] };
}

describe('print-renderer pure helpers', () => {
  it('builds print job pages for activeSheet, entireWorkbook (skipping hidden), and selection', () => {
    const wb = makeWorkbookWithSheets();
    const s1 = wb.sheets[0]!;

    const activePages = buildPrintJobPages(wb, s1.id, 'activeSheet');
    expect(activePages.length).toBeGreaterThan(1);
    expect(activePages[0]!.globalPageNumber).toBe(1);
    expect(activePages[0]!.totalPages).toBe(activePages.length);
    expect(activePages.every(p => p.sheet.id === s1.id)).toBe(true);

    const bookPages = buildPrintJobPages(wb, s1.id, 'entireWorkbook');
    expect(bookPages.some(p => p.sheet.name === 'HiddenTab')).toBe(false);
    expect(bookPages.some(p => p.sheet.name === 'Summary')).toBe(true);
    expect(bookPages.some(p => p.sheet.name === 'Details')).toBe(true);
    expect(bookPages.map(p => p.globalPageNumber)).toEqual(bookPages.map((_, i) => i + 1));

    const selectionPages = buildPrintJobPages(wb, s1.id, 'selection', {
      selection: { row: 1, column: 1, rows: 2, columns: 2 },
    });
    expect(selectionPages).toHaveLength(1);
    expect(selectionPages[0]!.pagination.printableArea).toEqual({ row: 1, column: 1, rows: 2, columns: 2 });

    const fitPages = buildPrintJobPages(wb, s1.id, 'activeSheet', {
      setupOverride: { scaleMode: { kind: 'fitTo', width: 1, height: 1 } },
    });
    expect(fitPages).toHaveLength(1);
  });

  it('adapts dark-mode ink colors for white paper and blackAndWhite mode', () => {
    expect(resolvePrintInkColor(undefined, 'text', false)).toBe('#000000');
    expect(resolvePrintInkColor(undefined, 'border', false)).toBe('#000000');
    expect(resolvePrintInkColor('#ffffff', 'text', false, false)).toBe('#000000');
    expect(resolvePrintInkColor('#ffffff', 'text', false, true)).toBe('#ffffff');
    expect(resolvePrintInkColor('#1f4e79', 'text', false, false)).toBe('#1f4e79');
    expect(resolvePrintInkColor('#ff0000', 'fill', false)).toBe('#ff0000');
    expect(resolvePrintInkColor('#ff0000', 'fill', true)).toBeUndefined();
    expect(resolvePrintInkColor('#1f4e79', 'text', true, true)).toBe('#000000');
    expect(resolvePrintInkColor(undefined, 'text', false, true)).toBe('#FFFFFF');
    expect(resolvePrintInkColor(undefined, 'text', true, true)).toBe('#000000');
  });

  it('adapts dark-mode PivotTable fills to light paper tints, uses dark text, and trims button indent', () => {
    const header = sanitizeStyleForPrint({ bold: true, fillRgb: '1E4471' }, false, true);
    expect(header?.fillRgb).toBe('D9E1F2');
    expect(header?.textRgb).toBe('000000');

    const total = sanitizeStyleForPrint({ bold: true, fillRgb: '163150' }, false, true);
    expect(total?.fillRgb).toBe('D9E1F2');
    expect(total?.textRgb).toBe('000000');

    const child = sanitizeStyleForPrint({ alignment: 'left', indent: 2 }, false, true);
    expect(child?.indent).toBe(1);

    const topLevel = sanitizeStyleForPrint({ alignment: 'left', indent: 1 }, false, true);
    expect(topLevel?.indent).toBeUndefined();

    // Non-pivot cell with dark fill keeps its fill and flips default text to white
    const userDark = sanitizeStyleForPrint({ bold: true, fillRgb: '1E4471' }, false, false);
    expect(userDark?.fillRgb).toBe('1E4471');
    expect(userDark?.textRgb).toBe('FFFFFF');
  });

  it('resolves first, odd, and even headers/footers and expands tokens', () => {
    const setup = resolvePageSetup({
      headerFooter: {
        differentFirst: true,
        differentOddEven: true,
        firstHeader: { center: 'Cover - &[Tab]' },
        oddHeader: { left: '&[File]', right: 'Page &[Page] of &[Pages]' },
        evenHeader: { center: 'Even &[Page]' },
        oddFooter: { center: 'Footer &[Tab]' },
      },
    });
    const wb = makeWorkbookWithSheets();
    const sheet = wb.sheets[0]!;
    const date = new Date(2026, 11, 20, 12, 30);

    const p1 = resolveHeaderFooterForPage(setup, { sheet, globalPageNumber: 1, totalPages: 3 }, 'Budget.exlt', date);
    expect(p1.headerCenter).toBe('Cover - Summary');
    expect(p1.footerCenter).toBe('');

    const p2 = resolveHeaderFooterForPage(setup, { sheet, globalPageNumber: 2, totalPages: 3 }, 'Budget.exlt', date);
    expect(p2.headerCenter).toBe('Even 2');

    const p3 = resolveHeaderFooterForPage(setup, { sheet, globalPageNumber: 3, totalPages: 3 }, 'Budget.exlt', date);
    expect(p3.headerLeft).toBe('Budget.exlt');
    expect(p3.headerRight).toBe('Page 3 of 3');
    expect(p3.footerCenter).toBe('Footer Summary');

    const offsetSetup = resolvePageSetup({
      firstPageNumber: 5,
      headerFooter: { oddHeader: { right: 'Page &[Page]' } },
    });
    const offsetP1 = resolveHeaderFooterForPage(offsetSetup, { sheet, globalPageNumber: 1, totalPages: 3 }, 'Budget.exlt', date);
    expect(offsetP1.headerRight).toBe('Page 5');
  });

  it('builds axis indices prepending repeat spans without duplicates and skipping hidden tracks', () => {
    const indices = buildPageAxisIndices(3, 5, { start: 1, end: 3 }, new Set([5]));
    expect(indices).toEqual([1, 2, 3, 4, 6, 7]);
  });

  it('expands printable area to include floating drawings and respects ignorePrintArea', () => {
    const base = makeWorkbookWithSheets();
    const s1 = base.sheets[0]!;
    const wbWithDrawing: WorkbookDocument = {
      ...base,
      sheets: [
        { ...s1, pageSetup: { printArea: { row: 1, column: 1, rows: 2, columns: 2 } } },
        ...base.sheets.slice(1),
      ],
      drawings: [
        {
          kind: 'shape',
          id: 'shape-1',
          name: 'Rect',
          preset: 'rect',
          placement: { sheetId: s1.id, row: 1, column: 15, offsetX: 0, offsetY: 0, width: 120, height: 100 },
        },
      ],
    };
    const withArea = computeSheetPagination(wbWithDrawing.sheets[0]!, { workbook: wbWithDrawing });
    expect(withArea.printableArea).toEqual({ row: 1, column: 1, rows: 2, columns: 2 });

    const ignored = computeSheetPagination(wbWithDrawing.sheets[0]!, { workbook: wbWithDrawing, ignorePrintArea: true });
    expect(ignored.printableArea.column + ignored.printableArea.columns - 1).toBeGreaterThanOrEqual(16);
    expect(ignored.printableArea.row + ignored.printableArea.rows - 1).toBeGreaterThanOrEqual(60);
  });

  it('filters print pages by range and repeats them in collated or uncollated order', () => {
    const wb = makeWorkbookWithSheets();
    const pages = buildPrintJobPages(wb, wb.sheets[0]!.id, 'activeSheet', {
      setupOverride: { rowBreaks: [10, 20, 30] },
    });
    expect(pages.length).toBeGreaterThanOrEqual(3);

    const range = filterAndCollatePrintPages(pages, { fromPage: 2, toPage: 3 });
    expect(range.map(p => p.globalPageNumber)).toEqual([2, 3]);

    const collated = filterAndCollatePrintPages(pages, { fromPage: 1, toPage: 2, copies: 2, collated: true });
    expect(collated.map(p => p.globalPageNumber)).toEqual([1, 2, 1, 2]);

    const uncollated = filterAndCollatePrintPages(pages, { fromPage: 1, toPage: 2, copies: 2, collated: false });
    expect(uncollated.map(p => p.globalPageNumber)).toEqual([1, 1, 2, 2]);
  });

  it('matches Excel A4 Portrait column breaks for Example workbook sheet3 column widths and drawings', () => {
    const base = makeWorkbookWithSheets();
    // Exact Excel 96-DPI pixel widths (width * 7 + 5) from Example workbook.xlsx sheet3.xml
    const colWidthPx = (w: number) => w * 7 + 5;
    const sheet3: SheetDocument = {
      ...base.sheets[0]!,
      name: 'Revenue',
      pageSetup: { paperSize: 'a4', orientation: 'portrait' },
      columns: [
        { index: 1, size: colWidthPx(17.90625), hidden: false },
        { index: 2, size: colWidthPx(15.26953125), hidden: false },
        { index: 3, size: colWidthPx(7.26953125), hidden: false },
        { index: 4, size: colWidthPx(7.26953125), hidden: false },
        { index: 5, size: colWidthPx(7.26953125), hidden: false },
        { index: 6, size: colWidthPx(10.7265625), hidden: false },
        { index: 12, size: colWidthPx(31.453125), hidden: false },
        { index: 13, size: colWidthPx(13.1796875), hidden: false },
        { index: 14, size: colWidthPx(40.6328125), hidden: false },
      ],
      cells: [{ id: 'a1', row: 1, column: 1, content: { kind: 'text', value: 'Revenue' } } as CellDocument],
    };
    const wb: WorkbookDocument = {
      ...base,
      sheets: [sheet3],
      drawings: [
        {
          kind: 'shape',
          id: 'far-shape',
          name: 'Star',
          preset: 'star4',
          placement: { sheetId: sheet3.id, row: 20, column: 18, offsetX: 0, offsetY: 0, width: 150, height: 150 },
        },
      ],
    };
    const pagination = computeSheetPagination(sheet3, { workbook: wb });
    const colBands = pagination.pages.map(p => [p.extent.column, p.extent.column + p.extent.columns - 1]);
    expect(colBands).toEqual([
      [1, 8],   // A:H
      [9, 13],  // I:M
      [14, 19], // N:S
      [20, 20], // T
    ]);
  });

  it('matches Excel A4 Portrait narrow-margin column breaks with narrowed L/M/N widths and drawings out to AD', () => {
    const base = makeWorkbookWithSheets();
    const colWidthPx = (w: number) => w * 7 + 5;
    const pivotSheet: SheetDocument = {
      ...base.sheets[0]!,
      name: 'Pivot',
      pageSetup: {
        paperSize: 'a4',
        orientation: 'portrait',
        margins: { top: 0.75, bottom: 0.75, left: 0.25, right: 0.25, header: 0.3, footer: 0.3 },
      },
      columns: [
        { index: 1, size: colWidthPx(17.08984375), hidden: false },
        { index: 2, size: colWidthPx(15.6328125), hidden: false },
        { index: 3, size: colWidthPx(7.1796875), hidden: false },
        { index: 4, size: colWidthPx(7.1796875), hidden: false },
        { index: 5, size: colWidthPx(7.1796875), hidden: false },
        { index: 6, size: colWidthPx(10.36328125), hidden: false },
        { index: 12, size: colWidthPx(13.54296875), hidden: false },
        { index: 13, size: colWidthPx(13.1796875), hidden: false },
        { index: 14, size: colWidthPx(13.54296875), hidden: false },
      ],
      cells: [{ id: 'a1', row: 1, column: 1, content: { kind: 'text', value: 'Revenue' } } as CellDocument],
    };
    const wb: WorkbookDocument = {
      ...base,
      sheets: [pivotSheet],
      drawings: [
        {
          kind: 'shape',
          id: 'far-ink',
          name: 'Ink',
          preset: 'rect',
          placement: { sheetId: pivotSheet.id, row: 16, column: 25, offsetX: 0, offsetY: 0, width: 320, height: 80 },
        },
      ],
    };
    const pagination = computeSheetPagination(pivotSheet, { workbook: wb });
    const colBands = pagination.pages.map(p => [p.extent.column, p.extent.column + p.extent.columns - 1]);
    expect(colBands).toEqual([
      [1, 9],   // A:I
      [10, 18], // J:R
      [19, 29], // S:AC
      [30, 30], // AD
    ]);
  });

  it('matches A4 Portrait vertical row breaks on Dashboard (after row 45) and Pivot (after row 36) at 1.0x row height', () => {
    const base = makeWorkbookWithSheets();
    const ptToPx = (pt: number) => pt / 0.75;

    const dashboard: SheetDocument = {
      ...base.sheets[0]!,
      name: 'Dashboard',
      defaultRowHeight: ptToPx(14.5),
      pageSetup: {
        paperSize: 'a4',
        orientation: 'portrait',
        margins: { top: 0.74803149606299213, bottom: 0.74803149606299213, left: 0.70866141732283472, right: 0.70866141732283472, header: 0.31496062992125984, footer: 0.31496062992125984 },
      },
      rows: [
        { index: 1, size: ptToPx(25.5), hidden: false },
        { index: 5, size: ptToPx(22.5), hidden: false },
        { index: 7, size: ptToPx(16), hidden: false },
        { index: 9, size: ptToPx(19.5), hidden: false },
        { index: 10, size: ptToPx(19.5), hidden: false },
        { index: 11, size: ptToPx(19.5), hidden: false },
        { index: 12, size: ptToPx(19.5), hidden: false },
        { index: 16, size: ptToPx(51), hidden: false },
        { index: 25, size: ptToPx(16), hidden: false },
      ],
      cells: [
        { id: 'a1', row: 1, column: 1, content: { kind: 'text', value: 'Sales dashboard' } } as CellDocument,
        { id: 'a50', row: 50, column: 1, content: { kind: 'text', value: 'Bottom' } } as CellDocument,
      ],
    };
    const dashPagination = computeSheetPagination(dashboard);
    expect(dashPagination.pages.map(p => [p.extent.row, p.extent.row + p.extent.rows - 1])).toEqual([
      [1, 45],
      [46, 50],
    ]);

    const pivot: SheetDocument = {
      ...base.sheets[0]!,
      name: 'Pivot',
      defaultRowHeight: ptToPx(14.5),
      pageSetup: {
        paperSize: 'a4',
        orientation: 'portrait',
        margins: { top: 0.75, bottom: 0.75, left: 0.25, right: 0.25, header: 0.3, footer: 0.3 },
      },
      rows: [
        { index: 1, size: ptToPx(18.5), hidden: false },
        { index: 17, size: ptToPx(152), hidden: false },
        { index: 18, size: ptToPx(70.5), hidden: false },
      ],
      cells: [
        { id: 'a1', row: 1, column: 1, content: { kind: 'text', value: 'Revenue' } } as CellDocument,
        { id: 'a40', row: 40, column: 1, content: { kind: 'text', value: 'Bottom' } } as CellDocument,
      ],
    };
    const pivotPagination = computeSheetPagination(pivot);
    expect(pivotPagination.pages.map(p => [p.extent.row, p.extent.rows])).toEqual([
      [1, 36],
      [37, 4],
    ]);
  });

  it('pads ink stroke bottom bounds so strokes ending near a row edge extend printableArea to the next row', () => {
    const base = makeWorkbookWithSheets();
    const rowH = 20;
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      defaultRowHeight: rowH,
      cells: [{ id: 'a1', row: 1, column: 1, content: { kind: 'text', value: 'Top' } } as CellDocument],
      inkStrokes: [
        {
          id: 'ink-1',
          tool: 'pen',
          colorRgb: '888888',
          width: 2,
          opacity: 1,
          points: [
            { x: 10, y: 10 },
            // Ends 2 px from the bottom of row 38 (y = 38 * 20 - 2 = 758); 6 px pad crosses into row 39
            { x: 50, y: 38 * rowH - 2 },
          ],
        },
      ],
    };
    const pagination = computeSheetPagination(sheet);
    expect(pagination.printableArea.row + pagination.printableArea.rows - 1).toBe(39);
  });
});

describe('page break preview drag helpers and movePageBreak command', () => {
  it('resizes print area cleanly when dragging each of the four edges', () => {
    const area = { row: 2, column: 2, rows: 5, columns: 4 };
    expect(computeDraggedPrintArea(area, 'top', 4)).toEqual({ row: 4, column: 2, rows: 3, columns: 4 });
    expect(computeDraggedPrintArea(area, 'bottom', 10)).toEqual({ row: 2, column: 2, rows: 8, columns: 4 });
    expect(computeDraggedPrintArea(area, 'left', 3)).toEqual({ row: 2, column: 3, rows: 5, columns: 3 });
    expect(computeDraggedPrintArea(area, 'right', 8)).toEqual({ row: 2, column: 2, rows: 5, columns: 6 });
    // Clamps to valid minimum 1x1 extent
    expect(computeDraggedPrintArea(area, 'top', 99)).toEqual({ row: 6, column: 2, rows: 1, columns: 4 });
    expect(computeDraggedPrintArea(area, 'bottom', 1)).toEqual({ row: 2, column: 2, rows: 1, columns: 4 });
  });

  it('moves, converts, and removes manual breaks atomically with Undo/Redo', () => {
    const wb = makeWorkbookWithSheets();
    let idCounter = 0;
    const session = new WorkbookSession(wb, { makeId: () => `cmd-${++idCounter}` });
    const sheetId = wb.sheets[0]!.id;

    // Insert/convert break at row 10
    session.execute(movePageBreak(session.capture(), sheetId, 'row', 5, 10));
    expect(session.active.sheets[0]!.pageSetup?.rowBreaks).toEqual([10]);

    // Move break from 10 to 15
    session.execute(movePageBreak(session.capture(), sheetId, 'row', 10, 15));
    expect(session.active.sheets[0]!.pageSetup?.rowBreaks).toEqual([15]);

    // Remove break by dragging outside print area
    session.execute(movePageBreak(session.capture(), sheetId, 'row', 15, undefined));
    expect(session.active.sheets[0]!.pageSetup?.rowBreaks).toBeUndefined();

    // Undo restores 15, then 10
    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.pageSetup?.rowBreaks).toEqual([15]);
    expect(session.undo()).toBe(true);
    expect(session.active.sheets[0]!.pageSetup?.rowBreaks).toEqual([10]);
  });

  it('renders overflowing cell text from page 1 onto page 2 instead of cutting it off', async () => {
    const { renderPrintPageToCanvas } = await import('../../src/features/page-layout/print-renderer');
    const longText = 'Example workbook — every figure here is invented sample data. Change anything on the Orders sheet and watch this page recalculate.';
    const base = makeWorkbookWithSheets();
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      name: 'Dashboard',
      pageSetup: { paperSize: 'a4', orientation: 'portrait', colBreaks: [9] },
      cells: [
        { id: 'a2', row: 2, column: 1, content: { kind: 'text', value: longText } } as CellDocument,
        { id: 'i2', row: 2, column: 9, content: { kind: 'blank' } } as CellDocument,
        { id: 's5', row: 5, column: 19, content: { kind: 'text', value: 'End' } } as CellDocument,
      ],
    };
    const wb: WorkbookDocument = { ...base, sheets: [sheet] };
    const pages = buildPrintJobPages(wb, sheet.id, 'activeSheet');
    expect(pages.length).toBeGreaterThanOrEqual(2);
    const page2 = pages.find(p => p.pageSpec.extent.column === 9);
    expect(page2).toBeDefined();

    const drawnTexts: string[] = [];
    const fakeCtx = {
      setTransform: () => {},
      fillRect: () => {},
      strokeRect: () => {},
      beginPath: () => {},
      rect: () => {},
      clip: () => {},
      save: () => {},
      restore: () => {},
      translate: () => {},
      scale: () => {},
      moveTo: () => {},
      lineTo: () => {},
      stroke: () => {},
      fill: () => {},
      setLineDash: () => {},
      measureText: (t: string) => ({ width: t.length * 7 }),
      fillText: (t: string) => { drawnTexts.push(t); },
      drawImage: () => {},
      fillStyle: '#000',
      strokeStyle: '#000',
      lineWidth: 1,
      font: '11px sans-serif',
      textAlign: 'left',
      textBaseline: 'alphabetic',
      globalAlpha: 1,
    };
    const fakeCanvas = {
      width: 0,
      height: 0,
      getContext: () => fakeCtx,
    } as unknown as HTMLCanvasElement;

    renderPrintPageToCanvas(fakeCanvas, page2!, { workbook: wb }, 1);
    expect(drawnTexts).toContain(longText);
  });

  it('renders visible comments with printComments: asDisplayed even when the anchor cell is outside the printed page', async () => {
    const { renderPrintPageToCanvas } = await import('../../src/features/page-layout/print-renderer');
    let n = 0;
    const base = newWorkbook(() => `cm-${++n}`);
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      defaultColumnWidth: 64,
      defaultRowHeight: 20,
      pageSetup: {
        printArea: { row: 1, column: 1, rows: 10, columns: 8 },
        sheetOptions: { printComments: 'asDisplayed' },
      },
      cells: [
        { id: 'a1', row: 1, column: 1, content: { kind: 'text', value: 'Dashboard' } } as CellDocument,
      ],
      comments: [
        {
          row: 6,
          column: 20, // T6 is outside printArea A1:H10
          author: 'Reviewer',
          text: 'MyComment',
          visible: true,
          offsetX: -1100, // lands inside A1:H10
          offsetY: -40,
          width: 140,
          height: 60,
        },
      ],
    };
    const wb: WorkbookDocument = { ...base, sheets: [sheet] };
    const pages = buildPrintJobPages(wb, sheet.id, 'activeSheet');
    expect(pages).toHaveLength(1);

    const drawnTexts: string[] = [];
    const fakeCtx = {
      setTransform: () => {},
      fillRect: () => {},
      strokeRect: () => {},
      beginPath: () => {},
      closePath: () => {},
      rect: () => {},
      clip: () => {},
      save: () => {},
      restore: () => {},
      translate: () => {},
      scale: () => {},
      moveTo: () => {},
      lineTo: () => {},
      stroke: () => {},
      fill: () => {},
      setLineDash: () => {},
      measureText: (t: string) => ({ width: t.length * 6 }),
      fillText: (t: string) => { drawnTexts.push(t); },
      drawImage: () => {},
      fillStyle: '#000',
      strokeStyle: '#000',
      lineWidth: 1,
      font: '11px sans-serif',
      textAlign: 'left',
      textBaseline: 'alphabetic',
      globalAlpha: 1,
    };
    const fakeCanvas = {
      width: 0,
      height: 0,
      getContext: () => fakeCtx,
    } as unknown as HTMLCanvasElement;

    renderPrintPageToCanvas(fakeCanvas, pages[0]!, { workbook: wb }, 1);
    expect(drawnTexts).toContain('Reviewer:');
    expect(drawnTexts).toContain('MyComment');
  });

  it('embeds gradient, texture, picture, solid, and none fills in shape effect SVGs', () => {
    const baseShape: ShapeObject = {
      kind: 'shape',
      id: 'shape-1',
      name: 'Banner',
      preset: 'roundRect',
      placement: { sheetId: 's1', row: 1, column: 1, offsetX: 0, offsetY: 0, width: 320, height: 80 },
      effects: { shadow: 'outer-br', glow: { colorRgb: '0EA5E9', size: 8 }, bevel: 'circle' },
    };

    const banner = buildShapeEffectSvgDataUrl({
      ...baseShape,
      fill: { kind: 'gradient', colorRgb: '0F2544', gradientVariant: 'dark-right' },
      outline: { colorRgb: '0EA5E9', width: 1.5 },
    });
    expect(banner).toBeDefined();
    const bannerSvg = decodeURIComponent(banner!.dataUrl.replace('data:image/svg+xml;charset=utf-8,', ''));
    expect(bannerSvg).toContain('<linearGradient id="fill"');
    expect(bannerSvg).toContain('stop-color="#0F2544"');
    expect(bannerSvg).toContain('fill="url(#fill)"');
    expect(bannerSvg).toContain('stroke="#0EA5E9"');

    const callout = buildShapeEffectSvgDataUrl({
      ...baseShape,
      placement: { sheetId: 's1', row: 11, column: 16, offsetX: 48, offsetY: 6, width: 244, height: 34 },
      preset: 'wedgeRoundRectCallout',
      adjustments: { adj1: -0.324, adj2: 1.88, adj3: 0.22 },
      fill: { kind: 'gradient', colorRgb: '2D1E07', gradientVariant: 'dark-right' },
      outline: { colorRgb: 'F59E0B', width: 1.5 },
      effects: { shadow: 'outer-br', glow: { colorRgb: 'F59E0B', size: 8 }, bevel: 'soft-round' },
    });
    expect(callout).toBeDefined();
    expect(callout!.pad).toBeGreaterThanOrEqual(70);
    const calloutSvg = decodeURIComponent(callout!.dataUrl.replace('data:image/svg+xml;charset=utf-8,', ''));
    expect(calloutSvg).toContain('<linearGradient id="fill"');
    expect(calloutSvg).toContain('stop-color="#2D1E07"');
    expect(calloutSvg).toContain('fill="url(#fill)"');
    expect(calloutSvg).toContain('filterUnits="userSpaceOnUse"');
    expect(calloutSvg).toContain(`height="${34 + callout!.pad * 2}"`);

    const radial = buildShapeEffectSvgDataUrl({
      ...baseShape,
      fill: { kind: 'gradient', colorRgb: '4472C4', gradientVariant: 'light-center' },
    });
    const radialSvg = decodeURIComponent(radial!.dataUrl.replace('data:image/svg+xml;charset=utf-8,', ''));
    expect(radialSvg).toContain('<radialGradient id="fill"');
    expect(radialSvg).toContain('cx="50%" cy="50%" r="60%"');
    expect(radialSvg).toContain('fill="url(#fill)"');

    const { effects: _effects, ...shapeWithoutEffects } = baseShape;
    const textured = buildShapeEffectSvgDataUrl({
      ...shapeWithoutEffects,
      fill: { kind: 'texture', textureId: 'walnut' },
      opacity: 0.8,
    });
    expect(textured).toBeDefined();
    expect(textured!.pad).toBe(0);
    const texturedSvg = decodeURIComponent(textured!.dataUrl.replace('data:image/svg+xml;charset=utf-8,', ''));
    expect(texturedSvg).toContain('<pattern id="fill"');
    expect(texturedSvg).toContain('fill="url(#fill)"');
    expect(texturedSvg).toContain('opacity="0.8"');
    expect(texturedSvg).not.toContain('filter="url(#fx)"');

    const media: MediaAsset = {
      id: 'm1',
      mimeType: 'image/png',
      dataBase64: 'iVBORw0KGgo=',
      width: 1,
      height: 1,
    };
    const pictured = buildShapeEffectSvgDataUrl(
      { ...baseShape, fill: { kind: 'picture', mediaId: 'm1' } },
      [media],
    );
    const picturedSvg = decodeURIComponent(pictured!.dataUrl.replace('data:image/svg+xml;charset=utf-8,', ''));
    expect(picturedSvg).toContain('<pattern id="fill"');
    expect(picturedSvg).toContain('href="data:image/png;base64,iVBORw0KGgo="');
    expect(picturedSvg).toContain('fill="url(#fill)"');

    const solid = buildShapeEffectSvgDataUrl({
      ...baseShape,
      fill: { kind: 'solid', colorRgb: '0EA5E9' },
    });
    const solidSvg = decodeURIComponent(solid!.dataUrl.replace('data:image/svg+xml;charset=utf-8,', ''));
    expect(solidSvg).toContain('fill="#0EA5E9"');

    const noFill = buildShapeEffectSvgDataUrl({
      ...baseShape,
      fill: { kind: 'none' },
    });
    const noFillSvg = decodeURIComponent(noFill!.dataUrl.replace('data:image/svg+xml;charset=utf-8,', ''));
    expect(noFillSvg).toContain('fill="none"');
  });

  it('renders 2D picture effects including glow, rounded corners, and embedded media', () => {
    const media: MediaAsset = {
      id: 'hero-media',
      mimeType: 'image/svg+xml',
      dataBase64: 'PHN2Zy8+',
      width: 480,
      height: 112,
    };
    const pic: PictureObject = {
      kind: 'picture',
      id: 'hero-pic',
      name: 'Hero Banner',
      mediaId: 'hero-media',
      placement: { sheetId: 's1', row: 1, column: 14, offsetX: 0, offsetY: 0, width: 480, height: 112 },
      effects: {
        borderRadius: '8px',
        shadow: 'outer-br',
        glow: { colorRgb: '0EA5E9', size: 8 },
        bevel: 'circle',
      },
    };

    const built = buildDrawingEffectImageDataUrl(pic, undefined, [media]);
    expect(built).toBeDefined();
    expect(built).toEqual(buildPictureEffectSvgDataUrl(pic, [media]));
    const svg = decodeURIComponent(built!.dataUrl.replace('data:image/svg+xml;charset=utf-8,', ''));
    expect(svg).toContain('flood-color="#0EA5E9"');
    expect(svg).toContain('filter="url(#fx)"');
    expect(svg).toContain('clip-path="url(#picClip)"');
    expect(svg).toContain('rx="8" ry="8"');
    expect(svg).toContain('href="data:image/svg+xml;base64,PHN2Zy8+"');
  });

  it('preserves PivotTable indent when keepPivotButtonIndent is true and decrements it otherwise', () => {
    const stripped = sanitizeStyleForPrint({ indent: 1 }, false, true);
    expect(stripped?.indent).toBeUndefined();

    const stripped2 = sanitizeStyleForPrint({ indent: 2 }, false, true);
    expect(stripped2?.indent).toBe(1);

    const preserved = sanitizeStyleForPrint({ indent: 1 }, false, true, true);
    expect(preserved?.indent).toBe(1);

    const preserved2 = sanitizeStyleForPrint({ indent: 2 }, false, true, true);
    expect(preserved2?.indent).toBe(2);
  });

  it('fitGeneralNumberText rounds General decimals to fit width, trims trailing zeros, and falls back to E+ and ###', async () => {
    const { fitGeneralNumberText } = await import('../../src/grid/cell-appearance');
    const mono = (s: string) => s.length * 7;

    expect(fitGeneralNumberText('49894.9902726', 120, mono)).toBe('49894.9902726');
    expect(fitGeneralNumberText('49894.9902726', 11 * 7, mono)).toBe('49894.99027');
    expect(fitGeneralNumberText('54444.1910024', 11 * 7, mono)).toBe('54444.191');
    expect(fitGeneralNumberText('224077.61183715', 11 * 7, mono)).toBe('224077.6118');
    expect(fitGeneralNumberText('49894,9902726', 11 * 7, mono)).toBe('49894,99027');
    expect(fitGeneralNumberText('1234567890', 7 * 7, mono)).toMatch(/^1\.2E\+09$|^1E\+09$/);
    expect(fitGeneralNumberText('1234567890', 3 * 7, mono)).toBe('###');
  });

  it('clips PivotTable cell text to its own cell rect and uses workbook.defaultFontFamily when printing', async () => {
    const { renderPrintPageToCanvas } = await import('../../src/features/page-layout/print-renderer');
    let n = 0;
    const base = newWorkbook(() => `pv-${++n}`);
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      defaultColumnWidth: 64,
      defaultRowHeight: 20,
      cells: [
        {
          id: 'gt1',
          row: 1,
          column: 1,
          content: { kind: 'text', value: 'Grand Total Long Label' },
          spillKind: 'pivot',
          spillOwner: 'p1',
        } as CellDocument,
      ],
    };
    const wb: WorkbookDocument = { ...base, defaultFontFamily: 'Calibri', defaultFontSize: 11, sheets: [sheet] };
    const pages = buildPrintJobPages(wb, sheet.id, 'activeSheet');

    const clips: { x: number; y: number; w: number; h: number }[] = [];
    const fontsUsed: string[] = [];
    let currentFont = '';
    const fakeCtx = {
      setTransform: () => {},
      fillRect: () => {},
      strokeRect: () => {},
      beginPath: () => {},
      rect: (x: number, y: number, w: number, h: number) => { clips.push({ x, y, w, h }); },
      clip: () => {},
      save: () => {},
      restore: () => {},
      translate: () => {},
      scale: () => {},
      moveTo: () => {},
      lineTo: () => {},
      stroke: () => {},
      fill: () => {},
      setLineDash: () => {},
      measureText: (t: string) => ({ width: t.length * 7 }),
      fillText: () => { fontsUsed.push(currentFont); },
      drawImage: () => {},
      fillStyle: '#000',
      strokeStyle: '#000',
      lineWidth: 1,
      get font() { return currentFont; },
      set font(v: string) { currentFont = v; },
      textAlign: 'left',
      textBaseline: 'alphabetic',
      globalAlpha: 1,
    };
    const fakeCanvas = {
      width: 0,
      height: 0,
      getContext: () => fakeCtx,
    } as unknown as HTMLCanvasElement;

    renderPrintPageToCanvas(fakeCanvas, pages[0]!, { workbook: wb }, 1);
    expect(fontsUsed.some(f => f.includes('Calibri'))).toBe(true);
    // PivotTable cell clip width must match column A width (64), not widen into empty column B+
    expect(clips.some(c => c.x === 0 && c.y === 0 && c.w === 64 && c.h === 20)).toBe(true);
  });

  it('centers a cross-page merged banner across the full merge width instead of re-centering on each page', async () => {
    const { renderPrintPageToCanvas } = await import('../../src/features/page-layout/print-renderer');
    let n = 0;
    const base = newWorkbook(() => `mg-${++n}`);
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      defaultColumnWidth: 100,
      defaultRowHeight: 30,
      pageSetup: {
        paperSize: 'a4',
        orientation: 'portrait',
        colBreaks: [5], // Page 1: A..D (400px), Page 2: E..G (300px)
      },
      merges: [{ row: 1, column: 1, rows: 1, columns: 7 }],
      cells: [
        {
          id: 'banner',
          row: 1,
          column: 1,
          content: { kind: 'text', value: 'Revenue by category and region' },
          style: { alignment: 'center', verticalAlignment: 'center', bold: true, fontSize: 16 },
        } as CellDocument,
      ],
    };
    const wb: WorkbookDocument = { ...base, sheets: [sheet] };
    const pages = buildPrintJobPages(wb, sheet.id, 'activeSheet');
    expect(pages).toHaveLength(2);

    const captureDraws = (page: typeof pages[number]) => {
      const draws: { text: string; x: number }[] = [];
      const clips: { x: number; y: number; w: number; h: number }[] = [];
      const fakeCtx = {
        setTransform: () => {},
        fillRect: () => {},
        strokeRect: () => {},
        beginPath: () => {},
        rect: (x: number, y: number, w: number, h: number) => { clips.push({ x, y, w, h }); },
        clip: () => {},
        save: () => {},
        restore: () => {},
        translate: () => {},
        scale: () => {},
        moveTo: () => {},
        lineTo: () => {},
        stroke: () => {},
        fill: () => {},
        setLineDash: () => {},
        measureText: (t: string) => ({ width: t.length * 8 }),
        fillText: (text: string, x: number) => { draws.push({ text, x }); },
        drawImage: () => {},
        fillStyle: '#000',
        strokeStyle: '#000',
        lineWidth: 1,
        font: '16px sans-serif',
        textAlign: 'center',
        textBaseline: 'middle',
        globalAlpha: 1,
      };
      renderPrintPageToCanvas({ width: 0, height: 0, getContext: () => fakeCtx } as unknown as HTMLCanvasElement, page, { workbook: wb }, 1);
      return { draws, clips };
    };

    const p1 = captureDraws(pages[0]!);
    const p2 = captureDraws(pages[1]!);
    const p1Draw = p1.draws.find(d => d.text === 'Revenue by category and region')!;
    const p2Draw = p2.draws.find(d => d.text === 'Revenue by category and region')!;
    expect(p1Draw).toBeDefined();
    expect(p2Draw).toBeDefined();
    // Full merge is 700px wide -> centered at x = 350 on Page 1, and x = -50 on Page 2 (350 - 400px)
    expect(p1Draw.x).toBe(350);
    expect(p2Draw.x).toBe(-50);
    // Clips match each page's visible slice of the merge
    expect(p1.clips.some(c => c.x === 0 && c.y === 0 && c.w === 400 && c.h === 30)).toBe(true);
    expect(p2.clips.some(c => c.x === 0 && c.y === 0 && c.w === 300 && c.h === 30)).toBe(true);
  });

  it('appends sorted comment appendix pages only for printComments="atEnd"', () => {
    const base = makeWorkbookWithSheets();
    const withComments: WorkbookDocument = {
      ...base,
      sheets: base.sheets.map((s, idx) => idx !== 0 ? s : {
        ...s,
        cells: [
          { id: 'c1', row: 1, column: 1, content: { kind: 'text', value: 'Data' } } as CellDocument,
        ],
        comments: [
          { row: 5, column: 2, author: 'Bob', text: 'Later note' },
          { row: 1, column: 1, author: 'Alice', text: 'First note', visible: true },
        ],
      }),
    };
    const sheetId = withComments.sheets[0]!.id;

    const nonePages = buildPrintJobPages(withComments, sheetId, 'activeSheet', {
      setupOverride: { sheetOptions: { printComments: 'none' } },
    });
    expect(nonePages).toHaveLength(1);
    expect(nonePages[0]!.commentsPage).toBeUndefined();

    const asDisplayedPages = buildPrintJobPages(withComments, sheetId, 'activeSheet', {
      setupOverride: { sheetOptions: { printComments: 'asDisplayed' } },
    });
    expect(asDisplayedPages).toHaveLength(1);
    expect(asDisplayedPages[0]!.commentsPage).toBeUndefined();

    const atEndPages = buildPrintJobPages(withComments, sheetId, 'activeSheet', {
      setupOverride: { sheetOptions: { printComments: 'atEnd' } },
    });
    expect(atEndPages).toHaveLength(2);
    expect(atEndPages[0]!.totalPages).toBe(2);
    expect(atEndPages[0]!.globalPageNumber).toBe(1);
    expect(atEndPages[1]!.totalPages).toBe(2);
    expect(atEndPages[1]!.globalPageNumber).toBe(2);
    expect(atEndPages[1]!.commentsPage?.map(c => c.text)).toEqual(['First note', 'Later note']);
  });

  it('uses grayscale filter and monochrome hex colors for data bars and sparklines when blackAndWhite is enabled', async () => {
    const { renderPrintPageToCanvas } = await import('../../src/features/page-layout/print-renderer');
    const base = makeWorkbookWithSheets();
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [
        { id: 'c1', row: 1, column: 1, content: { kind: 'number', value: 50 } } as CellDocument,
        { id: 'c2', row: 1, column: 2, content: { kind: 'text', value: 'Spark' } } as CellDocument,
      ],
      pageSetup: { sheetOptions: { blackAndWhite: true } },
    };
    const wb: WorkbookDocument = { ...base, sheets: [sheet] };
    const pages = buildPrintJobPages(wb, sheet.id, 'activeSheet');

    const filtersByText: { text: string; filter: string }[] = [];
    const fillsUsed: string[] = [];
    const strokesUsed: string[] = [];
    const filterStack: string[] = [];
    const fakeCtx = {
      setTransform: () => {},
      fillRect: () => { fillsUsed.push(String(fakeCtx.fillStyle)); },
      strokeRect: () => { strokesUsed.push(String(fakeCtx.strokeStyle)); },
      beginPath: () => {},
      rect: () => {},
      clip: () => {},
      save: () => { filterStack.push(fakeCtx.filter); },
      restore: () => { fakeCtx.filter = filterStack.pop() ?? 'none'; },
      translate: () => {},
      scale: () => {},
      moveTo: () => {},
      lineTo: () => {},
      arc: () => {},
      stroke: () => { strokesUsed.push(String(fakeCtx.strokeStyle)); },
      fill: () => { fillsUsed.push(String(fakeCtx.fillStyle)); },
      setLineDash: () => {},
      measureText: (t: string) => ({ width: t.length * 7 }),
      fillText: (text: string) => { filtersByText.push({ text, filter: fakeCtx.filter }); },
      drawImage: () => {},
      createLinearGradient: () => ({ addColorStop: () => {} }),
      fillStyle: '#000',
      strokeStyle: '#000',
      filter: 'none',
      lineWidth: 1,
      lineJoin: 'miter',
      lineCap: 'butt',
      font: '11px sans-serif',
      textAlign: 'left',
      textBaseline: 'top',
      globalAlpha: 1,
    };

    const cfMap = new Map([
      [sheet.id, {
        get: (row: number, col: number) => row === 1 && col === 1
          ? {
              dataBar: {
                fillRatio: 0.5,
                axisRatio: 0,
                negative: false,
                direction: 'leftToRight' as const,
                fillType: 'solid' as const,
                color: '3B82F6',
                borderColor: '1D4ED8',
                showValue: true,
              },
            }
          : undefined,
      }],
    ]);
    const sparkMap = new Map([
      [sheet.id, {
        get: (row: number, col: number) => row === 1 && col === 2
          ? {
              group: {
                id: 'sg-1',
                type: 'line' as const,
                target: { row: 1, column: 2, rows: 1, columns: 1 },
                source: { sheetId: sheet.id, row: 1, column: 1, rows: 1, columns: 2 },
                markers: true,
                colors: { series: '38BDF8', markers: '2563EB' },
              },
              points: [
                { value: 1, isFirst: true, isLast: false, isHigh: false, isLow: true, isNegative: false },
                { value: 5, isFirst: false, isLast: true, isHigh: true, isLow: false, isNegative: false },
              ],
              minValue: 1,
              maxValue: 5,
              hasDateAxis: false,
            }
          : undefined,
      }],
    ]);

    renderPrintPageToCanvas(
      { width: 0, height: 0, getContext: () => fakeCtx } as unknown as HTMLCanvasElement,
      pages[0]!,
      {
        workbook: wb,
        conditionalFormatsBySheet: cfMap as never,
        sparklinesBySheet: sparkMap as never,
      },
      1,
    );

    // Normal cells avoid the expensive outer ctx.filter
    expect(filtersByText.every(entry => entry.filter === 'none')).toBe(true);
    expect(fillsUsed).not.toContain('Highlight');
    expect(fillsUsed).not.toContain('CanvasText');
    expect(strokesUsed).not.toContain('CanvasText');
    expect(fillsUsed).toContain('#D0D0D0');
    expect(strokesUsed).toContain('#000000');

    // Color emoji text still triggers a targeted grayscale filter
    const emojiSheet: SheetDocument = {
      ...sheet,
      cells: [
        { id: 'c1', row: 1, column: 1, content: { kind: 'text', value: 'Plain' } } as CellDocument,
        { id: 'c2', row: 1, column: 2, content: { kind: 'text', value: '⚡ Peak Month' } } as CellDocument,
      ],
    };
    const emojiWb: WorkbookDocument = { ...base, sheets: [emojiSheet] };
    const emojiPages = buildPrintJobPages(emojiWb, emojiSheet.id, 'activeSheet');
    filtersByText.length = 0;
    fakeCtx.filter = 'none';
    renderPrintPageToCanvas(
      { width: 0, height: 0, getContext: () => fakeCtx } as unknown as HTMLCanvasElement,
      emojiPages[0]!,
      { workbook: emojiWb },
      1,
    );
    expect(filtersByText.find(entry => entry.text === 'Plain')?.filter).toBe('none');
    expect(filtersByText.find(entry => entry.text.includes('⚡'))?.filter).toBe('grayscale(100%)');
  });

  it('renders hidden comments for printComments="asDisplayed" when showAllComments is true', async () => {
    const { renderPrintPageToCanvas } = await import('../../src/features/page-layout/print-renderer');
    const base = makeWorkbookWithSheets();
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [{ id: 'c1', row: 1, column: 1, content: { kind: 'text', value: 'Data' } } as CellDocument],
      comments: [{ row: 1, column: 1, author: 'Vita1024', text: 'Hidden note' }],
      pageSetup: { sheetOptions: { printComments: 'asDisplayed' } },
    };
    const wb: WorkbookDocument = { ...base, sheets: [sheet] };
    const pages = buildPrintJobPages(wb, sheet.id, 'activeSheet');

    const renderWith = (showAllComments: boolean) => {
      const texts: string[] = [];
      const fakeCtx = {
        setTransform: () => {},
        fillRect: () => {},
        strokeRect: () => {},
        beginPath: () => {},
        rect: () => {},
        clip: () => {},
        save: () => {},
        restore: () => {},
        translate: () => {},
        scale: () => {},
        moveTo: () => {},
        lineTo: () => {},
        closePath: () => {},
        stroke: () => {},
        fill: () => {},
        setLineDash: () => {},
        measureText: (t: string) => ({ width: t.length * 6 }),
        fillText: (text: string) => { texts.push(text); },
        drawImage: () => {},
        fillStyle: '#000',
        strokeStyle: '#000',
        filter: 'none',
        lineWidth: 1,
        font: '10px sans-serif',
        textAlign: 'left',
        textBaseline: 'top',
        globalAlpha: 1,
      };
      renderPrintPageToCanvas(
        { width: 0, height: 0, getContext: () => fakeCtx } as unknown as HTMLCanvasElement,
        pages[0]!,
        { workbook: wb, ...(showAllComments ? { showAllComments: true } : {}) },
        1,
      );
      return texts;
    };

    expect(renderWith(false)).not.toContain('Hidden note');
    expect(renderWith(true)).toContain('Hidden note');
  });

  it('formats printComments="atEnd" using Excel two-column layout with author on its own line', async () => {
    const { renderPrintPageToCanvas } = await import('../../src/features/page-layout/print-renderer');
    const base = makeWorkbookWithSheets();
    const sheet: SheetDocument = {
      ...base.sheets[0]!,
      cells: [{ id: 'c1', row: 1, column: 1, content: { kind: 'text', value: 'Data' } } as CellDocument],
      comments: [
        { row: 6, column: 22, author: 'Vítězslav Vacek', text: 'MyComment' },
        { row: 16, column: 7, author: 'Vítězslav Vacek', text: 'My Test' },
      ],
      pageSetup: { sheetOptions: { printComments: 'atEnd' } },
    };
    const wb: WorkbookDocument = { ...base, sheets: [sheet] };
    const pages = buildPrintJobPages(wb, sheet.id, 'activeSheet');
    expect(pages).toHaveLength(2);

    const draws: { text: string; x: number; y: number; align: string; font: string }[] = [];
    const fakeCtx = {
      setTransform: () => {},
      fillRect: () => {},
      strokeRect: () => {},
      beginPath: () => {},
      rect: () => {},
      clip: () => {},
      save: () => {},
      restore: () => {},
      translate: () => {},
      scale: () => {},
      moveTo: () => {},
      lineTo: () => {},
      stroke: () => {},
      fill: () => {},
      setLineDash: () => {},
      measureText: (t: string) => ({ width: t.length * 6.5 }),
      fillText: (text: string, x: number, y: number) => {
        draws.push({ text, x, y, align: fakeCtx.textAlign, font: fakeCtx.font });
      },
      drawImage: () => {},
      fillStyle: '#000',
      strokeStyle: '#000',
      filter: 'none',
      lineWidth: 1,
      font: '11px sans-serif',
      textAlign: 'left',
      textBaseline: 'top',
      globalAlpha: 1,
    };

    renderPrintPageToCanvas(
      { width: 0, height: 0, getContext: () => fakeCtx } as unknown as HTMLCanvasElement,
      pages[1]!,
      { workbook: wb },
      1,
    );

    const cellLabel = draws.find(d => d.text === 'Cell:')!;
    const commentLabel = draws.find(d => d.text === 'Comment:')!;
    const cellRef = draws.find(d => d.text === 'V6')!;
    const author = draws.find(d => d.text === 'Vítězslav Vacek:')!;
    const body = draws.find(d => d.text === 'MyComment')!;

    expect(cellLabel.align).toBe('right');
    expect(commentLabel.align).toBe('right');
    expect(cellLabel.x).toBe(commentLabel.x);
    expect(cellRef.align).toBe('left');
    expect(author.align).toBe('left');
    expect(body.align).toBe('left');
    expect(cellRef.x).toBe(author.x);
    expect(body.x).toBe(author.x);
    expect(author.y).toBe(commentLabel.y);
    expect(body.y).toBeGreaterThan(author.y);
    expect(draws.every(d => !d.font.startsWith('700 '))).toBe(true);
  });
});
