import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { emptySheet, ownDto, type CellDocument, type SheetDocument } from '../../src/core/workbook';
import { NumberRibbon } from '../../src/features/formatting/NumberRibbon';
import { RibbonFlyout } from '../../src/features/shell/RibbonFlyout';
import { drawWorksheet } from '../../src/grid/draw-worksheet';
import { GridAxis, gridMetrics } from '../../src/grid/grid-geometry';
import { selectionAreas, singleSelection } from '../../src/grid/grid-selection';

function makeMockCanvas() {
  const fillText = vi.fn();
  const drawImage = vi.fn();
  const ctx = {
    fillStyle: '',
    strokeStyle: '',
    lineWidth: 1,
    lineDashOffset: 0,
    font: '',
    direction: 'ltr',
    textAlign: 'left',
    textBaseline: 'middle',
    globalAlpha: 1,
    setTransform: vi.fn(),
    fillRect: vi.fn(),
    strokeRect: vi.fn(),
    clearRect: vi.fn(),
    beginPath: vi.fn(),
    rect: vi.fn(),
    clip: vi.fn(),
    save: vi.fn(),
    restore: vi.fn(),
    moveTo: vi.fn(),
    lineTo: vi.fn(),
    closePath: vi.fn(),
    fill: vi.fn(),
    stroke: vi.fn(),
    arc: vi.fn(),
    ellipse: vi.fn(),
    setLineDash: vi.fn(),
    fillText,
    measureText: vi.fn((text: string) => ({ width: text.length * 7 })),
    drawImage,
  };
  const canvas = {
    width: 0,
    height: 0,
    getContext: vi.fn(() => ctx),
  } as unknown as HTMLCanvasElement;
  return { canvas, ctx, fillText, drawImage };
}

function makeSheet(value = 42): SheetDocument {
  const base = emptySheet('sheet-1', 'Sheet1');
  const cell: CellDocument = {
    id: 'cell-1',
    row: 1,
    column: 1,
    content: { kind: 'number', value },
  };
  return ownDto({ ...base, cells: [cell] });
}

describe('lazy ribbon flyout items', () => {
  it('does not invoke lazy items factory while closed', () => {
    const items = vi.fn(() => [{ label: 'One', select: () => {} }]);
    const html = renderToStaticMarkup(createElement(RibbonFlyout, {
      label: 'Lazy menu',
      items,
    }));
    expect(html).toContain('Lazy menu');
    expect(items).not.toHaveBeenCalled();
  });

  it('does not call getCell on NumberRibbon while its flyout is closed', () => {
    const getCell = vi.fn(() => undefined);
    const html = renderToStaticMarkup(createElement(NumberRibbon, {
      getCell,
      onFormat: () => {},
      onDialog: () => {},
    }));
    expect(html).toContain('Number Format');
    expect(getCell).not.toHaveBeenCalled();
  });

  it('avoids redundant accessible names when label already includes caption', () => {
    const cropHtml = renderToStaticMarkup(createElement(RibbonFlyout, {
      label: 'Crop options',
      caption: 'Crop',
      items: [],
    }));
    expect(cropHtml).toContain('aria-label="Crop options"');

    const formatHtml = renderToStaticMarkup(createElement(RibbonFlyout, {
      label: 'Number Format',
      caption: 'General',
      items: [],
    }));
    expect(formatHtml).toContain('aria-label="Number Format General"');
  });
});

describe('drawWorksheet static body cache', () => {
  const originalWindow = globalThis.window;
  const originalDocument = globalThis.document;
  const originalMatchMedia = globalThis.matchMedia;
  const originalGetComputedStyle = globalThis.getComputedStyle;

  afterEach(() => {
    for (const [key, value] of [
      ['window', originalWindow],
      ['document', originalDocument],
      ['matchMedia', originalMatchMedia],
      ['getComputedStyle', originalGetComputedStyle],
    ] as const) {
      if (value === undefined) {
        Reflect.deleteProperty(globalThis, key);
      } else {
        Object.defineProperty(globalThis, key, { configurable: true, writable: true, value });
      }
    }
  });

  function installDomStubs() {
    const offscreen = makeMockCanvas();
    const createElementStub = vi.fn(() => offscreen.canvas);
    Object.defineProperty(globalThis, 'window', {
      configurable: true,
      value: { devicePixelRatio: 1 },
    });
    Object.defineProperty(globalThis, 'document', {
      configurable: true,
      value: { createElement: createElementStub },
    });
    Object.defineProperty(globalThis, 'matchMedia', {
      configurable: true,
      value: () => ({ matches: false }),
    });
    Object.defineProperty(globalThis, 'getComputedStyle', {
      configurable: true,
      value: () => ({
        fontFamily: 'sans-serif',
        getPropertyValue: (key: string) => {
          const tokens: Record<string, string> = {
            '--sheet': '#181818',
            '--grid-header': '#242424',
            '--gridline': '#333333',
            '--text': '#f0f0f0',
            '--accent': '#2f85f5',
            '--grid-selection': 'rgba(47,133,245,0.2)',
            '--stale-calculation': '#d29922',
            '--freeze-line': '#888888',
            '--formula-reference': '#58a6ff',
          };
          return tokens[key] ?? '';
        },
      }),
    });
    return { offscreen, createElementStub };
  }

  function makeFrame(sheet: SheetDocument, anchor: { row: number; column: number }, overrides: Partial<Parameters<typeof drawWorksheet>[1]> = {}) {
    const rowAxis = new GridAxis(100, gridMetrics.row, sheet.rows, 1, 0);
    const columnAxis = new GridAxis(26, gridMetrics.column, sheet.columns, 1, 0);
    const view = overrides.view ?? { x: 0, y: 0, width: 400, height: 200 };
    const selection = singleSelection(anchor);
    return {
      sheet,
      view,
      rows: rowAxis.projected(view.y, view.height - gridMetrics.columnHeader),
      columns: columnAxis.projected(view.x, view.width - gridMetrics.rowHeader),
      rowAxis,
      columnAxis,
      selection,
      areas: selectionAreas(selection),
      scale: 1,
      headings: true,
      gridlines: true,
      showFormulas: false,
      staleCells: new Set<string>(),
      calculatingCells: new Set<string>(),
      separator: ',' as const,
      frozenRows: 0,
      frozenColumns: 0,
      frozenHeight: 0,
      frozenWidth: 0,
      rowHeaderWidth: gridMetrics.rowHeader,
      themeVersion: 0,
      ...overrides,
    };
  }

  it('activates body cache on the second paint and skips cell fillText on subsequent selection moves', () => {
    const { offscreen, createElementStub } = installDomStubs();
    const main = makeMockCanvas();
    const sheet = makeSheet(42);
    const staleCells = new Set<string>();
    const calculatingCells = new Set<string>();

    const rowAxis = new GridAxis(100, gridMetrics.row, sheet.rows, 1, 0);
    const columnAxis = new GridAxis(26, gridMetrics.column, sheet.columns, 1, 0);
    const axes = { rowAxis, columnAxis };

    // First paint: renders directly to main canvas, no offscreen allocation or blit.
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 1 }, { ...axes, staleCells, calculatingCells }));
    expect(createElementStub).not.toHaveBeenCalled();
    expect(main.drawImage).not.toHaveBeenCalled();
    expect(main.fillText.mock.calls.some(call => call[0] === '42')).toBe(true);

    // Second paint at same static scene (selection moved A1 -> B1): builds offscreen body and blits it.
    main.fillText.mockClear();
    main.drawImage.mockClear();
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 2 }, { ...axes, staleCells, calculatingCells }));
    expect(createElementStub).toHaveBeenCalledTimes(1);
    expect(offscreen.fillText.mock.calls.some(call => call[0] === '42')).toBe(true);
    expect(main.drawImage).toHaveBeenCalledTimes(1);
    expect(main.fillText.mock.calls.some(call => call[0] === '42')).toBe(false);

    // Third paint (selection moved B1 -> C1): hits cache without re-rendering body canvas.
    main.fillText.mockClear();
    main.drawImage.mockClear();
    offscreen.fillText.mockClear();
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 3 }, { ...axes, staleCells, calculatingCells }));
    expect(createElementStub).toHaveBeenCalledTimes(1);
    expect(offscreen.fillText).not.toHaveBeenCalled();
    expect(main.drawImage).toHaveBeenCalledTimes(1);
    expect(main.fillText.mock.calls.some(call => call[0] === '42')).toBe(false);
  });

  it('invalidates the cache when sheet, view, or gridlines change', () => {
    installDomStubs();
    const main = makeMockCanvas();
    const sheet = makeSheet(42);
    const staleCells = new Set<string>();
    const calculatingCells = new Set<string>();
    const rowAxis = new GridAxis(100, gridMetrics.row, sheet.rows, 1, 0);
    const columnAxis = new GridAxis(26, gridMetrics.column, sheet.columns, 1, 0);
    const axes = { rowAxis, columnAxis };

    // Prime cache (2 paints).
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 1 }, { ...axes, staleCells, calculatingCells }));
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 2 }, { ...axes, staleCells, calculatingCells }));

    // Sheet changed -> invalidates.
    const nextSheet = makeSheet(99);
    main.drawImage.mockClear();
    main.fillText.mockClear();
    drawWorksheet(main.canvas, makeFrame(nextSheet, { row: 1, column: 2 }, { ...axes, staleCells, calculatingCells }));
    expect(main.drawImage).not.toHaveBeenCalled();
    expect(main.fillText.mock.calls.some(call => call[0] === '99')).toBe(true);

    // Prime again on nextSheet.
    drawWorksheet(main.canvas, makeFrame(nextSheet, { row: 1, column: 3 }, { ...axes, staleCells, calculatingCells }));

    // Large view jump (>= viewport height) -> invalidates instead of scroll-blitting.
    main.drawImage.mockClear();
    drawWorksheet(main.canvas, makeFrame(nextSheet, { row: 1, column: 3 }, {
      ...axes,
      staleCells,
      calculatingCells,
      view: { x: 0, y: 500, width: 400, height: 200 },
    }));
    expect(main.drawImage).not.toHaveBeenCalled();

    // Prime again on jumped view.
    drawWorksheet(main.canvas, makeFrame(nextSheet, { row: 1, column: 4 }, {
      ...axes,
      staleCells,
      calculatingCells,
      view: { x: 0, y: 500, width: 400, height: 200 },
    }));

    // Gridlines changed -> invalidates.
    main.drawImage.mockClear();
    drawWorksheet(main.canvas, makeFrame(nextSheet, { row: 1, column: 4 }, {
      ...axes,
      staleCells,
      calculatingCells,
      view: { x: 0, y: 500, width: 400, height: 200 },
      gridlines: false,
    }));
    expect(main.drawImage).not.toHaveBeenCalled();
  });

  it('incrementally scroll-blits cached body on single-axis horizontal and vertical scrolls', () => {
    const { offscreen } = installDomStubs();
    const main = makeMockCanvas();
    const base = emptySheet('sheet-1', 'Sheet1');
    const cells: CellDocument[] = [];
    let id = 1;
    for (let row = 1; row <= 12; row++) {
      for (let col = 1; col <= 8; col++) {
        cells.push({
          id: `c-${id++}`,
          row,
          column: col,
          content: { kind: 'text', value: `R${row}C${col}` },
        });
      }
    }
    const sheet = ownDto({ ...base, cells });
    const staleCells = new Set<string>();
    const calculatingCells = new Set<string>();
    const rowAxis = new GridAxis(100, gridMetrics.row, sheet.rows, 1, 0);
    const columnAxis = new GridAxis(26, gridMetrics.column, sheet.columns, 1, 0);
    const axes = { rowAxis, columnAxis, staleCells, calculatingCells };

    // Prime body cache (2 paints at view 0,0).
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 1 }, { ...axes, view: { x: 0, y: 0, width: 400, height: 200 } }));
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 2 }, { ...axes, view: { x: 0, y: 0, width: 400, height: 200 } }));

    // Scroll horizontally by 1 column (96 px).
    main.drawImage.mockClear();
    offscreen.ctx.drawImage.mockClear();
    offscreen.fillText.mockClear();
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 3 }, { ...axes, view: { x: gridMetrics.column, y: 0, width: 400, height: 200 } }));
    expect(offscreen.ctx.drawImage).toHaveBeenCalledTimes(1);
    expect(main.drawImage).toHaveBeenCalledTimes(1);
    const hTexts = offscreen.fillText.mock.calls.map(call => call[0]);
    expect(hTexts).toContain('R1C5');
    expect(hTexts).not.toContain('R1C2');

    // Scroll vertically by 1 row (26 px).
    main.drawImage.mockClear();
    offscreen.ctx.drawImage.mockClear();
    offscreen.fillText.mockClear();
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 2, column: 3 }, { ...axes, view: { x: gridMetrics.column, y: gridMetrics.row, width: 400, height: 200 } }));
    expect(offscreen.ctx.drawImage).toHaveBeenCalledTimes(1);
    expect(main.drawImage).toHaveBeenCalledTimes(1);
    const vTexts = offscreen.fillText.mock.calls.map(call => call[0]);
    expect(vTexts).toContain('R8C2');
    expect(vTexts).not.toContain('R2C2');
    expect(vTexts).not.toContain('R3C2');
  });

  it('builds bodyCanvas during continuous scrolling after the first paint of a fresh sheet', () => {
    const { offscreen, createElementStub } = installDomStubs();
    const main = makeMockCanvas();
    const base = emptySheet('sheet-1', 'Sheet1');
    const cells: CellDocument[] = [];
    let id = 1;
    for (let row = 1; row <= 12; row++) {
      for (let col = 1; col <= 8; col++) {
        cells.push({
          id: `c-${id++}`,
          row,
          column: col,
          content: { kind: 'text', value: `R${row}C${col}` },
        });
      }
    }
    const sheet = ownDto({ ...base, cells });
    const staleCells = new Set<string>();
    const calculatingCells = new Set<string>();
    const rowAxis = new GridAxis(100, gridMetrics.row, sheet.rows, 1, 0);
    const columnAxis = new GridAxis(26, gridMetrics.column, sheet.columns, 1, 0);
    const axes = { rowAxis, columnAxis, staleCells, calculatingCells };

    // Frame 0: initial paint at y=0 (no cache yet).
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 1 }, { ...axes, view: { x: 0, y: 0, width: 400, height: 200 } }));
    expect(createElementStub).not.toHaveBeenCalled();

    // Frame 1: scrolls immediately to y=26 -> builds bodyCanvas via bodySceneEqual.
    main.drawImage.mockClear();
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 1 }, { ...axes, view: { x: 0, y: gridMetrics.row, width: 400, height: 200 } }));
    expect(createElementStub).toHaveBeenCalledTimes(1);
    expect(main.drawImage).toHaveBeenCalledTimes(1);

    // Frame 2: scrolls to y=52 -> hits incremental scroll-blit.
    main.drawImage.mockClear();
    offscreen.ctx.drawImage.mockClear();
    offscreen.fillText.mockClear();
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 1 }, { ...axes, view: { x: 0, y: gridMetrics.row * 2, width: 400, height: 200 } }));
    expect(offscreen.ctx.drawImage).toHaveBeenCalledTimes(1);
    expect(main.drawImage).toHaveBeenCalledTimes(1);
    const texts = offscreen.fillText.mock.calls.map(call => call[0]);
    expect(texts).toContain('R9C1');
    expect(texts).not.toContain('R3C1');
    expect(texts).not.toContain('R4C1');
  });

  it('keeps canvas save/restore balanced when drawing light-filled overflowing cells', () => {
    installDomStubs();
    const main = makeMockCanvas();
    const base = emptySheet('sheet-overflow', 'Sheet1');
    const sheet = ownDto({
      ...base,
      cells: [{
        id: 'c-overflow',
        row: 1,
        column: 1,
        content: { kind: 'text' as const, value: 'VeryLongPivotHeaderThatOverflows' },
        style: { fillRgb: 'D9E1F2', textRgb: '172B4D' },
      }],
    });
    const rowAxis = new GridAxis(100, gridMetrics.row, sheet.rows, 1, 0);
    const columnAxis = new GridAxis(26, gridMetrics.column, sheet.columns, 1, 0);
    drawWorksheet(main.canvas, makeFrame(sheet, { row: 1, column: 1 }, {
      rowAxis,
      columnAxis,
      staleCells: new Set<string>(),
      calculatingCells: new Set<string>(),
    }));
    expect(main.ctx.save).toHaveBeenCalled();
    expect(main.ctx.save.mock.calls.length).toBe(main.ctx.restore.mock.calls.length);
  });
});
