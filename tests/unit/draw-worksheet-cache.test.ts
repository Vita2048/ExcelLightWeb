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

    // View changed -> invalidates.
    main.drawImage.mockClear();
    drawWorksheet(main.canvas, makeFrame(nextSheet, { row: 1, column: 3 }, {
      ...axes,
      staleCells,
      calculatingCells,
      view: { x: 0, y: 20, width: 400, height: 200 },
    }));
    expect(main.drawImage).not.toHaveBeenCalled();

    // Prime again on scrolled view.
    drawWorksheet(main.canvas, makeFrame(nextSheet, { row: 1, column: 4 }, {
      ...axes,
      staleCells,
      calculatingCells,
      view: { x: 0, y: 20, width: 400, height: 200 },
    }));

    // Gridlines changed -> invalidates.
    main.drawImage.mockClear();
    drawWorksheet(main.canvas, makeFrame(nextSheet, { row: 1, column: 4 }, {
      ...axes,
      staleCells,
      calculatingCells,
      view: { x: 0, y: 20, width: 400, height: 200 },
      gridlines: false,
    }));
    expect(main.drawImage).not.toHaveBeenCalled();
  });
});
