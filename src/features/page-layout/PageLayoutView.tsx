import {
  useEffect,
  useImperativeHandle,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type MouseEvent,
  type PointerEvent as ReactPointerEvent,
  type Ref,
} from 'react';
import type { AutoFillDirection } from '../../application/fill-commands';
import {
  computeSheetPagination,
  pageSetupLimits,
  resolvePageSetup,
  type HeaderFooterSection,
  type PageHeaderFooter,
  type PrintPageSpec,
  type ResolvedSheetPageSetup,
  type SheetPagination,
} from '../../core/page-setup';
import type { Coordinate, DocumentId, SheetDocument, WorkbookDocument } from '../../core/workbook';
import { evaluateSheetConditionalFormats, type SheetConditionalFormatResult } from '../../calculation/conditional-format';
import { evaluateSheetSparklines, type SheetSparklineResult } from '../../calculation/sparkline';
import { columnName } from '../../grid/grid-geometry';
import { includes, selectionAreas, type Area, type GridSelection } from '../../grid/grid-selection';
import type { HorizontalScrollMetrics } from '../../grid/Worksheet';
import { resolveMeasurementUnit } from './measurement-unit';
import { PrintChartRasterizer } from './PrintChartRasterizer';
import {
  buildDrawingEffectImageDataUrl,
  buildPageAxisIndices,
  renderPrintPageToCanvas,
  resolveHeaderFooterForPage,
  type PrintJobPage,
  type PrintRenderContext,
} from './print-renderer';

export interface PageLayoutViewOptions {
  readonly zoom: number;
  readonly headings: boolean;
  readonly gridlines: boolean;
}

export interface HeaderFooterEditState {
  readonly pageNumber: number;
  readonly band: 'header' | 'footer';
  readonly slot: 'left' | 'center' | 'right';
}

export interface HeaderFooterInsertRequest {
  readonly id: number;
  readonly token: string;
}

export interface PageLayoutViewHandle {
  scrollHorizontalTo(scrollLeft: number): void;
  scrollHorizontalBy(deltaPx: number): void;
}

export interface PageLayoutViewProps {
  readonly ref?: Ref<PageLayoutViewHandle>;
  readonly workbook: WorkbookDocument;
  readonly sheet: SheetDocument;
  readonly selection: GridSelection;
  readonly view: PageLayoutViewOptions;
  readonly fileName?: string | undefined;
  readonly userName?: string | undefined;
  readonly locale?: string | undefined;
  readonly rulerUnits?: import('../../core/page-setup').RulerUnitsPreference | undefined;
  readonly separator?: ',' | ';' | undefined;
  readonly conditionalFormatsBySheet?: ReadonlyMap<DocumentId, SheetConditionalFormatResult> | undefined;
  readonly sparklinesBySheet?: ReadonlyMap<DocumentId, SheetSparklineResult> | undefined;
  readonly inkHidden?: boolean | undefined;
  readonly showAllComments?: boolean | undefined;
  readonly headerFooterEdit?: HeaderFooterEditState | undefined;
  readonly headerFooterInsertRequest?: HeaderFooterInsertRequest | undefined;
  readonly onHeaderFooterEditChange: (next: HeaderFooterEditState | undefined) => void;
  readonly onUpdateHeaderFooter: (next: PageHeaderFooter) => void;
  readonly onSelectCell: (coord: Coordinate) => void;
  readonly onContextMenuCell?: (x: number, y: number, coord: Coordinate) => void;
  readonly onFillHandleDrag?: (source: Area, target: Area, direction: AutoFillDirection, ctrlKey: boolean) => void;
  readonly previewFillHandle?: (source: Area, target: Area, direction: AutoFillDirection, ctrlKey: boolean) => string | undefined;
  readonly onFocusGrid: () => void;
  readonly onHorizontalScrollChange?: (metrics: HorizontalScrollMetrics) => void;
}

type HeaderFooterSlotKey = 'oddHeader' | 'oddFooter' | 'evenHeader' | 'evenFooter' | 'firstHeader' | 'firstFooter';

function resolveHfSlotKey(
  hf: PageHeaderFooter,
  band: 'header' | 'footer',
  pageNumber: number,
): HeaderFooterSlotKey {
  if (hf.differentFirst && pageNumber === 1) {
    return band === 'header' ? 'firstHeader' : 'firstFooter';
  }
  if (hf.differentOddEven && pageNumber % 2 === 0) {
    return band === 'header' ? 'evenHeader' : 'evenFooter';
  }
  return band === 'header' ? 'oddHeader' : 'oddFooter';
}

interface AxisLayout {
  readonly indices: readonly number[];
  readonly offsets: ReadonlyMap<number, number>;
  readonly sizes: ReadonlyMap<number, number>;
  readonly total: number;
}

interface PageGeometry {
  readonly rowLayout: AxisLayout;
  readonly colLayout: AxisLayout;
  readonly marginLeft: number;
  readonly marginRight: number;
  readonly marginTop: number;
  readonly marginBottom: number;
  readonly offsetX: number;
  readonly offsetY: number;
  readonly scale: number;
}

const RULER_THICKNESS = 18;
const ROW_HEADER_WIDTH = 28;
const COL_HEADER_HEIGHT = 20;
const PAGE_GAP = 14;

function buildAxisLayout(
  sheet: SheetDocument,
  indices: readonly number[],
  axis: 'row' | 'col',
): AxisLayout {
  const defaultSize = axis === 'row'
    ? (sheet.defaultRowHeight ?? pageSetupLimits.defaultPrintRowHeightPx)
    : (sheet.defaultColumnWidth ?? pageSetupLimits.defaultPrintColumnWidthPx);
  const customMap = new Map<number, number>();
  const customList = axis === 'row' ? sheet.rows : sheet.columns;
  if (customList) {
    for (const item of customList) {
      if (item.size !== undefined) customMap.set(item.index, item.size);
    }
  }
  const offsets = new Map<number, number>();
  const sizes = new Map<number, number>();
  let total = 0;
  for (const idx of indices) {
    const size = Math.max(1, customMap.get(idx) ?? defaultSize);
    offsets.set(idx, total);
    sizes.set(idx, size);
    total += size;
  }
  return { indices, offsets, sizes, total };
}

function buildHiddenSets(sheet: SheetDocument): { hiddenRows: Set<number>; hiddenCols: Set<number> } {
  const hiddenRows = new Set<number>();
  const hiddenCols = new Set<number>();
  if (sheet.rows) {
    for (const r of sheet.rows) {
      if (r.hidden) hiddenRows.add(r.index);
    }
  }
  if (sheet.columns) {
    for (const c of sheet.columns) {
      if (c.hidden) hiddenCols.add(c.index);
    }
  }
  return { hiddenRows, hiddenCols };
}

function computePageGeometry(
  sheet: SheetDocument,
  pageSpec: PrintPageSpec,
  pagination: SheetPagination,
  resolvedSetup: ResolvedSheetPageSetup,
  hiddenRows: ReadonlySet<number>,
  hiddenCols: ReadonlySet<number>,
): PageGeometry {
  const ppi = pageSetupLimits.pixelsPerInch;
  const marginLeft = resolvedSetup.margins.left * ppi;
  const marginRight = resolvedSetup.margins.right * ppi;
  const marginTop = resolvedSetup.margins.top * ppi;
  const marginBottom = resolvedSetup.margins.bottom * ppi;
  const contentBoxW = Math.max(1, pagination.paperWidthPx - marginLeft - marginRight);
  const contentBoxH = Math.max(1, pagination.paperHeightPx - marginTop - marginBottom);

  const rowIndices = buildPageAxisIndices(pageSpec.extent.row, pageSpec.extent.rows, pageSpec.repeatRows, hiddenRows);
  const colIndices = buildPageAxisIndices(pageSpec.extent.column, pageSpec.extent.columns, pageSpec.repeatColumns, hiddenCols);
  const rowLayout = buildAxisLayout(sheet, rowIndices, 'row');
  const colLayout = buildAxisLayout(sheet, colIndices, 'col');

  const scale = pagination.scale;
  const drawnBlockW = colLayout.total * scale;
  const drawnBlockH = rowLayout.total * scale;
  const offsetX = resolvedSetup.sheetOptions.centerHorizontally
    ? marginLeft + Math.max(0, (contentBoxW - drawnBlockW) / 2)
    : marginLeft;
  const offsetY = resolvedSetup.sheetOptions.centerVertically
    ? marginTop + Math.max(0, (contentBoxH - drawnBlockH) / 2)
    : marginTop;

  return { rowLayout, colLayout, marginLeft, marginRight, marginTop, marginBottom, offsetX, offsetY, scale };
}

interface RulerTick {
  readonly posPx: number;
  readonly kind: 'major' | 'mid' | 'minor';
  readonly label?: string;
}

function buildRulerTicks(lengthPx: number, unit: 'in' | 'cm' | 'mm', zoomScale: number): readonly RulerTick[] {
  const ppi = pageSetupLimits.pixelsPerInch;
  const pxPerUnit = (unit === 'mm' ? ppi / 25.4 : unit === 'cm' ? ppi / 2.54 : ppi) * zoomScale;
  if (pxPerUnit <= 0) return [];
  const stepUnit = unit === 'mm' ? 5 : unit === 'cm' ? 0.5 : 0.25;
  const majorEvery = unit === 'mm' ? (pxPerUnit * 10 >= 28 ? 10 : 20) : unit === 'cm' ? 2 : 1;
  const midEvery = unit === 'mm' ? 10 : unit === 'cm' ? 1 : 0.5;
  const maxUnit = lengthPx / pxPerUnit;
  const ticks: RulerTick[] = [];
  const totalSteps = Math.floor(maxUnit / stepUnit + 1e-6);
  for (let i = 1; i <= totalSteps; i++) {
    const val = i * stepUnit;
    const posPx = val * pxPerUnit;
    if (posPx > lengthPx - 1) break;
    const isMajor = Math.abs(val / majorEvery - Math.round(val / majorEvery)) < 1e-4;
    const isMid = !isMajor && Math.abs(val / midEvery - Math.round(val / midEvery)) < 1e-4;
    ticks.push({
      posPx,
      kind: isMajor ? 'major' : isMid ? 'mid' : 'minor',
      ...(isMajor ? { label: String(Math.round(val)) } : {}),
    });
  }
  return ticks;
}

interface PageCanvasProps {
  readonly jobPage: PrintJobPage;
  readonly renderContext: PrintRenderContext;
  readonly displayWidth: number;
  readonly displayHeight: number;
}

function PageLayoutCanvas({ jobPage, renderContext, displayWidth, displayHeight }: PageCanvasProps) {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    renderPrintPageToCanvas(canvas, jobPage, renderContext);
  }, [jobPage, renderContext]);

  return (
    <canvas
      ref={canvasRef}
      className="page-layout-sheet-canvas"
      style={{ width: `${displayWidth}px`, height: `${displayHeight}px` }}
    />
  );
}

export function PageLayoutView({
  ref,
  workbook,
  sheet,
  selection,
  view,
  fileName,
  userName,
  locale,
  rulerUnits,
  separator,
  conditionalFormatsBySheet,
  sparklinesBySheet,
  inkHidden,
  showAllComments,
  headerFooterEdit,
  headerFooterInsertRequest,
  onHeaderFooterEditChange,
  onUpdateHeaderFooter,
  onSelectCell,
  onContextMenuCell,
  onFillHandleDrag,
  previewFillHandle,
  onFocusGrid,
  onHorizontalScrollChange,
}: PageLayoutViewProps) {
  const [mediaImages, setMediaImages] = useState<ReadonlyMap<DocumentId, HTMLImageElement>>(() => new Map());
  const [drawingImages, setDrawingImages] = useState<ReadonlyMap<DocumentId, { readonly img: HTMLImageElement; readonly pad: number }>>(() => new Map());
  const [chartImages, setChartImages] = useState<ReadonlyMap<DocumentId, HTMLImageElement>>(() => new Map());
  const [fillDragState, setFillDragState] = useState<{
    readonly source: Area;
    readonly target: Area;
    readonly tooltip?: string | undefined;
    readonly tipX: number;
    readonly tipY: number;
  } | null>(null);
  const paperMapRef = useRef<Map<number, { el: HTMLDivElement; pageSpec: PrintPageSpec; geom: PageGeometry }>>(new Map());
  const activeHfInputRef = useRef<HTMLInputElement | null>(null);
  const lastInsertIdRef = useRef<number>(0);
  const scrollRef = useRef<HTMLDivElement>(null);
  const gridRef = useRef<HTMLDivElement>(null);
  const lastHScrollMetricsRef = useRef<HorizontalScrollMetrics | null>(null);
  const onHScrollChangeRef = useRef(onHorizontalScrollChange);
  onHScrollChangeRef.current = onHorizontalScrollChange;

  const emitHorizontalScrollMetrics = (node: HTMLElement) => {
    const cb = onHScrollChangeRef.current;
    if (!cb) return;
    const scrollLeft = node.scrollLeft;
    const clientWidth = node.clientWidth;
    const scrollWidth = node.scrollWidth;
    const maxScrollLeft = Math.max(0, scrollWidth - clientWidth);
    const prev = lastHScrollMetricsRef.current;
    if (
      prev &&
      prev.scrollLeft === scrollLeft &&
      prev.maxScrollLeft === maxScrollLeft &&
      prev.clientWidth === clientWidth &&
      prev.scrollWidth === scrollWidth
    ) {
      return;
    }
    const next: HorizontalScrollMetrics = { scrollLeft, maxScrollLeft, clientWidth, scrollWidth };
    lastHScrollMetricsRef.current = next;
    cb(next);
  };

  useImperativeHandle(ref, () => ({
    scrollHorizontalTo(scrollLeft: number) {
      const node = scrollRef.current;
      if (!node) return;
      const maxNow = Math.max(0, node.scrollWidth - node.clientWidth);
      const clamped = Math.max(0, Math.min(maxNow, scrollLeft));
      node.scrollLeft = clamped;
      emitHorizontalScrollMetrics(node);
    },
    scrollHorizontalBy(deltaPx: number) {
      const node = scrollRef.current;
      if (!node || deltaPx === 0) return;
      const maxNow = Math.max(0, node.scrollWidth - node.clientWidth);
      const clamped = Math.max(0, Math.min(maxNow, node.scrollLeft + deltaPx));
      node.scrollLeft = clamped;
      emitHorizontalScrollMetrics(node);
    },
  }));

  useEffect(() => {
    const targets = (workbook.drawings ?? []).filter(
      (d): d is Extract<typeof d, { kind: 'shape' | 'picture' }> =>
        (d.kind === 'shape' || d.kind === 'picture') && !d.hidden,
    );
    const items = targets
      .map(d => ({ id: d.id, built: buildDrawingEffectImageDataUrl(d, mediaImages) }))
      .filter((item): item is { id: DocumentId; built: { dataUrl: string; pad: number } } => item.built !== undefined);
    if (items.length === 0) {
      setDrawingImages(prev => (prev.size === 0 ? prev : new Map()));
      return;
    }
    let cancelled = false;
    const loaded = new Map<DocumentId, { readonly img: HTMLImageElement; readonly pad: number }>();
    Promise.all(
      items.map(({ id, built }) => new Promise<void>(resolve => {
        const img = new Image();
        img.onload = () => {
          loaded.set(id, { img, pad: built.pad });
          resolve();
        };
        img.onerror = () => resolve();
        img.src = built.dataUrl;
      })),
    ).then(() => {
      if (!cancelled) setDrawingImages(loaded);
    });
    return () => {
      cancelled = true;
    };
  }, [workbook.drawings, mediaImages]);

  useEffect(() => {
    const assets = workbook.media ?? [];
    if (assets.length === 0) {
      setMediaImages(prev => (prev.size === 0 ? prev : new Map()));
      return;
    }
    let cancelled = false;
    const loaded = new Map<DocumentId, HTMLImageElement>();
    Promise.all(
      assets.map(asset => new Promise<void>(resolve => {
        const img = new Image();
        img.onload = () => {
          loaded.set(asset.id, img);
          resolve();
        };
        img.onerror = () => resolve();
        img.src = `data:${asset.mimeType};base64,${asset.dataBase64}`;
      })),
    ).then(() => {
      if (!cancelled) setMediaImages(loaded);
    });
    return () => {
      cancelled = true;
    };
  }, [workbook.media]);

  const evaluatedConditionalFormats = useMemo(() => {
    if (conditionalFormatsBySheet) return conditionalFormatsBySheet;
    const map = new Map<DocumentId, SheetConditionalFormatResult>();
    for (const s of workbook.sheets) {
      if (s.conditionalFormats?.length) {
        map.set(s.id, evaluateSheetConditionalFormats(workbook, s.id));
      }
    }
    return map;
  }, [conditionalFormatsBySheet, workbook]);

  const evaluatedSparklines = useMemo(() => {
    if (sparklinesBySheet) return sparklinesBySheet;
    const map = new Map<DocumentId, SheetSparklineResult>();
    for (const s of workbook.sheets) {
      if (s.sparklineGroups?.length) {
        map.set(s.id, evaluateSheetSparklines(workbook, s));
      }
    }
    return map;
  }, [sparklinesBySheet, workbook]);

  const unit = useMemo(() => resolveMeasurementUnit(rulerUnits, locale), [rulerUnits, locale]);
  const pagination = useMemo(() => computeSheetPagination(sheet, { workbook, ignorePrintArea: true }), [sheet, workbook]);
  const resolvedSetup = useMemo(() => resolvePageSetup(sheet.pageSetup), [sheet.pageSetup]);
  const { hiddenRows, hiddenCols } = useMemo(() => buildHiddenSets(sheet), [sheet]);

  const zoomScale = Math.max(0.25, Math.min(4, view.zoom / 100));
  const paperW = pagination.paperWidthPx * zoomScale;
  const paperH = pagination.paperHeightPx * zoomScale;
  const ppi = pageSetupLimits.pixelsPerInch;

  const hTicks = useMemo(() => buildRulerTicks(paperW, unit, zoomScale), [paperW, unit, zoomScale]);
  const vTicks = useMemo(() => buildRulerTicks(paperH, unit, zoomScale), [paperH, unit, zoomScale]);

  const sheetIndex = useMemo(
    () => Math.max(0, workbook.sheets.findIndex(s => s.id === sheet.id)),
    [workbook.sheets, sheet.id],
  );

  // Strip headerFooter and printHeadings for canvas rendering so Page Layout draws
  // its own dark Excel headers outside the paper and interactive Add header/footer bands.
  const canvasResolvedSetup = useMemo<ResolvedSheetPageSetup>(() => ({
    ...resolvedSetup,
    headerFooter: {
      ...resolvedSetup.headerFooter,
      differentFirst: false,
      differentOddEven: false,
      oddHeader: {},
      oddFooter: {},
      evenHeader: {},
      evenFooter: {},
      firstHeader: {},
      firstFooter: {},
    },
    sheetOptions: {
      ...resolvedSetup.sheetOptions,
      printGridlines: view.gridlines,
      printHeadings: false,
    },
  }), [resolvedSetup, view.gridlines]);

  const renderContext = useMemo<PrintRenderContext>(() => ({
    workbook,
    fileName,
    userName,
    separator,
    showMargins: false,
    ...(inkHidden ? { hideInk: true } : {}),
    ...(showAllComments ? { showAllComments: true } : {}),
    conditionalFormatsBySheet: evaluatedConditionalFormats,
    sparklinesBySheet: evaluatedSparklines,
    mediaImages,
    drawingImages,
    chartImages,
  }), [workbook, fileName, userName, separator, inkHidden, showAllComments, evaluatedConditionalFormats, evaluatedSparklines, mediaImages, drawingImages, chartImages]);

  const pageMatrix = useMemo(() => {
    const byKey = new Map<string, PrintPageSpec>();
    const rowPageCountLocal = Math.max(1, pagination.rowPageCount);
    const colPageCountLocal = Math.max(1, pagination.colPageCount);
    const defaultRowHLocal = sheet.defaultRowHeight ?? pageSetupLimits.defaultPrintRowHeightPx;
    const defaultColWLocal = sheet.defaultColumnWidth ?? pageSetupLimits.defaultPrintColumnWidthPx;
    const customRows = new Map<number, number>();
    if (sheet.rows) {
      for (const r of sheet.rows) {
        if (r.size !== undefined) customRows.set(r.index, r.size);
      }
    }
    const customCols = new Map<number, number>();
    if (sheet.columns) {
      for (const c of sheet.columns) {
        if (c.size !== undefined) customCols.set(c.index, c.size);
      }
    }
    const maxContentColW = pagination.contentWidthPx / Math.max(0.01, pagination.scale);
    const maxContentRowH = pagination.contentHeightPx / Math.max(0.01, pagination.scale);

    for (const p of pagination.pages) {
      let effectivePage = p;
      // On the last column page, fill remaining paper width with trailing empty columns
      // so Excel-style cross-column overflow renders visibly and the grid fills the page margin.
      if (p.colPageIndex === colPageCountLocal - 1) {
        const baseIndices = buildPageAxisIndices(p.extent.column, p.extent.columns, p.repeatColumns, hiddenCols);
        let usedW = 0;
        for (const c of baseIndices) {
          usedW += Math.max(1, customCols.get(c) ?? defaultColWLocal);
        }
        let extraCols = 0;
        let nextCol = p.extent.column + p.extent.columns;
        while (extraCols < 12 && usedW < maxContentColW) {
          if (hiddenCols.has(nextCol)) {
            nextCol++;
            extraCols++;
            continue;
          }
          const cw = Math.max(1, customCols.get(nextCol) ?? defaultColWLocal);
          if (usedW + cw > maxContentColW + 0.5) break;
          usedW += cw;
          nextCol++;
          extraCols++;
        }
        if (extraCols > 0) {
          effectivePage = {
            ...effectivePage,
            extent: { ...effectivePage.extent, columns: effectivePage.extent.columns + extraCols },
          };
        }
      }
      // On the last row page, fill remaining paper height with trailing empty rows (up to 60).
      if (p.rowPageIndex === rowPageCountLocal - 1) {
        const baseRowIndices = buildPageAxisIndices(p.extent.row, p.extent.rows, p.repeatRows, hiddenRows);
        let usedH = 0;
        for (const r of baseRowIndices) {
          usedH += Math.max(1, customRows.get(r) ?? defaultRowHLocal);
        }
        let extraRows = 0;
        let nextRow = p.extent.row + p.extent.rows;
        while (extraRows < 60 && usedH < maxContentRowH) {
          if (hiddenRows.has(nextRow)) {
            nextRow++;
            extraRows++;
            continue;
          }
          const rh = Math.max(1, customRows.get(nextRow) ?? defaultRowHLocal);
          if (usedH + rh > maxContentRowH + 0.5) break;
          usedH += rh;
          nextRow++;
          extraRows++;
        }
        if (extraRows > 0) {
          effectivePage = {
            ...effectivePage,
            extent: { ...effectivePage.extent, rows: effectivePage.extent.rows + extraRows },
          };
        }
      }
      byKey.set(`${p.rowPageIndex}:${p.colPageIndex}`, effectivePage);
    }
    return byKey;
  }, [
    pagination.pages,
    pagination.rowPageCount,
    pagination.colPageCount,
    pagination.contentWidthPx,
    pagination.contentHeightPx,
    pagination.scale,
    sheet.rows,
    sheet.columns,
    sheet.defaultRowHeight,
    sheet.defaultColumnWidth,
    hiddenRows,
    hiddenCols,
  ]);

  const pageGeometries = useMemo(() => {
    const map = new Map<string, PageGeometry>();
    for (const [key, p] of pageMatrix.entries()) {
      map.set(
        key,
        computePageGeometry(sheet, p, pagination, resolvedSetup, hiddenRows, hiddenCols),
      );
    }
    return map;
  }, [sheet, pageMatrix, pagination, resolvedSetup, hiddenRows, hiddenCols]);

  const rowPageCount = Math.max(1, pagination.rowPageCount);
  const colPageCount = Math.max(1, pagination.colPageCount);
  const showHeadings = view.headings;
  const leftStripW = RULER_THICKNESS + (showHeadings ? ROW_HEADER_WIDTH : 0);
  const topStripH = RULER_THICKNESS + (showHeadings ? COL_HEADER_HEIGHT : 0);

  const defaultRowH = sheet.defaultRowHeight ?? pageSetupLimits.defaultPrintRowHeightPx;
  const defaultColW = sheet.defaultColumnWidth ?? pageSetupLimits.defaultPrintColumnWidthPx;
  const marginTopPx = resolvedSetup.margins.top * ppi * zoomScale;
  const marginBottomPx = resolvedSetup.margins.bottom * ppi * zoomScale;
  const headerTopPx = Math.max(2, Math.min(marginTopPx - 14, resolvedSetup.margins.header * ppi * zoomScale * 0.55));
  const footerBottomPx = Math.max(2, Math.min(marginBottomPx - 14, resolvedSetup.margins.footer * ppi * zoomScale * 0.55));

  const lastActualColPage = pageMatrix.get(`0:${colPageCount - 1}`);
  const lastColEnd = lastActualColPage
    ? lastActualColPage.extent.column + lastActualColPage.extent.columns
    : pagination.printableArea.column + pagination.printableArea.columns;
  const lastRowEnd = pagination.printableArea.row + pagination.printableArea.rows;

  // Focus active inline header/footer input when edit target changes
  useEffect(() => {
    if (!headerFooterEdit) return;
    const raf = requestAnimationFrame(() => {
      activeHfInputRef.current?.focus();
    });
    return () => cancelAnimationFrame(raf);
  }, [headerFooterEdit?.pageNumber, headerFooterEdit?.band, headerFooterEdit?.slot]);

  // Handle token insertions dispatched from the contextual Header & Footer ribbon
  useEffect(() => {
    if (!headerFooterInsertRequest || !headerFooterEdit) return;
    if (headerFooterInsertRequest.id === lastInsertIdRef.current) return;
    lastInsertIdRef.current = headerFooterInsertRequest.id;

    const currentHf: PageHeaderFooter = resolvedSetup.headerFooter ?? {};
    const slotKey = resolveHfSlotKey(currentHf, headerFooterEdit.band, headerFooterEdit.pageNumber);
    const currentSection: HeaderFooterSection = currentHf[slotKey] ?? {};
    const field = headerFooterEdit.slot;
    const rawValue = currentSection[field] ?? '';
    const inputEl = activeHfInputRef.current;
    const start = inputEl?.selectionStart ?? rawValue.length;
    const end = inputEl?.selectionEnd ?? rawValue.length;
    const token = headerFooterInsertRequest.token;
    const nextValue = rawValue.slice(0, start) + token + rawValue.slice(end);
    const nextSection: HeaderFooterSection = { ...currentSection, [field]: nextValue };
    onUpdateHeaderFooter({ ...currentHf, [slotKey]: nextSection });

    requestAnimationFrame(() => {
      if (activeHfInputRef.current) {
        const caret = start + token.length;
        activeHfInputRef.current.focus();
        activeHfInputRef.current.setSelectionRange(caret, caret);
      }
    });
  }, [headerFooterInsertRequest, headerFooterEdit, resolvedSetup.headerFooter, onUpdateHeaderFooter]);

  const hitTestPaperPoint = (
    clientX: number,
    clientY: number,
    rect: DOMRect,
    pageSpec: PrintPageSpec,
    geom: PageGeometry,
  ): Coordinate => {
    const xPaper = (clientX - rect.left) / zoomScale;
    const yPaper = (clientY - rect.top) / zoomScale;
    const xContent = (xPaper - geom.offsetX) / geom.scale;
    const yContent = (yPaper - geom.offsetY) / geom.scale;

    let clickedCol = pageSpec.extent.column;
    if (xContent >= 0) {
      let matched = false;
      for (const c of geom.colLayout.indices) {
        const off = geom.colLayout.offsets.get(c)!;
        const size = geom.colLayout.sizes.get(c)!;
        if (xContent >= off && xContent < off + size) {
          clickedCol = c;
          matched = true;
          break;
        }
      }
      if (!matched && geom.colLayout.indices.length > 0) {
        clickedCol = geom.colLayout.indices[geom.colLayout.indices.length - 1]!;
      }
    }

    let clickedRow = pageSpec.extent.row;
    if (yContent >= 0) {
      let matched = false;
      for (const r of geom.rowLayout.indices) {
        const off = geom.rowLayout.offsets.get(r)!;
        const size = geom.rowLayout.sizes.get(r)!;
        if (yContent >= off && yContent < off + size) {
          clickedRow = r;
          matched = true;
          break;
        }
      }
      if (!matched && geom.rowLayout.indices.length > 0) {
        clickedRow = geom.rowLayout.indices[geom.rowLayout.indices.length - 1]!;
      }
    }

    return { row: clickedRow, column: clickedCol };
  };

  const hitTestPaperCell = (
    e: MouseEvent<HTMLDivElement>,
    pageSpec: PrintPageSpec,
    geom: PageGeometry,
  ): Coordinate => hitTestPaperPoint(e.clientX, e.clientY, e.currentTarget.getBoundingClientRect(), pageSpec, geom);

  const areaRectOnPage = (area: Area, geom: PageGeometry) => {
    const visibleCols = geom.colLayout.indices.filter(c => c >= area.left && c <= area.right);
    const visibleRows = geom.rowLayout.indices.filter(r => r >= area.top && r <= area.bottom);
    if (visibleCols.length === 0 || visibleRows.length === 0) return undefined;
    const firstCol = visibleCols[0]!;
    const lastCol = visibleCols[visibleCols.length - 1]!;
    const firstRow = visibleRows[0]!;
    const lastRow = visibleRows[visibleRows.length - 1]!;
    const colStart = geom.colLayout.offsets.get(firstCol)!;
    const colEnd = geom.colLayout.offsets.get(lastCol)! + geom.colLayout.sizes.get(lastCol)!;
    const rowStart = geom.rowLayout.offsets.get(firstRow)!;
    const rowEnd = geom.rowLayout.offsets.get(lastRow)! + geom.rowLayout.sizes.get(lastRow)!;
    return {
      left: (geom.offsetX + colStart * geom.scale) * zoomScale,
      top: (geom.offsetY + rowStart * geom.scale) * zoomScale,
      width: (colEnd - colStart) * geom.scale * zoomScale,
      height: (rowEnd - rowStart) * geom.scale * zoomScale,
    };
  };

  const computeFillTarget = (source: Area, coord: Coordinate): { target: Area; direction: AutoFillDirection } => {
    const dDown = coord.row > source.bottom ? coord.row - source.bottom : 0;
    const dUp = coord.row < source.top ? source.top - coord.row : 0;
    const dRight = coord.column > source.right ? coord.column - source.right : 0;
    const dLeft = coord.column < source.left ? source.left - coord.column : 0;
    const vMax = Math.max(dDown, dUp);
    const hMax = Math.max(dRight, dLeft);
    if (vMax === 0 && hMax === 0) return { target: source, direction: 'down' };
    if (vMax >= hMax) {
      if (dDown >= dUp) return { target: { ...source, bottom: coord.row }, direction: 'down' };
      return { target: { ...source, top: coord.row }, direction: 'up' };
    }
    if (dRight >= dLeft) return { target: { ...source, right: coord.column }, direction: 'right' };
    return { target: { ...source, left: coord.column }, direction: 'left' };
  };

  const startFillHandleDrag = (
    event: ReactPointerEvent<HTMLDivElement>,
    source: Area,
    startPageNumber: number,
  ) => {
    if (event.button !== 0 || !onFillHandleDrag) return;
    event.stopPropagation();
    event.preventDefault();
    const handleEl = event.currentTarget;
    handleEl.setPointerCapture(event.pointerId);
    const pointerId = event.pointerId;
    let currentTarget: Area = source;
    let currentDir: AutoFillDirection = 'down';
    let lastClientX = event.clientX;
    let lastClientY = event.clientY;
    let currentCtrl = event.ctrlKey || event.metaKey;

    setFillDragState({ source, target: source, tipX: lastClientX, tipY: lastClientY });

    const findPaperAt = (cx: number, cy: number) => {
      for (const entry of paperMapRef.current.values()) {
        const rect = entry.el.getBoundingClientRect();
        if (cx >= rect.left && cx <= rect.right && cy >= rect.top && cy <= rect.bottom) {
          return { ...entry, rect };
        }
      }
      const fallback = paperMapRef.current.get(startPageNumber);
      return fallback ? { ...fallback, rect: fallback.el.getBoundingClientRect() } : undefined;
    };

    const update = () => {
      const hit = findPaperAt(lastClientX, lastClientY);
      if (!hit) return;
      const coord = hitTestPaperPoint(lastClientX, lastClientY, hit.rect, hit.pageSpec, hit.geom);
      const { target, direction } = computeFillTarget(source, coord);
      currentTarget = target;
      currentDir = direction;
      const same = target.top === source.top && target.bottom === source.bottom &&
        target.left === source.left && target.right === source.right;
      const tooltip = same ? undefined : previewFillHandle?.(source, target, direction, currentCtrl);
      setFillDragState({ source, target, tooltip, tipX: lastClientX, tipY: lastClientY });
    };

    const cleanup = () => {
      window.removeEventListener('pointermove', onMove, true);
      window.removeEventListener('pointerup', onUp, true);
      window.removeEventListener('pointercancel', onCancel, true);
      window.removeEventListener('keydown', onKey, true);
      setFillDragState(null);
      try { handleEl.releasePointerCapture(pointerId); } catch { /* ignore */ }
    };

    const onMove = (ev: globalThis.PointerEvent) => {
      if (ev.pointerId !== pointerId) return;
      lastClientX = ev.clientX;
      lastClientY = ev.clientY;
      currentCtrl = ev.ctrlKey || ev.metaKey;
      update();
    };
    const onUp = (ev: globalThis.PointerEvent) => {
      if (ev.pointerId !== pointerId) return;
      const same = currentTarget.top === source.top && currentTarget.bottom === source.bottom &&
        currentTarget.left === source.left && currentTarget.right === source.right;
      const target = currentTarget;
      const dir = currentDir;
      const ctrl = ev.ctrlKey || ev.metaKey;
      cleanup();
      if (!same) {
        onFillHandleDrag(source, target, dir, ctrl);
        onFocusGrid();
      }
    };
    const onCancel = (ev: globalThis.PointerEvent) => {
      if (ev.pointerId !== pointerId) return;
      cleanup();
    };
    const onKey = (ev: globalThis.KeyboardEvent) => {
      if (ev.key === 'Escape') {
        ev.preventDefault();
        cleanup();
      } else if (ev.key === 'Control' || ev.key === 'Meta') {
        currentCtrl = ev.ctrlKey || ev.metaKey;
        update();
      }
    };

    window.addEventListener('pointermove', onMove, true);
    window.addEventListener('pointerup', onUp, true);
    window.addEventListener('pointercancel', onCancel, true);
    window.addEventListener('keydown', onKey, true);
  };

  const handlePaperClick = (
    e: MouseEvent<HTMLDivElement>,
    pageSpec: PrintPageSpec,
    geom: PageGeometry,
  ) => {
    // Ignore clicks on header/footer interactive zones/editors or fill handle
    if ((e.target as HTMLElement).closest('.page-layout-hf-zone, .page-layout-hf-editor, .page-layout-fill-handle')) return;
    if (headerFooterEdit) onHeaderFooterEditChange(undefined);
    onSelectCell(hitTestPaperCell(e, pageSpec, geom));
    onFocusGrid();
  };

  const handlePaperContextMenu = (
    e: MouseEvent<HTMLDivElement>,
    pageSpec: PrintPageSpec,
    geom: PageGeometry,
  ) => {
    if ((e.target as HTMLElement).closest('.page-layout-hf-zone, .page-layout-hf-editor, .page-layout-fill-handle')) return;
    if (!onContextMenuCell) return;
    e.preventDefault();
    if (headerFooterEdit) onHeaderFooterEditChange(undefined);
    const coord = hitTestPaperCell(e, pageSpec, geom);
    if (!selectionAreas(selection).some(area => includes(area, coord))) {
      onSelectCell(coord);
    }
    onContextMenuCell(e.clientX, e.clientY, coord);
  };

  const ghostCellCoord = (rPage: number, cPage: number): Coordinate => {
    const colStart = cPage < colPageCount
      ? (pageMatrix.get(`0:${cPage}`)?.extent.column ?? pagination.printableArea.column)
      : lastColEnd;
    const rowStart = rPage < rowPageCount
      ? (pageMatrix.get(`${rPage}:0`)?.extent.row ?? pagination.printableArea.row)
      : lastRowEnd;
    return { row: Math.max(1, rowStart), column: Math.max(1, colStart) };
  };

  const handleGhostClick = (rPage: number, cPage: number) => {
    if (headerFooterEdit) onHeaderFooterEditChange(undefined);
    onSelectCell(ghostCellCoord(rPage, cPage));
    onFocusGrid();
  };

  const handleGhostContextMenu = (
    e: MouseEvent<HTMLDivElement>,
    rPage: number,
    cPage: number,
  ) => {
    if ((e.target as HTMLElement).closest('.page-layout-hf-zone, .page-layout-hf-editor')) return;
    if (!onContextMenuCell) return;
    e.preventDefault();
    if (headerFooterEdit) onHeaderFooterEditChange(undefined);
    const coord = ghostCellCoord(rPage, cPage);
    if (!selectionAreas(selection).some(area => includes(area, coord))) {
      onSelectCell(coord);
    }
    onContextMenuCell(e.clientX, e.clientY, coord);
  };

  const renderHeaderFooterBand = (
    pageNumber: number | undefined,
    kind: 'header' | 'footer',
    left: string,
    center: string,
    right: string,
  ) => {
    const isEditing =
      pageNumber !== undefined &&
      headerFooterEdit !== undefined &&
      headerFooterEdit.pageNumber === pageNumber &&
      headerFooterEdit.band === kind;

    const bandStyle = kind === 'header'
      ? { top: `${headerTopPx}px`, height: `${Math.max(20, marginTopPx - headerTopPx)}px` }
      : { bottom: `${footerBottomPx}px`, height: `${Math.max(20, marginBottomPx - footerBottomPx)}px` };

    if (isEditing && pageNumber !== undefined && headerFooterEdit) {
      const currentHf: PageHeaderFooter = resolvedSetup.headerFooter ?? {};
      const slotKey = resolveHfSlotKey(currentHf, kind, pageNumber);
      const section: HeaderFooterSection = currentHf[slotKey] ?? {};
      const bandLabel = kind === 'header' ? 'Header' : 'Footer';
      const slots: readonly ('left' | 'center' | 'right')[] = ['left', 'center', 'right'];

      const updateSlot = (field: 'left' | 'center' | 'right', value: string) => {
        const nextSection: HeaderFooterSection = { ...section, [field]: value };
        onUpdateHeaderFooter({ ...currentHf, [slotKey]: nextSection });
      };

      return (
        <div
          className={`page-layout-hf-editor ${kind === 'header' ? 'is-header' : 'is-footer'}`}
          style={{
            ...bandStyle,
            left: `${resolvedSetup.margins.left * ppi * zoomScale}px`,
            right: `${resolvedSetup.margins.right * ppi * zoomScale}px`,
          }}
          onClick={e => e.stopPropagation()}
          onMouseDown={e => e.stopPropagation()}
        >
          <span className="page-layout-hf-editor-tag">{bandLabel}</span>
          <div className="page-layout-hf-editor-boxes">
            {slots.map(slot => {
              const isSlotActive = headerFooterEdit.slot === slot;
              return (
                <input
                  key={slot}
                  ref={isSlotActive ? activeHfInputRef : undefined}
                  type="text"
                  className={`page-layout-hf-input is-${slot}${isSlotActive ? ' is-focused' : ''}`}
                  aria-label={`${bandLabel} ${slot}`}
                  value={section[slot] ?? ''}
                  onFocus={() => {
                    if (headerFooterEdit.slot !== slot) {
                      onHeaderFooterEditChange({ pageNumber, band: kind, slot });
                    }
                  }}
                  onChange={e => updateSlot(slot, e.currentTarget.value)}
                  onKeyDown={e => {
                    e.stopPropagation();
                    if (e.key === 'Escape') {
                      e.preventDefault();
                      onHeaderFooterEditChange(undefined);
                      onFocusGrid();
                    }
                  }}
                />
              );
            })}
          </div>
        </div>
      );
    }

    const hasContent = !!(left || center || right);
    const placeholder = kind === 'header' ? 'Add header' : 'Add footer';

    return (
      <button
        type="button"
        className={`page-layout-hf-zone ${kind === 'header' ? 'is-header' : 'is-footer'}${hasContent ? ' has-content' : ''}`}
        style={{
          ...bandStyle,
          left: `${resolvedSetup.margins.left * ppi * zoomScale}px`,
          right: `${resolvedSetup.margins.right * ppi * zoomScale}px`,
        }}
        title={`Click to edit ${kind}`}
        onMouseDown={e => e.stopPropagation()}
        onClick={e => {
          e.stopPropagation();
          if (pageNumber === undefined) return;
          const rect = e.currentTarget.getBoundingClientRect();
          const relX = rect.width > 0 ? (e.clientX - rect.left) / rect.width : 0.5;
          const slot: 'left' | 'center' | 'right' =
            e.detail === 0 ? 'center' : relX < 0.33 ? 'left' : relX > 0.67 ? 'right' : 'center';
          onHeaderFooterEditChange({ pageNumber, band: kind, slot });
        }}
      >
        {hasContent ? (
          <>
            <span className="page-layout-hf-left">{left}</span>
            <span className="page-layout-hf-center">{center}</span>
            <span className="page-layout-hf-right">{right}</span>
          </>
        ) : (
          <span className="page-layout-hf-placeholder">{placeholder}</span>
        )}
      </button>
    );
  };

  const active = selection.anchor;
  const areas = selectionAreas(selection);
  const singleArea = selection.kind === 'cells' && areas.length === 1 ? areas[0] : undefined;
  const totalColsToRender = colPageCount + 1; // +1 ghost column
  const totalRowsToRender = rowPageCount + 1; // +1 ghost row

  useLayoutEffect(() => {
    const node = scrollRef.current;
    if (!node) return;
    emitHorizontalScrollMetrics(node);
    const observer = new ResizeObserver(() => {
      emitHorizontalScrollMetrics(node);
    });
    observer.observe(node);
    if (gridRef.current) observer.observe(gridRef.current);

    const onWheel = (event: globalThis.WheelEvent) => {
      const dy = event.deltaMode === 1
        ? event.deltaY * 48
        : event.deltaMode === 2
          ? event.deltaY * node.clientHeight
          : event.deltaY;
      const dx = event.deltaMode === 1
        ? event.deltaX * 48
        : event.deltaMode === 2
          ? event.deltaX * node.clientWidth
          : event.deltaX;
      const effectiveDx = dx !== 0 ? dx : (event.shiftKey && dy !== 0 ? dy : 0);
      if (effectiveDx === 0) return;
      if (dx === 0 && event.shiftKey) {
        event.preventDefault();
      }
      const maxNow = Math.max(0, node.scrollWidth - node.clientWidth);
      const nextLeft = Math.max(0, Math.min(maxNow, node.scrollLeft + effectiveDx));
      if (nextLeft !== node.scrollLeft) {
        node.scrollLeft = nextLeft;
        emitHorizontalScrollMetrics(node);
      }
    };
    node.addEventListener('wheel', onWheel, { passive: false });
    return () => {
      observer.disconnect();
      node.removeEventListener('wheel', onWheel);
    };
  }, []);

  useLayoutEffect(() => {
    const node = scrollRef.current;
    if (!node) return;
    emitHorizontalScrollMetrics(node);
  }, [sheet.id, paperW, leftStripW, totalColsToRender]);

  return (
    <div
      ref={scrollRef}
      className="page-layout-view"
      aria-label="Page Layout View"
      data-unit={unit}
      onScroll={e => emitHorizontalScrollMetrics(e.currentTarget)}
      onMouseDown={e => {
        // Keep focus on inline header/footer inputs when editing them
        if ((e.target as HTMLElement).closest('.page-layout-hf-zone, .page-layout-hf-editor')) return;
        e.preventDefault();
        if (headerFooterEdit) onHeaderFooterEditChange(undefined);
        onFocusGrid();
      }}
    >
      <PrintChartRasterizer
        workbook={workbook}
        sheetId={sheet.id}
        onChartImages={setChartImages}
      />
      <div
        ref={gridRef}
        className="page-layout-canvas-grid"
        style={{
          gridTemplateColumns: `${leftStripW}px ${Array.from({ length: totalColsToRender }, () => `${paperW}px`).join(' ')}`,
          columnGap: `${PAGE_GAP}px`,
          rowGap: `${PAGE_GAP}px`,
        }}
      >
        {/* Top-left corner square */}
        <div
          className="page-layout-corner"
          style={{ width: `${leftStripW}px`, height: `${topStripH}px` }}
          aria-hidden="true"
        >
          {showHeadings && <span className="page-layout-corner-triangle" />}
        </div>

        {/* Top column rulers + column letters */}
        {Array.from({ length: totalColsToRender }, (_, cPage) => {
          const isGhostCol = cPage >= colPageCount;
          const firstPageInCol = !isGhostCol ? pageMatrix.get(`0:${cPage}`) : undefined;
          const colGeom = !isGhostCol ? pageGeometries.get(`0:${cPage}`) : undefined;
          const ghostColCount = Math.max(1, Math.floor((pagination.contentWidthPx / pagination.scale) / defaultColW));

          return (
            <div
              key={`top-${cPage}`}
              className="page-layout-top-band"
              style={{ width: `${paperW}px`, height: `${topStripH}px` }}
            >
              <div className="page-layout-ruler-h" aria-hidden="true">
                {hTicks.map((t, idx) => (
                  <span
                    key={idx}
                    className={`page-layout-ruler-tick is-${t.kind}`}
                    style={{ left: `${t.posPx}px` }}
                  >
                    {t.label && <span className="page-layout-ruler-label">{t.label}</span>}
                  </span>
                ))}
              </div>
              {showHeadings && (
                <div className="page-layout-col-headers" style={{ height: `${COL_HEADER_HEIGHT}px` }}>
                  {!isGhostCol && firstPageInCol && colGeom ? (
                    colGeom.colLayout.indices.map(c => {
                      const leftPx = (colGeom.offsetX + colGeom.colLayout.offsets.get(c)! * colGeom.scale) * zoomScale;
                      const widthPx = colGeom.colLayout.sizes.get(c)! * colGeom.scale * zoomScale;
                      const isActiveCol = active.column === c;
                      return (
                        <span
                          key={c}
                          className={`page-layout-axis-label is-col${isActiveCol ? ' is-active' : ''}`}
                          style={{ left: `${leftPx}px`, width: `${widthPx}px` }}
                        >
                          {columnName(c)}
                        </span>
                      );
                    })
                  ) : (
                    Array.from({ length: Math.min(ghostColCount, 12) }, (_, idx) => {
                      const c = lastColEnd + idx;
                      const leftPx = (resolvedSetup.margins.left * ppi + idx * defaultColW * pagination.scale) * zoomScale;
                      const widthPx = defaultColW * pagination.scale * zoomScale;
                      if (leftPx + widthPx > paperW) return null;
                      return (
                        <span
                          key={c}
                          className="page-layout-axis-label is-col is-ghost"
                          style={{ left: `${leftPx}px`, width: `${widthPx}px` }}
                        >
                          {columnName(c)}
                        </span>
                      );
                    })
                  )}
                </div>
              )}
            </div>
          );
        })}

        {/* Page rows */}
        {Array.from({ length: totalRowsToRender }, (_, rPage) => {
          const isGhostRow = rPage >= rowPageCount;
          const firstPageInRow = !isGhostRow ? pageMatrix.get(`${rPage}:0`) : undefined;
          const rowGeom = !isGhostRow ? pageGeometries.get(`${rPage}:0`) : undefined;
          const ghostRowCount = Math.max(1, Math.floor((pagination.contentHeightPx / pagination.scale) / defaultRowH));

          return (
            <div key={`row-${rPage}`} className="page-layout-row-contents" style={{ display: 'contents' }}>
              {/* Left vertical ruler + row numbers */}
              <div
                className="page-layout-left-band"
                style={{ width: `${leftStripW}px`, height: `${paperH}px` }}
              >
                <div className="page-layout-ruler-v" aria-hidden="true">
                  {vTicks.map((t, idx) => (
                    <span
                      key={idx}
                      className={`page-layout-ruler-tick is-${t.kind}`}
                      style={{ top: `${t.posPx}px` }}
                    >
                      {t.label && <span className="page-layout-ruler-label">{t.label}</span>}
                    </span>
                  ))}
                </div>
                {showHeadings && (
                  <div className="page-layout-row-headers" style={{ width: `${ROW_HEADER_WIDTH}px` }}>
                    {!isGhostRow && firstPageInRow && rowGeom ? (
                      rowGeom.rowLayout.indices.map(r => {
                        const topPx = (rowGeom.offsetY + rowGeom.rowLayout.offsets.get(r)! * rowGeom.scale) * zoomScale;
                        const heightPx = rowGeom.rowLayout.sizes.get(r)! * rowGeom.scale * zoomScale;
                        const isActiveRow = active.row === r;
                        return (
                          <span
                            key={r}
                            className={`page-layout-axis-label is-row${isActiveRow ? ' is-active' : ''}`}
                            style={{ top: `${topPx}px`, height: `${heightPx}px` }}
                          >
                            {r}
                          </span>
                        );
                      })
                    ) : (
                      Array.from({ length: Math.min(ghostRowCount, 40) }, (_, idx) => {
                        const r = lastRowEnd + idx;
                        const topPx = (resolvedSetup.margins.top * ppi + idx * defaultRowH * pagination.scale) * zoomScale;
                        const heightPx = defaultRowH * pagination.scale * zoomScale;
                        if (topPx + heightPx > paperH) return null;
                        return (
                          <span
                            key={r}
                            className="page-layout-axis-label is-row is-ghost"
                            style={{ top: `${topPx}px`, height: `${heightPx}px` }}
                          >
                            {r}
                          </span>
                        );
                      })
                    )}
                  </div>
                )}
              </div>

              {/* Paper sheets in this row */}
              {Array.from({ length: totalColsToRender }, (_, cPage) => {
                const isGhost = isGhostRow || cPage >= colPageCount;
                const pageSpec = !isGhost ? pageMatrix.get(`${rPage}:${cPage}`) : undefined;
                const geom = !isGhost ? pageGeometries.get(`${rPage}:${cPage}`) : undefined;

                if (isGhost || !pageSpec || !geom) {
                  return (
                    <div
                      key={`sheet-${rPage}-${cPage}`}
                      className="page-layout-sheet is-ghost"
                      style={{ width: `${paperW}px`, height: `${paperH}px` }}
                      onClick={() => handleGhostClick(rPage, cPage)}
                      onContextMenu={e => handleGhostContextMenu(e, rPage, cPage)}
                    >
                      {renderHeaderFooterBand(undefined, 'header', '', '', '')}
                      <span className="page-layout-ghost-label">Click to add data</span>
                      {renderHeaderFooterBand(undefined, 'footer', '', '', '')}
                    </div>
                  );
                }

                const jobPage: PrintJobPage = {
                  sheet,
                  sheetIndex,
                  pageSpec,
                  pagination,
                  globalPageNumber: pageSpec.pageNumber,
                  totalPages: pagination.pages.length,
                  resolvedSetup: canvasResolvedSetup,
                };

                const hf = resolveHeaderFooterForPage(
                  resolvedSetup,
                  {
                    sheet,
                    globalPageNumber: pageSpec.pageNumber,
                    totalPages: pagination.pages.length,
                  },
                  fileName,
                  undefined,
                  userName,
                );

                // Active cell / selection overlay rectangle on this page
                const activeRowOff = geom.rowLayout.offsets.get(active.row);
                const activeColOff = geom.colLayout.offsets.get(active.column);
                const activeCellRect = activeRowOff !== undefined && activeColOff !== undefined
                  ? {
                      left: (geom.offsetX + activeColOff * geom.scale) * zoomScale,
                      top: (geom.offsetY + activeRowOff * geom.scale) * zoomScale,
                      width: geom.colLayout.sizes.get(active.column)! * geom.scale * zoomScale,
                      height: geom.rowLayout.sizes.get(active.row)! * geom.scale * zoomScale,
                    }
                  : undefined;
                const selRect = singleArea ? areaRectOnPage(singleArea, geom) : activeCellRect;
                const hasFillCorner = Boolean(
                  !headerFooterEdit &&
                  onFillHandleDrag &&
                  singleArea &&
                  geom.rowLayout.offsets.has(singleArea.bottom) &&
                  geom.colLayout.offsets.has(singleArea.right),
                );
                const fillPreviewRect = fillDragState && (
                  fillDragState.target.top !== fillDragState.source.top ||
                  fillDragState.target.bottom !== fillDragState.source.bottom ||
                  fillDragState.target.left !== fillDragState.source.left ||
                  fillDragState.target.right !== fillDragState.source.right
                )
                  ? areaRectOnPage(fillDragState.target, geom)
                  : undefined;

                return (
                  <div
                    key={`sheet-${rPage}-${cPage}`}
                    ref={el => {
                      if (el) paperMapRef.current.set(pageSpec.pageNumber, { el, pageSpec, geom });
                      else paperMapRef.current.delete(pageSpec.pageNumber);
                    }}
                    className="page-layout-sheet"
                    data-page-number={pageSpec.pageNumber}
                    style={{ width: `${paperW}px`, height: `${paperH}px` }}
                    onClick={e => handlePaperClick(e, pageSpec, geom)}
                    onContextMenu={e => handlePaperContextMenu(e, pageSpec, geom)}
                  >
                    <PageLayoutCanvas
                      jobPage={jobPage}
                      renderContext={renderContext}
                      displayWidth={paperW}
                      displayHeight={paperH}
                    />
                    {renderHeaderFooterBand(pageSpec.pageNumber, 'header', hf.headerLeft, hf.headerCenter, hf.headerRight)}
                    {renderHeaderFooterBand(pageSpec.pageNumber, 'footer', hf.footerLeft, hf.footerCenter, hf.footerRight)}
                    {fillPreviewRect && (
                      <div
                        className="page-layout-fill-preview"
                        style={{
                          left: `${fillPreviewRect.left}px`,
                          top: `${fillPreviewRect.top}px`,
                          width: `${fillPreviewRect.width}px`,
                          height: `${fillPreviewRect.height}px`,
                        }}
                        aria-hidden="true"
                      />
                    )}
                    {selRect && (
                      <div
                        className="page-layout-active-cell"
                        style={{
                          left: `${selRect.left}px`,
                          top: `${selRect.top}px`,
                          width: `${selRect.width}px`,
                          height: `${selRect.height}px`,
                        }}
                        aria-hidden="true"
                      />
                    )}
                    {hasFillCorner && selRect && singleArea && (
                      <div
                        className="page-layout-fill-handle"
                        data-testid="page-layout-fill-handle"
                        role="presentation"
                        title="Drag to fill (hold Ctrl to toggle copy/series)"
                        style={{
                          left: `${Math.round(selRect.left + selRect.width - 7)}px`,
                          top: `${Math.round(selRect.top + selRect.height - 7)}px`,
                        }}
                        onPointerDown={e => startFillHandleDrag(e, singleArea, pageSpec.pageNumber)}
                        onClick={e => e.stopPropagation()}
                      >
                        <span className="page-layout-fill-handle-box" aria-hidden="true" />
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          );
        })}
      </div>
      {fillDragState?.tooltip && (
        <div
          className="fill-handle-tooltip"
          role="status"
          aria-live="off"
          style={{
            left: `${Math.min(Math.max(8, fillDragState.tipX + 14), window.innerWidth - 160)}px`,
            top: `${Math.min(Math.max(8, fillDragState.tipY + 14), window.innerHeight - 32)}px`,
          }}
        >
          {fillDragState.tooltip}
        </div>
      )}
    </div>
  );
}
