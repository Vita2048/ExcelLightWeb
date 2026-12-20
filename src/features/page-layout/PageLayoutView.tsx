import { useEffect, useMemo, useRef, useState, type MouseEvent } from 'react';
import {
  computeSheetPagination,
  pageSetupLimits,
  resolvePageSetup,
  type PrintPageSpec,
  type ResolvedSheetPageSetup,
  type SheetPagination,
} from '../../core/page-setup';
import type { Coordinate, DocumentId, SheetDocument, WorkbookDocument } from '../../core/workbook';
import { evaluateSheetConditionalFormats, type SheetConditionalFormatResult } from '../../calculation/conditional-format';
import { evaluateSheetSparklines, type SheetSparklineResult } from '../../calculation/sparkline';
import { columnName } from '../../grid/grid-geometry';
import type { GridSelection } from '../../grid/grid-selection';
import { detectMeasurementUnit } from './measurement-unit';
import {
  buildPageAxisIndices,
  buildShapeEffectSvgDataUrl,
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

export interface PageLayoutViewProps {
  readonly workbook: WorkbookDocument;
  readonly sheet: SheetDocument;
  readonly selection: GridSelection;
  readonly view: PageLayoutViewOptions;
  readonly fileName?: string | undefined;
  readonly locale?: string | undefined;
  readonly separator?: ',' | ';' | undefined;
  readonly conditionalFormatsBySheet?: ReadonlyMap<DocumentId, SheetConditionalFormatResult> | undefined;
  readonly sparklinesBySheet?: ReadonlyMap<DocumentId, SheetSparklineResult> | undefined;
  readonly onSelectCell: (coord: Coordinate) => void;
  readonly onOpenHeaderFooter: () => void;
  readonly onFocusGrid: () => void;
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

function buildRulerTicks(lengthPx: number, unit: 'in' | 'cm', zoomScale: number): readonly RulerTick[] {
  const ppi = pageSetupLimits.pixelsPerInch;
  const pxPerUnit = (unit === 'cm' ? ppi / 2.54 : ppi) * zoomScale;
  if (pxPerUnit <= 0) return [];
  const stepUnit = unit === 'cm' ? 0.5 : 0.25;
  const majorEvery = unit === 'cm' ? 2 : 1;
  const midEvery = unit === 'cm' ? 1 : 0.5;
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
  workbook,
  sheet,
  selection,
  view,
  fileName,
  locale,
  separator,
  conditionalFormatsBySheet,
  sparklinesBySheet,
  onSelectCell,
  onOpenHeaderFooter,
  onFocusGrid,
}: PageLayoutViewProps) {
  const [mediaImages, setMediaImages] = useState<ReadonlyMap<DocumentId, HTMLImageElement>>(() => new Map());
  const [drawingImages, setDrawingImages] = useState<ReadonlyMap<DocumentId, { readonly img: HTMLImageElement; readonly pad: number }>>(() => new Map());

  useEffect(() => {
    const shapes = (workbook.drawings ?? []).filter(
      (d): d is Extract<typeof d, { kind: 'shape' }> => d.kind === 'shape' && !d.hidden,
    );
    const items = shapes
      .map(shape => ({ id: shape.id, built: buildShapeEffectSvgDataUrl(shape) }))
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
  }, [workbook.drawings]);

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

  const unit = useMemo(() => detectMeasurementUnit(locale), [locale]);
  const pagination = useMemo(() => computeSheetPagination(sheet, { workbook }), [sheet, workbook]);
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
    separator,
    showMargins: false,
    conditionalFormatsBySheet: evaluatedConditionalFormats,
    sparklinesBySheet: evaluatedSparklines,
    mediaImages,
    drawingImages,
  }), [workbook, fileName, separator, evaluatedConditionalFormats, evaluatedSparklines, mediaImages, drawingImages]);

  const pageMatrix = useMemo(() => {
    const byKey = new Map<string, PrintPageSpec>();
    for (const p of pagination.pages) {
      byKey.set(`${p.rowPageIndex}:${p.colPageIndex}`, p);
    }
    return byKey;
  }, [pagination.pages]);

  const pageGeometries = useMemo(() => {
    const map = new Map<string, PageGeometry>();
    for (const p of pagination.pages) {
      map.set(
        `${p.rowPageIndex}:${p.colPageIndex}`,
        computePageGeometry(sheet, p, pagination, resolvedSetup, hiddenRows, hiddenCols),
      );
    }
    return map;
  }, [sheet, pagination, resolvedSetup, hiddenRows, hiddenCols]);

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

  const lastColEnd = pagination.printableArea.column + pagination.printableArea.columns;
  const lastRowEnd = pagination.printableArea.row + pagination.printableArea.rows;

  const handlePaperClick = (
    e: MouseEvent<HTMLDivElement>,
    pageSpec: PrintPageSpec,
    geom: PageGeometry,
  ) => {
    // Ignore clicks on header/footer interactive buttons
    if ((e.target as HTMLElement).closest('.page-layout-hf-zone')) return;
    const rect = e.currentTarget.getBoundingClientRect();
    const xPaper = (e.clientX - rect.left) / zoomScale;
    const yPaper = (e.clientY - rect.top) / zoomScale;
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

    onSelectCell({ row: clickedRow, column: clickedCol });
    onFocusGrid();
  };

  const handleGhostClick = (rPage: number, cPage: number) => {
    const colStart = cPage < colPageCount
      ? (pageMatrix.get(`0:${cPage}`)?.extent.column ?? pagination.printableArea.column)
      : lastColEnd;
    const rowStart = rPage < rowPageCount
      ? (pageMatrix.get(`${rPage}:0`)?.extent.row ?? pagination.printableArea.row)
      : lastRowEnd;
    onSelectCell({ row: Math.max(0, rowStart), column: Math.max(0, colStart) });
    onFocusGrid();
  };

  const renderHeaderFooterBand = (
    kind: 'header' | 'footer',
    left: string,
    center: string,
    right: string,
  ) => {
    const hasContent = !!(left || center || right);
    const placeholder = kind === 'header' ? 'Add header' : 'Add footer';
    const bandStyle = kind === 'header'
      ? { top: `${headerTopPx}px`, height: `${Math.max(18, marginTopPx - headerTopPx)}px` }
      : { bottom: `${footerBottomPx}px`, height: `${Math.max(18, marginBottomPx - footerBottomPx)}px` };

    return (
      <button
        type="button"
        className={`page-layout-hf-zone ${kind === 'header' ? 'is-header' : 'is-footer'}${hasContent ? ' has-content' : ''}`}
        style={{
          ...bandStyle,
          left: `${resolvedSetup.margins.left * ppi * zoomScale}px`,
          right: `${resolvedSetup.margins.right * ppi * zoomScale}px`,
        }}
        title={`Click to edit ${kind} in Page Setup`}
        onClick={e => {
          e.stopPropagation();
          onOpenHeaderFooter();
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
  const totalColsToRender = colPageCount + 1; // +1 ghost column
  const totalRowsToRender = rowPageCount + 1; // +1 ghost row

  return (
    <div
      className="page-layout-view"
      aria-label="Page Layout View"
      data-unit={unit}
      onMouseDown={e => {
        // Keep focus on worksheet grid when clicking dark gutter workspace
        if ((e.target as HTMLElement).closest('.page-layout-hf-zone')) return;
        e.preventDefault();
        onFocusGrid();
      }}
    >
      <div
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
                            {r + 1}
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
                            {r + 1}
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
                    >
                      {renderHeaderFooterBand('header', '', '', '')}
                      <span className="page-layout-ghost-label">Click to add data</span>
                      {renderHeaderFooterBand('footer', '', '', '')}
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
                );

                // Active cell overlay rectangle on this page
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

                return (
                  <div
                    key={`sheet-${rPage}-${cPage}`}
                    className="page-layout-sheet"
                    data-page-number={pageSpec.pageNumber}
                    style={{ width: `${paperW}px`, height: `${paperH}px` }}
                    onClick={e => handlePaperClick(e, pageSpec, geom)}
                  >
                    <PageLayoutCanvas
                      jobPage={jobPage}
                      renderContext={renderContext}
                      displayWidth={paperW}
                      displayHeight={paperH}
                    />
                    {renderHeaderFooterBand('header', hf.headerLeft, hf.headerCenter, hf.headerRight)}
                    {renderHeaderFooterBand('footer', hf.footerLeft, hf.footerCenter, hf.footerRight)}
                    {activeCellRect && (
                      <div
                        className="page-layout-active-cell"
                        style={{
                          left: `${activeCellRect.left}px`,
                          top: `${activeCellRect.top}px`,
                          width: `${activeCellRect.width}px`,
                          height: `${activeCellRect.height}px`,
                        }}
                        aria-hidden="true"
                      />
                    )}
                  </div>
                );
              })}
            </div>
          );
        })}
      </div>
    </div>
  );
}
