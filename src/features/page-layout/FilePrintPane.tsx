import { useEffect, useMemo, useRef, useState, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import { resolveMeasurementUnit } from './measurement-unit';
import {
  formatMeasure,
  formatPaperDimensions,
  getPaperSizeSpec,
  marginPresets,
  matchingMarginPreset,
  paperSizes,
  resolvePageSetup,
  type MarginPresetId,
  type PageMargins,
  type PageOrientation,
  type PageScaleMode,
  type PaperSizeCode,
} from '../../core/page-setup';
import type { CellExtent, DocumentId, WorkbookDocument } from '../../core/workbook';
import { evaluateSheetConditionalFormats, type SheetConditionalFormatResult } from '../../calculation/conditional-format';
import { evaluateSheetSparklines, type SheetSparklineResult } from '../../calculation/sparkline';
import type { PageSetupDialogTab } from './PageLayoutRibbon';
import { PrintChartRasterizer } from './PrintChartRasterizer';
import {
  buildDrawingEffectImageDataUrl,
  buildPrintJobPages,
  filterAndCollatePrintPages,
  renderPrintPageToCanvas,
  renderPrintPageToDataUrl,
  type PrintRenderContext,
  type PrintScope,
} from './print-renderer';

export interface FilePrintPaneProps {
  readonly workbook: WorkbookDocument;
  readonly activeSheetId: DocumentId;
  readonly selection?: CellExtent | undefined;
  readonly fileName?: string | undefined;
  readonly userName?: string | undefined;
  readonly locale?: string | undefined;
  readonly rulerUnits?: import('../../core/page-setup').RulerUnitsPreference | undefined;
  readonly separator?: ',' | ';' | undefined;
  readonly conditionalFormatsBySheet?: ReadonlyMap<DocumentId, SheetConditionalFormatResult> | undefined;
  readonly inkHidden?: boolean | undefined;
  readonly showAllComments?: boolean | undefined;
  readonly sparklinesBySheet?: ReadonlyMap<DocumentId, SheetSparklineResult> | undefined;
  readonly onOrientation: (orientation: PageOrientation) => void;
  readonly onPaperSize: (paperSize: PaperSizeCode) => void;
  readonly onMargins: (margins: PageMargins) => void;
  readonly onScaleMode: (scaleMode: PageScaleMode) => void;
  readonly onOpenPageSetup: (tab: PageSetupDialogTab) => void;
}

type DropdownId = 'scope' | 'collate' | 'orientation' | 'paper' | 'margins' | 'scaling';
type ScalingPresetId = 'none' | 'fitSheet' | 'fitColumns' | 'fitRows' | 'custom';

function scalingPresetFrom(mode: PageScaleMode): ScalingPresetId {
  if (mode.kind === 'percent') return mode.percent === 100 ? 'none' : 'custom';
  if (mode.width === 1 && mode.height === 1) return 'fitSheet';
  if (mode.width === 1 && mode.height === 0) return 'fitColumns';
  if (mode.width === 0 && mode.height === 1) return 'fitRows';
  return 'custom';
}

function scalingModeFromPreset(preset: ScalingPresetId, fallback: PageScaleMode): PageScaleMode {
  switch (preset) {
    case 'none':
      return { kind: 'percent', percent: 100 };
    case 'fitSheet':
      return { kind: 'fitTo', width: 1, height: 1 };
    case 'fitColumns':
      return { kind: 'fitTo', width: 1, height: 0 };
    case 'fitRows':
      return { kind: 'fitTo', width: 0, height: 1 };
    default:
      return fallback;
  }
}

function formatInchesAsCm(inches: number): string {
  return `${(inches * 2.54).toFixed(2).replace('.', ',')} cm`;
}

function PrintIcon({ kind }: {
  readonly kind:
    | 'print'
    | 'scopeActive'
    | 'scopeWorkbook'
    | 'scopeSelection'
    | 'collated'
    | 'uncollated'
    | 'portrait'
    | 'landscape'
    | 'marginsNormal'
    | 'marginsWide'
    | 'marginsNarrow'
    | 'scaleNone'
    | 'scaleFitSheet'
    | 'scaleFitCols'
    | 'scaleFitRows'
    | 'showMargins'
    | 'zoomToPage';
}) {
  const stroke = 'currentColor';
  const blue = 'var(--ribbon-glyph-blue, #4ea1ff)';
  switch (kind) {
    case 'print':
      return (
        <svg width="26" height="26" viewBox="0 0 24 24" aria-hidden="true">
          <path d="M7 8 V3.5 H17 V8 M7 17 H4 V9.5 H20 V17 H17 M7 14 H17 V20.5 H7 Z" fill="none" stroke={stroke} strokeWidth="1.4" strokeLinejoin="round" />
          <path d="M9.5 17 H14.5" stroke={stroke} strokeWidth="1.3" strokeLinecap="round" />
        </svg>
      );
    case 'scopeActive':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="3" y="4" width="18" height="13" fill="none" stroke={stroke} strokeWidth="1.25" />
          <path d="M3 8.5 H21 M3 13 H21 M9 4 V17 M15 4 V17 M4 17 L6 20 H10 L12 17" fill="none" stroke={stroke} strokeWidth="1.15" />
        </svg>
      );
    case 'scopeWorkbook':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="3" y="4" width="18" height="13" fill="none" stroke={stroke} strokeWidth="1.25" />
          <path d="M3 8.5 H21 M3 13 H21 M9 4 V17 M15 4 V17" fill="none" stroke={stroke} strokeWidth="1.15" />
          <path d="M4 17 L5.5 20 H10.5 L11.5 17 M12.5 17 L13.5 20 H18.5 L20 17" fill={blue} stroke={blue} strokeWidth="0.6" />
        </svg>
      );
    case 'scopeSelection':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="3" y="4" width="18" height="13" fill="none" stroke={stroke} strokeWidth="1.25" />
          <rect x="3" y="8.5" width="12" height="4.5" fill={blue} />
          <path d="M3 8.5 H21 M3 13 H21 M9 4 V17 M15 4 V17 M4 17 L6 20 H10 L12 17" fill="none" stroke={stroke} strokeWidth="1.15" />
        </svg>
      );
    case 'collated':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="3" y="4" width="8.5" height="16" fill="none" stroke={stroke} strokeWidth="1.25" />
          <rect x="12.5" y="4" width="8.5" height="16" fill="none" stroke={stroke} strokeWidth="1.25" />
        </svg>
      );
    case 'uncollated':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="4" y="3" width="7" height="12" fill="none" stroke={stroke} strokeWidth="1.2" />
          <rect x="13" y="3" width="7" height="12" fill="none" stroke={stroke} strokeWidth="1.2" />
          <rect x="8.5" y="9" width="7" height="12" fill="var(--top-field, #242424)" stroke={stroke} strokeWidth="1.25" />
        </svg>
      );
    case 'portrait':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <path d="M6 2.5 H14 L18.5 7 V21.5 H6 Z M14 2.5 V7 H18.5" fill="none" stroke={stroke} strokeWidth="1.25" strokeLinejoin="round" />
        </svg>
      );
    case 'landscape':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <path d="M2.5 6.5 H17 L21.5 11 V18.5 H2.5 Z M17 6.5 V11 H21.5" fill="none" stroke={stroke} strokeWidth="1.25" strokeLinejoin="round" />
        </svg>
      );
    case 'marginsNormal':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="4.5" y="2.5" width="15" height="19" fill="none" stroke={stroke} strokeWidth="1.2" />
          <path d="M8 2.5 V21.5 M16 2.5 V21.5 M4.5 6.5 H19.5 M4.5 17.5 H19.5" stroke={blue} strokeWidth="1.15" />
        </svg>
      );
    case 'marginsWide':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="4.5" y="2.5" width="15" height="19" fill="none" stroke={stroke} strokeWidth="1.2" />
          <path d="M9.5 2.5 V21.5 M14.5 2.5 V21.5 M4.5 8 H19.5 M4.5 16 H19.5" stroke={blue} strokeWidth="1.15" />
        </svg>
      );
    case 'marginsNarrow':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="4.5" y="2.5" width="15" height="19" fill="none" stroke={stroke} strokeWidth="1.2" />
          <path d="M6.5 2.5 V21.5 M17.5 2.5 V21.5 M4.5 4.8 H19.5 M4.5 19.2 H19.5" stroke={blue} strokeWidth="1.15" />
        </svg>
      );
    case 'scaleNone':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <path d="M6 2.5 H14 L18 6.5 V14 H6 Z M14 2.5 V6.5 H18" fill="none" stroke={stroke} strokeWidth="1.2" strokeLinejoin="round" />
          <text x="12" y="21.5" textAnchor="middle" fill={blue} fontSize="9" fontWeight="700" fontFamily="Segoe UI, sans-serif">100</text>
        </svg>
      );
    case 'scaleFitSheet':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <path d="M7 5 H14 L17 8 V19 H7 Z M14 5 V8 H17" fill="none" stroke={stroke} strokeWidth="1.2" strokeLinejoin="round" />
          <path d="M3 6 V3 H6 M18 3 H21 V6 M21 18 V21 H18 M6 21 H3 V18" fill="none" stroke={blue} strokeWidth="1.35" strokeLinecap="round" />
        </svg>
      );
    case 'scaleFitCols':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="4.5" y="3" width="15" height="18" fill="none" stroke={stroke} strokeWidth="1.2" />
          <rect x="6.5" y="5" width="7" height="14" fill="none" stroke={blue} strokeWidth="1.2" />
          <path d="M8.8 5 V19 M11.2 5 V19" stroke={blue} strokeWidth="0.9" />
        </svg>
      );
    case 'scaleFitRows':
      return (
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="4.5" y="3" width="15" height="18" fill="none" stroke={stroke} strokeWidth="1.2" />
          <rect x="6.5" y="5" width="11" height="7" fill="none" stroke={blue} strokeWidth="1.2" />
          <path d="M6.5 7.5 H17.5 M6.5 9.8 H17.5" stroke={blue} strokeWidth="0.9" />
        </svg>
      );
    case 'showMargins':
      return (
        <svg width="16" height="16" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="4" y="3" width="16" height="18" fill="none" stroke={stroke} strokeWidth="1.4" />
          <path d="M8 3 V21 M16 3 V21 M4 7 H20 M4 17 H20" stroke={stroke} strokeWidth="1.15" strokeDasharray="2 1.5" />
        </svg>
      );
    case 'zoomToPage':
      return (
        <svg width="16" height="16" viewBox="0 0 24 24" aria-hidden="true">
          <rect x="5" y="4" width="14" height="16" fill="none" stroke={stroke} strokeWidth="1.4" />
          <path d="M2 8 V2 H8 M16 2 H22 V8 M22 16 V22 H16 M8 22 H2 V16" fill="none" stroke={stroke} strokeWidth="1.3" />
        </svg>
      );
  }
}

function SettingDropdown({
  id,
  openId,
  setOpenId,
  icon,
  title,
  subtitle,
  ariaLabel,
  children,
}: {
  readonly id: DropdownId;
  readonly openId: DropdownId | null;
  readonly setOpenId: (id: DropdownId | null) => void;
  readonly icon: ReactNode;
  readonly title: string;
  readonly subtitle?: string | undefined;
  readonly ariaLabel: string;
  readonly children: ReactNode;
}) {
  const isOpen = openId === id;
  return (
    <div className="print-setting-dropdown">
      <button
        type="button"
        className="print-setting-card"
        aria-label={ariaLabel}
        aria-haspopup="menu"
        aria-expanded={isOpen}
        onClick={() => setOpenId(isOpen ? null : id)}
      >
        <span className="print-setting-card-icon">{icon}</span>
        <span className="print-setting-card-text">
          <span className="print-setting-card-title">{title}</span>
          {subtitle && <span className="print-setting-card-sub">{subtitle}</span>}
        </span>
        <span className="print-setting-card-chevron" aria-hidden="true">▾</span>
      </button>
      {isOpen && (
        <div className="print-setting-menu" role="menu" aria-label={ariaLabel}>
          {children}
        </div>
      )}
    </div>
  );
}

export function FilePrintPane({
  workbook,
  activeSheetId,
  selection,
  fileName,
  userName,
  locale,
  rulerUnits,
  separator,
  conditionalFormatsBySheet,
  sparklinesBySheet,
  inkHidden,
  showAllComments,
  onOrientation,
  onPaperSize,
  onMargins,
  onScaleMode,
  onOpenPageSetup,
}: FilePrintPaneProps) {
  const paneRef = useRef<HTMLDivElement | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const previewPaneRef = useRef<HTMLDivElement | null>(null);
  const previewStageRef = useRef<HTMLDivElement | null>(null);
  const wheelAccumRef = useRef({ delta: 0, lastAt: 0 });

  const activeSheet = useMemo(
    () => workbook.sheets.find(s => s.id === activeSheetId) ?? workbook.sheets[0]!,
    [workbook.sheets, activeSheetId],
  );
  const resolved = useMemo(() => resolvePageSetup(activeSheet.pageSetup), [activeSheet.pageSetup]);
  const unit = resolveMeasurementUnit(rulerUnits, locale);
  const fmtMeasure = (inches: number) => formatMeasure(inches, unit, locale);

  const [scope, setScope] = useState<PrintScope>('activeSheet');
  const [ignorePrintArea, setIgnorePrintArea] = useState(false);
  const [copies, setCopies] = useState(1);
  const [collated, setCollated] = useState(true);
  const [fromPageRaw, setFromPageRaw] = useState('');
  const [toPageRaw, setToPageRaw] = useState('');
  const [pageIndex, setPageIndex] = useState(0);
  const [showMargins, setShowMargins] = useState(false);
  const [fitToView, setFitToView] = useState(true);
  const [openDropdown, setOpenDropdown] = useState<DropdownId | null>(null);
  const [mediaImages, setMediaImages] = useState<ReadonlyMap<DocumentId, HTMLImageElement>>(() => new Map());
  const [drawingImages, setDrawingImages] = useState<ReadonlyMap<DocumentId, { readonly img: HTMLImageElement; readonly pad: number }>>(() => new Map());
  const [chartImages, setChartImages] = useState<ReadonlyMap<DocumentId, HTMLImageElement>>(() => new Map());
  const [printing, setPrinting] = useState(false);

  useEffect(() => {
    const targets = (workbook.drawings ?? []).filter(
      (d): d is Extract<typeof d, { kind: 'shape' | 'picture' }> =>
        (d.kind === 'shape' || d.kind === 'picture') && !d.hidden,
    );
    const items = targets
      .map(d => ({ id: d.id, built: buildDrawingEffectImageDataUrl(d, mediaImages, workbook.media) }))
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
  }, [workbook.drawings, mediaImages, workbook.media]);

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
  const [printOutput, setPrintOutput] = useState<{
    readonly urls: readonly string[];
    readonly widthIn: number;
    readonly heightIn: number;
  } | null>(null);

  useEffect(() => {
    if (!openDropdown) return;
    function onPointerDown(e: MouseEvent) {
      if (!(e.target instanceof Node)) return;
      const openMenu = paneRef.current?.querySelector('.print-setting-dropdown:has(.print-setting-menu)');
      if (openMenu && !openMenu.contains(e.target)) {
        setOpenDropdown(null);
      }
    }
    function onKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape') {
        e.stopPropagation();
        setOpenDropdown(null);
      }
    }
    document.addEventListener('mousedown', onPointerDown);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('mousedown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [openDropdown]);

  const allPages = useMemo(
    () => buildPrintJobPages(workbook, activeSheetId, scope, {
      selection,
      ignorePrintArea,
    }),
    [workbook, activeSheetId, scope, selection, ignorePrintArea],
  );

  const safeIndex = Math.max(0, Math.min(pageIndex, Math.max(0, allPages.length - 1)));
  const currentPage = allPages[safeIndex];

  useEffect(() => {
    if (pageIndex !== safeIndex) setPageIndex(safeIndex);
  }, [pageIndex, safeIndex]);

  useEffect(() => {
    const pane = previewPaneRef.current;
    if (!pane) return;
    function onWheel(e: WheelEvent) {
      if (allPages.length <= 1 || e.ctrlKey || e.deltaY === 0 || Math.abs(e.deltaX) > Math.abs(e.deltaY)) {
        return;
      }
      if (!fitToView) {
        const stage = previewStageRef.current;
        if (stage && stage.scrollHeight > stage.clientHeight + 1) {
          if (e.deltaY > 0 && stage.scrollTop + stage.clientHeight < stage.scrollHeight - 1) return;
          if (e.deltaY < 0 && stage.scrollTop > 1) return;
        }
      }
      e.preventDefault();
      const normalized = e.deltaMode === 1 ? e.deltaY * 32 : e.deltaMode === 2 ? e.deltaY * 240 : e.deltaY;
      const now = performance.now();
      const acc = wheelAccumRef.current;
      if (now - acc.lastAt > 250 || (acc.delta !== 0 && Math.sign(acc.delta) !== Math.sign(normalized))) {
        acc.delta = 0;
      }
      acc.delta += normalized;
      acc.lastAt = now;
      if (Math.abs(acc.delta) >= 50) {
        const step = acc.delta > 0 ? 1 : -1;
        acc.delta = 0;
        setPageIndex(i => Math.max(0, Math.min(allPages.length - 1, i + step)));
        if (!fitToView && previewStageRef.current) {
          previewStageRef.current.scrollTop = 0;
        }
      }
    }
    pane.addEventListener('wheel', onWheel, { passive: false });
    return () => pane.removeEventListener('wheel', onWheel);
  }, [allPages.length, fitToView]);

  const renderContext = useMemo<PrintRenderContext>(
    () => ({
      workbook,
      fileName,
      userName,
      separator,
      showMargins,
      ...(inkHidden ? { hideInk: true } : {}),
      ...(showAllComments ? { showAllComments: true } : {}),
      conditionalFormatsBySheet: evaluatedConditionalFormats,
      sparklinesBySheet: evaluatedSparklines,
      mediaImages,
      drawingImages,
      chartImages,
    }),
    [workbook, fileName, userName, separator, showMargins, inkHidden, showAllComments, evaluatedConditionalFormats, evaluatedSparklines, mediaImages, drawingImages, chartImages],
  );

  const exportRenderContext = useMemo<PrintRenderContext>(
    () => ({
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
    }),
    [workbook, fileName, userName, separator, inkHidden, showAllComments, evaluatedConditionalFormats, evaluatedSparklines, mediaImages, drawingImages, chartImages],
  );

  useEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas || !currentPage) return;
    renderPrintPageToCanvas(canvas, currentPage, renderContext);
  }, [currentPage, renderContext]);

  useEffect(() => {
    if (!printOutput) return;
    const styleEl = document.createElement('style');
    styleEl.id = 'el-print-page-style';
    styleEl.textContent = `@media print { @page { size: ${printOutput.widthIn}in ${printOutput.heightIn}in; margin: 0; } }`;
    document.head.appendChild(styleEl);

    let cleaned = false;
    const cleanup = () => {
      if (cleaned) return;
      cleaned = true;
      styleEl.remove();
      setPrintOutput(null);
      setPrinting(false);
    };
    window.addEventListener('afterprint', cleanup, { once: true });

    const imgs = Array.from(document.querySelectorAll<HTMLImageElement>('.print-output-root img'));
    Promise.all(imgs.map(img => (img.complete ? Promise.resolve() : img.decode().catch(() => {}))))
      .then(() => {
        window.print();
        setTimeout(() => {
          if (!cleaned) {
            window.removeEventListener('afterprint', cleanup);
          }
        }, 0);
      });

    return () => {
      window.removeEventListener('afterprint', cleanup);
      styleEl.remove();
    };
  }, [printOutput]);

  function handlePrint() {
    if (allPages.length === 0 || printing) return;
    const parsedFrom = fromPageRaw.trim() ? Number.parseInt(fromPageRaw, 10) : undefined;
    const parsedTo = toPageRaw.trim() ? Number.parseInt(toPageRaw, 10) : undefined;
    const pagesToPrint = filterAndCollatePrintPages(allPages, {
      fromPage: Number.isFinite(parsedFrom) ? parsedFrom : undefined,
      toPage: Number.isFinite(parsedTo) ? parsedTo : undefined,
      copies,
      collated,
    });
    if (pagesToPrint.length === 0) return;
    setPrinting(true);
    const dpi = resolved.printQualityDpi;
    const printDpr = dpi >= 1200 ? 3 : dpi >= 600 ? 2.5 : dpi >= 300 ? 2 : 1.5;
    const urls = pagesToPrint.map(p => renderPrintPageToDataUrl(p, exportRenderContext, printDpr));
    const spec = getPaperSizeSpec(resolved.paperSize);
    const widthIn = resolved.orientation === 'landscape' ? spec.heightInches : spec.widthInches;
    const heightIn = resolved.orientation === 'landscape' ? spec.widthInches : spec.heightInches;
    setPrintOutput({ urls, widthIn, heightIn });
  }

  const activeMarginPreset: MarginPresetId | 'custom' = matchingMarginPreset(resolved.margins) ?? 'custom';
  const activeMarginSpec = marginPresets.find(m => m.id === activeMarginPreset);
  const activePaperSpec = getPaperSizeSpec(resolved.paperSize);
  const activeScalingPreset = scalingPresetFrom(resolved.scaleMode);

  const scopeMeta =
    scope === 'entireWorkbook'
      ? { title: 'Print Entire Workbook', sub: 'Print the entire workbook', icon: 'scopeWorkbook' as const }
      : scope === 'selection'
        ? { title: 'Print Selection', sub: 'Only print the current selection', icon: 'scopeSelection' as const }
        : { title: 'Print Active Sheets', sub: 'Only print the active sheets', icon: 'scopeActive' as const };

  const scalingMeta =
    activeScalingPreset === 'fitSheet'
      ? { title: 'Fit Sheet on One Page', sub: 'Shrink the printout so that it fits on one page', icon: 'scaleFitSheet' as const }
      : activeScalingPreset === 'fitColumns'
        ? { title: 'Fit All Columns on One Page', sub: 'Shrink the printout so that it is one page wide', icon: 'scaleFitCols' as const }
        : activeScalingPreset === 'fitRows'
          ? { title: 'Fit All Rows on One Page', sub: 'Shrink the printout so that it is one page high', icon: 'scaleFitRows' as const }
          : activeScalingPreset === 'custom'
            ? {
                title: resolved.scaleMode.kind === 'percent' ? `Custom Scaling (${resolved.scaleMode.percent}%)` : `Fit to ${resolved.scaleMode.width}×${resolved.scaleMode.height}`,
                sub: 'Custom page scaling options',
                icon: 'scaleNone' as const,
              }
            : { title: 'No Scaling', sub: 'Print sheets at their actual size', icon: 'scaleNone' as const };

  const marginSummary = `Top: ${fmtMeasure(resolved.margins.top)} Bottom: ${fmtMeasure(resolved.margins.bottom)}`;

  return (
    <section className="file-print-page" aria-label="Print" ref={paneRef}>
      <PrintChartRasterizer
        workbook={workbook}
        sheetId={scope === 'entireWorkbook' ? undefined : activeSheetId}
        onChartImages={setChartImages}
      />
      <div className="file-print-settings">
        <h1>Print</h1>

        <div className="file-print-top-row">
          <button
            type="button"
            className="file-print-primary-btn"
            disabled={printing || allPages.length === 0}
            onClick={handlePrint}
          >
            <PrintIcon kind="print" />
            <span>Print</span>
          </button>
          <label className="file-print-copies">
            <span>Copies:</span>
            <input
              type="number"
              min={1}
              max={99}
              aria-label="Copies"
              value={copies}
              onChange={e => {
                const v = Number.parseInt(e.currentTarget.value, 10);
                setCopies(Number.isFinite(v) ? Math.max(1, Math.min(99, v)) : 1);
              }}
            />
          </label>
        </div>

        <h2 className="file-print-section-heading">Settings</h2>

        <div className="file-print-cards">
          <SettingDropdown
            id="scope"
            openId={openDropdown}
            setOpenId={setOpenDropdown}
            ariaLabel="Print scope"
            icon={<PrintIcon kind={scopeMeta.icon} />}
            title={scopeMeta.title}
            subtitle={scopeMeta.sub}
          >
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (scope === 'activeSheet' ? ' is-active' : '')}
              onClick={() => { setScope('activeSheet'); setPageIndex(0); setOpenDropdown(null); }}
            >
              <PrintIcon kind="scopeActive" />
              <span className="print-setting-option-text">
                <strong>Print Active Sheets</strong>
                <span>Only print the active sheets</span>
              </span>
            </button>
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (scope === 'entireWorkbook' ? ' is-active' : '')}
              onClick={() => { setScope('entireWorkbook'); setPageIndex(0); setOpenDropdown(null); }}
            >
              <PrintIcon kind="scopeWorkbook" />
              <span className="print-setting-option-text">
                <strong>Print Entire Workbook</strong>
                <span>Print the entire workbook</span>
              </span>
            </button>
            <button
              type="button"
              role="menuitem"
              disabled={!selection}
              className={'print-setting-option' + (scope === 'selection' ? ' is-active' : '')}
              onClick={() => { setScope('selection'); setPageIndex(0); setOpenDropdown(null); }}
            >
              <PrintIcon kind="scopeSelection" />
              <span className="print-setting-option-text">
                <strong>Print Selection</strong>
                <span>Only print the current selection</span>
              </span>
            </button>
            <div className="print-setting-divider" />
            <button
              type="button"
              role="menuitemcheckbox"
              aria-checked={ignorePrintArea}
              className={'print-setting-option print-setting-option-compact' + (ignorePrintArea ? ' is-active' : '')}
              onClick={() => { setIgnorePrintArea(v => !v); setPageIndex(0); setOpenDropdown(null); }}
            >
              <span className="print-setting-check-mark" aria-hidden="true">{ignorePrintArea ? '✓' : ''}</span>
              <span>Ignore Print Area</span>
            </button>
          </SettingDropdown>

          <div className="file-print-pages-row">
            <label htmlFor="file-print-from">Pages:</label>
            <input
              id="file-print-from"
              type="number"
              min={1}
              max={Math.max(1, allPages.length)}
              aria-label="Pages from"
              value={fromPageRaw}
              onChange={e => setFromPageRaw(e.currentTarget.value)}
            />
            <span>to</span>
            <input
              id="file-print-to"
              type="number"
              min={1}
              max={Math.max(1, allPages.length)}
              aria-label="Pages to"
              value={toPageRaw}
              onChange={e => setToPageRaw(e.currentTarget.value)}
            />
          </div>

          <SettingDropdown
            id="collate"
            openId={openDropdown}
            setOpenId={setOpenDropdown}
            ariaLabel="Collation"
            icon={<PrintIcon kind={collated ? 'collated' : 'uncollated'} />}
            title={collated ? 'Collated' : 'Uncollated'}
            subtitle={collated ? '1,2,3   1,2,3   1,2,3' : '1,1,1   2,2,2   3,3,3'}
          >
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (collated ? ' is-active' : '')}
              onClick={() => { setCollated(true); setOpenDropdown(null); }}
            >
              <PrintIcon kind="collated" />
              <span className="print-setting-option-text">
                <strong>Collated</strong>
                <span>1,2,3   1,2,3   1,2,3</span>
              </span>
            </button>
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (!collated ? ' is-active' : '')}
              onClick={() => { setCollated(false); setOpenDropdown(null); }}
            >
              <PrintIcon kind="uncollated" />
              <span className="print-setting-option-text">
                <strong>Uncollated</strong>
                <span>1,1,1   2,2,2   3,3,3</span>
              </span>
            </button>
          </SettingDropdown>

          <SettingDropdown
            id="orientation"
            openId={openDropdown}
            setOpenId={setOpenDropdown}
            ariaLabel="Orientation"
            icon={<PrintIcon kind={resolved.orientation === 'landscape' ? 'landscape' : 'portrait'} />}
            title={resolved.orientation === 'landscape' ? 'Landscape Orientation' : 'Portrait Orientation'}
          >
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (resolved.orientation === 'portrait' ? ' is-active' : '')}
              onClick={() => { onOrientation('portrait'); setPageIndex(0); setOpenDropdown(null); }}
            >
              <PrintIcon kind="portrait" />
              <span className="print-setting-option-text">
                <strong>Portrait Orientation</strong>
              </span>
            </button>
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (resolved.orientation === 'landscape' ? ' is-active' : '')}
              onClick={() => { onOrientation('landscape'); setPageIndex(0); setOpenDropdown(null); }}
            >
              <PrintIcon kind="landscape" />
              <span className="print-setting-option-text">
                <strong>Landscape Orientation</strong>
              </span>
            </button>
          </SettingDropdown>

          <SettingDropdown
            id="paper"
            openId={openDropdown}
            setOpenId={setOpenDropdown}
            ariaLabel="Paper Size"
            icon={<PrintIcon kind="portrait" />}
            title={activePaperSpec.label}
            subtitle={formatPaperDimensions(activePaperSpec, unit, locale)}
          >
            {paperSizes.map(p => (
              <button
                key={p.code}
                type="button"
                role="menuitem"
                className={'print-setting-option print-setting-option-compact' + (resolved.paperSize === p.code ? ' is-active' : '')}
                onClick={() => { onPaperSize(p.code); setPageIndex(0); setOpenDropdown(null); }}
              >
                <span className="print-setting-option-text">
                  <strong>{p.label}</strong>
                  <span>{formatPaperDimensions(p, unit, locale)}</span>
                </span>
              </button>
            ))}
          </SettingDropdown>

          <SettingDropdown
            id="margins"
            openId={openDropdown}
            setOpenId={setOpenDropdown}
            ariaLabel="Margins"
            icon={<PrintIcon kind={activeMarginPreset === 'wide' ? 'marginsWide' : activeMarginPreset === 'narrow' ? 'marginsNarrow' : 'marginsNormal'} />}
            title={activeMarginSpec ? `${activeMarginSpec.label} Margins` : 'Custom Margins'}
            subtitle={marginSummary}
          >
            {marginPresets.map(m => (
              <button
                key={m.id}
                type="button"
                role="menuitem"
                className={'print-setting-option' + (activeMarginPreset === m.id ? ' is-active' : '')}
                onClick={() => { onMargins(m.margins); setPageIndex(0); setOpenDropdown(null); }}
              >
                <PrintIcon kind={m.id === 'wide' ? 'marginsWide' : m.id === 'narrow' ? 'marginsNarrow' : 'marginsNormal'} />
                <span className="print-setting-option-text">
                  <strong>{m.label}</strong>
                  <span className="print-margin-grid">
                    <span>Top: {fmtMeasure(m.margins.top)}</span>
                    <span>Bottom: {fmtMeasure(m.margins.bottom)}</span>
                    <span>Left: {fmtMeasure(m.margins.left)}</span>
                    <span>Right: {fmtMeasure(m.margins.right)}</span>
                    <span>Header: {fmtMeasure(m.margins.header)}</span>
                    <span>Footer: {fmtMeasure(m.margins.footer)}</span>
                  </span>
                </span>
              </button>
            ))}
            <div className="print-setting-divider" />
            <button
              type="button"
              role="menuitem"
              className="print-setting-option print-setting-option-compact"
              onClick={() => { setOpenDropdown(null); onOpenPageSetup('Margins'); }}
            >
              <span>Custom Margins...</span>
            </button>
          </SettingDropdown>

          <SettingDropdown
            id="scaling"
            openId={openDropdown}
            setOpenId={setOpenDropdown}
            ariaLabel="Scaling"
            icon={<PrintIcon kind={scalingMeta.icon} />}
            title={scalingMeta.title}
            subtitle={scalingMeta.sub}
          >
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (activeScalingPreset === 'none' ? ' is-active' : '')}
              onClick={() => { onScaleMode(scalingModeFromPreset('none', resolved.scaleMode)); setPageIndex(0); setOpenDropdown(null); }}
            >
              <PrintIcon kind="scaleNone" />
              <span className="print-setting-option-text">
                <strong>No Scaling</strong>
                <span>Print sheets at their actual size</span>
              </span>
            </button>
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (activeScalingPreset === 'fitSheet' ? ' is-active' : '')}
              onClick={() => { onScaleMode(scalingModeFromPreset('fitSheet', resolved.scaleMode)); setPageIndex(0); setOpenDropdown(null); }}
            >
              <PrintIcon kind="scaleFitSheet" />
              <span className="print-setting-option-text">
                <strong>Fit Sheet on One Page</strong>
                <span>Shrink the printout so that it fits on one page</span>
              </span>
            </button>
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (activeScalingPreset === 'fitColumns' ? ' is-active' : '')}
              onClick={() => { onScaleMode(scalingModeFromPreset('fitColumns', resolved.scaleMode)); setPageIndex(0); setOpenDropdown(null); }}
            >
              <PrintIcon kind="scaleFitCols" />
              <span className="print-setting-option-text">
                <strong>Fit All Columns on One Page</strong>
                <span>Shrink the printout so that it is one page wide</span>
              </span>
            </button>
            <button
              type="button"
              role="menuitem"
              className={'print-setting-option' + (activeScalingPreset === 'fitRows' ? ' is-active' : '')}
              onClick={() => { onScaleMode(scalingModeFromPreset('fitRows', resolved.scaleMode)); setPageIndex(0); setOpenDropdown(null); }}
            >
              <PrintIcon kind="scaleFitRows" />
              <span className="print-setting-option-text">
                <strong>Fit All Rows on One Page</strong>
                <span>Shrink the printout so that it is one page high</span>
              </span>
            </button>
            <div className="print-setting-divider" />
            <button
              type="button"
              role="menuitem"
              className="print-setting-option print-setting-option-compact"
              onClick={() => { setOpenDropdown(null); onOpenPageSetup('Page'); }}
            >
              <span>Custom Scaling Options...</span>
            </button>
          </SettingDropdown>
        </div>

        <div className="file-print-setup-link-row">
          <button
            type="button"
            className="file-print-link-btn"
            onClick={() => onOpenPageSetup('Page')}
          >
            Page Setup
          </button>
        </div>
      </div>

      <div className="file-print-preview-pane" aria-label="Print preview" ref={previewPaneRef}>
        <div className={'file-print-preview-stage' + (fitToView ? ' is-fit' : '')} ref={previewStageRef}>
          <canvas
            ref={canvasRef}
            className="print-preview-paper"
            aria-label={`Page ${allPages.length === 0 ? 0 : safeIndex + 1} of ${allPages.length}`}
          />
        </div>
        <div className="file-print-preview-footer">
          <div className="file-print-pager">
            <button
              type="button"
              aria-label="Previous page"
              disabled={safeIndex <= 0}
              onClick={() => setPageIndex(i => Math.max(0, i - 1))}
            >
              ◀
            </button>
            <input
              type="number"
              className="file-print-page-input"
              aria-label="Current page"
              min={1}
              max={Math.max(1, allPages.length)}
              value={allPages.length === 0 ? 0 : safeIndex + 1}
              onChange={e => {
                const v = Number.parseInt(e.currentTarget.value, 10);
                if (Number.isFinite(v) && v >= 1 && v <= allPages.length) {
                  setPageIndex(v - 1);
                }
              }}
            />
            <span className="print-preview-page-count" aria-live="polite">
              of {allPages.length}
            </span>
            <button
              type="button"
              aria-label="Next page"
              disabled={safeIndex >= allPages.length - 1}
              onClick={() => setPageIndex(i => Math.min(allPages.length - 1, i + 1))}
            >
              ▶
            </button>
          </div>
          <div className="file-print-preview-tools">
            <button
              type="button"
              className="file-print-tool-btn"
              aria-label="Show Margins"
              title="Show Margins"
              aria-pressed={showMargins}
              onClick={() => setShowMargins(v => !v)}
            >
              <PrintIcon kind="showMargins" />
            </button>
            <button
              type="button"
              className="file-print-tool-btn"
              aria-label="Zoom to Page"
              title="Zoom to Page"
              aria-pressed={fitToView}
              onClick={() => setFitToView(v => !v)}
            >
              <PrintIcon kind="zoomToPage" />
            </button>
          </div>
        </div>
      </div>

      {printOutput &&
        createPortal(
          <div className="print-output-root" aria-hidden="true">
            {printOutput.urls.map((url, idx) => (
              <div key={idx} className="print-page-sheet">
                <img src={url} alt="" />
              </div>
            ))}
          </div>,
          document.body,
        )}
    </section>
  );
}
