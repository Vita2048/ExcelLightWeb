import {
  forwardRef,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
  type KeyboardEvent,
  type MouseEvent as ReactMouseEvent,
} from 'react';
import { createPortal } from 'react-dom';
import type { ChartDocument } from '../../core/chart';
import type { DocumentId, SheetDocument, WorkbookDocument } from '../../core/workbook';
import type { ChartUpdatePatch } from '../../application/chart-commands';
import { resolveChartData } from '../../charts/chart-data';
import { ChartCanvas } from './ChartCanvas';
import { ChartQuickButtons } from './ChartQuickButtons';
import type { ChartSelectedElement } from './chart-chrome';
import type { HorizontalScrollMetrics } from '../../grid/Worksheet';

export interface ChartSheetViewHandle {
  focus(): void;
  scrollHorizontalTo(x: number): void;
  scrollHorizontalBy(dx: number): void;
}

export interface ChartSheetViewProps {
  readonly document: WorkbookDocument;
  readonly sheet: SheetDocument;
  readonly chart?: ChartDocument | undefined;
  readonly zoom: number;
  readonly selectedElement?: ChartSelectedElement | undefined;
  readonly onSelectElement: (el: ChartSelectedElement) => void;
  readonly onUpdateChart: (chartId: DocumentId, patch: ChartUpdatePatch) => void;
  readonly onOpenSelectData: (chartId: DocumentId) => void;
  readonly onOpenChangeChartType: (chartId: DocumentId) => void;
  readonly onOpenMoveChart: (chartId: DocumentId) => void;
  readonly onOpenFormatChartPane: (chartId: DocumentId, el?: ChartSelectedElement) => void;
  readonly onCopyChart?: ((chartId: DocumentId) => void) | undefined;
  readonly onResetChartToStyle?: ((chartId: DocumentId) => void) | undefined;
  readonly onAdjacentSheet: (delta: -1 | 1) => void;
  readonly onHorizontalScrollChange?: ((metrics: HorizontalScrollMetrics) => void) | undefined;
}

interface ContextMenuState {
  readonly x: number;
  readonly y: number;
}

export const ChartSheetView = forwardRef<ChartSheetViewHandle, ChartSheetViewProps>(
  function ChartSheetView(
    {
      document: doc,
      sheet,
      chart,
      zoom,
      selectedElement,
      onSelectElement,
      onUpdateChart,
      onOpenSelectData,
      onOpenChangeChartType,
      onOpenMoveChart,
      onOpenFormatChartPane,
      onCopyChart,
      onResetChartToStyle,
      onAdjacentSheet,
      onHorizontalScrollChange,
    },
    ref,
  ) {
    const containerRef = useRef<HTMLDivElement>(null);
    const [viewport, setViewport] = useState<{ width: number; height: number }>({ width: 960, height: 600 });
    const [editingTitle, setEditingTitle] = useState(false);
    const [titleDraft, setTitleDraft] = useState('');
    const [contextMenu, setContextMenu] = useState<ContextMenuState | undefined>(undefined);

    const emitScrollMetrics = (el: HTMLDivElement | null) => {
      if (!el || !onHorizontalScrollChange) return;
      const maxScrollLeft = Math.max(0, el.scrollWidth - el.clientWidth);
      onHorizontalScrollChange({
        scrollLeft: el.scrollLeft,
        scrollWidth: el.scrollWidth,
        clientWidth: el.clientWidth,
        maxScrollLeft,
      });
    };

    useImperativeHandle(ref, () => ({
      focus() {
        containerRef.current?.focus({ preventScroll: true });
      },
      scrollHorizontalTo(x: number) {
        const el = containerRef.current;
        if (!el) return;
        el.scrollLeft = Math.max(0, Math.min(Math.max(0, el.scrollWidth - el.clientWidth), x));
        emitScrollMetrics(el);
      },
      scrollHorizontalBy(dx: number) {
        const el = containerRef.current;
        if (!el) return;
        el.scrollLeft = Math.max(0, Math.min(Math.max(0, el.scrollWidth - el.clientWidth), el.scrollLeft + dx));
        emitScrollMetrics(el);
      },
    }));

    useEffect(() => {
      const el = containerRef.current;
      if (!el) return;
      const measure = () => {
        const rect = el.getBoundingClientRect();
        if (rect.width > 0 && rect.height > 0) {
          setViewport({ width: rect.width, height: rect.height });
        }
      };
      measure();
      const observer = new ResizeObserver(measure);
      observer.observe(el);
      return () => observer.disconnect();
    }, []);

    useEffect(() => {
      if (!contextMenu) return;
      const close = () => setContextMenu(undefined);
      const onKey = (event: globalThis.KeyboardEvent) => {
        if (event.key === 'Escape') close();
      };
      window.addEventListener('pointerdown', close);
      window.addEventListener('keydown', onKey);
      return () => {
        window.removeEventListener('pointerdown', close);
        window.removeEventListener('keydown', onKey);
      };
    }, [contextMenu]);

    const data = useMemo(
      () => (chart ? resolveChartData(doc, chart) : undefined),
      [doc, chart],
    );

    const safeZoom = Math.max(25, Math.min(400, Number.isFinite(zoom) ? zoom : 100)) / 100;
    const availW = Math.max(320, viewport.width - 72);
    const availH = Math.max(240, viewport.height - 48);
    // Keep a landscape page aspect ratio (~16:10 / Letter-landscape feel) fitted inside the viewport.
    const aspect = 1.5;
    let baseW = availW;
    let baseH = baseW / aspect;
    if (baseH > availH) {
      baseH = availH;
      baseW = baseH * aspect;
    }
    const pageW = Math.max(240, Math.round(baseW * safeZoom));
    const pageH = Math.max(180, Math.round(baseH * safeZoom));

    useEffect(() => {
      emitScrollMetrics(containerRef.current);
    }, [viewport.width, viewport.height, pageW, pageH, onHorizontalScrollChange]);

    function handleKeyDown(event: KeyboardEvent<HTMLDivElement>) {
      if (editingTitle) return;
      if ((event.ctrlKey || event.metaKey) && event.key === 'PageDown') {
        event.preventDefault();
        onAdjacentSheet(1);
        return;
      }
      if ((event.ctrlKey || event.metaKey) && event.key === 'PageUp') {
        event.preventDefault();
        onAdjacentSheet(-1);
        return;
      }
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'c' && chart) {
        event.preventDefault();
        onCopyChart?.(chart.id);
      }
    }

    function handleContextMenu(event: ReactMouseEvent<HTMLDivElement>) {
      if (!chart) return;
      event.preventDefault();
      event.stopPropagation();
      setContextMenu({ x: event.clientX, y: event.clientY });
    }

    function commitTitle() {
      if (!chart) {
        setEditingTitle(false);
        return;
      }
      const trimmed = titleDraft.trim();
      onUpdateChart(chart.id, {
        elements: {
          ...chart.elements,
          title: trimmed ? { show: true, text: trimmed } : { show: false },
        },
      });
      setEditingTitle(false);
    }

    return (
      <div
        ref={containerRef}
        className="chart-sheet-view"
        role="region"
        aria-label={`Chart sheet ${sheet.name}`}
        tabIndex={0}
        onKeyDown={handleKeyDown}
        onScroll={event => emitScrollMetrics(event.currentTarget)}
        onWheel={event => {
          if (event.shiftKey && event.deltaY !== 0) {
            event.currentTarget.scrollLeft += event.deltaY;
            emitScrollMetrics(event.currentTarget);
          }
        }}
        onMouseDown={event => {
          if (event.target === containerRef.current && chart) {
            onSelectElement({ kind: 'chartArea' });
          }
        }}
      >
        {chart && data ? (
          <div
            className="chart-sheet-page"
            style={{ width: pageW, height: pageH }}
            onContextMenu={handleContextMenu}
          >
            <ChartCanvas
              chart={chart}
              data={data}
              width={pageW}
              height={pageH}
              theme={doc.theme}
              selectedElement={selectedElement}
              editingTitle={editingTitle}
              onSelectElement={onSelectElement}
              onStartTitleEdit={() => {
                setTitleDraft(chart.elements.title?.text ?? '');
                setEditingTitle(true);
              }}
            />
            {editingTitle && (
              <input
                type="text"
                aria-label="Chart title"
                value={titleDraft}
                autoFocus
                style={{
                  position: 'absolute',
                  top: 8,
                  left: '50%',
                  transform: 'translateX(-50%)',
                  width: Math.min(360, pageW - 40),
                  zIndex: 10,
                }}
                onChange={event => setTitleDraft(event.currentTarget.value)}
                onBlur={commitTitle}
                onKeyDown={event => {
                  event.stopPropagation();
                  if (event.key === 'Enter') {
                    event.preventDefault();
                    commitTitle();
                  } else if (event.key === 'Escape') {
                    event.preventDefault();
                    setEditingTitle(false);
                  }
                }}
              />
            )}
            <ChartQuickButtons
              chart={chart}
              data={data}
              theme={doc.theme}
              flipLeft={pageW * safeZoom >= viewport.width - 120}
              onUpdateChart={onUpdateChart}
              onOpenSelectData={onOpenSelectData}
              onOpenFormatPane={onOpenFormatChartPane}
            />
            {contextMenu && createPortal(
              <div
                className="ribbon-flyout"
                role="menu"
                aria-label="Chart actions"
                style={{ position: 'fixed', left: contextMenu.x, top: contextMenu.y, zIndex: 2000 }}
                onPointerDown={event => event.stopPropagation()}
              >
                {onCopyChart && (
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => { setContextMenu(undefined); onCopyChart(chart.id); }}
                  >
                    <span className="ribbon-flyout-label">Copy</span>
                  </button>
                )}
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => { setContextMenu(undefined); onOpenChangeChartType(chart.id); }}
                >
                  <span className="ribbon-flyout-label">Change Chart Type...</span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => { setContextMenu(undefined); onOpenSelectData(chart.id); }}
                >
                  <span className="ribbon-flyout-label">Select Data...</span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => { setContextMenu(undefined); onOpenMoveChart(chart.id); }}
                >
                  <span className="ribbon-flyout-label">Move Chart...</span>
                </button>
                {onResetChartToStyle && (
                  <button
                    type="button"
                    role="menuitem"
                    onClick={() => { setContextMenu(undefined); onResetChartToStyle(chart.id); }}
                  >
                    <span className="ribbon-flyout-label">Reset to Match Style</span>
                  </button>
                )}
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setContextMenu(undefined);
                    onOpenFormatChartPane(chart.id, selectedElement ?? { kind: 'chartArea' });
                  }}
                >
                  <span className="ribbon-flyout-label">Format Chart Area...</span>
                </button>
              </div>,
              document.body,
            )}
          </div>
        ) : (
          <div className="chart-sheet-empty" role="status">
            <strong>{sheet.name}</strong>
            <p>This chart sheet has no supported 2D chart to display.</p>
          </div>
        )}
      </div>
    );
  },
);
