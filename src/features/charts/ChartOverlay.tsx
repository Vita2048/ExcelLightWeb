import { useEffect, useLayoutEffect, useRef, useState, type KeyboardEvent, type PointerEvent } from 'react';
import { createPortal } from 'react-dom';
import type { ChartDocument, ChartPlacement } from '../../core/chart';
import type { DocumentId, WorkbookDocument } from '../../core/workbook';
import type { ChartReorderAction, ChartUpdatePatch } from '../../application/chart-commands';
import type { ResolvedChartData } from '../../charts/chart-data';
import {
  chartLogicalRect,
  chartPlacementFromRect,
  chartScreenRect,
  logicalPoint,
  type FigureRect,
} from '../../grid/figure-geometry';
import { clamp, type GridAxis } from '../../grid/grid-geometry';
import type { Area } from '../../grid/grid-selection';
import { ChartCanvas, downloadChartPng, downloadChartSvg } from './ChartCanvas';
import { ChartQuickButtons } from './ChartQuickButtons';
import { PivotChartFieldButtons } from './PivotChartFieldButtons';
import { formatElementTitle, type ChartSelectedElement } from './chart-chrome';
import { DrawingContextIcon } from '../drawings/DrawingOverlay';
import { ArrangeContextSection, useFloatingArrangeSubmenu } from '../drawings/FloatingArrangeContext';

type ChartContextIconKind =
  | 'cut'
  | 'copy'
  | 'paste'
  | 'resetStyle'
  | 'changeType'
  | 'selectData'
  | 'moveChart'
  | 'bringToFront'
  | 'sendToBack'
  | 'save'
  | 'altText'
  | 'format'
  | 'fieldButtons'
  | 'delete';

function ChartContextIcon({ kind }: { readonly kind: ChartContextIconKind }) {
  if (
    kind === 'cut' ||
    kind === 'copy' ||
    kind === 'paste' ||
    kind === 'bringToFront' ||
    kind === 'sendToBack' ||
    kind === 'save' ||
    kind === 'altText' ||
    kind === 'format' ||
    kind === 'delete'
  ) {
    return <DrawingContextIcon kind={kind} />;
  }
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      {kind === 'resetStyle' && (
        <>
          <rect x="4" y="4" width="12" height="14" rx="1.2" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <path d="M13 13 L19 13 M15.5 10.5 L13 13 L15.5 15.5" fill="none" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
        </>
      )}
      {kind === 'changeType' && (
        <>
          <rect x="3" y="12" width="4" height="8" fill="#4ea1ff" />
          <rect x="9.5" y="7" width="4" height="13" fill="#9ca3af" />
          <rect x="16" y="4" width="4" height="16" fill="#4ea1ff" />
        </>
      )}
      {kind === 'selectData' && (
        <>
          <rect x="3" y="4" width="14" height="12" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <path d="M3 8.5 H17 M8 4 V16" stroke="currentColor" strokeWidth="1.2" />
          <rect x="12" y="11" width="9" height="9" rx="1" fill="#18202c" stroke="#4ea1ff" strokeWidth="1.4" />
          <path d="M14 17.5 V14.5 M16.5 17.5 V13 M19 17.5 V15.5" stroke="#4ea1ff" strokeWidth="1.4" />
        </>
      )}
      {kind === 'moveChart' && (
        <>
          <rect x="3" y="5" width="12" height="12" rx="1" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <path d="M13 13 L20 13 M17.5 10.5 L20 13 L17.5 15.5" fill="none" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
        </>
      )}
      {kind === 'fieldButtons' && (
        <>
          <rect x="3" y="4" width="18" height="16" rx="1.4" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <path d="M3 10 H21 M10 10 V20" stroke="currentColor" strokeWidth="1.2" />
          <rect x="13" y="13" width="5" height="4" fill="#4ea1ff" />
        </>
      )}
    </svg>
  );
}

export interface WorksheetChartItem {
  readonly chart: ChartDocument;
  readonly data: ResolvedChartData;
}

export interface ChartRangeHandleConfig {
  readonly area: Area;
  readonly color: string;
  readonly onResizeArea: (nextArea: Area) => void;
}

type ChartEdge = 'left' | 'top' | 'right' | 'bottom' | 'top-left' | 'top-right' | 'bottom-right' | 'bottom-left';
const chartEdges: readonly ChartEdge[] = [
  'top-left', 'top', 'top-right', 'right', 'bottom-right', 'bottom', 'bottom-left', 'left',
];

interface ChartDragState {
  readonly pointerId: number;
  readonly chartId: DocumentId;
  readonly mode: 'move' | 'resize';
  readonly groupDrag?: boolean;
  readonly edge?: ChartEdge;
  readonly start: { readonly x: number; readonly y: number };
  readonly initial: FigureRect;
}

interface RangeDragState {
  readonly pointerId: number;
  readonly startArea: Area;
  readonly currentArea: Area;
}

export function ChartOverlay({
  workbook,
  charts,
  selectedChartIds = [],
  selectedElement,
  rangePicking = false,
  canGroup = false,
  canRegroup = false,
  canUngroup = false,
  hasClipboardFloating = false,
  suppressSelectionChrome = false,
  chartBoxOverrides,
  rows,
  columns,
  scale,
  scrollX,
  scrollY,
  headerLeft,
  headerTop,
  scrollContainer,
  scrollOrigin,
  cellBounds,
  pointAt,
  chartRangeHandle,
  onSelectChart,
  onSelectElement,
  onChartPlacement,
  onUpdateChart,
  onReorderChart,
  onGroup,
  onRegroup,
  onUngroup,
  onCutChart,
  onCopyChart,
  onPasteFloating,
  onMixedContextMenu,
  onDragFloatingMove,
  onChartDelete,
  onResetToStyle,
  onOpenSelectData,
  onOpenChangeChartType,
  onOpenMoveChart,
  onOpenAltText,
  onOpenFormatPane,
  onPivotFilter,
  onFocusGrid,
}: {
  readonly workbook?: WorkbookDocument | undefined;
  readonly charts: readonly WorksheetChartItem[];
  readonly selectedChartIds?: readonly DocumentId[] | undefined;
  readonly selectedElement?: ChartSelectedElement | undefined;
  readonly rangePicking?: boolean;
  readonly canGroup?: boolean;
  readonly canRegroup?: boolean;
  readonly canUngroup?: boolean;
  readonly hasClipboardFloating?: boolean;
  readonly suppressSelectionChrome?: boolean;
  readonly chartBoxOverrides?: ReadonlyMap<DocumentId, FigureRect> | undefined;
  readonly rows: GridAxis;
  readonly columns: GridAxis;
  readonly scale: number;
  readonly scrollX: number;
  readonly scrollY: number;
  readonly headerLeft: number;
  readonly headerTop: number;
  readonly scrollContainer: () => HTMLDivElement | null;
  readonly scrollOrigin: (node: HTMLDivElement) => { readonly x: number; readonly y: number };
  readonly cellBounds: (row: number, column: number) => { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number } | undefined;
  readonly pointAt: (x: number, y: number) => { readonly row: number; readonly column: number } | undefined;
  readonly chartRangeHandle?: ChartRangeHandleConfig | undefined;
  readonly onSelectChart?: ((chartId: DocumentId | undefined, additive?: boolean) => void) | undefined;
  readonly onSelectElement?: ((el: ChartSelectedElement) => void) | undefined;
  readonly onChartPlacement?: ((chartId: DocumentId, placement: Partial<ChartPlacement>) => void) | undefined;
  readonly onUpdateChart?: ((chartId: DocumentId, patch: ChartUpdatePatch) => void) | undefined;
  readonly onReorderChart?: ((chartId: DocumentId, action: ChartReorderAction) => void) | undefined;
  readonly onGroup?: (() => void) | undefined;
  readonly onRegroup?: (() => void) | undefined;
  readonly onUngroup?: (() => void) | undefined;
  readonly onCutChart?: ((chartId: DocumentId) => void) | undefined;
  readonly onCopyChart?: ((chartId: DocumentId) => void) | undefined;
  readonly onPasteFloating?: (() => void) | undefined;
  readonly onMixedContextMenu?: ((x: number, y: number) => void) | undefined;
  readonly onDragFloatingMove?: ((dx: number, dy: number, commit: boolean) => void) | undefined;
  readonly onChartDelete?: ((chartId: DocumentId) => void) | undefined;
  readonly onResetToStyle?: ((chartId: DocumentId) => void) | undefined;
  readonly onOpenSelectData?: ((chartId: DocumentId) => void) | undefined;
  readonly onOpenChangeChartType?: ((chartId: DocumentId) => void) | undefined;
  readonly onOpenMoveChart?: ((chartId: DocumentId) => void) | undefined;
  readonly onOpenAltText?: ((chartId: DocumentId) => void) | undefined;
  readonly onOpenFormatPane?: ((chartId: DocumentId, el?: ChartSelectedElement) => void) | undefined;
  readonly onPivotFilter?: ((
    pivotId: DocumentId,
    kind: 'reportFilter' | 'rowLabel' | 'colLabel',
    fieldNames: readonly string[],
    anchor: { readonly x: number; readonly y: number },
  ) => void) | undefined;
  readonly onFocusGrid: () => void;
}) {
  const dragRef = useRef<ChartDragState | null>(null);
  const rangeDragRef = useRef<RangeDragState | null>(null);
  const svgRefs = useRef(new Map<DocumentId, SVGSVGElement | null>());
  const contextMenuRef = useRef<HTMLDivElement>(null);
  const [draft, setDraft] = useState<{ readonly chartId: DocumentId; readonly box: FigureRect } | undefined>(undefined);
  const [rangePreview, setRangePreview] = useState<Area | undefined>(undefined);
  const [editingTitleChartId, setEditingTitleChartId] = useState<DocumentId | undefined>(undefined);
  const [titleDraft, setTitleDraft] = useState('');
  const [contextMenu, setContextMenu] = useState<{
    readonly chart: ChartDocument;
    readonly width: number;
    readonly height: number;
    readonly x: number;
    readonly y: number;
  } | undefined>(undefined);
  const [contextMenuPos, setContextMenuPos] = useState<{
    readonly left: number;
    readonly top: number;
    readonly maxHeight: number;
  } | undefined>(undefined);
  const arrangeSub = useFloatingArrangeSubmenu(contextMenu !== undefined);
  const selectedSet = new Set(selectedChartIds);

  useLayoutEffect(() => {
    if (!contextMenu) {
      setContextMenuPos(undefined);
      return;
    }
    const node = contextMenuRef.current;
    if (!node) return;
    const margin = 8;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const maxHeight = Math.max(120, vh - margin * 2);
    const rect = node.getBoundingClientRect();
    const width = rect.width;
    const height = Math.min(rect.height, maxHeight);
    const left = contextMenu.x + width <= vw - margin
      ? Math.max(margin, contextMenu.x)
      : Math.max(margin, vw - width - margin);
    let top: number;
    if (contextMenu.y + height <= vh - margin) {
      top = Math.max(margin, contextMenu.y);
    } else if (contextMenu.y - height >= margin) {
      top = contextMenu.y - height;
    } else {
      top = Math.max(margin, vh - height - margin);
    }
    setContextMenuPos({ left, top, maxHeight });
  }, [contextMenu]);

  useEffect(() => {
    if (!contextMenu) return;
    const dismiss = (event: Event) => {
      const target = event.target as Node | null;
      if (
        event.type === 'pointerdown' &&
        (contextMenuRef.current?.contains(target) || arrangeSub.containsSubmenuTarget(target))
      ) {
        return;
      }
      setContextMenu(undefined);
    };
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        if (arrangeSub.submenu) arrangeSub.closeSubmenuImmediate();
        else setContextMenu(undefined);
      }
    };
    window.addEventListener('pointerdown', dismiss, true);
    window.addEventListener('blur', dismiss);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('pointerdown', dismiss, true);
      window.removeEventListener('blur', dismiss);
      window.removeEventListener('keydown', onKey);
    };
  }, [contextMenu, arrangeSub]);

  useEffect(() => {
    if (editingTitleChartId && !selectedSet.has(editingTitleChartId)) {
      setEditingTitleChartId(undefined);
    }
  }, [editingTitleChartId, selectedChartIds]);

  function logicalFromPointer(clientX: number, clientY: number) {
    const node = scrollContainer();
    if (!node) return { x: 0, y: 0 };
    const bounds = node.getBoundingClientRect();
    const origin = scrollOrigin(node);
    return {
      x: logicalPoint(clientX - bounds.left, headerLeft, columns, origin.x, scale),
      y: logicalPoint(clientY - bounds.top, headerTop, rows, origin.y, scale),
    };
  }

  function boxForPoint(active: ChartDragState, pt: { readonly x: number; readonly y: number }): FigureRect {
    const dx = pt.x - active.start.x;
    const dy = pt.y - active.start.y;
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    if (active.mode === 'move') {
      return {
        ...active.initial,
        x: clamp(active.initial.x + dx, 0, Math.max(0, maxW - active.initial.width)),
        y: clamp(active.initial.y + dy, 0, Math.max(0, maxH - active.initial.height)),
      };
    }
    const edge = active.edge!;
    let x = active.initial.x;
    let y = active.initial.y;
    let right = x + active.initial.width;
    let bottom = y + active.initial.height;
    if (edge.includes('left')) x = clamp(x + dx, 0, right - 120);
    if (edge.includes('right')) right = clamp(right + dx, x + 120, Math.min(maxW, x + 4096));
    if (edge.includes('top')) y = clamp(y + dy, 0, bottom - 90);
    if (edge.includes('bottom')) bottom = clamp(bottom + dy, y + 90, Math.min(maxH, y + 4096));
    return { x, y, width: right - x, height: bottom - y };
  }

  function beginDrag(
    event: PointerEvent<HTMLDivElement>,
    chart: ChartDocument,
    mode: 'move' | 'resize',
    edge?: ChartEdge,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    if (editingTitleChartId === chart.id) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const initial = chartLogicalRect(chart.placement, rows, columns, scale);
    if (!initial) return;
    const start = logicalFromPointer(event.clientX, event.clientY);
    const additive = event.ctrlKey || event.metaKey || event.shiftKey;
    const currentlySelected = selectedSet.has(chart.id);
    const useGroupDrag = mode === 'move' && !additive && currentlySelected && Boolean(onDragFloatingMove);
    dragRef.current = {
      pointerId: event.pointerId,
      chartId: chart.id,
      mode,
      ...(useGroupDrag && { groupDrag: true }),
      ...(edge && { edge }),
      start,
      initial,
    };
    if (!currentlySelected || additive) {
      onSelectChart?.(chart.id, additive);
    }
    if (!useGroupDrag) {
      setDraft({ chartId: chart.id, box: initial });
    }
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function updateDrag(event: PointerEvent<HTMLDivElement>) {
    const active = dragRef.current;
    if (!active || active.pointerId !== event.pointerId) return;
    const pt = logicalFromPointer(event.clientX, event.clientY);
    if (active.groupDrag && onDragFloatingMove) {
      onDragFloatingMove(pt.x - active.start.x, pt.y - active.start.y, false);
      return;
    }
    const box = boxForPoint(active, pt);
    setDraft({ chartId: active.chartId, box });
  }

  function finishDrag(event: PointerEvent<HTMLDivElement>) {
    const active = dragRef.current;
    if (!active || active.pointerId !== event.pointerId) return;
    const pt = logicalFromPointer(event.clientX, event.clientY);
    if (active.groupDrag && onDragFloatingMove) {
      const dx = pt.x - active.start.x;
      const dy = pt.y - active.start.y;
      dragRef.current = null;
      if (Math.hypot(dx, dy) >= 1) {
        onDragFloatingMove(dx, dy, true);
      } else {
        onDragFloatingMove(0, 0, false);
        if (Math.hypot(dx, dy) < 2) {
          onSelectChart?.(active.chartId, false);
        }
      }
      return;
    }
    const latest = boxForPoint(active, pt);
    const moved = active.mode !== 'move' || Math.hypot(latest.x - active.initial.x, latest.y - active.initial.y) >= 1;
    const resized = active.mode !== 'resize' || Math.hypot(latest.width - active.initial.width, latest.height - active.initial.height) >= 1;
    if (moved && resized) {
      try {
        const nextPlacement = chartPlacementFromRect(latest, rows, columns, scale);
        onChartPlacement?.(active.chartId, nextPlacement);
      } catch {
        // Ignore out-of-bounds drop
      }
    }
    dragRef.current = null;
    setDraft(undefined);
  }

  function cancelDrag(event?: PointerEvent<HTMLDivElement>) {
    if (event && dragRef.current?.pointerId !== event.pointerId) return;
    dragRef.current = null;
    setDraft(undefined);
  }

  function handleKeyDown(event: KeyboardEvent<HTMLDivElement>, chart: ChartDocument) {
    if (editingTitleChartId === chart.id) return;
    if (event.key === 'Delete' || event.key === 'Backspace') {
      event.preventDefault();
      event.stopPropagation();
      onChartDelete?.(chart.id);
      onFocusGrid();
      return;
    }
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      if (contextMenu) {
        setContextMenu(undefined);
        return;
      }
      onSelectChart?.(undefined);
      onFocusGrid();
      return;
    }
    const step = event.shiftKey ? 10 : 1;
    let dx = 0;
    let dy = 0;
    if (event.key === 'ArrowLeft') dx = -step;
    else if (event.key === 'ArrowRight') dx = step;
    else if (event.key === 'ArrowUp') dy = -step;
    else if (event.key === 'ArrowDown') dy = step;
    if (dx !== 0 || dy !== 0) {
      event.preventDefault();
      event.stopPropagation();
      const initial = chartLogicalRect(chart.placement, rows, columns, scale);
      if (!initial) return;
      try {
        const nextPlacement = chartPlacementFromRect(
          { ...initial, x: initial.x + dx, y: initial.y + dy },
          rows,
          columns,
          scale,
        );
        onChartPlacement?.(chart.id, nextPlacement);
      } catch {
        // Ignore boundary nudge
      }
    }
  }

  function commitTitleEdit(chart: ChartDocument) {
    if (editingTitleChartId !== chart.id) return;
    const raw = titleDraft.trim();
    setEditingTitleChartId(undefined);
    if (!onUpdateChart) return;
    if (!raw) {
      onUpdateChart(chart.id, { elements: { ...chart.elements, title: { show: false } } });
      return;
    }
    if (raw.startsWith('=')) {
      onUpdateChart(chart.id, {
        elements: { ...chart.elements, title: { show: true, formulaRef: raw } },
      });
    } else {
      onUpdateChart(chart.id, {
        elements: { ...chart.elements, title: { show: true, text: raw } },
      });
    }
  }

  const sortedCharts = [...charts].sort(
    (a, b) => (a.chart.placement.zIndex ?? 0) - (b.chart.placement.zIndex ?? 0),
  );

  const rangeCorner = !rangePicking && chartRangeHandle
    ? (() => {
      const area = rangePreview ?? chartRangeHandle.area;
      const br = cellBounds(area.bottom, area.right);
      const tl = cellBounds(area.top, area.left);
      return br && tl ? { br, tl, area } : undefined;
    })()
    : undefined;

  const viewportW = typeof window !== 'undefined' ? window.innerWidth : 1280;
  let quickAnchor: {
    readonly chart: ChartDocument;
    readonly data: ResolvedChartData;
    readonly bounds: { readonly x: number; readonly y: number; readonly width: number; readonly height: number };
    readonly flipLeft: boolean;
  } | undefined;

  return (
    <div className="worksheet-chart-layer" role="group" aria-label="Worksheet charts">
      {sortedCharts.map(({ chart, data }) => {
        const overrideBox = chartBoxOverrides?.get(chart.id);
        const isDraft = draft?.chartId === chart.id || overrideBox !== undefined;
        const displayPlacement: ChartPlacement = draft?.chartId === chart.id
          ? { ...chart.placement, ...chartPlacementFromRect(draft.box, rows, columns, scale) }
          : overrideBox !== undefined
            ? { ...chart.placement, ...chartPlacementFromRect(overrideBox, rows, columns, scale) }
            : chart.placement;
        const bounds = chartScreenRect(
          displayPlacement,
          rows,
          columns,
          scale,
          scrollX,
          scrollY,
          headerLeft,
          headerTop,
        );
        if (!bounds) return null;
        const selected = selectedSet.has(chart.id);
        const singleSelected = selected && selectedChartIds.length === 1 && !suppressSelectionChrome;
        const flipLeft = bounds.x + bounds.width + 260 > viewportW;
        const isEditingTitle = editingTitleChartId === chart.id;
        if (singleSelected && !rangePicking && !isDraft && onUpdateChart) {
          quickAnchor = { chart, data, bounds, flipLeft };
        }

        return (
          <div
            key={chart.id}
            tabIndex={0}
            role="group"
            aria-label={chart.name}
            data-chart-id={chart.id}
            className={'chart-frame' + (selected ? ' selected' : '') + (rangePicking ? ' range-picking' : '')}
            style={{
              transform: `translate3d(${bounds.x}px, ${bounds.y}px, 0)`,
              width: bounds.width,
              height: bounds.height,
              zIndex: 10 + (chart.placement.zIndex ?? 0),
            }}
            onPointerDown={event => {
              if (rangePicking) return;
              const target = event.target as HTMLElement;
              if (target.closest('.chart-quick-buttons, .chart-title-inline-input, .chart-title-text')) return;
              const edge = target.closest<HTMLElement>('[data-chart-edge]')?.dataset.chartEdge as ChartEdge | undefined;
              beginDrag(event, chart, edge ? 'resize' : 'move', edge);
            }}
            onPointerMove={updateDrag}
            onPointerUp={finishDrag}
            onPointerCancel={cancelDrag}
            onLostPointerCapture={cancelDrag}
            onKeyDown={event => handleKeyDown(event, chart)}
            onContextMenu={event => {
              if (rangePicking) return;
              event.preventDefault();
              event.stopPropagation();
              if (!selected) {
                onSelectChart?.(chart.id, false);
              } else if (onMixedContextMenu) {
                onMixedContextMenu(event.clientX, event.clientY);
                return;
              }
              setContextMenu({
                chart,
                width: Math.round(chart.placement.width),
                height: Math.round(chart.placement.height),
                x: event.clientX,
                y: event.clientY,
              });
            }}
          >
            <ChartCanvas
              chart={chart}
              data={data}
              width={displayPlacement.width}
              height={displayPlacement.height}
              svgRef={node => {
                if (node) svgRefs.current.set(chart.id, node);
                else svgRefs.current.delete(chart.id);
              }}
              interactive={!isDraft && !rangePicking}
              theme={workbook?.theme}
              selectedElement={selected ? selectedElement : undefined}
              editingTitle={isEditingTitle}
              onSelectElement={el => {
                onSelectElement?.(el);
              }}
              onStartTitleEdit={() => {
                onSelectElement?.({ kind: 'title' });
                setTitleDraft(chart.elements.title?.formulaRef ?? chart.elements.title?.text ?? data.title ?? 'Chart Title');
                setEditingTitleChartId(chart.id);
              }}
            />

            {!isDraft && !rangePicking && workbook && chart.source.kind === 'pivot' && chart.showFieldButtons !== false && onPivotFilter && (
              <PivotChartFieldButtons
                document={workbook}
                chart={chart}
                onPivotFilter={onPivotFilter}
              />
            )}

            {isEditingTitle && (
              <input
                type="text"
                className="chart-title-inline-input"
                aria-label="Edit chart title"
                value={titleDraft}
                autoFocus
                onFocus={event => event.currentTarget.select()}
                onPointerDown={event => event.stopPropagation()}
                onChange={event => setTitleDraft(event.currentTarget.value)}
                onBlur={() => commitTitleEdit(chart)}
                onKeyDown={event => {
                  if (event.key === 'Enter') {
                    event.preventDefault();
                    commitTitleEdit(chart);
                  } else if (event.key === 'Escape') {
                    event.preventDefault();
                    setEditingTitleChartId(undefined);
                  }
                  event.stopPropagation();
                }}
              />
            )}

            {singleSelected && !rangePicking && chartEdges.map(edge => (
              <button
                key={edge}
                type="button"
                className={'figure-handle ' + edge}
                data-chart-edge={edge}
                aria-label={`Resize ${chart.name} ${edge.replace('-', ' ')}`}
                title={`Resize ${chart.name} ${edge.replace('-', ' ')}`}
              />
            ))}

          </div>
        );
      })}

      {quickAnchor && onUpdateChart && (
        <div
          className="chart-quick-buttons-anchor"
          style={{
            position: 'absolute',
            top: 0,
            left: 0,
            transform: `translate3d(${quickAnchor.bounds.x}px, ${quickAnchor.bounds.y}px, 0)`,
            width: quickAnchor.bounds.width,
            height: quickAnchor.bounds.height,
            pointerEvents: 'none',
            zIndex: 1000,
          }}
        >
          <ChartQuickButtons
            chart={quickAnchor.chart}
            data={quickAnchor.data}
            theme={workbook?.theme}
            flipLeft={quickAnchor.flipLeft}
            onUpdateChart={onUpdateChart}
            onOpenSelectData={id => onOpenSelectData?.(id)}
            onOpenFormatPane={(id, el) => onOpenFormatPane?.(id, el)}
          />
        </div>
      )}

      {rangeCorner && chartRangeHandle && (
        <>
          {rangePreview && (
            <div
              aria-hidden="true"
              className="chart-range-preview"
              style={{
                left: rangeCorner.tl.left,
                top: rangeCorner.tl.top,
                width: Math.max(8, rangeCorner.br.right - rangeCorner.tl.left),
                height: Math.max(8, rangeCorner.br.bottom - rangeCorner.tl.top),
                borderColor: chartRangeHandle.color,
              }}
            />
          )}
          <button
            type="button"
            className="chart-range-handle"
            aria-label="Resize chart data range"
            title="Drag to resize chart data range"
            style={{
              transform: `translate3d(${rangeCorner.br.right}px, ${rangeCorner.br.bottom}px, 0)`,
              borderColor: chartRangeHandle.color,
            }}
            onPointerDown={event => {
              if (event.button !== 0 || !event.isPrimary) return;
              event.preventDefault();
              event.stopPropagation();
              rangeDragRef.current = {
                pointerId: event.pointerId,
                startArea: chartRangeHandle.area,
                currentArea: chartRangeHandle.area,
              };
              setRangePreview(chartRangeHandle.area);
              event.currentTarget.setPointerCapture(event.pointerId);
            }}
            onPointerMove={event => {
              const active = rangeDragRef.current;
              const node = scrollContainer();
              if (!active || active.pointerId !== event.pointerId || !node) return;
              const bounds = node.getBoundingClientRect();
              const pt = pointAt(event.clientX - bounds.left, event.clientY - bounds.top);
              if (!pt) return;
              const nextArea: Area = {
                top: active.startArea.top,
                left: active.startArea.left,
                bottom: Math.max(active.startArea.top, pt.row),
                right: Math.max(active.startArea.left, pt.column),
              };
              rangeDragRef.current = { ...active, currentArea: nextArea };
              setRangePreview(nextArea);
            }}
            onPointerUp={event => {
              const active = rangeDragRef.current;
              if (!active || active.pointerId !== event.pointerId) return;
              rangeDragRef.current = null;
              setRangePreview(undefined);
              if (
                active.currentArea.bottom !== active.startArea.bottom ||
                active.currentArea.right !== active.startArea.right
              ) {
                chartRangeHandle.onResizeArea(active.currentArea);
              }
            }}
            onPointerCancel={() => {
              rangeDragRef.current = null;
              setRangePreview(undefined);
            }}
          />
        </>
      )}

      {contextMenu && createPortal(
        <div
          ref={contextMenuRef}
          className="ribbon-flyout chart-context-menu"
          role="menu"
          aria-label="Chart context menu"
          style={{
            left: contextMenuPos?.left ?? Math.max(8, Math.min(contextMenu.x, (typeof window !== 'undefined' ? window.innerWidth : 1280) - 220)),
            top: contextMenuPos?.top ?? Math.max(8, Math.min(contextMenu.y, (typeof window !== 'undefined' ? window.innerHeight : 800) - 420)),
            maxHeight: contextMenuPos?.maxHeight ?? (typeof window !== 'undefined' ? Math.max(120, window.innerHeight - 16) : 784),
            overflowY: 'auto',
          }}
          onPointerDown={event => event.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeSub.closeSubmenuImmediate}
            onClick={() => {
              onCutChart?.(contextMenu.chart.id);
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="cut" /></span>
            <span className="ribbon-flyout-label">Cut</span>
          </button>
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeSub.closeSubmenuImmediate}
            onClick={() => {
              onCopyChart?.(contextMenu.chart.id);
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="copy" /></span>
            <span className="ribbon-flyout-label">Copy</span>
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={!hasClipboardFloating}
            onMouseEnter={arrangeSub.closeSubmenuImmediate}
            onClick={() => {
              onPasteFloating?.();
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="paste" /></span>
            <span className="ribbon-flyout-label">Paste</span>
          </button>
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onMouseEnter={arrangeSub.closeSubmenuImmediate}
              onClick={() => {
                onResetToStyle?.(contextMenu.chart.id);
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="resetStyle" /></span>
              <span className="ribbon-flyout-label">Reset to Match Style</span>
            </button>
          </div>
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                onOpenChangeChartType?.(contextMenu.chart.id);
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="changeType" /></span>
              <span className="ribbon-flyout-label">Change Chart Type...</span>
            </button>
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                onOpenSelectData?.(contextMenu.chart.id);
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="selectData" /></span>
              <span className="ribbon-flyout-label">Select Data...</span>
            </button>
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                onOpenMoveChart?.(contextMenu.chart.id);
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="moveChart" /></span>
              <span className="ribbon-flyout-label">Move Chart...</span>
            </button>
          </div>
          <ArrangeContextSection
            controller={arrangeSub}
            canGroup={canGroup}
            canRegroup={canRegroup}
            canUngroup={canUngroup}
            onGroup={onGroup}
            onRegroup={onRegroup}
            onUngroup={onUngroup}
            onReorder={action => onReorderChart?.(contextMenu.chart.id, action)}
            onCloseMenu={() => setContextMenu(undefined)}
          />
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                const svg = svgRefs.current.get(contextMenu.chart.id);
                if (svg) downloadChartPng(svg, contextMenu.width, contextMenu.height, contextMenu.chart.name);
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="save" /></span>
              <span className="ribbon-flyout-label">Save as Picture (PNG)...</span>
            </button>
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                const svg = svgRefs.current.get(contextMenu.chart.id);
                if (svg) downloadChartSvg(svg, contextMenu.chart.name);
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="save" /></span>
              <span className="ribbon-flyout-label">Save as Picture (SVG)...</span>
            </button>
          </div>
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                onOpenAltText?.(contextMenu.chart.id);
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="altText" /></span>
              <span className="ribbon-flyout-label">View Alt Text...</span>
            </button>
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                onOpenFormatPane?.(contextMenu.chart.id, selectedElement ?? { kind: 'chartArea' });
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="format" /></span>
              <span className="ribbon-flyout-label">{`${formatElementTitle(selectedElement ?? { kind: 'chartArea' }, contextMenu.chart)}...`}</span>
            </button>
            {contextMenu.chart.source.kind === 'pivot' && (
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onUpdateChart?.(contextMenu.chart.id, { showFieldButtons: contextMenu.chart.showFieldButtons === false });
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="fieldButtons" /></span>
                <span className="ribbon-flyout-label">{contextMenu.chart.showFieldButtons === false ? 'Show Field Buttons' : 'Hide Field Buttons'}</span>
              </button>
            )}
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                onChartDelete?.(contextMenu.chart.id);
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><ChartContextIcon kind="delete" /></span>
              <span className="ribbon-flyout-label">Delete Chart</span>
            </button>
          </div>
        </div>,
        document.body,
      )}
    </div>
  );
}
