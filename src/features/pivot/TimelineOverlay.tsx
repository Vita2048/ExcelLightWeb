import { useEffect, useLayoutEffect, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent } from 'react';
import { createPortal } from 'react-dom';
import { extractTimelineDateBounds } from '../../calculation/pivot-engine';
import {
  buildTimelinePeriods,
  formatTimelineSelectionLabel,
  resolveTimelineStyle,
  timelineLevelLabels,
  timelineLevels,
  type TimelineAnchor,
  type TimelineDocument,
  type TimelineLevel,
  type TimelinePeriod,
} from '../../core/timeline';
import type { TimelinePatch, TimelineReorderAction } from '../../application/timeline-commands';
import type { WorkbookDocument } from '../../core/workbook';
import { ArrangeContextSection, useFloatingArrangeSubmenu } from '../drawings/FloatingArrangeContext';

type ResizeEdge = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
const resizeEdges: readonly ResizeEdge[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

export interface TimelineOverlayItemProps {
  readonly timeline: TimelineDocument;
  readonly document: WorkbookDocument;
  readonly left: number;
  readonly top: number;
  readonly scale: number;
  readonly selected: boolean;
  readonly boxOverride?: { readonly width: number; readonly height: number } | undefined;
  readonly suppressSelectionChrome?: boolean | undefined;
  readonly canGroup?: boolean | undefined;
  readonly canRegroup?: boolean | undefined;
  readonly canUngroup?: boolean | undefined;
  readonly hasClipboardFloating?: boolean | undefined;
  readonly onGroup?: (() => void) | undefined;
  readonly onRegroup?: (() => void) | undefined;
  readonly onUngroup?: (() => void) | undefined;
  readonly onCut?: (() => void) | undefined;
  readonly onCopy?: (() => void) | undefined;
  readonly onPaste?: (() => void) | undefined;
  readonly onRefreshTimeline?: ((timelineId: string) => void) | undefined;
  readonly onOpenAltText?: ((timelineId: string) => void) | undefined;
  readonly onOpenSizeProperties?: ((timelineId: string) => void) | undefined;
  readonly onDragFloatingMove?: ((dx: number, dy: number, commit: boolean) => void) | undefined;
  readonly onSelect: (timelineId: string, additive?: boolean) => void;
  readonly onSetRange: (timelineId: string, startDate: string | undefined, endDate: string | undefined) => void;
  readonly onUpdateAnchor: (timelineId: string, anchor: TimelineAnchor) => void;
  readonly onUpdateTimeline?: (timelineId: string, patch: TimelinePatch) => void;
  readonly onReorderTimeline?: (timelineId: string, action: TimelineReorderAction) => void;
  readonly onDelete: (timelineId: string) => void;
  readonly onOpenReportConnections?: (timelineId: string) => void;
}

function periodWidthPx(level: TimelineLevel): number {
  if (level === 'years') return 64;
  if (level === 'quarters') return 54;
  if (level === 'months') return 42;
  return 26;
}

function periodHasData(period: TimelinePeriod, populatedDates: ReadonlySet<string>): boolean {
  for (const d of populatedDates) {
    if (d >= period.startDate && d <= period.endDate) return true;
  }
  return false;
}

export function TimelineOverlayItem({
  timeline,
  document,
  left,
  top,
  scale,
  selected,
  boxOverride,
  suppressSelectionChrome = false,
  canGroup = false,
  canRegroup = false,
  canUngroup = false,
  hasClipboardFloating = false,
  onGroup,
  onRegroup,
  onUngroup,
  onCut,
  onCopy,
  onPaste,
  onRefreshTimeline,
  onOpenAltText,
  onOpenSizeProperties,
  onDragFloatingMove,
  onSelect,
  onSetRange,
  onUpdateAnchor,
  onUpdateTimeline,
  onReorderTimeline,
  onDelete,
  onOpenReportConnections,
}: TimelineOverlayItemProps) {
  const [contextMenu, setContextMenu] = useState<{ x: number; y: number } | undefined>(undefined);
  const [menuPos, setMenuPos] = useState<{ left: number; top: number } | undefined>(undefined);
  const arrangeController = useFloatingArrangeSubmenu(Boolean(contextMenu));
  const [dragSelection, setDragSelection] = useState<{ startIdx: number; endIdx: number } | undefined>(undefined);
  const cardRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const trackRef = useRef<HTMLDivElement | null>(null);
  const rafRef = useRef<number | undefined>(undefined);
  const dragRef = useRef<{
    kind: 'move' | 'resize';
    delegated?: boolean;
    edge?: ResizeEdge;
    startX: number;
    startY: number;
    origAnchor: TimelineAnchor;
    dx: number;
    dy: number;
  } | undefined>(undefined);
  const blockDragRef = useRef<{
    kind: 'select' | 'extendLeft' | 'extendRight';
    anchorIdx: number;
    fixedStart: number;
    fixedEnd: number;
    curStart: number;
    curEnd: number;
  } | undefined>(undefined);

  const styleSpec = resolveTimelineStyle(timeline.style, document.customTimelineStyles);
  const showHeader = timeline.showHeader !== false;
  const showSelectionLabel = timeline.showSelectionLabel !== false;
  const showTimeLevel = timeline.showTimeLevel !== false;
  const showScrollbar = timeline.showScrollbar !== false;
  const isFiltered = Boolean(timeline.startDate && timeline.endDate);

  const bounds = useMemo(
    () => extractTimelineDateBounds(document, timeline.pivotIds, timeline.fieldName),
    [document, timeline.pivotIds, timeline.fieldName],
  );

  const periods = useMemo(() => {
    if (!bounds) return [];
    return buildTimelinePeriods(bounds.minDate, bounds.maxDate, timeline.level);
  }, [bounds, timeline.level]);

  const groupHeaders = useMemo(() => {
    const groups: { label: string; startIdx: number; span: number }[] = [];
    for (let i = 0; i < periods.length; i++) {
      const label = periods[i]!.groupLabel;
      const last = groups[groups.length - 1];
      if (last && last.label === label) last.span++;
      else groups.push({ label, startIdx: i, span: 1 });
    }
    return groups;
  }, [periods]);

  const selectedIndices = useMemo(() => {
    if (dragSelection) {
      return {
        lo: Math.min(dragSelection.startIdx, dragSelection.endIdx),
        hi: Math.max(dragSelection.startIdx, dragSelection.endIdx),
      };
    }
    if (periods.length === 0) return undefined;
    if (!timeline.startDate || !timeline.endDate) {
      return { lo: 0, hi: periods.length - 1 };
    }
    let lo = -1;
    let hi = -1;
    for (let i = 0; i < periods.length; i++) {
      const p = periods[i]!;
      if (p.endDate >= timeline.startDate && p.startDate <= timeline.endDate) {
        if (lo === -1) lo = i;
        hi = i;
      }
    }
    return lo >= 0 && hi >= 0 ? { lo, hi } : undefined;
  }, [dragSelection, timeline.startDate, timeline.endDate, periods]);

  const selectionLabelText = useMemo(() => {
    if (dragSelection && periods[dragSelection.startIdx] && periods[dragSelection.endIdx]) {
      const lo = Math.min(dragSelection.startIdx, dragSelection.endIdx);
      const hi = Math.max(dragSelection.startIdx, dragSelection.endIdx);
      return formatTimelineSelectionLabel(periods[lo]!.startDate, periods[hi]!.endDate, timeline.level);
    }
    return formatTimelineSelectionLabel(timeline.startDate, timeline.endDate, timeline.level);
  }, [dragSelection, periods, timeline.startDate, timeline.endDate, timeline.level]);

  useLayoutEffect(() => {
    if (!contextMenu || !menuRef.current) {
      setMenuPos(undefined);
      return;
    }
    const rect = menuRef.current.getBoundingClientRect();
    const maxLeft = Math.max(8, window.innerWidth - rect.width - 8);
    const maxTop = Math.max(8, window.innerHeight - rect.height - 8);
    setMenuPos({
      left: Math.max(8, Math.min(contextMenu.x, maxLeft)),
      top: Math.max(8, Math.min(contextMenu.y, maxTop)),
    });
  }, [contextMenu]);

  useEffect(() => {
    if (!contextMenu) {
      arrangeController.resetSubmenu();
      return;
    }
    const onPointerDown = (e: PointerEvent) => {
      const target = e.target as Node;
      if (menuRef.current?.contains(target) || arrangeController.containsSubmenuTarget(target)) return;
      setContextMenu(undefined);
      arrangeController.resetSubmenu();
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (arrangeController.submenu) arrangeController.resetSubmenu();
        else setContextMenu(undefined);
      }
    };
    window.addEventListener('pointerdown', onPointerDown, true);
    window.addEventListener('keydown', onKeyDown, true);
    return () => {
      window.removeEventListener('pointerdown', onPointerDown, true);
      window.removeEventListener('keydown', onKeyDown, true);
    };
  }, [contextMenu, arrangeController]);

  useEffect(() => () => {
    if (rafRef.current !== undefined) cancelAnimationFrame(rafRef.current);
  }, []);

  const applyDragTransform = () => {
    rafRef.current = undefined;
    const d = dragRef.current;
    const el = cardRef.current;
    if (!d || !el) return;
    if (d.kind === 'move') {
      el.style.transform = `translate3d(${d.dx}px, ${d.dy}px, 0)`;
    } else if (d.kind === 'resize' && d.edge) {
      const s = scale || 1;
      let nLeft = left;
      let nTop = top;
      let nWidth = d.origAnchor.width * s;
      let nHeight = d.origAnchor.height * s;
      if (d.edge.includes('e')) nWidth = Math.max(220 * s, nWidth + d.dx);
      if (d.edge.includes('s')) nHeight = Math.max(96 * s, nHeight + d.dy);
      if (d.edge.includes('w')) {
        const nextW = Math.max(220 * s, nWidth - d.dx);
        nLeft += nWidth - nextW;
        nWidth = nextW;
      }
      if (d.edge.includes('n')) {
        const nextH = Math.max(96 * s, nHeight - d.dy);
        nTop += nHeight - nextH;
        nHeight = nextH;
      }
      el.style.left = `${nLeft}px`;
      el.style.top = `${nTop}px`;
      el.style.width = `${nWidth}px`;
      el.style.height = `${nHeight}px`;
    }
  };

  const startDrag = (kind: 'move' | 'resize', e: ReactPointerEvent<HTMLElement>, edge?: ResizeEdge) => {
    if (e.button !== 0) return;
    e.stopPropagation();
    const additive = e.ctrlKey || e.metaKey || e.shiftKey;
    if (additive) {
      onSelect(timeline.id, true);
      return;
    }
    const delegated = kind === 'move' && selected && Boolean(onDragFloatingMove);
    if (!selected) onSelect(timeline.id, false);
    dragRef.current = {
      kind,
      delegated,
      ...(edge ? { edge } : {}),
      startX: e.clientX,
      startY: e.clientY,
      origAnchor: timeline.anchor,
      dx: 0,
      dy: 0,
    };
    const onMove = (ev: PointerEvent) => {
      const d = dragRef.current;
      if (!d) return;
      d.dx = ev.clientX - d.startX;
      d.dy = ev.clientY - d.startY;
      if (d.delegated && onDragFloatingMove) {
        onDragFloatingMove(d.dx / (scale || 1), d.dy / (scale || 1), false);
        return;
      }
      if (rafRef.current === undefined) rafRef.current = requestAnimationFrame(applyDragTransform);
    };
    const onUp = (ev: PointerEvent) => {
      window.removeEventListener('pointermove', onMove, true);
      window.removeEventListener('pointerup', onUp, true);
      if (rafRef.current !== undefined) {
        cancelAnimationFrame(rafRef.current);
        rafRef.current = undefined;
      }
      const d = dragRef.current;
      dragRef.current = undefined;
      if (d?.delegated && onDragFloatingMove) {
        if (ev.type === 'pointercancel' || (Math.abs(d.dx) < 2 && Math.abs(d.dy) < 2)) {
          onDragFloatingMove(0, 0, false);
        } else {
          onDragFloatingMove(d.dx / (scale || 1), d.dy / (scale || 1), true);
        }
        return;
      }
      const el = cardRef.current;
      if (el) {
        el.style.transform = '';
        el.style.left = `${left}px`;
        el.style.top = `${top}px`;
        el.style.width = `${timeline.anchor.width * scale}px`;
        el.style.height = `${timeline.anchor.height * scale}px`;
      }
      if (!d || (Math.abs(d.dx) < 2 && Math.abs(d.dy) < 2)) return;
      const s = scale || 1;
      const dxLog = Math.round(d.dx / s);
      const dyLog = Math.round(d.dy / s);
      if (d.kind === 'move') {
        onUpdateAnchor(timeline.id, {
          ...d.origAnchor,
          offsetX: (d.origAnchor.offsetX ?? 0) + dxLog,
          offsetY: (d.origAnchor.offsetY ?? 0) + dyLog,
        });
      } else if (d.edge) {
        let offsetX = d.origAnchor.offsetX ?? 0;
        let offsetY = d.origAnchor.offsetY ?? 0;
        let width = d.origAnchor.width;
        let height = d.origAnchor.height;
        if (d.edge.includes('e')) width = Math.max(220, width + dxLog);
        if (d.edge.includes('s')) height = Math.max(96, height + dyLog);
        if (d.edge.includes('w')) {
          const nw = Math.max(220, width - dxLog);
          offsetX += width - nw;
          width = nw;
        }
        if (d.edge.includes('n')) {
          const nh = Math.max(96, height - dyLog);
          offsetY += height - nh;
          height = nh;
        }
        onUpdateAnchor(timeline.id, { ...d.origAnchor, offsetX, offsetY, width, height });
      }
    };
    window.addEventListener('pointermove', onMove, true);
    window.addEventListener('pointerup', onUp, true);
  };

  const indexFromClientX = (clientX: number): number => {
    const track = trackRef.current;
    if (!track || periods.length === 0) return 0;
    const rect = track.getBoundingClientRect();
    const cellW = periodWidthPx(timeline.level) * (scale || 1);
    const rel = clientX - rect.left;
    return Math.max(0, Math.min(periods.length - 1, Math.floor(rel / cellW)));
  };

  const startBlockDrag = (
    kind: 'select' | 'extendLeft' | 'extendRight',
    idx: number,
    e: ReactPointerEvent<HTMLElement>,
  ) => {
    if (e.button !== 0 || periods.length === 0) return;
    e.stopPropagation();
    onSelect(timeline.id, false);
    const fixedStart = selectedIndices?.lo ?? idx;
    const fixedEnd = selectedIndices?.hi ?? idx;
    blockDragRef.current = {
      kind,
      anchorIdx: idx,
      fixedStart,
      fixedEnd,
      curStart: kind === 'select' ? idx : fixedStart,
      curEnd: kind === 'select' ? idx : fixedEnd,
    };
    setDragSelection({
      startIdx: blockDragRef.current.curStart,
      endIdx: blockDragRef.current.curEnd,
    });

    const onMove = (ev: PointerEvent) => {
      const bd = blockDragRef.current;
      if (!bd) return;
      const hoverIdx = indexFromClientX(ev.clientX);
      if (bd.kind === 'select') {
        bd.curStart = bd.anchorIdx;
        bd.curEnd = hoverIdx;
      } else if (bd.kind === 'extendLeft') {
        bd.curStart = Math.min(hoverIdx, bd.fixedEnd);
        bd.curEnd = bd.fixedEnd;
      } else {
        bd.curStart = bd.fixedStart;
        bd.curEnd = Math.max(hoverIdx, bd.fixedStart);
      }
      setDragSelection({ startIdx: bd.curStart, endIdx: bd.curEnd });
    };

    const onUp = () => {
      window.removeEventListener('pointermove', onMove, true);
      window.removeEventListener('pointerup', onUp, true);
      const bd = blockDragRef.current;
      blockDragRef.current = undefined;
      setDragSelection(undefined);
      if (!bd) return;
      const lo = Math.min(bd.curStart, bd.curEnd);
      const hi = Math.max(bd.curStart, bd.curEnd);
      const pLo = periods[lo];
      const pHi = periods[hi];
      if (pLo && pHi) {
        onSetRange(timeline.id, pLo.startDate, pHi.endDate);
      }
    };

    window.addEventListener('pointermove', onMove, true);
    window.addEventListener('pointerup', onUp, true);
  };

  const cellW = periodWidthPx(timeline.level);
  const trackWidth = periods.length * cellW;

  return (
    <>
      <div
        ref={cardRef}
        className={`timeline-card${selected ? ' selected' : ''}`}
        data-timeline-id={timeline.id}
        data-timeline-name={timeline.name}
        role="region"
        aria-label={`Timeline ${timeline.caption}`}
        style={{
          left,
          top,
          width: (boxOverride ? boxOverride.width : timeline.anchor.width) * scale,
          height: (boxOverride ? boxOverride.height : timeline.anchor.height) * scale,
          background: styleSpec.cardBg,
          borderColor: selected ? '#5b9bd5' : styleSpec.cardBorder,
          zIndex: 10 + (timeline.zIndex ?? 0),
          ...(styleSpec.fontFamily ? { fontFamily: styleSpec.fontFamily } : {}),
          ...(styleSpec.fontSize ? { fontSize: `${styleSpec.fontSize}pt` } : {}),
        }}
        onPointerDown={e => {
          if (e.button !== 0) return;
          const target = e.target as HTMLElement;
          if (target.closest('.timeline-block, .timeline-block-handle, .timeline-level-select, .timeline-clear-btn, .slicer-handle')) {
            return;
          }
          startDrag('move', e);
        }}
        onContextMenu={e => {
          e.preventDefault();
          e.stopPropagation();
          if (!selected) onSelect(timeline.id, false);
          arrangeController.resetSubmenu();
          setContextMenu({ x: e.clientX, y: e.clientY });
        }}
      >
        {showHeader && (
          <div
            className="timeline-header"
            style={{
              background: styleSpec.headerBg,
              color: styleSpec.headerText,
              fontWeight: styleSpec.headerBold === false ? 400 : 600,
              fontStyle: styleSpec.headerItalic ? 'italic' : undefined,
            }}
          >
            <span className="timeline-caption" title={timeline.caption}>{timeline.caption}</span>
            <button
              type="button"
              className={`timeline-clear-btn${isFiltered ? ' is-active' : ''}`}
              aria-label={`Clear Filter ${timeline.caption}`}
              title={isFiltered ? 'Clear Filter' : 'No filter applied'}
              disabled={!isFiltered}
              onClick={e => {
                e.stopPropagation();
                onSetRange(timeline.id, undefined, undefined);
              }}
            >
              <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                <path d="M2 3h12L9.5 8.2v4.3l-3 1.5V8.2L2 3z" stroke="currentColor" strokeWidth="1.2" strokeLinejoin="round" />
                {isFiltered && <path d="M11 11l3 3m0-3l-3 3" stroke="#ef4444" strokeWidth="1.4" strokeLinecap="round" />}
              </svg>
            </button>
          </div>
        )}

        {(showSelectionLabel || showTimeLevel) && (
          <div className="timeline-meta-row">
            {showSelectionLabel ? (
              <span className="timeline-selection-label" style={{ color: styleSpec.selectionLabelText }}>
                {selectionLabelText}
              </span>
            ) : <span />}
            {showTimeLevel && (
              <select
                className="timeline-level-select"
                aria-label="Timeline level"
                value={timeline.level}
                style={{ color: styleSpec.timeLevelText }}
                onClick={e => e.stopPropagation()}
                onChange={e => {
                  const lvl = e.currentTarget.value as TimelineLevel;
                  if (timelineLevels.includes(lvl)) {
                    onUpdateTimeline?.(timeline.id, { level: lvl });
                  }
                }}
              >
                {timelineLevels.map(lvl => (
                  <option key={lvl} value={lvl}>{timelineLevelLabels[lvl]}</option>
                ))}
              </select>
            )}
          </div>
        )}

        <div
          className={`timeline-scroll-area${showScrollbar ? '' : ' no-scrollbar'}`}
          onPointerDown={e => e.stopPropagation()}
        >
          {periods.length === 0 ? (
            <div className="timeline-empty">No valid dates in field &ldquo;{timeline.fieldName}&rdquo;.</div>
          ) : (
            <div ref={trackRef} className="timeline-track" style={{ width: trackWidth }}>
              <div className="timeline-group-row">
                {groupHeaders.map(g => (
                  <div
                    key={`${g.startIdx}-${g.label}`}
                    className="timeline-group-label"
                    style={{ width: g.span * cellW, color: styleSpec.periodLabel1Text }}
                  >
                    {g.label}
                  </div>
                ))}
              </div>
              <div className="timeline-period-row">
                {periods.map(p => (
                  <div
                    key={p.key}
                    className="timeline-period-label"
                    style={{ width: cellW, color: styleSpec.periodLabel2Text }}
                  >
                    {p.label}
                  </div>
                ))}
              </div>
              <div
                className="timeline-blocks-row"
                style={{ background: styleSpec.unselectedSpaceBg }}
              >
                {periods.map((p, idx) => {
                  const isSelected = Boolean(selectedIndices && idx >= selectedIndices.lo && idx <= selectedIndices.hi);
                  const hasData = bounds ? periodHasData(p, bounds.populatedDates) : true;
                  const isStart = Boolean(selectedIndices && idx === selectedIndices.lo);
                  const isEnd = Boolean(selectedIndices && idx === selectedIndices.hi);
                  return (
                    <div
                      key={p.key}
                      role="button"
                      tabIndex={0}
                      aria-pressed={isSelected}
                      aria-label={`${p.label} ${p.groupLabel}`.trim()}
                      className={`timeline-block${isSelected ? ' is-selected' : ''}${hasData ? '' : ' no-data'}`}
                      style={{
                        width: cellW,
                        background: isSelected ? styleSpec.selectedBlockBg : styleSpec.unselectedBlockBg,
                        borderColor: isSelected ? styleSpec.selectedBlockBorder : 'transparent',
                      }}
                      onPointerDown={e => startBlockDrag('select', idx, e)}
                      onKeyDown={e => {
                        if (e.key === 'Enter' || e.key === ' ') {
                          e.preventDefault();
                          onSetRange(timeline.id, p.startDate, p.endDate);
                        }
                      }}
                    >
                      {isStart && (
                        <span
                          className="timeline-block-handle is-left"
                          aria-label="Adjust timeline start"
                          onPointerDown={e => startBlockDrag('extendLeft', idx, e)}
                        />
                      )}
                      {isEnd && (
                        <span
                          className="timeline-block-handle is-right"
                          aria-label="Adjust timeline end"
                          onPointerDown={e => startBlockDrag('extendRight', idx, e)}
                        />
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </div>

        {selected && !suppressSelectionChrome && resizeEdges.map(edge => (
          <div
            key={edge}
            className={`slicer-handle slicer-handle-${edge}`}
            onPointerDown={e => startDrag('resize', e, edge)}
          />
        ))}
      </div>

      {contextMenu && createPortal(
        <div
          ref={menuRef}
          role="menu"
          aria-label="Timeline context menu"
          className="ribbon-flyout drawing-context-menu"
          style={{
            position: 'fixed',
            left: `${menuPos ? menuPos.left : Math.max(8, Math.min(contextMenu.x, window.innerWidth - 236))}px`,
            top: `${menuPos ? menuPos.top : Math.max(8, Math.min(contextMenu.y, window.innerHeight - 400))}px`,
            maxHeight: 'calc(100vh - 16px)',
            overflowY: 'auto',
          }}
          onPointerDown={e => e.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
              onCut?.();
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <circle cx="4.5" cy="12" r="2" stroke="currentColor" strokeWidth="1.2" />
                <circle cx="11.5" cy="12" r="2" stroke="currentColor" strokeWidth="1.2" />
                <path d="M5.8 10.3L11.5 2.5M10.2 10.3L4.5 2.5" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">Cut</span>
          </button>
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
              onCopy?.();
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <rect x="3" y="2.5" width="7" height="9" rx="1" stroke="currentColor" strokeWidth="1.2" />
                <rect x="6" y="4.5" width="7" height="9" rx="1" fill="var(--panel, #222)" stroke="currentColor" strokeWidth="1.2" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">Copy</span>
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={!hasClipboardFloating}
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
              onPaste?.();
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <rect x="3" y="4" width="10" height="10" rx="1" stroke="currentColor" strokeWidth="1.2" />
                <rect x="5.5" y="2" width="5" height="3" rx="0.6" stroke="currentColor" strokeWidth="1.1" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">Paste</span>
          </button>
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onMouseEnter={arrangeController.closeSubmenuImmediate}
              onClick={() => {
                setContextMenu(undefined);
                arrangeController.resetSubmenu();
                onRefreshTimeline?.(timeline.id);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true">
                <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                  <path d="M13 8a5 5 0 1 1-1.3-3.4M13 2.5v3h-3" stroke="#4ec968" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
                </svg>
              </span>
              <span className="ribbon-flyout-label">Refresh</span>
            </button>
          </div>
          <button
            type="button"
            role="menuitem"
            disabled={!isFiltered}
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
              onSetRange(timeline.id, undefined, undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <path d="M2 3h11L8.8 8v4.5l-2.3 1.2V8L2 3z" stroke="currentColor" strokeWidth="1.1" strokeLinejoin="round" />
                <path d="M10.5 10l3.5 3.5M14 10l-3.5 3.5" stroke="#e05555" strokeWidth="1.4" strokeLinecap="round" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">Clear Filter from &ldquo;{timeline.caption}&rdquo;</span>
          </button>
          {onOpenReportConnections && (
            <button
              type="button"
              role="menuitem"
              onMouseEnter={arrangeController.closeSubmenuImmediate}
              onClick={() => {
                setContextMenu(undefined);
                arrangeController.resetSubmenu();
                onOpenReportConnections(timeline.id);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true">
                <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                  <rect x="2" y="2.5" width="5.5" height="6.5" stroke="currentColor" strokeWidth="1.1" />
                  <rect x="8.5" y="7" width="5.5" height="6.5" stroke="#5aa9e6" strokeWidth="1.1" />
                  <path d="M8.5 3.5h3v2" stroke="#5aa9e6" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
                </svg>
              </span>
              <span className="ribbon-flyout-label">Report Connections...</span>
            </button>
          )}
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
              onDelete(timeline.id);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <path d="M4 4l8 8M12 4l-8 8" stroke="#e05555" strokeWidth="1.6" strokeLinecap="round" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">Remove Timeline</span>
          </button>
          <ArrangeContextSection
            controller={arrangeController}
            canGroup={canGroup}
            canRegroup={canRegroup}
            canUngroup={canUngroup}
            onGroup={onGroup}
            onRegroup={onRegroup}
            onUngroup={onUngroup}
            onReorder={action => onReorderTimeline?.(timeline.id, action)}
            onCloseMenu={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
            }}
          />
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onMouseEnter={arrangeController.closeSubmenuImmediate}
              onClick={() => {
                setContextMenu(undefined);
                arrangeController.resetSubmenu();
                onOpenAltText?.(timeline.id);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true">
                <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                  <rect x="2" y="3" width="12" height="10" rx="1.2" stroke="currentColor" strokeWidth="1.1" />
                  <path d="M4.5 6.5h7M4.5 9.5h4.5" stroke="#5aa9e6" strokeWidth="1.2" strokeLinecap="round" />
                </svg>
              </span>
              <span className="ribbon-flyout-label">View Alt Text...</span>
            </button>
          </div>
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
              onOpenSizeProperties?.(timeline.id);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <path d="M5 2v12M3 4l2-2 2 2M3 12l2 2 2-2" stroke="#5aa9e6" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M9 5h5M9 8h5M9 11h5" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">Size and Properties...</span>
          </button>
        </div>,
        globalThis.document.body,
      )}
    </>
  );
}
