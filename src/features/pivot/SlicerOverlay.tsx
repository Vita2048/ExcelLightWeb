import { useEffect, useLayoutEffect, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent } from 'react';
import { createPortal } from 'react-dom';
import { extractPivotRecords, formatPivotItemLabel } from '../../calculation/pivot-engine';
import { resolveSlicerStyle, type SlicerAnchor, type SlicerDocument } from '../../core/slicer';
import type { SlicerPatch, SlicerReorderAction } from '../../application/slicer-commands';
import type { WorkbookDocument } from '../../core/workbook';
import { positionRibbonPopup } from '../shell/RibbonFlyout';

type ResizeEdge = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
const resizeEdges: readonly ResizeEdge[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

export interface SlicerOverlayItemProps {
  readonly slicer: SlicerDocument;
  readonly document: WorkbookDocument;
  readonly left: number;
  readonly top: number;
  readonly scale: number;
  readonly selected: boolean;
  readonly onSelect: (slicerId: string) => void;
  readonly onSetSelection: (slicerId: string, selectedItems: readonly string[] | undefined) => void;
  readonly onUpdateAnchor: (slicerId: string, anchor: SlicerAnchor) => void;
  readonly onUpdateSlicer?: (slicerId: string, patch: SlicerPatch) => void;
  readonly onReorderSlicer?: (slicerId: string, action: SlicerReorderAction) => void;
  readonly onRefreshSlicer?: (slicerId: string) => void;
  readonly onDelete: (slicerId: string) => void;
  readonly onOpenReportConnections?: (slicerId: string) => void;
  readonly onOpenSettings?: (slicerId: string) => void;
}

export function SlicerOverlayItem({
  slicer,
  document,
  left,
  top,
  scale,
  selected,
  onSelect,
  onSetSelection,
  onUpdateAnchor,
  onUpdateSlicer,
  onReorderSlicer,
  onRefreshSlicer,
  onDelete,
  onOpenReportConnections,
  onOpenSettings,
}: SlicerOverlayItemProps) {
  const [multiSelect, setMultiSelect] = useState(false);
  const [contextMenu, setContextMenu] = useState<{ x: number; y: number } | undefined>(undefined);
  const [contextSubmenu, setContextSubmenu] = useState<'bringToFront' | 'sendToBack' | undefined>(undefined);
  const cardRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const submenuRef = useRef<HTMLDivElement | null>(null);
  const bringSubTriggerRef = useRef<HTMLButtonElement | null>(null);
  const sendSubTriggerRef = useRef<HTMLButtonElement | null>(null);
  const submenuCloseTimerRef = useRef<number | undefined>(undefined);
  const rafRef = useRef<number | undefined>(undefined);
  const dragRef = useRef<{
    kind: 'move' | 'resize';
    edge?: ResizeEdge;
    startX: number;
    startY: number;
    origAnchor: SlicerAnchor;
    dx: number;
    dy: number;
  } | undefined>(undefined);

  const styleSpec = resolveSlicerStyle(slicer.style, document.customSlicerStyles);
  const showHeader = slicer.showHeader !== false;
  const sortOrder = slicer.sortOrder ?? 'asc';
  const buttonHeight = slicer.buttonHeight ?? 26;

  const sourceDepsRef = useRef<{
    pivots: readonly NonNullable<WorkbookDocument['pivots']>[number][];
    sourceCells: readonly (readonly unknown[] | undefined)[];
    fieldName: string;
    sortOrder: 'asc' | 'desc';
    items: readonly string[];
  } | undefined>(undefined);

  const distinctItems = useMemo(() => {
    const pivots = (document.pivots ?? []).filter(p => slicer.pivotIds.includes(p.id));
    const sourceCells = pivots.map(p => {
      const src = p.source;
      if (src.kind === 'range') {
        return document.sheets.find(s => s.id === src.area.sheetId)?.cells;
      }
      if (src.kind === 'consolidation') {
        const first = src.rangeSets.find(rs => !rs.area.invalid);
        return first ? document.sheets.find(s => s.id === first.area.sheetId)?.cells : undefined;
      }
      const tbl = document.names.find(n => n.id === src.tableId);
      const sheetId = tbl?.area.sheetId;
      return sheetId ? document.sheets.find(s => s.id === sheetId)?.cells : undefined;
    });
    const prev = sourceDepsRef.current;
    if (
      prev &&
      prev.fieldName === slicer.fieldName &&
      prev.sortOrder === sortOrder &&
      prev.pivots.length === pivots.length &&
      prev.pivots.every((p, i) => p.source === pivots[i]!.source && p.fieldGroups === pivots[i]!.fieldGroups) &&
      prev.sourceCells.length === sourceCells.length &&
      prev.sourceCells.every((c, i) => c === sourceCells[i])
    ) {
      return prev.items;
    }
    const items = new Set<string>();
    for (const pivot of pivots) {
      const { records } = extractPivotRecords(document, pivot.source, pivot.fieldGroups);
      for (const rec of records) {
        items.add(formatPivotItemLabel(rec[slicer.fieldName] ?? null));
      }
    }
    const sorted = [...items].sort((a, b) => a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' }));
    const result = sortOrder === 'desc' ? sorted.reverse() : sorted;
    sourceDepsRef.current = { pivots, sourceCells, fieldName: slicer.fieldName, sortOrder, items: result };
    return result;
  }, [document, slicer.pivotIds, slicer.fieldName, sortOrder]);

  const activeSet = useMemo(
    () => slicer.selectedItems?.length ? new Set(slicer.selectedItems.map(x => x.toLowerCase())) : undefined,
    [slicer.selectedItems],
  );
  const isFiltered = Boolean(activeSet && activeSet.size > 0 && activeSet.size < distinctItems.length);

  function clearSubmenuCloseTimer() {
    if (submenuCloseTimerRef.current !== undefined) {
      window.clearTimeout(submenuCloseTimerRef.current);
      submenuCloseTimerRef.current = undefined;
    }
  }

  function openContextSubmenu(kind: 'bringToFront' | 'sendToBack') {
    clearSubmenuCloseTimer();
    setContextSubmenu(kind);
  }

  function closeContextSubmenuImmediate() {
    clearSubmenuCloseTimer();
    setContextSubmenu(undefined);
  }

  function scheduleSubmenuClose() {
    clearSubmenuCloseTimer();
    submenuCloseTimerRef.current = window.setTimeout(() => {
      submenuCloseTimerRef.current = undefined;
      setContextSubmenu(undefined);
    }, 120);
  }

  useEffect(() => () => clearSubmenuCloseTimer(), []);

  useLayoutEffect(() => {
    if (!contextMenu || !contextSubmenu || !submenuRef.current) return;
    const trigger = contextSubmenu === 'bringToFront' ? bringSubTriggerRef.current : sendSubTriggerRef.current;
    if (!trigger) return;
    positionRibbonPopup(trigger, submenuRef.current, true);
  }, [contextMenu, contextSubmenu]);

  useEffect(() => {
    if (!contextMenu) {
      clearSubmenuCloseTimer();
      setContextSubmenu(undefined);
      return;
    }
    const onPointerDown = (e: PointerEvent) => {
      const target = e.target as Node;
      if (menuRef.current?.contains(target) || submenuRef.current?.contains(target)) return;
      setContextMenu(undefined);
      setContextSubmenu(undefined);
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (contextSubmenu) setContextSubmenu(undefined);
        else setContextMenu(undefined);
      }
    };
    window.addEventListener('pointerdown', onPointerDown, true);
    window.addEventListener('keydown', onKeyDown, true);
    return () => {
      window.removeEventListener('pointerdown', onPointerDown, true);
      window.removeEventListener('keydown', onKeyDown, true);
    };
  }, [contextMenu, contextSubmenu]);

  useEffect(() => () => {
    if (rafRef.current !== undefined) {
      cancelAnimationFrame(rafRef.current);
      rafRef.current = undefined;
    }
  }, []);

  function computeRect(anchor: SlicerAnchor, delta?: { dx: number; dy: number; kind: 'move' | 'resize'; edge?: ResizeEdge }) {
    let w = anchor.width * scale;
    let h = anchor.height * scale;
    let tx = 0;
    let ty = 0;
    if (delta) {
      if (delta.kind === 'move') {
        tx = delta.dx;
        ty = delta.dy;
      } else if (delta.edge) {
        if (delta.edge.includes('e')) w += delta.dx;
        if (delta.edge.includes('s')) h += delta.dy;
        if (delta.edge.includes('w')) {
          const nextW = Math.max(120, w - delta.dx);
          tx = w - nextW;
          w = nextW;
        }
        if (delta.edge.includes('n')) {
          const nextH = Math.max(110, h - delta.dy);
          ty = h - nextH;
          h = nextH;
        }
      }
    }
    return {
      widthPx: Math.max(120, w),
      heightPx: Math.max(110, h),
      tx,
      ty,
    };
  }

  const { widthPx, heightPx } = computeRect(slicer.anchor);

  function startPointer(event: ReactPointerEvent, kind: 'move' | 'resize', edge?: ResizeEdge) {
    if (event.button !== 0) return;
    event.stopPropagation();
    if (!selected) onSelect(slicer.id);
    dragRef.current = {
      kind,
      ...(edge ? { edge } : {}),
      startX: event.clientX,
      startY: event.clientY,
      origAnchor: slicer.anchor,
      dx: 0,
      dy: 0,
    };
    (event.currentTarget as HTMLElement).setPointerCapture(event.pointerId);
  }

  function movePointer(event: ReactPointerEvent) {
    const st = dragRef.current;
    if (!st) return;
    event.stopPropagation();
    st.dx = event.clientX - st.startX;
    st.dy = event.clientY - st.startY;
    if (rafRef.current !== undefined) return;
    rafRef.current = requestAnimationFrame(() => {
      rafRef.current = undefined;
      const cur = dragRef.current;
      const node = cardRef.current;
      if (!cur || !node) return;
      if (cur.kind === 'move') {
        node.style.transform = `translate3d(${cur.dx}px, ${cur.dy}px, 0)`;
      } else {
        const nextRect = computeRect(cur.origAnchor, { dx: cur.dx, dy: cur.dy, kind: cur.kind, ...(cur.edge ? { edge: cur.edge } : {}) });
        node.style.left = `${left + nextRect.tx}px`;
        node.style.top = `${top + nextRect.ty}px`;
        node.style.width = `${nextRect.widthPx}px`;
        node.style.height = `${nextRect.heightPx}px`;
      }
    });
  }

  function endPointer(event: ReactPointerEvent) {
    const st = dragRef.current;
    if (!st) return;
    event.stopPropagation();
    if (rafRef.current !== undefined) {
      cancelAnimationFrame(rafRef.current);
      rafRef.current = undefined;
    }
    dragRef.current = undefined;
    try { (event.currentTarget as HTMLElement).releasePointerCapture(event.pointerId); } catch { /* ignore */ }
    const node = cardRef.current;
    if (event.type === 'pointercancel') {
      if (node) {
        node.style.transform = '';
        node.style.left = `${left}px`;
        node.style.top = `${top}px`;
        node.style.width = `${widthPx}px`;
        node.style.height = `${heightPx}px`;
      }
      return;
    }
    if (Math.abs(st.dx) < 2 && Math.abs(st.dy) < 2) {
      if (node) node.style.transform = '';
      return;
    }
    if (st.kind === 'move') {
      if (node) {
        node.style.transform = '';
        node.style.left = `${left + st.dx}px`;
        node.style.top = `${top + st.dy}px`;
      }
      onUpdateAnchor(slicer.id, {
        ...st.origAnchor,
        offsetX: (st.origAnchor.offsetX ?? 0) + st.dx / scale,
        offsetY: (st.origAnchor.offsetY ?? 0) + st.dy / scale,
      });
    } else {
      const nextRect = computeRect(st.origAnchor, { dx: st.dx, dy: st.dy, kind: 'resize', ...(st.edge ? { edge: st.edge } : {}) });
      if (node) {
        node.style.left = `${left + nextRect.tx}px`;
        node.style.top = `${top + nextRect.ty}px`;
        node.style.width = `${nextRect.widthPx}px`;
        node.style.height = `${nextRect.heightPx}px`;
      }
      onUpdateAnchor(slicer.id, {
        ...st.origAnchor,
        offsetX: (st.origAnchor.offsetX ?? 0) + nextRect.tx / scale,
        offsetY: (st.origAnchor.offsetY ?? 0) + nextRect.ty / scale,
        width: nextRect.widthPx / scale,
        height: nextRect.heightPx / scale,
      });
    }
  }

  function handleItemClick(item: string, ctrlKey: boolean) {
    onSelect(slicer.id);
    if (multiSelect || ctrlKey) {
      const next = new Set(activeSet ? distinctItems.filter(i => activeSet.has(i.toLowerCase())) : distinctItems);
      const match = distinctItems.find(i => i.toLowerCase() === item.toLowerCase()) ?? item;
      if (next.has(match)) {
        if (next.size > 1) next.delete(match);
      } else {
        next.add(match);
      }
      onSetSelection(slicer.id, next.size >= distinctItems.length ? undefined : [...next]);
    } else {
      onSetSelection(slicer.id, [item]);
    }
  }

  return (
    <div
      ref={cardRef}
      className={`slicer-card${selected ? ' selected' : ''}`}
      role="region"
      aria-label={`${slicer.caption} slicer`}
      tabIndex={0}
      style={{
        left: `${left}px`,
        top: `${top}px`,
        width: `${widthPx}px`,
        height: `${heightPx}px`,
        zIndex: 10 + (slicer.zIndex ?? 0),
        background: styleSpec.cardBg,
        ...(styleSpec.cardBorder ? { borderColor: styleSpec.cardBorder } : {}),
        ...(styleSpec.fontFamily ? { fontFamily: styleSpec.fontFamily } : {}),
        ...(styleSpec.fontSize !== undefined ? { fontSize: `${styleSpec.fontSize}px` } : {}),
        ...(styleSpec.hoverSelectedBg ? { '--slicer-hover-sel-bg': styleSpec.hoverSelectedBg } : {}),
        ...(styleSpec.hoverUnselectedBg ? { '--slicer-hover-unsel-bg': styleSpec.hoverUnselectedBg } : {}),
      } as React.CSSProperties}
      onPointerDown={event => {
        const target = event.target as HTMLElement;
        if (target.closest('.slicer-item, .slicer-icon-btn, .slicer-handle, .slicer-context-menu')) {
          event.stopPropagation();
          if (!selected) onSelect(slicer.id);
          return;
        }
        startPointer(event, 'move');
      }}
      onPointerMove={movePointer}
      onPointerUp={endPointer}
      onPointerCancel={endPointer}
      onLostPointerCapture={endPointer}
      onContextMenu={event => {
        event.preventDefault();
        event.stopPropagation();
        onSelect(slicer.id);
        setContextMenu({ x: event.clientX, y: event.clientY });
      }}
      onKeyDown={event => {
        if (event.key === 'Delete' && selected) {
          event.preventDefault();
          event.stopPropagation();
          onDelete(slicer.id);
        }
      }}
    >
      {showHeader && (
        <div
          className="slicer-header"
          style={{ background: styleSpec.headerBg }}
        >
          <span
            className="slicer-caption"
            title={slicer.caption}
            style={{
              ...(styleSpec.headerText ? { color: styleSpec.headerText } : {}),
              ...(styleSpec.headerBold !== undefined ? { fontWeight: styleSpec.headerBold ? 700 : 400 } : {}),
              ...(styleSpec.headerItalic !== undefined ? { fontStyle: styleSpec.headerItalic ? 'italic' : 'normal' } : {}),
            }}
          >
            {slicer.caption}
          </span>
          <div className="slicer-header-actions">
            <button
              type="button"
              className={`slicer-icon-btn${multiSelect ? ' active' : ''}`}
              aria-label="Multi-Select"
              aria-pressed={multiSelect}
              title="Multi-Select"
              onClick={() => setMultiSelect(m => !m)}
            >
              <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                <path d="M2 4h5M9 4h5M2 8h5M9 8h5M2 12h5" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
                <path d="M9.5 11.5l1.6 1.6 3-3.2" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </button>
            <button
              type="button"
              className="slicer-icon-btn"
              aria-label="Clear Filter"
              title="Clear Filter"
              disabled={!isFiltered}
              onClick={() => onSetSelection(slicer.id, undefined)}
            >
              <svg width="13" height="13" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                <path d="M2 3h12l-4.5 5v4.5L6.5 14V8L2 3z" stroke="currentColor" strokeWidth="1.2" strokeLinejoin="round" />
                {isFiltered && <path d="M11 10l3.5 3.5M14.5 10L11 13.5" stroke="#e05555" strokeWidth="1.4" strokeLinecap="round" />}
              </svg>
            </button>
          </div>
        </div>
      )}

      <div
        className="slicer-items"
        style={{ gridTemplateColumns: `repeat(${Math.max(1, slicer.columns)}, minmax(0, 1fr))` }}
      >
        {distinctItems.map(item => {
          const isSelected = !activeSet || activeSet.has(item.toLowerCase());
          return (
            <button
              key={item}
              type="button"
              className={`slicer-item${isSelected ? ' selected' : ''}`}
              aria-pressed={isSelected}
              title={item}
              style={{
                minHeight: `${buttonHeight}px`,
                ...(isSelected ? {
                  background: styleSpec.selectedBg,
                  borderColor: styleSpec.selectedBorder,
                  color: styleSpec.selectedText,
                  ...(styleSpec.selectedBold !== undefined ? { fontWeight: styleSpec.selectedBold ? 700 : 400 } : {}),
                  ...(styleSpec.selectedItalic !== undefined ? { fontStyle: styleSpec.selectedItalic ? 'italic' : 'normal' } : {}),
                } : {
                  background: styleSpec.unselectedBg,
                  ...(styleSpec.unselectedBorder ? { borderColor: styleSpec.unselectedBorder } : {}),
                  ...(styleSpec.unselectedText ? { color: styleSpec.unselectedText } : {}),
                }),
              }}
              onClick={e => handleItemClick(item, e.ctrlKey || e.metaKey)}
            >
              {item}
            </button>
          );
        })}
      </div>

      {selected && resizeEdges.map(edge => (
        <div
          key={edge}
          className={`slicer-handle slicer-handle-${edge}`}
          aria-hidden="true"
          onPointerDown={e => startPointer(e, 'resize', edge)}
          onPointerMove={movePointer}
          onPointerUp={endPointer}
          onPointerCancel={endPointer}
          onLostPointerCapture={endPointer}
        />
      ))}

      {contextMenu && createPortal(
        <div
          ref={menuRef}
          className="slicer-context-menu"
          role="menu"
          aria-label={`${slicer.caption} slicer options`}
          style={{
            left: `${Math.max(8, Math.min(contextMenu.x, window.innerWidth - 236))}px`,
            top: `${Math.max(8, Math.min(contextMenu.y, window.innerHeight - 380))}px`,
          }}
          onPointerDown={e => e.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            onClick={() => {
              setContextMenu(undefined);
              onRefreshSlicer?.(slicer.id);
            }}
          >
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <path d="M13 8a5 5 0 1 1-1.3-3.4M13 2.5v3h-3" stroke="#4ec968" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
            <span>Refresh</span>
          </button>
          <div className="slicer-context-menu-sep" role="separator" />
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            onClick={() => {
              setContextMenu(undefined);
              onUpdateSlicer?.(slicer.id, { sortOrder: 'asc' });
            }}
          >
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <path d="M3 6.5L5 2l2 4.5M3.6 5.2h2.8M3 10h4l-4 4h4" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
              <path d="M11.5 2.5v11M9.5 11.5l2 2 2-2" stroke="#5aa9e6" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
            <span>{sortOrder === 'asc' ? '✓ ' : ''}Sort A to Z</span>
          </button>
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            onClick={() => {
              setContextMenu(undefined);
              onUpdateSlicer?.(slicer.id, { sortOrder: 'desc' });
            }}
          >
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <path d="M3 2.5h4l-4 4h4M3 13.5L5 9l2 4.5M3.6 12.2h2.8" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
              <path d="M11.5 2.5v11M9.5 11.5l2 2 2-2" stroke="#5aa9e6" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
            <span>{sortOrder === 'desc' ? '✓ ' : ''}Sort Z to A</span>
          </button>
          <div className="slicer-context-menu-sep" role="separator" />
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            disabled={!isFiltered}
            onClick={() => {
              onSetSelection(slicer.id, undefined);
              setContextMenu(undefined);
            }}
          >
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <path d="M2 3h11L8.8 8v4.5l-2.3 1.2V8L2 3z" stroke="currentColor" strokeWidth="1.1" strokeLinejoin="round" />
              <path d="M10.5 10l3.5 3.5M14 10l-3.5 3.5" stroke="#e05555" strokeWidth="1.4" strokeLinecap="round" />
            </svg>
            <span>Clear Filter from &ldquo;{slicer.caption}&rdquo;</span>
          </button>
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            onClick={() => {
              setMultiSelect(m => !m);
              setContextMenu(undefined);
            }}
          >
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <path d="M2 4h5M2 8h5M2 12h5" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
              <path d="M9.5 4l1.4 1.4 2.6-2.8M9.5 8l1.4 1.4 2.6-2.8M9.5 12l1.4 1.4 2.6-2.8" stroke="#5aa9e6" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
            <span>{multiSelect ? '✓ ' : ''}Multi-Select &ldquo;{slicer.caption}&rdquo;</span>
          </button>
          <div className="slicer-context-menu-sep" role="separator" />
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            onClick={() => {
              setContextMenu(undefined);
              onOpenReportConnections?.(slicer.id);
            }}
          >
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <rect x="2" y="2.5" width="5.5" height="6.5" stroke="currentColor" strokeWidth="1.1" />
              <rect x="8.5" y="7" width="5.5" height="6.5" stroke="#5aa9e6" strokeWidth="1.1" />
              <path d="M8.5 3.5h3v2" stroke="#5aa9e6" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
            </svg>
            <span>Report Connections...</span>
          </button>
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            onClick={() => {
              setContextMenu(undefined);
              onDelete(slicer.id);
            }}
          >
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <path d="M4 4l8 8M12 4l-8 8" stroke="#e05555" strokeWidth="1.6" strokeLinecap="round" />
            </svg>
            <span>Remove &ldquo;{slicer.caption}&rdquo;</span>
          </button>
          <div className="slicer-context-menu-sep" role="separator" />
          <div className="context-menu-split-row" role="none">
            <button
              type="button"
              role="menuitem"
              className="slicer-context-menu-item context-menu-split-main"
              onMouseEnter={closeContextSubmenuImmediate}
              onClick={() => {
                setContextMenu(undefined);
                setContextSubmenu(undefined);
                onReorderSlicer?.(slicer.id, 'bringToFront');
              }}
            >
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                <rect x="2" y="6" width="6" height="6" stroke="currentColor" strokeWidth="1" opacity="0.6" />
                <rect x="6" y="2.5" width="7" height="7" fill="#e59b3c" stroke="currentColor" strokeWidth="1" />
              </svg>
              <span>Bring to Front</span>
            </button>
            <button
              ref={bringSubTriggerRef}
              type="button"
              role="menuitem"
              className="slicer-context-menu-item context-menu-split-arrow"
              aria-label="Bring to Front options"
              aria-haspopup="menu"
              aria-expanded={contextSubmenu === 'bringToFront'}
              onMouseEnter={() => openContextSubmenu('bringToFront')}
              onMouseLeave={event => {
                const related = event.relatedTarget;
                if (!(related instanceof Node) || !submenuRef.current?.contains(related)) {
                  scheduleSubmenuClose();
                }
              }}
              onClick={() => openContextSubmenu('bringToFront')}
            >
              <span className="ribbon-submenu-chevron" aria-hidden="true" />
            </button>
          </div>
          <div className="context-menu-split-row" role="none">
            <button
              type="button"
              role="menuitem"
              className="slicer-context-menu-item context-menu-split-main"
              onMouseEnter={closeContextSubmenuImmediate}
              onClick={() => {
                setContextMenu(undefined);
                setContextSubmenu(undefined);
                onReorderSlicer?.(slicer.id, 'sendToBack');
              }}
            >
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                <rect x="2.5" y="6" width="7" height="7" fill="#e59b3c" stroke="currentColor" strokeWidth="1" />
                <rect x="7.5" y="2.5" width="6" height="6" stroke="currentColor" strokeWidth="1" opacity="0.6" />
              </svg>
              <span>Send to Back</span>
            </button>
            <button
              ref={sendSubTriggerRef}
              type="button"
              role="menuitem"
              className="slicer-context-menu-item context-menu-split-arrow"
              aria-label="Send to Back options"
              aria-haspopup="menu"
              aria-expanded={contextSubmenu === 'sendToBack'}
              onMouseEnter={() => openContextSubmenu('sendToBack')}
              onMouseLeave={event => {
                const related = event.relatedTarget;
                if (!(related instanceof Node) || !submenuRef.current?.contains(related)) {
                  scheduleSubmenuClose();
                }
              }}
              onClick={() => openContextSubmenu('sendToBack')}
            >
              <span className="ribbon-submenu-chevron" aria-hidden="true" />
            </button>
          </div>
          <div className="slicer-context-menu-sep" role="separator" />
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            onMouseEnter={closeContextSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              setContextSubmenu(undefined);
              onOpenSettings?.(slicer.id);
            }}
          >
            <svg width="15" height="15" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <rect x="2.5" y="2" width="11" height="12" rx="1" stroke="currentColor" strokeWidth="1.1" />
              <path d="M5 5.5h6M5 8.5h4M5 11.5h5" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" />
            </svg>
            <span>Slicer Settings...</span>
          </button>
        </div>,
        globalThis.document.body,
      )}
      {contextMenu && contextSubmenu && createPortal(
        <div
          ref={submenuRef}
          className="ribbon-flyout chart-context-menu context-menu-submenu"
          role="menu"
          aria-label={contextSubmenu === 'bringToFront' ? 'Bring to Front submenu' : 'Send to Back submenu'}
          style={{ position: 'fixed', zIndex: 910 }}
          onPointerDown={e => e.stopPropagation()}
          onMouseEnter={clearSubmenuCloseTimer}
          onMouseLeave={event => {
            const activeTrigger = contextSubmenu === 'bringToFront' ? bringSubTriggerRef.current : sendSubTriggerRef.current;
            const related = event.relatedTarget;
            if (!(related instanceof Node) || !activeTrigger?.contains(related)) {
              scheduleSubmenuClose();
            }
          }}
        >
          {contextSubmenu === 'bringToFront' && (
            <>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setContextMenu(undefined);
                  setContextSubmenu(undefined);
                  onReorderSlicer?.(slicer.id, 'bringToFront');
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true">
                  <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                    <rect x="2" y="6" width="6" height="6" stroke="currentColor" strokeWidth="1" opacity="0.6" />
                    <rect x="6" y="2.5" width="7" height="7" fill="#e59b3c" stroke="currentColor" strokeWidth="1" />
                  </svg>
                </span>
                <span className="ribbon-flyout-label">Bring to Front</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setContextMenu(undefined);
                  setContextSubmenu(undefined);
                  onReorderSlicer?.(slicer.id, 'bringForward');
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true">
                  <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                    <rect x="2.5" y="6.5" width="6" height="6" stroke="currentColor" strokeWidth="1" opacity="0.6" />
                    <rect x="6.5" y="3" width="6.5" height="6.5" fill="#e59b3c" stroke="currentColor" strokeWidth="1" />
                  </svg>
                </span>
                <span className="ribbon-flyout-label">Bring Forward</span>
              </button>
            </>
          )}
          {contextSubmenu === 'sendToBack' && (
            <>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setContextMenu(undefined);
                  setContextSubmenu(undefined);
                  onReorderSlicer?.(slicer.id, 'sendToBack');
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true">
                  <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                    <rect x="2.5" y="6" width="7" height="7" fill="#e59b3c" stroke="currentColor" strokeWidth="1" />
                    <rect x="7.5" y="2.5" width="6" height="6" stroke="currentColor" strokeWidth="1" opacity="0.6" />
                  </svg>
                </span>
                <span className="ribbon-flyout-label">Send to Back</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setContextMenu(undefined);
                  setContextSubmenu(undefined);
                  onReorderSlicer?.(slicer.id, 'sendBackward');
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true">
                  <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                    <rect x="3" y="6.5" width="6.5" height="6.5" fill="#e59b3c" stroke="currentColor" strokeWidth="1" />
                    <rect x="7" y="3" width="6" height="6" stroke="currentColor" strokeWidth="1" opacity="0.6" />
                  </svg>
                </span>
                <span className="ribbon-flyout-label">Send Backward</span>
              </button>
            </>
          )}
        </div>,
        globalThis.document.body,
      )}
    </div>
  );
}
