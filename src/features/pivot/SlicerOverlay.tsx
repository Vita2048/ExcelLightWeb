import { useEffect, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent } from 'react';
import { extractPivotRecords, formatPivotItemLabel } from '../../calculation/pivot-engine';
import { resolveSlicerStyle, type SlicerAnchor, type SlicerDocument } from '../../core/slicer';
import type { SlicerPatch } from '../../application/slicer-commands';
import type { WorkbookDocument } from '../../core/workbook';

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
  onDelete,
  onOpenReportConnections,
  onOpenSettings,
}: SlicerOverlayItemProps) {
  const [multiSelect, setMultiSelect] = useState(false);
  const [contextMenu, setContextMenu] = useState<{ x: number; y: number } | undefined>(undefined);
  const cardRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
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

  const styleSpec = resolveSlicerStyle(slicer.style);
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

  useEffect(() => {
    if (!contextMenu) return;
    const onPointerDown = (e: PointerEvent) => {
      if (menuRef.current?.contains(e.target as Node)) return;
      setContextMenu(undefined);
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setContextMenu(undefined);
    };
    window.addEventListener('pointerdown', onPointerDown, true);
    window.addEventListener('keydown', onKeyDown, true);
    return () => {
      window.removeEventListener('pointerdown', onPointerDown, true);
      window.removeEventListener('keydown', onKeyDown, true);
    };
  }, [contextMenu]);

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
        background: styleSpec.cardBg,
      }}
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
          <span className="slicer-caption" title={slicer.caption}>{slicer.caption}</span>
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
                } : {
                  background: styleSpec.unselectedBg,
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

      {contextMenu && (
        <div
          ref={menuRef}
          className="slicer-context-menu"
          role="menu"
          aria-label={`${slicer.caption} slicer options`}
          style={{ left: `${contextMenu.x}px`, top: `${contextMenu.y}px` }}
          onPointerDown={e => e.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            onClick={() => {
              setContextMenu(undefined);
              onUpdateSlicer?.(slicer.id, { sortOrder: 'asc' });
            }}
          >
            {sortOrder === 'asc' ? '✓ ' : ''}Sort A to Z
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
            {sortOrder === 'desc' ? '✓ ' : ''}Sort Z to A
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
            Clear Filter from &ldquo;{slicer.caption}&rdquo;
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
            Remove &ldquo;{slicer.caption}&rdquo;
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
            Report Connections...
          </button>
          <button
            type="button"
            role="menuitem"
            className="slicer-context-menu-item"
            onClick={() => {
              setContextMenu(undefined);
              onOpenSettings?.(slicer.id);
            }}
          >
            Slicer Settings...
          </button>
        </div>
      )}
    </div>
  );
}
