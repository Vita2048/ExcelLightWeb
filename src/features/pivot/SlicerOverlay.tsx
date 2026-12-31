import { useEffect, useLayoutEffect, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent } from 'react';
import { createPortal } from 'react-dom';
import { comparePivotLabels, extractPivotRecords, formatPivotItemLabel } from '../../calculation/pivot-engine';
import { resolveSlicerStyle, type SlicerAnchor, type SlicerDocument } from '../../core/slicer';
import type { SlicerPatch, SlicerReorderAction } from '../../application/slicer-commands';
import type { WorkbookDocument } from '../../core/workbook';
import { ArrangeContextSection, useFloatingArrangeSubmenu } from '../drawings/FloatingArrangeContext';

type ResizeEdge = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
const resizeEdges: readonly ResizeEdge[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

export interface SlicerOverlayItemProps {
  readonly slicer: SlicerDocument;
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
  readonly onOpenAltText?: ((slicerId: string) => void) | undefined;
  readonly onOpenSizeProperties?: ((slicerId: string) => void) | undefined;
  readonly onDragFloatingMove?: ((dx: number, dy: number, commit: boolean) => void) | undefined;
  readonly onSelect: (slicerId: string, additive?: boolean) => void;
  readonly onSetSelection: (slicerId: string, selectedItems: readonly string[] | undefined) => void;
  readonly onUpdateAnchor: (slicerId: string, anchor: SlicerAnchor) => void;
  readonly onUpdateSlicer?: (slicerId: string, patch: SlicerPatch) => void;
  readonly onReorderSlicer?: (slicerId: string, action: SlicerReorderAction) => void;
  readonly onRefreshSlicer?: (slicerId: string) => void;
  readonly onDelete: (slicerId: string) => void;
  readonly onOpenReportConnections?: (slicerId: string) => void;
  readonly onOpenSettings?: (slicerId: string) => void;
  readonly customSortLists?: readonly (readonly string[])[] | undefined;
}

export function SlicerOverlayItem({
  slicer,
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
  onOpenAltText,
  onOpenSizeProperties,
  onDragFloatingMove,
  onSelect,
  onSetSelection,
  onUpdateAnchor,
  onUpdateSlicer,
  onReorderSlicer,
  onRefreshSlicer,
  onDelete,
  onOpenReportConnections,
  onOpenSettings,
  customSortLists,
}: SlicerOverlayItemProps) {
  const [multiSelect, setMultiSelect] = useState(false);
  const [contextMenu, setContextMenu] = useState<{ x: number; y: number } | undefined>(undefined);
  const [menuPos, setMenuPos] = useState<{ left: number; top: number } | undefined>(undefined);
  const arrangeController = useFloatingArrangeSubmenu(Boolean(contextMenu));
  const cardRef = useRef<HTMLDivElement | null>(null);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const rafRef = useRef<number | undefined>(undefined);
  const dragRef = useRef<{
    kind: 'move' | 'resize';
    edge?: ResizeEdge;
    delegated?: boolean;
    startX: number;
    startY: number;
    origAnchor: SlicerAnchor;
    dx: number;
    dy: number;
  } | undefined>(undefined);

  const styleSpec = resolveSlicerStyle(slicer.style, document.customSlicerStyles);
  const showHeader = slicer.showHeader !== false;
  const sortOrder = slicer.sortOrder ?? 'asc';
  const useCustomLists = slicer.useCustomLists !== false;
  const buttonHeight = slicer.buttonHeight ?? 26;

  const sourceDepsRef = useRef<{
    pivots: readonly NonNullable<WorkbookDocument['pivots']>[number][];
    sourceCells: readonly (readonly unknown[] | undefined)[];
    fieldName: string;
    sortOrder: 'asc' | 'desc';
    useCustomLists: boolean;
    customSortLists: readonly (readonly string[])[] | undefined;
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
      prev.useCustomLists === useCustomLists &&
      prev.customSortLists === customSortLists &&
      prev.pivots.length === pivots.length &&
      prev.pivots.every((p, i) => p.source === pivots[i]!.source && p.fieldGroups === pivots[i]!.fieldGroups) &&
      prev.sourceCells.length === sourceCells.length &&
      prev.sourceCells.every((c, i) => c === sourceCells[i])
    ) {
      return prev.items;
    }
    const items = new Set<string>();
    for (const pivot of pivots) {
      const { records, fieldFormats } = extractPivotRecords(document, pivot.source, pivot.fieldGroups);
      const fmt = fieldFormats[slicer.fieldName];
      for (const rec of records) {
        items.add(formatPivotItemLabel(rec[slicer.fieldName] ?? null, fmt));
      }
    }
    const sorted = [...items].sort((a, b) => comparePivotLabels(a, b, useCustomLists, customSortLists));
    const result = sortOrder === 'desc' ? sorted.reverse() : sorted;
    sourceDepsRef.current = {
      pivots,
      sourceCells,
      fieldName: slicer.fieldName,
      sortOrder,
      useCustomLists,
      customSortLists,
      items: result,
    };
    return result;
  }, [document, slicer.pivotIds, slicer.fieldName, sortOrder, useCustomLists, customSortLists]);

  const activeSet = useMemo(
    () => slicer.selectedItems?.length ? new Set(slicer.selectedItems.map(x => x.toLowerCase())) : undefined,
    [slicer.selectedItems],
  );
  const isFiltered = Boolean(activeSet && activeSet.size > 0 && activeSet.size < distinctItems.length);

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

  const widthPx = boxOverride ? Math.max(120, boxOverride.width * scale) : computeRect(slicer.anchor).widthPx;
  const heightPx = boxOverride ? Math.max(110, boxOverride.height * scale) : computeRect(slicer.anchor).heightPx;

  function startPointer(event: ReactPointerEvent, kind: 'move' | 'resize', edge?: ResizeEdge) {
    if (event.button !== 0) return;
    event.stopPropagation();
    const additive = event.ctrlKey || event.metaKey || event.shiftKey;
    if (additive) {
      onSelect(slicer.id, true);
      return;
    }
    const delegated = kind === 'move' && selected && Boolean(onDragFloatingMove);
    if (!selected) onSelect(slicer.id, false);
    dragRef.current = {
      kind,
      delegated,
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
    if (st.delegated && onDragFloatingMove) {
      onDragFloatingMove(st.dx / (scale || 1), st.dy / (scale || 1), false);
      return;
    }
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
    if (st.delegated && onDragFloatingMove) {
      if (event.type === 'pointercancel' || (Math.abs(st.dx) < 2 && Math.abs(st.dy) < 2)) {
        onDragFloatingMove(0, 0, false);
      } else {
        onDragFloatingMove(st.dx / (scale || 1), st.dy / (scale || 1), true);
      }
      return;
    }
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
    onSelect(slicer.id, false);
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
          if (!selected) onSelect(slicer.id, false);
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
        onSelect(slicer.id, false);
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

      {selected && !suppressSelectionChrome && resizeEdges.map(edge => (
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
          className="ribbon-flyout drawing-context-menu"
          role="menu"
          aria-label={`${slicer.caption} slicer options`}
          style={{
            position: 'fixed',
            left: `${menuPos ? menuPos.left : Math.max(8, Math.min(contextMenu.x, window.innerWidth - 236))}px`,
            top: `${menuPos ? menuPos.top : Math.max(8, Math.min(contextMenu.y, window.innerHeight - 440))}px`,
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
                onRefreshSlicer?.(slicer.id);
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
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onMouseEnter={arrangeController.closeSubmenuImmediate}
              onClick={() => {
                setContextMenu(undefined);
                arrangeController.resetSubmenu();
                onUpdateSlicer?.(slicer.id, { sortOrder: 'asc' });
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true">
                <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                  <path d="M3 6.5L5 2l2 4.5M3.6 5.2h2.8M3 10h4l-4 4h4" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
                  <path d="M11.5 2.5v11M9.5 11.5l2 2 2-2" stroke="#5aa9e6" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
                </svg>
              </span>
              <span className="ribbon-flyout-label">{sortOrder === 'asc' ? '✓ ' : ''}Sort A to Z</span>
            </button>
          </div>
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
              onUpdateSlicer?.(slicer.id, { sortOrder: 'desc' });
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <path d="M3 2.5h4l-4 4h4M3 13.5L5 9l2 4.5M3.6 12.2h2.8" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
                <path d="M11.5 2.5v11M9.5 11.5l2 2 2-2" stroke="#5aa9e6" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">{sortOrder === 'desc' ? '✓ ' : ''}Sort Z to A</span>
          </button>
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              disabled={!isFiltered}
              onMouseEnter={arrangeController.closeSubmenuImmediate}
              onClick={() => {
                onSetSelection(slicer.id, undefined);
                setContextMenu(undefined);
                arrangeController.resetSubmenu();
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true">
                <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                  <path d="M2 3h11L8.8 8v4.5l-2.3 1.2V8L2 3z" stroke="currentColor" strokeWidth="1.1" strokeLinejoin="round" />
                  <path d="M10.5 10l3.5 3.5M14 10l-3.5 3.5" stroke="#e05555" strokeWidth="1.4" strokeLinecap="round" />
                </svg>
              </span>
              <span className="ribbon-flyout-label">Clear Filter from &ldquo;{slicer.caption}&rdquo;</span>
            </button>
          </div>
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setMultiSelect(m => !m);
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <path d="M2 4h5M2 8h5M2 12h5" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
                <path d="M9.5 4l1.4 1.4 2.6-2.8M9.5 8l1.4 1.4 2.6-2.8M9.5 12l1.4 1.4 2.6-2.8" stroke="#5aa9e6" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">{multiSelect ? '✓ ' : ''}Multi-Select &ldquo;{slicer.caption}&rdquo;</span>
          </button>
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onMouseEnter={arrangeController.closeSubmenuImmediate}
              onClick={() => {
                setContextMenu(undefined);
                arrangeController.resetSubmenu();
                onOpenReportConnections?.(slicer.id);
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
          </div>
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
              onDelete(slicer.id);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <path d="M4 4l8 8M12 4l-8 8" stroke="#e05555" strokeWidth="1.6" strokeLinecap="round" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">Remove &ldquo;{slicer.caption}&rdquo;</span>
          </button>
          <ArrangeContextSection
            controller={arrangeController}
            canGroup={canGroup}
            canRegroup={canRegroup}
            canUngroup={canUngroup}
            onGroup={onGroup}
            onRegroup={onRegroup}
            onUngroup={onUngroup}
            onReorder={action => onReorderSlicer?.(slicer.id, action)}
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
                onOpenAltText?.(slicer.id);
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
              onOpenSizeProperties?.(slicer.id);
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
          <button
            type="button"
            role="menuitem"
            onMouseEnter={arrangeController.closeSubmenuImmediate}
            onClick={() => {
              setContextMenu(undefined);
              arrangeController.resetSubmenu();
              onOpenSettings?.(slicer.id);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true">
              <svg width="15" height="15" viewBox="0 0 16 16" fill="none">
                <rect x="2.5" y="2" width="11" height="12" rx="1" stroke="currentColor" strokeWidth="1.1" />
                <path d="M5 5.5h6M5 8.5h4M5 11.5h5" stroke="currentColor" strokeWidth="1.1" strokeLinecap="round" />
              </svg>
            </span>
            <span className="ribbon-flyout-label">Slicer Settings...</span>
          </button>
        </div>,
        globalThis.document.body,
      )}
    </div>
  );
}
