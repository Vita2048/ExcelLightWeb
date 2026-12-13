import { useEffect, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent } from 'react';
import { formatAuditCellAddress, type WatchEntry } from '../../calculation/formula-auditing';
import { displayCellValue, formatCellValue } from '../../core/formats/cell-format';
import {
  findCell,
  resolvedCellStyle,
  type CellReference,
  type WorkbookDocument,
} from '../../core/workbook';
import { RibbonGlyph } from '../shell/RibbonFlyout';

export interface WatchWindowPaneProps {
  readonly workbookName: string;
  readonly document: WorkbookDocument;
  readonly entries: readonly WatchEntry[];
  readonly onAddWatch: () => void;
  readonly onDeleteWatches: (ids: readonly string[]) => void;
  readonly onNavigate: (target: CellReference) => void;
  readonly onClose: () => void;
}

interface FloatingRect {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

type ResizeEdge = 'n' | 's' | 'e' | 'w' | 'se';

const MIN_WIDTH = 360;
const MIN_HEIGHT = 150;
const MARGIN = 8;

function clampRect(rect: FloatingRect): FloatingRect {
  const vw = typeof window !== 'undefined' ? window.innerWidth : 1280;
  const vh = typeof window !== 'undefined' ? window.innerHeight : 720;
  const maxWidth = Math.max(MIN_WIDTH, vw - MARGIN * 2);
  const maxHeight = Math.max(MIN_HEIGHT, vh - MARGIN * 2);
  const width = Math.max(MIN_WIDTH, Math.min(rect.width, maxWidth));
  const height = Math.max(MIN_HEIGHT, Math.min(rect.height, maxHeight));
  const x = Math.max(MARGIN, Math.min(rect.x, Math.max(MARGIN, vw - width - MARGIN)));
  const y = Math.max(MARGIN, Math.min(rect.y, Math.max(MARGIN, vh - height - MARGIN)));
  return { x, y, width, height };
}

function initialFloatingRect(): FloatingRect {
  const vw = typeof window !== 'undefined' ? window.innerWidth : 1280;
  const vh = typeof window !== 'undefined' ? window.innerHeight : 720;
  const width = Math.min(580, Math.max(MIN_WIDTH, vw - 40));
  const height = Math.min(220, Math.max(MIN_HEIGHT, vh - 120));
  return clampRect({
    x: Math.round((vw - width) / 2),
    y: Math.max(60, vh - height - 56),
    width,
    height,
  });
}

/** Floating, movable, and resizable Watch Window displaying live values and formulas for watched cells. */
export function WatchWindowPane({
  workbookName,
  document,
  entries,
  onAddWatch,
  onDeleteWatches,
  onNavigate,
  onClose,
}: WatchWindowPaneProps) {
  const [selectedIds, setSelectedIds] = useState<ReadonlySet<string>>(() => new Set());
  const [anchorId, setAnchorId] = useState<string | undefined>();
  const [rect, setRect] = useState<FloatingRect>(initialFloatingRect);

  const dragRef = useRef<{
    readonly kind: 'move' | ResizeEdge;
    readonly pointerId: number;
    readonly startX: number;
    readonly startY: number;
    readonly origin: FloatingRect;
  } | undefined>(undefined);

  useEffect(() => {
    const onWindowResize = () => setRect(current => clampRect(current));
    window.addEventListener('resize', onWindowResize);
    return () => window.removeEventListener('resize', onWindowResize);
  }, []);

  function beginDrag(kind: 'move' | ResizeEdge, event: ReactPointerEvent<HTMLElement>) {
    if (event.button !== 0) return;
    if (kind === 'move' && (event.target as HTMLElement).closest('button')) return;
    event.preventDefault();
    event.stopPropagation();
    event.currentTarget.setPointerCapture(event.pointerId);
    dragRef.current = {
      kind,
      pointerId: event.pointerId,
      startX: event.clientX,
      startY: event.clientY,
      origin: rect,
    };
  }

  function moveDrag(event: ReactPointerEvent<HTMLElement>) {
    const active = dragRef.current;
    if (!active || active.pointerId !== event.pointerId) return;
    const dx = event.clientX - active.startX;
    const dy = event.clientY - active.startY;
    const { origin, kind } = active;
    if (kind === 'move') {
      setRect(clampRect({ ...origin, x: origin.x + dx, y: origin.y + dy }));
      return;
    }
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    let { x, y, width, height } = origin;
    if (kind === 'e' || kind === 'se') {
      width = Math.max(MIN_WIDTH, Math.min(origin.width + dx, vw - origin.x - MARGIN));
    }
    if (kind === 's' || kind === 'se') {
      height = Math.max(MIN_HEIGHT, Math.min(origin.height + dy, vh - origin.y - MARGIN));
    }
    if (kind === 'w') {
      const right = origin.x + origin.width;
      const nextX = Math.max(MARGIN, Math.min(origin.x + dx, right - MIN_WIDTH));
      x = nextX;
      width = right - nextX;
    }
    if (kind === 'n') {
      const bottom = origin.y + origin.height;
      const nextY = Math.max(MARGIN, Math.min(origin.y + dy, bottom - MIN_HEIGHT));
      y = nextY;
      height = bottom - nextY;
    }
    setRect({ x, y, width, height });
  }

  function endDrag(event: ReactPointerEvent<HTMLElement>) {
    if (dragRef.current?.pointerId === event.pointerId) {
      dragRef.current = undefined;
    }
  }

  const rows = useMemo(() => {
    const sheetsById = new Map(document.sheets.map(sheet => [sheet.id, sheet]));
    return entries.flatMap(entry => {
      const sheet = sheetsById.get(entry.sheetId);
      if (!sheet) return [];
      const cell = findCell(sheet, entry);
      const definedName = document.names.find(
        name =>
          !name.isTable &&
          !name.area.invalid &&
          name.area.sheetId === entry.sheetId &&
          name.area.rows === 1 &&
          name.area.columns === 1 &&
          name.area.row === entry.row &&
          name.area.column === entry.column,
      )?.name ?? '';
      const style = resolvedCellStyle(sheet, entry, cell);
      const shown = displayCellValue(cell);
      const valueText = shown
        ? formatCellValue(
          cell && cell.content.kind !== 'formula' && cell.content.kind !== 'python'
            ? cell
            : {
              id: entry.id,
              row: entry.row,
              column: entry.column,
              content: shown.kind === 'number' || shown.kind === 'text' || shown.kind === 'boolean'
                ? shown
                : { kind: 'text', value: shown.kind === 'error' ? shown.value : '' },
              ...(style ? { style } : {}),
            },
          style?.numberFormat,
        ).text
        : '';
      const formulaText = cell?.content.kind === 'formula'
        ? cell.content.source
        : cell?.content.kind === 'python'
          ? '=PY(...)'
          : '';
      return [{
        entry,
        book: workbookName,
        sheetName: sheet.name,
        name: definedName,
        cellLabel: formatAuditCellAddress(entry, false),
        valueText,
        formulaText,
      }];
    });
  }, [document, entries, workbookName]);

  const activeSelectedIds = useMemo(() => {
    const valid = new Set(rows.map(row => row.entry.id));
    const filtered = new Set<string>();
    for (const id of selectedIds) {
      if (valid.has(id)) filtered.add(id);
    }
    return filtered;
  }, [rows, selectedIds]);

  function handleRowClick(id: string, index: number, event: React.MouseEvent<HTMLTableRowElement>) {
    const ctrl = event.ctrlKey || event.metaKey;
    if (event.shiftKey && anchorId) {
      const anchorIndex = rows.findIndex(r => r.entry.id === anchorId);
      if (anchorIndex >= 0) {
        const start = Math.min(anchorIndex, index);
        const end = Math.max(anchorIndex, index);
        const next = ctrl ? new Set(activeSelectedIds) : new Set<string>();
        for (let i = start; i <= end; i++) {
          next.add(rows[i]!.entry.id);
        }
        setSelectedIds(next);
        return;
      }
    }
    if (ctrl) {
      const next = new Set(activeSelectedIds);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      setSelectedIds(next);
      setAnchorId(id);
      return;
    }
    setSelectedIds(new Set([id]));
    setAnchorId(id);
  }

  return (
    <section
      className="watch-window-pane watch-window-floating"
      style={{ left: rect.x, top: rect.y, width: rect.width, height: rect.height }}
      aria-label="Watch Window"
      onKeyDown={event => {
        if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a') {
          event.preventDefault();
          event.stopPropagation();
          if (rows.length > 0) {
            setSelectedIds(new Set(rows.map(row => row.entry.id)));
            setAnchorId(rows[0]!.entry.id);
          }
        }
      }}
    >
      <header
        className="watch-window-header"
        onPointerDown={e => beginDrag('move', e)}
        onPointerMove={moveDrag}
        onPointerUp={endDrag}
        onPointerCancel={endDrag}
      >
        <span className="watch-window-title">Watch Window</span>
        <button
          type="button"
          className="format-dialog-close"
          aria-label="Close Watch Window"
          onClick={onClose}
        >
          ×
        </button>
      </header>
      <div className="watch-window-toolbar" role="toolbar" aria-label="Watch Window actions">
        <button type="button" className="watch-window-btn" onClick={onAddWatch}>
          <RibbonGlyph name="Watch Window" size={16} />
          <span>Add Watch...</span>
        </button>
        <button
          type="button"
          className="watch-window-btn"
          disabled={activeSelectedIds.size === 0}
          onClick={() => {
            if (activeSelectedIds.size > 0) {
              onDeleteWatches([...activeSelectedIds]);
              setSelectedIds(new Set());
              setAnchorId(undefined);
            }
          }}
        >
          <RibbonGlyph name="Remove Arrows" size={16} />
          <span>Delete Watch</span>
        </button>
      </div>
      <div className="watch-window-table-wrap">
        <table className="watch-window-table">
          <thead>
            <tr>
              <th>Book</th>
              <th>Sheet</th>
              <th>Name</th>
              <th>Cell</th>
              <th>Value</th>
              <th>Formula</th>
            </tr>
          </thead>
          <tbody>
            {rows.length === 0 ? (
              <tr className="watch-window-empty">
                <td colSpan={6}>Click Add Watch... to monitor cells across any worksheet.</td>
              </tr>
            ) : (
              rows.map((row, rowIndex) => {
                const isSelected = activeSelectedIds.has(row.entry.id);
                const target: CellReference = {
                  sheetId: row.entry.sheetId,
                  row: row.entry.row,
                  column: row.entry.column,
                };
                return (
                  <tr
                    key={row.entry.id}
                    aria-selected={isSelected}
                    className={isSelected ? 'selected' : undefined}
                    tabIndex={0}
                    onClick={event => handleRowClick(row.entry.id, rowIndex, event)}
                    onDoubleClick={() => onNavigate(target)}
                    onKeyDown={event => {
                      if (event.key === 'Enter') {
                        event.preventDefault();
                        onNavigate(target);
                      } else if (event.key === 'Delete' || event.key === 'Backspace') {
                        event.preventDefault();
                        const toDelete = activeSelectedIds.has(row.entry.id)
                          ? [...activeSelectedIds]
                          : [row.entry.id];
                        onDeleteWatches(toDelete);
                        setSelectedIds(new Set());
                        setAnchorId(undefined);
                      }
                    }}
                  >
                    <td>{row.book}</td>
                    <td>{row.sheetName}</td>
                    <td>{row.name}</td>
                    <td>{row.cellLabel}</td>
                    <td>{row.valueText}</td>
                    <td><code>{row.formulaText}</code></td>
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>
      <div
        className="watch-window-resize watch-window-resize-n"
        onPointerDown={e => beginDrag('n', e)}
        onPointerMove={moveDrag}
        onPointerUp={endDrag}
        onPointerCancel={endDrag}
      />
      <div
        className="watch-window-resize watch-window-resize-s"
        onPointerDown={e => beginDrag('s', e)}
        onPointerMove={moveDrag}
        onPointerUp={endDrag}
        onPointerCancel={endDrag}
      />
      <div
        className="watch-window-resize watch-window-resize-e"
        onPointerDown={e => beginDrag('e', e)}
        onPointerMove={moveDrag}
        onPointerUp={endDrag}
        onPointerCancel={endDrag}
      />
      <div
        className="watch-window-resize watch-window-resize-w"
        onPointerDown={e => beginDrag('w', e)}
        onPointerMove={moveDrag}
        onPointerUp={endDrag}
        onPointerCancel={endDrag}
      />
      <div
        className="watch-window-resize watch-window-resize-se"
        aria-label="Resize Watch Window"
        onPointerDown={e => beginDrag('se', e)}
        onPointerMove={moveDrag}
        onPointerUp={endDrag}
        onPointerCancel={endDrag}
      />
    </section>
  );
}
