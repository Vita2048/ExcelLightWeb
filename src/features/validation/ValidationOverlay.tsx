import { useEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react';
import { resolveValidationListEntries } from '../../calculation/data-validation';
import type { DataValidationRule } from '../../core/data-validation';
import type { Coordinate, DocumentId, WorkbookDocument } from '../../core/workbook';

export interface ActiveCellRect {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly width: number;
  readonly height: number;
}

export function ValidationOverlay({
  document: workbookDoc,
  sheetId,
  coord,
  rule,
  currentValueText,
  cellRect,
  viewport,
  scale,
  openSignal,
  onSelectValue,
  onReturnFocus,
}: {
  readonly document: WorkbookDocument;
  readonly sheetId: DocumentId;
  readonly coord: Coordinate;
  readonly rule: DataValidationRule;
  readonly currentValueText: string;
  readonly cellRect: ActiveCellRect;
  readonly viewport: { readonly left: number; readonly top: number; readonly width: number; readonly height: number };
  readonly scale: number;
  readonly openSignal: number;
  readonly onSelectValue: (value: string) => void;
  readonly onReturnFocus: () => void;
}) {
  const [open, setOpen] = useState(false);
  const [activeIndex, setActiveIndex] = useState(0);
  const containerRef = useRef<HTMLDivElement>(null);
  const listboxRef = useRef<HTMLDivElement>(null);
  const handledSignal = useRef(openSignal);
  const lastPointerRef = useRef<{ x: number; y: number } | null>(null);

  const hasDropdown = rule.type === 'list' && rule.showDropDown !== false;
  const entries = useMemo(
    () => (open && hasDropdown ? resolveValidationListEntries(workbookDoc, sheetId, coord, rule) : []),
    [open, hasDropdown, workbookDoc, sheetId, coord.row, coord.column, rule],
  );

  const items = useMemo(() => entries.map(entry => entry.display), [entries]);

  // Close when active cell or rule changes.
  useEffect(() => {
    setOpen(false);
  }, [sheetId, coord.row, coord.column, rule.id]);

  // Open on Alt+Down keyboard shortcut signal.
  useEffect(() => {
    if (openSignal !== handledSignal.current) {
      handledSignal.current = openSignal;
      if (hasDropdown) setOpen(true);
    }
  }, [openSignal, hasDropdown]);

  // Focus listbox & initialize highlighted index when opened.
  useEffect(() => {
    if (!open) return;
    const matchIdx = entries.findIndex(entry => entry.display.toLowerCase() === currentValueText.toLowerCase() ||
      entry.raw.toLowerCase() === currentValueText.toLowerCase());
    setActiveIndex(matchIdx >= 0 ? matchIdx : 0);
    listboxRef.current?.focus();
  }, [open, items.length]);

  // Close on outside click.
  useEffect(() => {
    if (!open) return;
    function onPointerDown(event: PointerEvent) {
      if (containerRef.current && !containerRef.current.contains(event.target as Node)) {
        setOpen(false);
      }
    }
    window.addEventListener('pointerdown', onPointerDown);
    return () => window.removeEventListener('pointerdown', onPointerDown);
  }, [open]);

  const btnSize = Math.max(14, Math.min(18 * scale, cellRect.height));
  const btnX = cellRect.right + btnSize <= viewport.width ? cellRect.right : cellRect.right - btnSize;
  const btnY = cellRect.top + (cellRect.height - btnSize) / 2;
  const btnVisible = hasDropdown &&
    btnX >= viewport.left && btnX + btnSize <= viewport.width &&
    btnY >= viewport.top && btnY + btnSize <= viewport.height;

  const listWidth = Math.max(120, cellRect.width, btnSize + 100);
  const estimatedListHeight = Math.min(220, Math.max(36, items.length * 26 + 8));
  const listOpenAbove = cellRect.bottom + estimatedListHeight > viewport.height && cellRect.top - estimatedListHeight >= viewport.top;
  const listLeft = Math.max(viewport.left + 2, Math.min(cellRect.left, viewport.width - listWidth - 4));
  const listTop = listOpenAbove ? cellRect.top - estimatedListHeight - 2 : cellRect.bottom + 2;

  const inputTitle = rule.inputTitle?.trim() ?? '';
  const inputMessage = rule.inputMessage?.trim() ?? '';
  const showTooltip = !open && rule.showInputMessage !== false && (inputTitle.length > 0 || inputMessage.length > 0) &&
    cellRect.right > viewport.left && cellRect.left < viewport.width &&
    cellRect.bottom > viewport.top && cellRect.top < viewport.height;
  const tooltipLeft = Math.max(viewport.left + 4, Math.min(cellRect.left, viewport.width - 230));
  const tooltipTop = cellRect.bottom + 76 > viewport.height && cellRect.top - 76 >= viewport.top
    ? cellRect.top - 64
    : cellRect.bottom + 6;

  function commitIndex(idx: number) {
    const chosen = entries[idx];
    setOpen(false);
    if (chosen !== undefined) onSelectValue(chosen.raw);
    onReturnFocus();
  }

  function handleListKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      setOpen(false);
      onReturnFocus();
      return;
    }
    if (items.length === 0) return;
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      setActiveIndex(prev => Math.min(items.length - 1, prev + 1));
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      setActiveIndex(prev => Math.max(0, prev - 1));
    } else if (event.key === 'Home') {
      event.preventDefault();
      setActiveIndex(0);
    } else if (event.key === 'End') {
      event.preventDefault();
      setActiveIndex(items.length - 1);
    } else if (event.key === 'Enter' || event.key === 'Tab') {
      event.preventDefault();
      event.stopPropagation();
      commitIndex(activeIndex);
    }
  }

  return (
    <div ref={containerRef} className="validation-overlay-root">
      {btnVisible && (
        <button
          type="button"
          className="validation-dropdown-btn"
          aria-label="Open validation list"
          aria-expanded={open}
          aria-haspopup="listbox"
          title="Select from list (Alt+Down)"
          style={{
            position: 'absolute',
            left: btnX,
            top: btnY,
            width: btnSize,
            height: btnSize,
          }}
          onPointerDown={event => event.stopPropagation()}
          onClick={event => {
            event.stopPropagation();
            setOpen(prev => !prev);
          }}
        >
          <svg width="10" height="6" viewBox="0 0 10 6" fill="none" stroke="currentColor" strokeWidth="1.5">
            <path d="M1 1L5 5L9 1" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
        </button>
      )}

      {open && hasDropdown && (
        <div
          ref={listboxRef}
          role="listbox"
          tabIndex={0}
          aria-label="Validation list options"
          aria-activedescendant={items.length > 0 ? `dv-opt-${activeIndex}` : undefined}
          className="validation-dropdown-list"
          style={{
            position: 'absolute',
            left: listLeft,
            top: listTop,
            minWidth: listWidth,
          }}
          onPointerDown={event => event.stopPropagation()}
          onKeyDown={handleListKeyDown}
        >
          {items.length === 0 ? (
            <div className="validation-dropdown-empty">(No items)</div>
          ) : (
            items.map((item, idx) => {
              const selected = item.toLowerCase() === currentValueText.toLowerCase() ||
                entries[idx]?.raw.toLowerCase() === currentValueText.toLowerCase();
              const highlighted = idx === activeIndex;
              return (
                <button
                  key={`${idx}-${item}`}
                  id={`dv-opt-${idx}`}
                  type="button"
                  role="option"
                  aria-selected={selected}
                  className={
                    'validation-dropdown-option' +
                    (highlighted ? ' active' : '') +
                    (selected ? ' selected' : '')
                  }
                  onPointerDown={event => {
                    lastPointerRef.current = { x: event.clientX, y: event.clientY };
                  }}
                  onPointerMove={event => {
                    const prev = lastPointerRef.current;
                    if (prev && prev.x === event.clientX && prev.y === event.clientY) return;
                    lastPointerRef.current = { x: event.clientX, y: event.clientY };
                    setActiveIndex(idx);
                  }}
                  onClick={() => commitIndex(idx)}
                >
                  {item}
                </button>
              );
            })
          )}
        </div>
      )}

      {showTooltip && (
        <div
          role="note"
          className="validation-input-tooltip"
          style={{
            position: 'absolute',
            left: tooltipLeft,
            top: tooltipTop,
          }}
        >
          {inputTitle && <div className="validation-input-tooltip-title">{inputTitle}</div>}
          {inputMessage && <div className="validation-input-tooltip-body">{inputMessage}</div>}
        </div>
      )}
    </div>
  );
}
