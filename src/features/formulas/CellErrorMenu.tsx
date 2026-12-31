import { useEffect, useId, useLayoutEffect, useRef, useState, type KeyboardEvent } from 'react';
import { createPortal } from 'react-dom';
import type { CellReference } from '../../core/workbook';
import { positionRibbonPopup } from '../shell/RibbonFlyout';

export interface CellErrorMenuProps {
  readonly kind?: 'formula' | 'number-as-text';
  readonly target: CellReference;
  readonly formulaSource: string;
  readonly errorTitle: string;
  readonly anchorBounds: { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number };
  readonly viewport: { readonly left: number; readonly top: number; readonly width: number; readonly height: number };
  readonly onShowCalculationSteps?: (target: CellReference) => void;
  readonly onConvertToNumber?: (target: CellReference) => void;
  readonly onIgnoreError: (target: CellReference, formulaSource: string) => void;
  readonly onEditInFormulaBar: (target: CellReference) => void;
  readonly onOpenOptions?: () => void;
}

/** Smart-tag button and Excel-style popup menu displayed beside an active error cell. */
export function CellErrorMenu({
  kind = 'formula',
  target,
  formulaSource,
  errorTitle,
  anchorBounds,
  viewport,
  onShowCalculationSteps,
  onConvertToNumber,
  onIgnoreError,
  onEditInFormulaBar,
  onOpenOptions,
}: CellErrorMenuProps) {
  const menuId = useId();
  const [open, setOpen] = useState(false);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const targetKey = `${target.sheetId}:${target.row}:${target.column}:${formulaSource}`;

  useEffect(() => {
    setOpen(false);
  }, [targetKey]);

  useLayoutEffect(() => {
    if (!open) return;
    const trigger = triggerRef.current;
    const menu = menuRef.current;
    if (!trigger || !menu) return;
    const position = () => positionRibbonPopup(trigger, menu);
    position();
    menu.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true });

    const dismiss = (event: PointerEvent | FocusEvent) => {
      const node = event.target as Node | null;
      if (node && (menu.contains(node) || trigger.contains(node))) return;
      setOpen(false);
    };
    window.addEventListener('resize', position);
    document.addEventListener('pointerdown', dismiss);
    document.addEventListener('focusin', dismiss);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('pointerdown', dismiss);
      document.removeEventListener('focusin', dismiss);
    };
  }, [open]);

  const btnW = 36;
  const btnH = 22;
  const preferredLeft = anchorBounds.left - btnW - 2;
  const btnLeft = preferredLeft >= viewport.left + 2
    ? preferredLeft
    : Math.min(viewport.width - btnW - 2, anchorBounds.right + 2);
  const btnTop = Math.max(viewport.top + 2, Math.min(anchorBounds.top, viewport.height - btnH - 2));

  if (
    anchorBounds.bottom <= viewport.top ||
    anchorBounds.top >= viewport.height ||
    anchorBounds.right <= viewport.left ||
    anchorBounds.left >= viewport.width
  ) {
    return null;
  }

  function handleMenuKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (event.key === 'Escape') {
      event.preventDefault();
      setOpen(false);
      triggerRef.current?.focus();
      return;
    }
    const buttons = [...event.currentTarget.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
    if (buttons.length === 0) return;
    const current = buttons.indexOf(document.activeElement as HTMLButtonElement);
    const next = event.key === 'Home' ? 0
      : event.key === 'End' ? buttons.length - 1
      : event.key === 'ArrowDown' ? (current + 1) % buttons.length
      : event.key === 'ArrowUp' ? (current + buttons.length - 1) % buttons.length
      : undefined;
    if (next !== undefined) {
      event.preventDefault();
      buttons[next]?.focus();
    } else if (event.key === 'Tab') {
      setOpen(false);
    }
  }

  return (
    <>
      <button
        ref={triggerRef}
        type="button"
        className="cell-error-smarttag"
        aria-label="Error checking options"
        title={errorTitle}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? menuId : undefined}
        style={{ transform: `translate3d(${btnLeft}px, ${btnTop}px, 0)` }}
        onPointerDown={e => e.stopPropagation()}
        onDoubleClick={e => e.stopPropagation()}
        onMouseDown={e => e.preventDefault()}
        onClick={() => setOpen(curr => !curr)}
      >
        <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
          <path d="M8 2 L1.5 13.5 H14.5 Z" fill="#e5a93c" stroke="#1e1e1e" strokeWidth="1" strokeLinejoin="round" />
          <path d="M8 6.2 V9.6" stroke="#1e1e1e" strokeWidth="1.6" strokeLinecap="round" />
          <circle cx="8" cy="11.6" r="0.85" fill="#1e1e1e" />
        </svg>
        <span className="cell-error-smarttag-caret" aria-hidden="true" />
      </button>
      {open && createPortal(
        <div
          ref={menuRef}
          id={menuId}
          role="menu"
          aria-label="Error checking options"
          className="ribbon-flyout cell-error-menu"
          onKeyDown={handleMenuKeyDown}
        >
          <div className="cell-error-menu-header" role="menuitem" aria-disabled="true">
            {errorTitle}
          </div>
          {kind === 'number-as-text' ? (
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                setOpen(false);
                onConvertToNumber?.(target);
              }}
            >
              <span className="ribbon-flyout-label">Convert to Number</span>
            </button>
          ) : (
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                setOpen(false);
                onShowCalculationSteps?.(target);
              }}
            >
              <span className="ribbon-flyout-label">Show Calculation Steps</span>
            </button>
          )}
          <div role="none" className="ribbon-flyout-divider">
            <button
              type="button"
              role="menuitem"
              onClick={() => {
                setOpen(false);
                onIgnoreError(target, formulaSource);
              }}
            >
              <span className="ribbon-flyout-label">Ignore Error</span>
            </button>
          </div>
          <button
            type="button"
            role="menuitem"
            onClick={() => {
              setOpen(false);
              onEditInFormulaBar(target);
            }}
          >
            <span className="ribbon-flyout-label">Edit in Formula Bar</span>
          </button>
          {kind !== 'number-as-text' && onOpenOptions && (
            <div role="none" className="ribbon-flyout-divider">
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setOpen(false);
                  onOpenOptions();
                }}
              >
                <span className="ribbon-flyout-label">Error Checking Options...</span>
              </button>
            </div>
          )}
        </div>,
        document.body,
      )}
    </>
  );
}
