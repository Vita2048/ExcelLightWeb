import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import type { DrawingReorderAction } from '../../application/drawing-commands';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import { DrawingContextIcon } from './DrawingOverlay';

export type FloatingArrangeSubmenu = 'group' | 'bringToFront' | 'sendToBack';

export interface FloatingArrangeSubmenuController {
  readonly submenu: FloatingArrangeSubmenu | undefined;
  readonly submenuRef: React.RefObject<HTMLDivElement | null>;
  readonly groupTriggerRef: React.RefObject<HTMLButtonElement | null>;
  readonly bringTriggerRef: React.RefObject<HTMLButtonElement | null>;
  readonly sendTriggerRef: React.RefObject<HTMLButtonElement | null>;
  readonly openSubmenu: (kind: FloatingArrangeSubmenu) => void;
  readonly closeSubmenuImmediate: () => void;
  readonly scheduleSubmenuClose: () => void;
  readonly clearSubmenuCloseTimer: () => void;
  readonly resetSubmenu: () => void;
  readonly containsSubmenuTarget: (node: Node | null) => boolean;
}

export function useFloatingArrangeSubmenu(menuOpen: boolean): FloatingArrangeSubmenuController {
  const [submenu, setSubmenu] = useState<FloatingArrangeSubmenu | undefined>(undefined);
  const submenuRef = useRef<HTMLDivElement>(null);
  const groupTriggerRef = useRef<HTMLButtonElement>(null);
  const bringTriggerRef = useRef<HTMLButtonElement>(null);
  const sendTriggerRef = useRef<HTMLButtonElement>(null);
  const closeTimerRef = useRef<number | undefined>(undefined);

  function clearSubmenuCloseTimer() {
    if (closeTimerRef.current !== undefined) {
      window.clearTimeout(closeTimerRef.current);
      closeTimerRef.current = undefined;
    }
  }

  function openSubmenu(kind: FloatingArrangeSubmenu) {
    clearSubmenuCloseTimer();
    setSubmenu(kind);
  }

  function closeSubmenuImmediate() {
    clearSubmenuCloseTimer();
    setSubmenu(undefined);
  }

  function scheduleSubmenuClose() {
    clearSubmenuCloseTimer();
    closeTimerRef.current = window.setTimeout(() => {
      closeTimerRef.current = undefined;
      setSubmenu(undefined);
    }, 120);
  }

  function resetSubmenu() {
    clearSubmenuCloseTimer();
    setSubmenu(undefined);
  }

  function containsSubmenuTarget(node: Node | null): boolean {
    return node !== null && Boolean(submenuRef.current?.contains(node));
  }

  useEffect(() => {
    if (!menuOpen) {
      clearSubmenuCloseTimer();
      setSubmenu(undefined);
    }
  }, [menuOpen]);

  useEffect(() => () => clearSubmenuCloseTimer(), []);

  useLayoutEffect(() => {
    if (!menuOpen || !submenu || !submenuRef.current) return;
    const trigger = submenu === 'group'
      ? groupTriggerRef.current
      : submenu === 'bringToFront'
        ? bringTriggerRef.current
        : sendTriggerRef.current;
    if (!trigger) return;
    positionRibbonPopup(trigger, submenuRef.current, true);
  }, [menuOpen, submenu]);

  return {
    submenu,
    submenuRef,
    groupTriggerRef,
    bringTriggerRef,
    sendTriggerRef,
    openSubmenu,
    closeSubmenuImmediate,
    scheduleSubmenuClose,
    clearSubmenuCloseTimer,
    resetSubmenu,
    containsSubmenuTarget,
  };
}

export function ArrangeContextSection({
  controller,
  canGroup,
  canRegroup,
  canUngroup,
  onGroup,
  onRegroup,
  onUngroup,
  onReorder,
  onCloseMenu,
}: {
  readonly controller: FloatingArrangeSubmenuController;
  readonly canGroup: boolean;
  readonly canRegroup: boolean;
  readonly canUngroup: boolean;
  readonly onGroup?: (() => void) | undefined;
  readonly onRegroup?: (() => void) | undefined;
  readonly onUngroup?: (() => void) | undefined;
  readonly onReorder: (action: DrawingReorderAction) => void;
  readonly onCloseMenu: () => void;
}) {
  const {
    submenu,
    submenuRef,
    groupTriggerRef,
    bringTriggerRef,
    sendTriggerRef,
    openSubmenu,
    closeSubmenuImmediate,
    scheduleSubmenuClose,
    clearSubmenuCloseTimer,
  } = controller;

  return (
    <>
      <div className="ribbon-flyout-divider" role="none">
        <button
          ref={groupTriggerRef}
          type="button"
          role="menuitem"
          className="context-menu-submenu-item"
          aria-haspopup="menu"
          aria-expanded={submenu === 'group'}
          disabled={!canGroup && !canRegroup && !canUngroup}
          onMouseEnter={() => {
            if (canGroup || canRegroup || canUngroup) openSubmenu('group');
            else closeSubmenuImmediate();
          }}
          onMouseLeave={event => {
            const related = event.relatedTarget;
            if (!(related instanceof Node) || !submenuRef.current?.contains(related)) {
              scheduleSubmenuClose();
            }
          }}
          onClick={() => {
            if (canGroup || canRegroup || canUngroup) openSubmenu('group');
          }}
        >
          <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="group" /></span>
          <span className="ribbon-flyout-label">Group</span>
          <span className="context-menu-arrow-slot" aria-hidden="true">
            <span className="ribbon-submenu-chevron" />
          </span>
        </button>
        <div className="context-menu-split-row" role="none">
          <button
            type="button"
            role="menuitem"
            className="context-menu-split-main"
            onMouseEnter={closeSubmenuImmediate}
            onClick={() => {
              onReorder('bringToFront');
              onCloseMenu();
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="bringToFront" /></span>
            <span className="ribbon-flyout-label">Bring to Front</span>
          </button>
          <button
            ref={bringTriggerRef}
            type="button"
            role="menuitem"
            className="context-menu-split-arrow"
            aria-label="Bring to Front options"
            aria-haspopup="menu"
            aria-expanded={submenu === 'bringToFront'}
            onMouseEnter={() => openSubmenu('bringToFront')}
            onMouseLeave={event => {
              const related = event.relatedTarget;
              if (!(related instanceof Node) || !submenuRef.current?.contains(related)) {
                scheduleSubmenuClose();
              }
            }}
            onClick={() => openSubmenu('bringToFront')}
          >
            <span className="ribbon-submenu-chevron" aria-hidden="true" />
          </button>
        </div>
        <div className="context-menu-split-row" role="none">
          <button
            type="button"
            role="menuitem"
            className="context-menu-split-main"
            onMouseEnter={closeSubmenuImmediate}
            onClick={() => {
              onReorder('sendToBack');
              onCloseMenu();
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="sendToBack" /></span>
            <span className="ribbon-flyout-label">Send to Back</span>
          </button>
          <button
            ref={sendTriggerRef}
            type="button"
            role="menuitem"
            className="context-menu-split-arrow"
            aria-label="Send to Back options"
            aria-haspopup="menu"
            aria-expanded={submenu === 'sendToBack'}
            onMouseEnter={() => openSubmenu('sendToBack')}
            onMouseLeave={event => {
              const related = event.relatedTarget;
              if (!(related instanceof Node) || !submenuRef.current?.contains(related)) {
                scheduleSubmenuClose();
              }
            }}
            onClick={() => openSubmenu('sendToBack')}
          >
            <span className="ribbon-submenu-chevron" aria-hidden="true" />
          </button>
        </div>
      </div>
      {submenu && createPortal(
        <div
          ref={submenuRef}
          className="ribbon-flyout chart-context-menu context-menu-submenu"
          role="menu"
          aria-label={
            submenu === 'group'
              ? 'Group submenu'
              : submenu === 'bringToFront'
                ? 'Bring to Front submenu'
                : 'Send to Back submenu'
          }
          onPointerDown={event => event.stopPropagation()}
          onMouseEnter={clearSubmenuCloseTimer}
          onMouseLeave={event => {
            const activeTrigger = submenu === 'group'
              ? groupTriggerRef.current
              : submenu === 'bringToFront'
                ? bringTriggerRef.current
                : sendTriggerRef.current;
            const related = event.relatedTarget;
            if (!(related instanceof Node) || !activeTrigger?.contains(related)) {
              scheduleSubmenuClose();
            }
          }}
        >
          {submenu === 'group' && (
            <>
              <button
                type="button"
                role="menuitem"
                disabled={!canGroup}
                onClick={() => {
                  onGroup?.();
                  onCloseMenu();
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="group" /></span>
                <span className="ribbon-flyout-label">Group</span>
              </button>
              <button
                type="button"
                role="menuitem"
                disabled={!canRegroup}
                onClick={() => {
                  onRegroup?.();
                  onCloseMenu();
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="regroup" /></span>
                <span className="ribbon-flyout-label">Regroup</span>
              </button>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  disabled={!canUngroup}
                  onClick={() => {
                    onUngroup?.();
                    onCloseMenu();
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="ungroup" /></span>
                  <span className="ribbon-flyout-label">Ungroup</span>
                </button>
              </div>
            </>
          )}
          {submenu === 'bringToFront' && (
            <>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorder('bringToFront');
                  onCloseMenu();
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="bringToFront" /></span>
                <span className="ribbon-flyout-label">Bring to Front</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorder('bringForward');
                  onCloseMenu();
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="bringForward" /></span>
                <span className="ribbon-flyout-label">Bring Forward</span>
              </button>
            </>
          )}
          {submenu === 'sendToBack' && (
            <>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorder('sendToBack');
                  onCloseMenu();
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="sendToBack" /></span>
                <span className="ribbon-flyout-label">Send to Back</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorder('sendBackward');
                  onCloseMenu();
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="sendBackward" /></span>
                <span className="ribbon-flyout-label">Send Backward</span>
              </button>
            </>
          )}
        </div>,
        document.body,
      )}
    </>
  );
}

export function MixedFloatingContextMenu({
  x,
  y,
  canGroup,
  canRegroup,
  canUngroup,
  hasClipboard,
  onCut,
  onCopy,
  onPaste,
  onGroup,
  onRegroup,
  onUngroup,
  onReorder,
  onDelete,
  onClose,
}: {
  readonly x: number;
  readonly y: number;
  readonly canGroup: boolean;
  readonly canRegroup: boolean;
  readonly canUngroup: boolean;
  readonly hasClipboard: boolean;
  readonly onCut: () => void;
  readonly onCopy: () => void;
  readonly onPaste: () => void;
  readonly onGroup: () => void;
  readonly onRegroup: () => void;
  readonly onUngroup: () => void;
  readonly onReorder: (action: DrawingReorderAction) => void;
  readonly onDelete: () => void;
  readonly onClose: () => void;
}) {
  const menuRef = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState<{ readonly left: number; readonly top: number; readonly maxHeight: number } | undefined>(undefined);
  const arrangeSub = useFloatingArrangeSubmenu(true);

  useLayoutEffect(() => {
    const node = menuRef.current;
    if (!node) return;
    const margin = 8;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const maxHeight = Math.max(120, vh - margin * 2);
    const rect = node.getBoundingClientRect();
    const left = x + rect.width <= vw - margin
      ? Math.max(margin, x)
      : Math.max(margin, vw - rect.width - margin);
    const height = Math.min(rect.height, maxHeight);
    let top: number;
    if (y + height <= vh - margin) {
      top = Math.max(margin, y);
    } else if (y - height >= margin) {
      top = y - height;
    } else {
      top = Math.max(margin, vh - height - margin);
    }
    setPos({ left, top, maxHeight });
  }, [x, y]);

  useEffect(() => {
    const dismiss = (event: Event) => {
      const target = event.target as Node | null;
      if (
        event.type === 'pointerdown' &&
        (menuRef.current?.contains(target) || arrangeSub.containsSubmenuTarget(target))
      ) {
        return;
      }
      onClose();
    };
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        if (arrangeSub.submenu) arrangeSub.closeSubmenuImmediate();
        else onClose();
      }
    };
    window.addEventListener('pointerdown', dismiss, true);
    window.addEventListener('blur', dismiss);
    window.addEventListener('keydown', onKey, true);
    return () => {
      window.removeEventListener('pointerdown', dismiss, true);
      window.removeEventListener('blur', dismiss);
      window.removeEventListener('keydown', onKey, true);
    };
  }, [onClose, arrangeSub]);

  return createPortal(
    <div
      ref={menuRef}
      className="ribbon-flyout chart-context-menu"
      role="menu"
      aria-label="Selection context menu"
      style={{
        left: pos?.left ?? x,
        top: pos?.top ?? y,
        ...(pos ? { maxHeight: pos.maxHeight } : { visibility: 'hidden' as const }),
      }}
      onPointerDown={event => event.stopPropagation()}
    >
      <button
        type="button"
        role="menuitem"
        onMouseEnter={arrangeSub.closeSubmenuImmediate}
        onClick={() => {
          onCut();
          onClose();
        }}
      >
        <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="cut" /></span>
        <span className="ribbon-flyout-label">Cut</span>
      </button>
      <button
        type="button"
        role="menuitem"
        onMouseEnter={arrangeSub.closeSubmenuImmediate}
        onClick={() => {
          onCopy();
          onClose();
        }}
      >
        <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="copy" /></span>
        <span className="ribbon-flyout-label">Copy</span>
      </button>
      <button
        type="button"
        role="menuitem"
        disabled={!hasClipboard}
        onMouseEnter={arrangeSub.closeSubmenuImmediate}
        onClick={() => {
          onPaste();
          onClose();
        }}
      >
        <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="paste" /></span>
        <span className="ribbon-flyout-label">Paste</span>
      </button>
      <ArrangeContextSection
        controller={arrangeSub}
        canGroup={canGroup}
        canRegroup={canRegroup}
        canUngroup={canUngroup}
        onGroup={onGroup}
        onRegroup={onRegroup}
        onUngroup={onUngroup}
        onReorder={onReorder}
        onCloseMenu={onClose}
      />
      <div className="ribbon-flyout-divider" role="none">
        <button
          type="button"
          role="menuitem"
          onMouseEnter={arrangeSub.closeSubmenuImmediate}
          onClick={() => {
            onDelete();
            onClose();
          }}
        >
          <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="delete" /></span>
          <span className="ribbon-flyout-label">Delete</span>
        </button>
      </div>
    </div>,
    document.body,
  );
}
