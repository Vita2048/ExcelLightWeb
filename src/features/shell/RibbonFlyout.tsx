import { useId, useLayoutEffect, useRef, useState, type KeyboardEvent, type ReactNode, type RefObject } from 'react';
import { createPortal } from 'react-dom';
import { desktopGlyphs } from './desktop-glyphs';

export function RibbonGlyph({ name, size = 20 }: { name: string; size?: number }) {
  const drawing = desktopGlyphs[name];
  return drawing ? <svg className="ribbon-glyph" width={size} height={size} viewBox="0 0 24 24" aria-hidden="true"
    dangerouslySetInnerHTML={{ __html: drawing }} /> : null;
}

export function positionRibbonPopup(anchor: HTMLElement, panel: HTMLElement, beside = false) {
  const box = (!beside && (anchor.closest('.ribbon-split, .ribbon-font-input') as HTMLElement)) || anchor;
  const rect = box.getBoundingClientRect();
  const gap = 4;
  const savedScrollTop = panel.scrollTop;
  panel.style.maxHeight = '';
  const below = innerHeight - rect.bottom - 2 - gap;
  const above = rect.top - 2 - gap;
  const toRight = innerWidth - rect.right - gap;
  const naturalHeight = panel.offsetHeight;
  let openAbove = false;
  if (!beside) {
    openAbove = naturalHeight > below && above > below;
    const available = Math.max(120, openAbove ? above : below);
    if (naturalHeight > available) panel.style.maxHeight = available + 'px';
  } else {
    const available = Math.max(120, innerHeight - 2 * gap);
    if (naturalHeight > available) panel.style.maxHeight = available + 'px';
  }
  if (savedScrollTop && panel.scrollTop !== savedScrollTop) panel.scrollTop = savedScrollTop;
  const width = panel.offsetWidth;
  const height = panel.offsetHeight;
  const preferredLeft = beside ? (toRight >= width ? rect.right : rect.left - width) : rect.left;
  const preferredTop = beside ? rect.top : (openAbove ? rect.top - height - 2 : rect.bottom + 2);
  panel.style.left = Math.max(gap, Math.min(preferredLeft, innerWidth - width - gap)) + 'px';
  panel.style.top = Math.max(gap, Math.min(preferredTop, innerHeight - height - gap)) + 'px';
}

export function useRibbonPopover(anchor: RefObject<HTMLElement | null>, panel: RefObject<HTMLElement | null>, beside = false) {
  useLayoutEffect(() => {
    const popup = panel.current;
    if (!popup) return;
    function position() {
      const button = anchor.current;
      if (button && popup?.matches(':popover-open')) positionRibbonPopup(button, popup, beside);
    }
    function onBeforeToggle(event: Event) {
      const nextState = (event as ToggleEvent).newState;
      if (nextState === 'open') {
        popup!.style.visibility = 'hidden';
        queueMicrotask(() => {
          if (popup!.matches(':popover-open')) {
            position();
            popup!.style.visibility = '';
          }
        });
      } else {
        popup!.style.visibility = '';
      }
    }
    function onToggle() {
      position();
      popup!.style.visibility = '';
    }
    function onScroll(event: Event) {
      if (event.target instanceof Node && popup?.contains(event.target)) return;
      position();
    }
    popup.addEventListener('beforetoggle', onBeforeToggle);
    popup.addEventListener('toggle', onToggle);
    window.addEventListener('resize', position);
    document.addEventListener('scroll', onScroll, true);
    return () => {
      popup.removeEventListener('beforetoggle', onBeforeToggle);
      popup.removeEventListener('toggle', onToggle);
      window.removeEventListener('resize', position);
      document.removeEventListener('scroll', onScroll, true);
    };
  }, [anchor, panel, beside]);
}

export interface RibbonItem {
  readonly label: string;
  readonly icon?: string;
  readonly iconNode?: ReactNode;
  readonly detail?: string;
  readonly group?: string;
  readonly divider?: boolean;
  readonly checked?: boolean;
  readonly disabled?: boolean;
  readonly select?: () => void;
  readonly children?: readonly RibbonItem[];
  readonly submenuContent?: (closeAll: () => void) => ReactNode;
}

export function RibbonFlyout({ label, caption, captionLines, icon, iconSize, iconNode, items, large = false, disabled = false, preserveFocus = false }: {
  label: string; caption?: ReactNode; captionLines?: readonly [string, string]; icon?: string; iconSize?: number; iconNode?: ReactNode;
  items: readonly RibbonItem[] | (() => readonly RibbonItem[]);
  large?: boolean;
  disabled?: boolean; preserveFocus?: boolean;
}) {
  const id = useId();
  const [open, setOpen] = useState(false);
  const [submenu, setSubmenu] = useState<{ item: RibbonItem; anchor: HTMLButtonElement; focusChild: boolean }>();
  const trigger = useRef<HTMLButtonElement>(null);
  const menu = useRef<HTMLDivElement>(null);
  const childMenu = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    if (!open) return;
    const button = trigger.current!, panel = menu.current!;
    const position = () => positionRibbonPopup(button, panel);
    function dismiss(event: PointerEvent | FocusEvent) {
      const target = event.target as Node;
      if (!panel.contains(target) && !childMenu.current?.contains(target) && !button.contains(target) &&
          !(target instanceof Element && target.closest('.el-dialog-popover'))) {
        setOpen(false);
        setSubmenu(undefined);
      }
    }
    function onScroll(event: Event) {
      if (event.target instanceof Node && (panel.contains(event.target) || childMenu.current?.contains(event.target))) return;
      position();
    }
    position();
    if (!preserveFocus || document.activeElement === trigger.current) {
      panel.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true });
    }
    window.addEventListener('resize', position);
    document.addEventListener('scroll', onScroll, true);
    document.addEventListener('pointerdown', dismiss);
    document.addEventListener('focusin', dismiss);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('scroll', onScroll, true);
      document.removeEventListener('pointerdown', dismiss);
      document.removeEventListener('focusin', dismiss);
    };
  }, [open, preserveFocus]);

  useLayoutEffect(() => {
    if (!submenu) return;
    const panel = childMenu.current!;
    const position = () => positionRibbonPopup(submenu.anchor, panel, true);
    function onScroll(event: Event) {
      if (event.target instanceof Node && panel.contains(event.target)) return;
      position();
    }
    position();
    if (submenu.focusChild) panel.querySelector('button')?.focus({ preventScroll: true });
    window.addEventListener('resize', position);
    document.addEventListener('scroll', onScroll, true);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('scroll', onScroll, true);
    };
  }, [submenu]);

  function close() {
    const shouldRestore = !preserveFocus ||
      menu.current?.contains(document.activeElement) ||
      childMenu.current?.contains(document.activeElement);
    setOpen(false);
    setSubmenu(undefined);
    if (shouldRestore) trigger.current?.focus();
  }

  function enter(item: RibbonItem, anchor: HTMLButtonElement) {
    if (item.children || item.submenuContent) setSubmenu({ item, anchor, focusChild: true });
    else {
      close();
      item.select?.();
    }
  }

  function handleMenu(event: KeyboardEvent<HTMLDivElement>, choices: readonly RibbonItem[], child = false) {
    if (child && submenu && (event.key === 'ArrowLeft' || event.key === 'Escape')) {
      event.preventDefault();
      submenu.anchor.focus();
      setSubmenu(undefined);
      return;
    }
    if (event.key === 'Escape') { event.preventDefault(); close(); return; }
    const buttons = [...event.currentTarget.querySelectorAll('button')];
    const current = buttons.indexOf(document.activeElement as HTMLButtonElement);
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? buttons.length - 1 :
      event.key === 'ArrowDown' ? (current + 1) % buttons.length :
      event.key === 'ArrowUp' ? (current + buttons.length - 1) % buttons.length : undefined;
    if (event.key === 'ArrowRight' && (choices[current]?.children || choices[current]?.submenuContent) && buttons[current]) {
      event.preventDefault();
      enter(choices[current], buttons[current]);
    }
    if (next !== undefined) { event.preventDefault(); buttons[next]?.focus(); }
    if (event.key === 'Tab') close();
  }

  function rows(choices: readonly RibbonItem[], isChild = false) {
    return choices.map((item, index) => {
      const { label: text, icon: glyph, detail, group, checked } = item;
      const newGroup = group !== choices[index - 1]?.group;
      const hasSubmenu = Boolean(item.children || item.submenuContent);
      return <div key={group ? `${group}:${text}` : text} role="none" className={index > 0 && (newGroup || item.divider) ? 'ribbon-flyout-divider' : undefined}>
        {group && newGroup && <div className="ribbon-flyout-heading" aria-hidden="true">{group}</div>}
        <button type="button" className={detail !== undefined ? 'ribbon-flyout-sample' : undefined}
          role={checked === undefined ? 'menuitem' : 'menuitemcheckbox'} aria-checked={checked} disabled={item.disabled}
          aria-haspopup={hasSubmenu ? 'menu' : undefined} aria-expanded={hasSubmenu ? submenu?.item === item : undefined}
          {...(preserveFocus && { onMouseDown: e => e.preventDefault() })}
          onMouseEnter={!isChild ? event => {
            if (hasSubmenu && !item.disabled) {
              setSubmenu({ item, anchor: event.currentTarget, focusChild: false });
            } else if (submenu) {
              setSubmenu(undefined);
            }
          } : undefined}
          onClick={event => enter(item, event.currentTarget)}>
          <span className="ribbon-flyout-glyph" aria-hidden="true">{item.iconNode ? item.iconNode : glyph ? <RibbonGlyph name={glyph} size={detail !== undefined ? 32 : 22} /> :
            checked && <span className="ribbon-flyout-check">✓</span>}</span>
          <span className="ribbon-flyout-label">{text}{detail && <small>{detail}</small>}</span>
          {hasSubmenu && <span className="ribbon-submenu-chevron" aria-hidden="true" />}
        </button>
      </div>;
    });
  }

  // The accessible name keeps the visible caption, so a changing value like the Number
  // Format sample still satisfies label-in-name while avoiding redundant names like "Crop options Crop".
  const accessibleName = typeof caption === 'string' && caption !== '' && !label.toLowerCase().includes(caption.toLowerCase()) ? label + ' ' + caption : label;
  const resolvedItems = open ? (typeof items === 'function' ? items() : items) : undefined;
  return <>
    <button type="button" ref={trigger} className={'ribbon-command' + (large ? ' ribbon-large' : '')} aria-label={accessibleName}
      disabled={disabled}
      aria-haspopup="menu" aria-expanded={open} aria-controls={open ? id : undefined} title={label}
      {...(preserveFocus && { onMouseDown: e => e.preventDefault() })}
      onClick={() => { if (disabled) return; if (open) close(); else setOpen(true); }} onKeyDown={event => {
        if (disabled) return;
        if (event.key === 'ArrowDown') { event.preventDefault(); setOpen(true); }
        if (event.key === 'Escape' && open) { event.preventDefault(); close(); }
      }}>
      {iconNode ? iconNode : icon && <RibbonGlyph name={icon} size={iconSize ?? (large ? 30 : 18)} />}
      {captionLines ? (
        <span className="ribbon-caption-two-line">
          <span>{captionLines[0]}</span>{' '}
          <span className="ribbon-caption-last-line">
            {captionLines[1]}
            <span className="ribbon-chevron" aria-hidden="true" />
          </span>
        </span>
      ) : (
        <>
          {caption ?? label}<span className="ribbon-chevron" aria-hidden="true" />
        </>
      )}
    </button>
    {open && resolvedItems && createPortal(<>
      <div ref={menu} id={id} role="menu" aria-label={label} className="ribbon-flyout" onKeyDown={event => handleMenu(event, resolvedItems)}>
        {rows(resolvedItems)}
      </div>
      {submenu?.item.children && <div ref={childMenu} role="menu" aria-label={submenu.item.label} className="ribbon-flyout"
        onKeyDown={event => handleMenu(event, submenu.item.children!, true)}>{rows(submenu.item.children, true)}</div>}
      {submenu?.item.submenuContent && <div ref={childMenu} role="menu" aria-label={submenu.item.label} className="ribbon-flyout ribbon-palette tab-color-submenu"
        onKeyDown={event => {
          if (event.key === 'Escape' || event.key === 'ArrowLeft') {
            event.preventDefault();
            submenu.anchor.focus();
            setSubmenu(undefined);
          }
        }}>{submenu.item.submenuContent(close)}</div>}
    </>, document.body)}
  </>;
}
