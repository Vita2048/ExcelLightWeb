import { useLayoutEffect, useRef, useState, type FormEvent } from 'react';
import type { Axis } from '../../core/axis-edit';
import type { SheetDocument } from '../../core/workbook';
import { RibbonFlyout, RibbonGlyph, type RibbonItem } from '../shell/RibbonFlyout';
import { TabColorPalette } from '../formatting/ColorControl';
import { DialogActions, ModalDialog } from '../dialogs';

export type StructureAction = 'insert-cells' | 'delete-cells' | 'insert-row' | 'insert-column' |
  'delete-row' | 'delete-column' | 'insert-sheet' | 'delete-sheet' | 'rename-sheet' | 'place-sheet' | 'hide-sheet' | 'unhide-sheet' |
  'format-cells' | 'size-row' | 'size-column' | 'default-width' | 'fit-row' | 'fit-column' | 'hide-row' | 'hide-column' | 'show-row' | 'show-column';

export const structureLabels: Record<StructureAction, string> = {
  'format-cells': 'Format Cells…',
  'insert-cells': 'Insert Cells…', 'delete-cells': 'Delete Cells…',
  'insert-row': 'Insert Sheet Rows', 'insert-column': 'Insert Sheet Columns',
  'delete-row': 'Delete Sheet Rows', 'delete-column': 'Delete Sheet Columns',
  'insert-sheet': 'Insert Sheet', 'delete-sheet': 'Delete Sheet', 'rename-sheet': 'Rename Sheet',
  'place-sheet': 'Move or Copy Sheet…', 'hide-sheet': 'Hide', 'unhide-sheet': 'Unhide…', 'size-row': 'Row Height…', 'size-column': 'Column Width…',
  'default-width': 'Default Width…',
  'fit-row': 'AutoFit Row Height', 'fit-column': 'AutoFit Column Width',
  'hide-row': 'Hide Rows', 'hide-column': 'Hide Columns', 'show-row': 'Unhide Rows', 'show-column': 'Unhide Columns',
};

export function StructureRibbon({
  onAction,
  disabledActions,
  sheetProtected = false,
  workbookProtected = false,
  onProtectSheet,
  selectionLocked = true,
  onToggleLockCell,
  tabColor,
  onTabColor,
  onOpenTabColorPicker,
  hasHiddenSheets = false,
}: {
  onAction: (action: StructureAction) => void;
  disabledActions?: ReadonlySet<StructureAction>;
  sheetProtected?: boolean;
  workbookProtected?: boolean;
  onProtectSheet?: (() => void) | undefined;
  selectionLocked?: boolean;
  onToggleLockCell?: (() => void) | undefined;
  tabColor?: string | undefined;
  onTabColor?: ((color?: string) => void) | undefined;
  onOpenTabColorPicker?: (() => void) | undefined;
  hasHiddenSheets?: boolean;
}) {
  const sheetStructureActions = new Set<StructureAction>([
    'insert-sheet',
    'delete-sheet',
    'rename-sheet',
    'place-sheet',
    'hide-sheet',
    'unhide-sheet',
  ]);
  function entry(action: StructureAction, group?: string, opts?: { label?: string; iconless?: boolean; divider?: boolean; disabled?: boolean }): RibbonItem {
    const label = opts?.label ?? structureLabels[action];
    const lockedByWorkbook = workbookProtected && sheetStructureActions.has(action);
    const disabled = opts?.disabled ?? (lockedByWorkbook || (disabledActions?.has(action) ?? false));
    const iconName = opts?.iconless ? undefined : label.replace('…', '...');
    return {
      label,
      ...(iconName !== undefined && { icon: iconName }),
      ...(group && { group }),
      ...(opts?.divider && { divider: true }),
      ...(disabled && { disabled: true }),
      select: () => onAction(action),
    };
  }
  return <fieldset className="cells-ribbon"><legend>Cells</legend>
    <RibbonFlyout label="Insert" icon="Insert" large items={(['insert-cells', 'insert-row', 'insert-column', 'insert-sheet'] as const).map(action => entry(action))} />
    <RibbonFlyout label="Delete" icon="Delete" large items={(['delete-cells', 'delete-row', 'delete-column', 'delete-sheet'] as const).map(action => entry(action))} />
    <RibbonFlyout label="Format" icon="Format" large items={[
      entry('size-row', 'Cell Size'),
      entry('fit-row', 'Cell Size', { iconless: true }),
      entry('size-column', 'Cell Size', { divider: true }),
      entry('fit-column', 'Cell Size', { iconless: true }),
      entry('default-width', 'Cell Size', { iconless: true }),
      {
        label: 'Hide & Unhide',
        group: 'Visibility',
        children: [
          entry('hide-row', undefined, { iconless: true }),
          entry('hide-column', undefined, { iconless: true }),
          entry('hide-sheet', undefined, { label: 'Hide Sheet', iconless: true }),
          entry('show-row', undefined, { iconless: true, divider: true }),
          entry('show-column', undefined, { iconless: true }),
          entry('unhide-sheet', undefined, { label: 'Unhide Sheet…', iconless: true, disabled: !hasHiddenSheets || workbookProtected || (disabledActions?.has('unhide-sheet') ?? false) }),
        ],
      },
      entry('rename-sheet', 'Organize Sheets'),
      entry('place-sheet', 'Organize Sheets', { iconless: true }),
      {
        label: 'Tab Color',
        group: 'Organize Sheets',
        ...(workbookProtected && { disabled: true }),
        submenuContent: closeAll => (
          <TabColorPalette
            value={tabColor}
            onSelect={color => {
              closeAll();
              onTabColor?.(color);
            }}
            onMoreColors={() => {
              closeAll();
              onOpenTabColorPicker?.();
            }}
          />
        ),
      },
      {
        label: sheetProtected ? 'Unprotect Sheet…' : 'Protect Sheet…',
        group: 'Protection',
        icon: sheetProtected ? 'Unprotect Sheet' : 'Protect Sheet',
        select: () => onProtectSheet?.(),
      },
      {
        label: 'Lock Cell',
        group: 'Protection',
        icon: 'Lock Cell',
        checked: selectionLocked,
        disabled: sheetProtected,
        select: () => onToggleLockCell?.(),
      },
      entry('format-cells', 'Protection', { divider: true }),
    ]} />
  </fieldset>;
}

export type DialogAction = 'insert-cells' | 'delete-cells' | 'delete-sheet' | 'place-sheet' | 'unhide-sheet' | 'size-row' | 'size-column' | 'default-width';
export interface StructureInput { readonly axis: Axis; readonly entire: boolean; readonly before: string; readonly selectedIds?: readonly string[]; readonly copy: boolean; readonly size: number }
export function StructureDialog({ action, target, sheets, initialSize, onSubmit, onCancel }: {
  action: DialogAction;
  target: SheetDocument;
  sheets: readonly SheetDocument[];
  initialSize: number;
  onSubmit: (input: StructureInput) => string | undefined;
  onCancel: () => void;
}) {
  const ref = useRef<HTMLDialogElement>(null);
  const [error, setError] = useState('');
  const shift = action === 'insert-cells' || action === 'delete-cells';
  const place = action === 'place-sheet';
  const unhide = action === 'unhide-sheet';
  const hiddenSheets = sheets.filter(item => item.hidden);
  const visibleSheets = sheets.filter(item => !item.hidden);
  const size = action === 'size-row' || action === 'size-column' || action === 'default-width';
  const deleting = action === 'delete-cells';
  const title = shift ? deleting ? 'Delete' : 'Insert' : structureLabels[action].replace('…', '');

  useLayoutEffect(() => {
    const dialog = ref.current;
    if (!dialog) return;
    if (action === 'insert-cells' || action === 'delete-cells') dialog.querySelector<HTMLInputElement>('[name="shift"]')?.focus();
    if (action === 'delete-sheet') dialog.querySelector<HTMLButtonElement>('.dialog-actions button[type="button"]')?.focus();
  }, [action]);
  function submit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const data = new FormData(event.currentTarget);
    const mode = String(data.get('shift') ?? '');
    const selectedIds = data.getAll('before').map(String).filter(Boolean);
    if (unhide && selectedIds.length === 0) {
      setError('Select at least one hidden sheet.');
      return;
    }
    setError(onSubmit({
      axis: mode.endsWith('row') ? 'row' : 'column', entire: mode.startsWith('entire'),
      before: String(data.get('before') ?? ''),
      ...(unhide && { selectedIds }),
      copy: data.has('copy'), size: Number(data.get('size')),
    }) ?? '');
  }
  return (
    <ModalDialog
      title={title}
      size="sm"
      className={shift ? 'structure-dialog shift-dialog' : 'structure-dialog'}
      showClose={shift}
      dialogRef={ref}
      onSubmit={submit}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel={action === 'delete-sheet' ? 'Delete' : 'OK'} onCancel={onCancel} />}
    >
      {shift && <fieldset className="shift-options" aria-label="Cell movement">
        {[['lane-column', 'Shift cells ' + (deleting ? 'left' : 'right')], ['lane-row', 'Shift cells ' + (deleting ? 'up' : 'down')],
          ['entire-row', 'Entire row'], ['entire-column', 'Entire column']].map(([value, label], index) =>
          <label key={value}><input type="radio" name="shift" value={value} defaultChecked={index === 0} />{label}</label>)}
      </fieldset>}
      {place && <>
        <label>Before worksheet<select name="before" defaultValue={target.id} autoFocus>
          {visibleSheets.map(sheet => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}
          <option value="">Move to end</option>
        </select></label>
        <label className="structure-checkbox"><input type="checkbox" name="copy" /> Create a copy</label>
      </>}
      {unhide && <label>Unhide sheet<select name="before" multiple size={Math.min(6, Math.max(2, hiddenSheets.length))}
        defaultValue={hiddenSheets[0] ? [hiddenSheets[0].id] : []} autoFocus>
        {hiddenSheets.map(sheet => <option key={sheet.id} value={sheet.id}>{sheet.name}</option>)}
      </select></label>}
      {size && <label>Size in pixels<input name="size" type="number" min="4" max="4096" step="any" required autoFocus defaultValue={initialSize} /></label>}
      {action === 'delete-sheet' && <p>Delete {target.name} and its contents? References to it become #REF!.</p>}
      {error && <p role="alert">{error}</p>}
    </ModalDialog>
  );
}

export interface StructureSubmenuAction {
  readonly label: string;
  readonly icon?: string;
  readonly divider?: boolean;
  readonly disabled?: boolean;
  readonly onSelect: () => void;
}

export function StructureMenu({ x, y, actions, disabledActions, pasteSpecialActions, sparklineActions, commentActions, hyperlinkActions, pageBreakActions, tabColorSubmenu, onAction, onClose }: {
  x: number; y: number; actions: readonly StructureAction[];
  disabledActions?: readonly StructureAction[] | undefined;
  pasteSpecialActions?: readonly StructureSubmenuAction[] | undefined;
  sparklineActions?: readonly StructureSubmenuAction[] | undefined;
  commentActions?: readonly StructureSubmenuAction[] | undefined;
  hyperlinkActions?: readonly StructureSubmenuAction[] | undefined;
  pageBreakActions?: readonly StructureSubmenuAction[] | undefined;
  tabColorSubmenu?: {
    readonly current?: string | undefined;
    readonly disabled?: boolean | undefined;
    readonly onSelect: (color?: string) => void;
    readonly onMoreColors: () => void;
  } | undefined;
  onAction: (action: StructureAction) => void; onClose: () => void;
}) {
  const ref = useRef<HTMLDivElement>(null);
  const subRef = useRef<HTMLDivElement>(null);
  const pasteTriggerRef = useRef<HTMLButtonElement>(null);
  const sparklineTriggerRef = useRef<HTMLButtonElement>(null);
  const tabColorTriggerRef = useRef<HTMLButtonElement>(null);
  const [openSubmenu, setOpenSubmenu] = useState<'pasteSpecial' | 'sparklines' | 'tabColor' | null>(null);

  const activeSubmenuItems = openSubmenu === 'pasteSpecial'
    ? pasteSpecialActions
    : openSubmenu === 'sparklines'
      ? sparklineActions
      : undefined;
  const activeTriggerRef = openSubmenu === 'pasteSpecial'
    ? pasteTriggerRef
    : openSubmenu === 'sparklines'
      ? sparklineTriggerRef
      : tabColorTriggerRef;

  useLayoutEffect(() => {
    const node = ref.current!;
    node.style.left = Math.max(0, Math.min(x, innerWidth - node.offsetWidth)) + 'px';
    node.style.top = Math.max(0, Math.min(y, innerHeight - node.offsetHeight)) + 'px';
    node.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus();
    function dismiss(event: PointerEvent) {
      const target = event.target as Node;
      if (!node.contains(target) && !subRef.current?.contains(target)) onClose();
    }
    document.addEventListener('pointerdown', dismiss);
    return () => document.removeEventListener('pointerdown', dismiss);
  }, [x, y]);

  useLayoutEffect(() => {
    if (!openSubmenu || !subRef.current || !activeTriggerRef.current) return;
    const triggerRect = activeTriggerRef.current.getBoundingClientRect();
    const panel = subRef.current;
    const toRight = innerWidth - triggerRect.right - 4;
    const leftPos = toRight >= panel.offsetWidth ? triggerRect.right : triggerRect.left - panel.offsetWidth;
    panel.style.left = Math.max(4, Math.min(leftPos, innerWidth - panel.offsetWidth - 4)) + 'px';
    panel.style.top = Math.max(4, Math.min(triggerRect.top, innerHeight - panel.offsetHeight - 4)) + 'px';
    panel.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus();
  }, [openSubmenu]);

  return <>
    <div ref={ref} className="structure-menu" role="group" aria-label="Structure commands" onKeyDown={event => {
      if (event.key === 'Escape') { event.preventDefault(); onClose(); }
      if (event.key === 'ArrowRight') {
        if (document.activeElement === pasteTriggerRef.current && pasteSpecialActions?.length) {
          event.preventDefault();
          setOpenSubmenu('pasteSpecial');
          return;
        }
        if (document.activeElement === sparklineTriggerRef.current && sparklineActions?.length) {
          event.preventDefault();
          setOpenSubmenu('sparklines');
          return;
        }
        if (document.activeElement === tabColorTriggerRef.current && tabColorSubmenu) {
          event.preventDefault();
          setOpenSubmenu('tabColor');
          return;
        }
      }
      if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
        event.preventDefault();
        const buttons = [...event.currentTarget.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
        const index = buttons.indexOf(document.activeElement as HTMLButtonElement);
        buttons[(index + buttons.length + (event.key === 'ArrowUp' ? -1 : 1)) % buttons.length]?.focus();
      }
    }}>
      {actions.map(action => <button key={action} type="button" disabled={disabledActions?.includes(action)} onClick={() => onAction(action)}>{structureLabels[action]}</button>)}
      {pasteSpecialActions && pasteSpecialActions.length > 0 && <>
        <div className="structure-menu-separator" role="separator" />
        <button
          ref={pasteTriggerRef}
          type="button"
          className="structure-submenu-trigger"
          aria-haspopup="menu"
          aria-expanded={openSubmenu === 'pasteSpecial'}
          onClick={() => setOpenSubmenu(cur => cur === 'pasteSpecial' ? null : 'pasteSpecial')}
        >
          <span>Paste Special</span>
          <span className="ribbon-submenu-chevron" aria-hidden="true" />
        </button>
      </>}
      {commentActions && commentActions.length > 0 && <>
        <div className="structure-menu-separator" role="separator" />
        {commentActions.map(item => (
          <button
            key={item.label}
            type="button"
            className="structure-menu-with-icon"
            disabled={item.disabled}
            onClick={() => {
              onClose();
              item.onSelect();
            }}
          >
            {item.icon && <RibbonGlyph name={item.icon} />}
            <span>{item.label}</span>
          </button>
        ))}
      </>}
      {hyperlinkActions && hyperlinkActions.length > 0 && <>
        <div className="structure-menu-separator" role="separator" />
        {hyperlinkActions.map(item => (
          <button
            key={item.label}
            type="button"
            className="structure-menu-with-icon"
            disabled={item.disabled}
            onClick={() => {
              onClose();
              item.onSelect();
            }}
          >
            {item.icon && <RibbonGlyph name={item.icon} />}
            <span>{item.label}</span>
          </button>
        ))}
      </>}
      {sparklineActions && sparklineActions.length > 0 && (
        <button
          ref={sparklineTriggerRef}
          type="button"
          className="structure-submenu-trigger"
          aria-haspopup="menu"
          aria-expanded={openSubmenu === 'sparklines'}
          onClick={() => setOpenSubmenu(cur => cur === 'sparklines' ? null : 'sparklines')}
        >
          <span>Sparklines</span>
          <span className="ribbon-submenu-chevron" aria-hidden="true" />
        </button>
      )}
      {tabColorSubmenu && <>
        <div className="structure-menu-separator" role="separator" />
        <button
          ref={tabColorTriggerRef}
          type="button"
          className="structure-submenu-trigger"
          disabled={tabColorSubmenu.disabled}
          aria-haspopup="menu"
          aria-expanded={openSubmenu === 'tabColor'}
          onClick={() => { if (!tabColorSubmenu.disabled) setOpenSubmenu(cur => cur === 'tabColor' ? null : 'tabColor'); }}
        >
          <span>Tab Color</span>
          <span className="ribbon-submenu-chevron" aria-hidden="true" />
        </button>
      </>}
      {pageBreakActions && pageBreakActions.length > 0 && <>
        <div className="structure-menu-separator" role="separator" />
        {pageBreakActions.map(item => (
          <button
            key={item.label}
            type="button"
            className="structure-menu-with-icon"
            disabled={item.disabled}
            onClick={() => {
              onClose();
              item.onSelect();
            }}
          >
            {item.icon && <RibbonGlyph name={item.icon} />}
            <span>{item.label}</span>
          </button>
        ))}
      </>}
    </div>
    {openSubmenu === 'tabColor' && tabColorSubmenu && (
      <div
        ref={subRef}
        className="structure-menu structure-submenu ribbon-palette tab-color-submenu"
        role="menu"
        aria-label="Tab Color"
        onKeyDown={event => {
          if (event.key === 'Escape') { event.preventDefault(); onClose(); return; }
          if (event.key === 'ArrowLeft') {
            event.preventDefault();
            setOpenSubmenu(null);
            tabColorTriggerRef.current?.focus();
          }
        }}
      >
        <TabColorPalette
          value={tabColorSubmenu.current}
          onSelect={color => {
            onClose();
            tabColorSubmenu.onSelect(color);
          }}
          onMoreColors={() => {
            onClose();
            tabColorSubmenu.onMoreColors();
          }}
        />
      </div>
    )}
    {openSubmenu && activeSubmenuItems && (
      <div
        ref={subRef}
        className="structure-menu structure-submenu"
        role="menu"
        aria-label={openSubmenu === 'pasteSpecial' ? 'Paste Special' : 'Sparklines'}
        onKeyDown={event => {
          if (event.key === 'Escape') { event.preventDefault(); onClose(); return; }
          if (event.key === 'ArrowLeft') {
            event.preventDefault();
            const targetTrigger = activeTriggerRef.current;
            setOpenSubmenu(null);
            targetTrigger?.focus();
            return;
          }
          if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
            event.preventDefault();
            const buttons = [...event.currentTarget.querySelectorAll<HTMLButtonElement>('button:not(:disabled)')];
            const index = buttons.indexOf(document.activeElement as HTMLButtonElement);
            buttons[(index + buttons.length + (event.key === 'ArrowUp' ? -1 : 1)) % buttons.length]?.focus();
          }
        }}
      >
        {activeSubmenuItems.map(item => (
          <div key={item.label} role="none">
            {item.divider && <div className="structure-menu-separator" role="separator" />}
            <button
              type="button"
              role="menuitem"
              className={item.icon ? 'structure-menu-with-icon' : undefined}
              disabled={item.disabled}
              onClick={() => {
                onClose();
                item.onSelect();
              }}
            >
              {item.icon && <RibbonGlyph name={item.icon} />}
              <span>{item.label}</span>
            </button>
          </div>
        ))}
      </div>
    )}
  </>;
}
