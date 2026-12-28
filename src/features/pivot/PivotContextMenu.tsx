import { useEffect, useLayoutEffect, useRef, useState, type KeyboardEvent as ReactKeyboardEvent } from 'react';
import { createPortal } from 'react-dom';
import type { ActivePivotFieldInfo } from '../../calculation/pivot-engine';
import type {
  PivotAggregation,
  PivotShowValuesAs,
  PivotTableDocument,
  PivotValueField,
} from '../../core/pivot';

type SubmenuId = 'sort' | 'filter' | 'summarize' | 'showAs';
type MenuIconId =
  | 'copy'
  | 'formatCells'
  | 'refresh'
  | 'remove'
  | 'showDetails'
  | 'fieldSettings'
  | 'fieldList'
  | 'sortAsc'
  | 'sortDesc';

function MenuIcon({ icon }: { readonly icon?: MenuIconId }) {
  if (!icon) return <span className="pivot-menu-icon" aria-hidden="true" />;
  return (
    <span className="pivot-menu-icon" aria-hidden="true">
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none">
        {icon === 'copy' && (
          <>
            <rect x="2" y="2" width="7" height="9" rx="0.6" stroke="currentColor" strokeWidth="1.1" />
            <rect x="6" y="5" width="7.5" height="9" rx="0.6" fill="var(--bg-elevated, #222)" stroke="currentColor" strokeWidth="1.1" />
            <path d="M8 8h3.5M8 10.5h3.5" stroke="currentColor" strokeWidth="0.9" />
          </>
        )}
        {icon === 'formatCells' && (
          <>
            <rect x="3.2" y="2" width="9.6" height="12" rx="0.8" stroke="currentColor" strokeWidth="1.1" />
            <circle cx="6" cy="5.8" r="1.2" stroke="currentColor" strokeWidth="0.9" />
            <path d="M8.5 5.8h2.5M5 10h6M5 12h4" stroke="currentColor" strokeWidth="0.9" />
          </>
        )}
        {icon === 'refresh' && (
          <>
            <path d="M3 2.2h6l2.2 2.2v1.6M3 2.2v11.6h4.2" stroke="currentColor" strokeWidth="1.1" strokeLinejoin="round" />
            <path d="M13.5 9.2a3.3 3.3 0 0 0-5.4-1.3" stroke="#4ec970" strokeWidth="1.2" strokeLinecap="round" />
            <path d="M7.6 6.4v2h2" stroke="#4ec970" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
            <path d="M7.5 11.4a3.3 3.3 0 0 0 5.4 1.3" stroke="#4ec970" strokeWidth="1.2" strokeLinecap="round" />
            <path d="M13.4 14.2v-2h-2" stroke="#4ec970" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
          </>
        )}
        {icon === 'remove' && (
          <path d="M3.5 3.5l9 9M12.5 3.5l-9 9" stroke="#e05555" strokeWidth="1.5" strokeLinecap="round" />
        )}
        {icon === 'showDetails' && (
          <>
            <rect x="4" y="6" width="9.5" height="8" rx="0.6" stroke="currentColor" strokeWidth="1" />
            <path d="M4 8.8h9.5M7.2 6v8M10.4 6v8" stroke="currentColor" strokeWidth="0.8" />
            <path d="M3.5 1.5v4.5M1.3 3.8h4.5" stroke="#4ec970" strokeWidth="1.3" strokeLinecap="round" />
            <path d="M8 3.8h5.5M11.7 2l1.8 1.8-1.8 1.8" stroke="#5aa9e6" strokeWidth="1.1" strokeLinecap="round" strokeLinejoin="round" />
            <path d="M2.2 8.2v5M1 11.8l1.2 1.4 1.2-1.4" stroke="#5aa9e6" strokeWidth="1" strokeLinecap="round" strokeLinejoin="round" />
          </>
        )}
        {icon === 'fieldSettings' && (
          <>
            <path d="M2 3h11v5M2 3v9.5h5.5M2 6h11M5.5 3v9.5" stroke="currentColor" strokeWidth="1" />
            <circle cx="11.2" cy="11.2" r="2.1" stroke="#5aa9e6" strokeWidth="1.2" />
            <path d="M11.2 7.8v1.1M11.2 13.5v1.1M7.8 11.2h1.1M13.5 11.2h1.1M8.8 8.8l.8.8M12.8 12.8l.8.8M13.6 8.8l-.8.8M9.6 12.8l-.8.8"
              stroke="#5aa9e6" strokeWidth="1.1" strokeLinecap="round" />
          </>
        )}
        {icon === 'fieldList' && (
          <>
            <rect x="2.5" y="2" width="11" height="12" rx="0.6" stroke="currentColor" strokeWidth="1.1" />
            <path d="M2.5 5h11" stroke="currentColor" strokeWidth="1" />
            <rect x="4.5" y="6.8" width="2" height="2" stroke="currentColor" strokeWidth="0.8" />
            <path d="M8 7.8h3.5" stroke="currentColor" strokeWidth="0.9" />
            <rect x="4.5" y="10.2" width="2" height="2" stroke="currentColor" strokeWidth="0.8" />
            <path d="M8 11.2h3.5" stroke="currentColor" strokeWidth="0.9" />
          </>
        )}
        {icon === 'sortAsc' && (
          <>
            <text x="1.5" y="7.5" fill="currentColor" fontSize="7" fontWeight="700" fontFamily="sans-serif">A</text>
            <text x="1.8" y="14.2" fill="currentColor" fontSize="7" fontWeight="700" fontFamily="sans-serif">Z</text>
            <path d="M11.5 2.5v10.5M9.2 10.6l2.3 2.6 2.3-2.6" stroke="#5aa9e6" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
          </>
        )}
        {icon === 'sortDesc' && (
          <>
            <text x="1.8" y="7.5" fill="currentColor" fontSize="7" fontWeight="700" fontFamily="sans-serif">Z</text>
            <text x="1.5" y="14.2" fill="currentColor" fontSize="7" fontWeight="700" fontFamily="sans-serif">A</text>
            <path d="M11.5 2.5v10.5M9.2 10.6l2.3 2.6 2.3-2.6" stroke="#5aa9e6" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
          </>
        )}
      </svg>
    </span>
  );
}

export interface PivotContextMenuProps {
  readonly x: number;
  readonly y: number;
  readonly pivot: PivotTableDocument;
  readonly activeField: ActivePivotFieldInfo | undefined;
  readonly activeValueField: PivotValueField | undefined;
  readonly isDataCell: boolean;
  readonly fieldListOpen: boolean;
  readonly onCopy: () => void;
  readonly onFormatCells: () => void;
  readonly onNumberFormat: () => void;
  readonly onRefresh: () => void;
  readonly onSort: (direction: 'asc' | 'desc') => void;
  readonly onMoreSortOptions: () => void;
  readonly onOpenAxisFilter?: (mode: 'topN' | 'value' | 'label') => void;
  readonly onClearAxisFilter?: () => void;
  readonly onOpenGroup?: () => void;
  readonly onUngroup?: () => void;
  readonly onRemoveField: () => void;
  readonly onSummarizeBy: (aggregation: PivotAggregation) => void;
  readonly onShowValuesAs: (mode: PivotShowValuesAs) => void;
  readonly onShowDetails: () => void;
  readonly onOpenFieldSettings: (mode: 'value' | 'axis', initialTab?: 'summarize' | 'showAs') => void;
  readonly onOpenPivotOptions: () => void;
  readonly onToggleFieldList: () => void;
  readonly onClose: () => void;
}

const summarizeQuickItems: readonly { readonly id: PivotAggregation; readonly label: string }[] = [
  { id: 'sum', label: 'Sum' },
  { id: 'count', label: 'Count' },
  { id: 'average', label: 'Average' },
  { id: 'max', label: 'Max' },
  { id: 'min', label: 'Min' },
  { id: 'product', label: 'Product' },
];

const showValuesAsItems: readonly {
  readonly id: PivotShowValuesAs;
  readonly label: string;
  readonly needsDialog?: boolean;
}[] = [
  { id: 'none', label: 'No Calculation' },
  { id: 'percentOfGrandTotal', label: '% of Grand Total' },
  { id: 'percentOfColumnTotal', label: '% of Column Total' },
  { id: 'percentOfRowTotal', label: '% of Row Total' },
  { id: 'percentOf', label: '% Of...', needsDialog: true },
  { id: 'percentOfParentRowTotal', label: '% of Parent Row Total' },
  { id: 'percentOfParentColumnTotal', label: '% of Parent Column Total' },
  { id: 'differenceFrom', label: 'Difference From...', needsDialog: true },
  { id: 'percentDifferenceFrom', label: '% Difference From...', needsDialog: true },
  { id: 'runningTotalIn', label: 'Running Total In...', needsDialog: true },
  { id: 'rankAscending', label: 'Rank Smallest to Largest...', needsDialog: true },
  { id: 'rankDescending', label: 'Rank Largest to Smallest...', needsDialog: true },
  { id: 'index', label: 'Index' },
];

export function PivotContextMenu({
  x,
  y,
  pivot,
  activeField,
  activeValueField,
  isDataCell,
  fieldListOpen,
  onCopy,
  onFormatCells,
  onNumberFormat,
  onRefresh,
  onSort,
  onMoreSortOptions,
  onOpenAxisFilter,
  onClearAxisFilter,
  onOpenGroup,
  onUngroup,
  onRemoveField,
  onSummarizeBy,
  onShowValuesAs,
  onShowDetails,
  onOpenFieldSettings,
  onOpenPivotOptions,
  onToggleFieldList,
  onClose,
}: PivotContextMenuProps) {
  const menuRef = useRef<HTMLDivElement>(null);
  const submenuRef = useRef<HTMLDivElement>(null);
  const [openSubmenu, setOpenSubmenu] = useState<{ readonly id: SubmenuId; readonly anchor: DOMRect } | undefined>();
  const [pos, setPos] = useState<{ readonly left: number; readonly top: number }>({ left: x, top: y });
  const [subPos, setSubPos] = useState<{ readonly left: number; readonly top: number }>({ left: x + 200, top: y });

  useLayoutEffect(() => {
    const el = menuRef.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    const margin = 8;
    const left = Math.max(margin, Math.min(x, window.innerWidth - rect.width - margin));
    const top = Math.max(margin, Math.min(y, window.innerHeight - rect.height - margin));
    setPos({ left, top });
    el.querySelector<HTMLButtonElement>('[role="menuitem"]:not([disabled])')?.focus();
  }, [x, y]);

  useLayoutEffect(() => {
    if (!openSubmenu || !submenuRef.current) return;
    const rect = submenuRef.current.getBoundingClientRect();
    const margin = 8;
    let left = openSubmenu.anchor.right - 2;
    if (left + rect.width + margin > window.innerWidth) {
      left = Math.max(margin, openSubmenu.anchor.left - rect.width + 2);
    }
    const top = Math.max(margin, Math.min(openSubmenu.anchor.top, window.innerHeight - rect.height - margin));
    setSubPos({ left, top });
  }, [openSubmenu]);

  useEffect(() => {
    function handlePointerDown(event: PointerEvent) {
      const target = event.target as Node;
      if (menuRef.current?.contains(target) || submenuRef.current?.contains(target)) return;
      onClose();
    }
    function handleKey(event: KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        if (openSubmenu) setOpenSubmenu(undefined);
        else onClose();
      }
    }
    window.addEventListener('pointerdown', handlePointerDown, true);
    window.addEventListener('keydown', handleKey, true);
    return () => {
      window.removeEventListener('pointerdown', handlePointerDown, true);
      window.removeEventListener('keydown', handleKey, true);
    };
  }, [onClose, openSubmenu]);

  function openSub(id: SubmenuId, target: HTMLElement) {
    setOpenSubmenu({ id, anchor: target.getBoundingClientRect() });
  }

  function handleMainKeyDown(event: ReactKeyboardEvent<HTMLDivElement>) {
    const items = [...(menuRef.current?.querySelectorAll<HTMLButtonElement>('[role="menuitem"]:not([disabled])') ?? [])];
    const idx = items.indexOf(document.activeElement as HTMLButtonElement);
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      items[(idx + 1) % items.length]?.focus();
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      items[(idx - 1 + items.length) % items.length]?.focus();
    } else if (event.key === 'ArrowRight') {
      const subId = (document.activeElement as HTMLElement | null)?.dataset.pivotSubmenu as SubmenuId | undefined;
      if (subId && document.activeElement instanceof HTMLElement) {
        event.preventDefault();
        openSub(subId, document.activeElement);
        requestAnimationFrame(() => submenuRef.current?.querySelector<HTMLButtonElement>('[role="menuitem"]:not([disabled])')?.focus());
      }
    }
  }

  function handleSubKeyDown(event: ReactKeyboardEvent<HTMLDivElement>) {
    const items = [...(submenuRef.current?.querySelectorAll<HTMLButtonElement>('[role="menuitem"]:not([disabled])') ?? [])];
    const idx = items.indexOf(document.activeElement as HTMLButtonElement);
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      items[(idx + 1) % items.length]?.focus();
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      items[(idx - 1 + items.length) % items.length]?.focus();
    } else if (event.key === 'ArrowLeft') {
      event.preventDefault();
      const id = openSubmenu?.id;
      setOpenSubmenu(undefined);
      if (id) menuRef.current?.querySelector<HTMLButtonElement>(`[data-pivot-submenu="${id}"]`)?.focus();
    }
  }

  const runAction = (fn: () => void) => () => {
    setOpenSubmenu(undefined);
    onClose();
    fn();
  };

  const canSort = Boolean(activeValueField || pivot.rows.length > 0 || pivot.columns.length > 0);
  const sortAscLabel = activeValueField ? 'Sort Smallest to Largest' : 'Sort A to Z';
  const sortDescLabel = activeValueField ? 'Sort Largest to Smallest' : 'Sort Z to A';
  const removeLabel = activeField ? `Remove "${activeField.displayName}"` : undefined;
  const currentAgg = activeValueField?.aggregation;
  const currentShowAs = activeValueField?.showValuesAs ?? 'none';

  return createPortal(
    <>
      <div
        ref={menuRef}
        className="ribbon-flyout chart-context-menu pivot-context-menu"
        role="menu"
        aria-label="PivotTable options"
        style={{ position: 'fixed', left: pos.left, top: pos.top, zIndex: 45 }}
        onKeyDown={handleMainKeyDown}
      >
        <button type="button" role="menuitem" onClick={runAction(onCopy)}><MenuIcon icon="copy" />Copy</button>
        <button type="button" role="menuitem" onClick={runAction(onFormatCells)}><MenuIcon icon="formatCells" />Format Cells...</button>
        <button type="button" role="menuitem" onClick={runAction(onNumberFormat)}><MenuIcon />Number Format...</button>
        <hr className="name-manager-filter-divider" />
        <button type="button" role="menuitem" onClick={runAction(onRefresh)}><MenuIcon icon="refresh" />Refresh</button>
        <button
          type="button"
          role="menuitem"
          data-pivot-submenu="sort"
          className="context-menu-submenu-item"
          aria-haspopup="menu"
          aria-expanded={openSubmenu?.id === 'sort'}
          disabled={!canSort}
          onMouseEnter={e => { if (canSort) openSub('sort', e.currentTarget); }}
          onClick={e => { if (canSort) openSub('sort', e.currentTarget); }}
        >
          <MenuIcon />
          <span>Sort</span>
          <span className="context-menu-arrow-slot" aria-hidden="true">▸</span>
        </button>
        {activeField?.axisField && (activeField.area === 'rows' || activeField.area === 'columns') && onOpenAxisFilter && (
          <button
            type="button"
            role="menuitem"
            data-pivot-submenu="filter"
            className="context-menu-submenu-item"
            aria-haspopup="menu"
            aria-expanded={openSubmenu?.id === 'filter'}
            onMouseEnter={e => openSub('filter', e.currentTarget)}
            onClick={e => openSub('filter', e.currentTarget)}
          >
            <MenuIcon />
            <span>Filter</span>
            <span className="context-menu-arrow-slot" aria-hidden="true">▸</span>
          </button>
        )}
        {activeField?.axisField && (activeField.area === 'rows' || activeField.area === 'columns') && onOpenGroup && (
          <>
            <button type="button" role="menuitem" onClick={runAction(onOpenGroup)}><MenuIcon />Group...</button>
            {onUngroup && (
              <button
                type="button"
                role="menuitem"
                disabled={!(pivot.fieldGroups ?? []).some(fg => fg.baseField === activeField.fieldName || fg.name === activeField.fieldName)}
                onClick={runAction(onUngroup)}
              >
                <MenuIcon />Ungroup
              </button>
            )}
          </>
        )}
        {removeLabel && (
          <>
            <hr className="name-manager-filter-divider" />
            <button type="button" role="menuitem" onClick={runAction(onRemoveField)}><MenuIcon icon="remove" />{removeLabel}</button>
          </>
        )}
        {activeValueField && (
          <>
            <hr className="name-manager-filter-divider" />
            <button
              type="button"
              role="menuitem"
              data-pivot-submenu="summarize"
              className="context-menu-submenu-item"
              aria-haspopup="menu"
              aria-expanded={openSubmenu?.id === 'summarize'}
              onMouseEnter={e => openSub('summarize', e.currentTarget)}
              onClick={e => openSub('summarize', e.currentTarget)}
            >
              <MenuIcon />
              <span>Summarize Values By</span>
              <span className="context-menu-arrow-slot" aria-hidden="true">▸</span>
            </button>
            <button
              type="button"
              role="menuitem"
              data-pivot-submenu="showAs"
              className="context-menu-submenu-item"
              aria-haspopup="menu"
              aria-expanded={openSubmenu?.id === 'showAs'}
              onMouseEnter={e => openSub('showAs', e.currentTarget)}
              onClick={e => openSub('showAs', e.currentTarget)}
            >
              <MenuIcon />
              <span>Show Values As</span>
              <span className="context-menu-arrow-slot" aria-hidden="true">▸</span>
            </button>
          </>
        )}
        <hr className="name-manager-filter-divider" />
        {isDataCell && (
          <button
            type="button"
            role="menuitem"
            disabled={pivot.enableShowDetails === false}
            onClick={runAction(onShowDetails)}
          >
            <MenuIcon icon="showDetails" />Show Details
          </button>
        )}
        {activeValueField && isDataCell ? (
          <button type="button" role="menuitem" onClick={runAction(() => onOpenFieldSettings('value'))}>
            <MenuIcon icon="fieldSettings" />Value Field Settings...
          </button>
        ) : activeField && (activeField.area === 'rows' || activeField.area === 'columns') ? (
          <button type="button" role="menuitem" onClick={runAction(() => onOpenFieldSettings('axis'))}>
            <MenuIcon icon="fieldSettings" />Field Settings...
          </button>
        ) : activeValueField ? (
          <button type="button" role="menuitem" onClick={runAction(() => onOpenFieldSettings('value'))}>
            <MenuIcon icon="fieldSettings" />Value Field Settings...
          </button>
        ) : null}
        <button type="button" role="menuitem" onClick={runAction(onOpenPivotOptions)}><MenuIcon />PivotTable Options...</button>
        <button type="button" role="menuitem" onClick={runAction(onToggleFieldList)}>
          <MenuIcon icon="fieldList" />{fieldListOpen ? 'Hide Field List' : 'Show Field List'}
        </button>
      </div>

      {openSubmenu && (
        <div
          ref={submenuRef}
          className="ribbon-flyout chart-context-menu context-menu-submenu pivot-context-menu"
          role="menu"
          aria-label={
            openSubmenu.id === 'sort'
              ? 'Sort'
              : openSubmenu.id === 'filter'
                ? 'Filter'
                : openSubmenu.id === 'summarize'
                  ? 'Summarize Values By'
                  : 'Show Values As'
          }
          style={{ position: 'fixed', left: subPos.left, top: subPos.top, zIndex: 46 }}
          onKeyDown={handleSubKeyDown}
        >
          {openSubmenu.id === 'sort' && (
            <>
              <button type="button" role="menuitem" onClick={runAction(() => onSort('asc'))}><MenuIcon icon="sortAsc" />{sortAscLabel}</button>
              <button type="button" role="menuitem" onClick={runAction(() => onSort('desc'))}><MenuIcon icon="sortDesc" />{sortDescLabel}</button>
              <hr className="name-manager-filter-divider" />
              <button type="button" role="menuitem" onClick={runAction(onMoreSortOptions)}><MenuIcon />More Sort Options...</button>
            </>
          )}
          {openSubmenu.id === 'filter' && activeField?.axisField && onOpenAxisFilter && (
            <>
              <button type="button" role="menuitem" onClick={runAction(() => onOpenAxisFilter('label'))}>Label Filters...</button>
              <button type="button" role="menuitem" disabled={pivot.values.length === 0} onClick={runAction(() => onOpenAxisFilter('value'))}>Value Filters...</button>
              <button type="button" role="menuitem" disabled={pivot.values.length === 0} onClick={runAction(() => onOpenAxisFilter('topN'))}>Top 10...</button>
              {onClearAxisFilter && (
                <>
                  <hr className="name-manager-filter-divider" />
                  <button
                    type="button"
                    role="menuitem"
                    disabled={!activeField.axisField.hiddenItems?.length && !activeField.axisField.labelFilter && !activeField.axisField.valueFilter}
                    onClick={runAction(onClearAxisFilter)}
                  >
                    Clear Filter From &quot;{activeField.fieldName}&quot;
                  </button>
                </>
              )}
            </>
          )}
          {openSubmenu.id === 'summarize' && activeValueField && (
            <>
              {summarizeQuickItems.map(item => (
                <button
                  key={item.id}
                  type="button"
                  role="menuitem"
                  onClick={runAction(() => onSummarizeBy(item.id))}
                >
                  <span className="name-manager-filter-check" aria-hidden="true">{currentAgg === item.id ? '✓' : ''}</span>
                  {item.label}
                </button>
              ))}
              <hr className="name-manager-filter-divider" />
              <button type="button" role="menuitem" onClick={runAction(() => onOpenFieldSettings('value', 'summarize'))}>
                More Options...
              </button>
            </>
          )}
          {openSubmenu.id === 'showAs' && activeValueField && (
            <>
              {showValuesAsItems.map(item => (
                <button
                  key={item.id}
                  type="button"
                  role="menuitem"
                  onClick={runAction(() => item.needsDialog ? onOpenFieldSettings('value', 'showAs') : onShowValuesAs(item.id))}
                >
                  <span className="name-manager-filter-check" aria-hidden="true">{currentShowAs === item.id ? '✓' : ''}</span>
                  {item.label}
                </button>
              ))}
              <hr className="name-manager-filter-divider" />
              <button type="button" role="menuitem" onClick={runAction(() => onOpenFieldSettings('value', 'showAs'))}>
                More Options...
              </button>
            </>
          )}
        </div>
      )}
    </>,
    window.document.body,
  );
}
