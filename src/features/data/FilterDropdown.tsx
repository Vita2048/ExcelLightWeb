import { useEffect, useLayoutEffect, useRef, useState, type FormEvent } from 'react';
import type { FilterClause, FilterComparisonOp, FilterCondition } from '../../core/workbook';
import type { FilterValue } from '../../application/data-commands';
import { DialogActions } from '../dialogs/DialogActions';
import { DialogTitleBar } from '../dialogs/DialogTitleBar';

export interface FilterColorOptions {
  readonly fills: readonly string[];
  readonly fonts: readonly string[];
}

export interface FilterDropdownProps {
  readonly anchor: { readonly x: number; readonly y: number };
  readonly header: string;
  readonly textColumn: boolean;
  readonly values: readonly FilterValue[];
  readonly colors: FilterColorOptions;
  readonly selected: readonly string[];
  readonly activeCondition?: FilterCondition;
  readonly hasColumnFilter: boolean;
  readonly onApply: (selected: readonly string[]) => void;
  readonly onApplyCondition: (condition: FilterCondition) => void;
  readonly onOpenCustomDialog: (initialOp: FilterComparisonOp, secondOp?: FilterComparisonOp) => void;
  readonly onOpenTop10Dialog: () => void;
  readonly onClearColumn: () => void;
  readonly onSort: (ascending: boolean) => void;
  readonly onSortByColor: (target: 'fill' | 'font', rgb: string) => void;
  readonly onCancel: () => void;
}

const comparisonLabels: readonly { readonly op: FilterComparisonOp; readonly label: string }[] = [
  { op: 'eq', label: 'equals' },
  { op: 'neq', label: 'does not equal' },
  { op: 'gt', label: 'is greater than' },
  { op: 'gte', label: 'is greater than or equal to' },
  { op: 'lt', label: 'is less than' },
  { op: 'lte', label: 'is less than or equal to' },
  { op: 'beginsWith', label: 'begins with' },
  { op: 'endsWith', label: 'ends with' },
  { op: 'contains', label: 'contains' },
  { op: 'notContains', label: 'does not contain' },
];

/** The desktop header funnel menu: sort, color/conditional filters, search and value checklist. */
export function FilterDropdown({ anchor, header, textColumn, values, colors, selected, activeCondition, hasColumnFilter,
  onApply, onApplyCondition, onOpenCustomDialog, onOpenTop10Dialog, onClearColumn, onSort, onSortByColor, onCancel }: FilterDropdownProps) {
  const panel = useRef<HTMLDivElement>(null);
  const search = useRef<HTMLInputElement>(null);
  const selectAll = useRef<HTMLInputElement>(null);
  const [chosen, setChosen] = useState(() => new Set(selected));
  const [query, setQuery] = useState('');
  const [submenu, setSubmenu] = useState<'sortColor' | 'filterColor' | 'conditions'>();
  const [valuesTouched, setValuesTouched] = useState(false);

  const shown = query.trim().length === 0 ? values :
    values.filter(value => value.label.toLowerCase().includes(query.trim().toLowerCase()));
  const shownSelected = shown.filter(value => chosen.has(value.key)).length;
  const selectedCount = values.filter(value => chosen.has(value.key)).length;
  const allChecked = shown.length > 0 && shownSelected === shown.length;
  const someChecked = shownSelected > 0 && !allChecked;
  const hasAnyColor = colors.fills.length > 0 || colors.fonts.length > 0;

  useLayoutEffect(() => {
    const node = panel.current!;
    node.style.left = Math.max(8, Math.min(anchor.x, innerWidth - node.offsetWidth - 8)) + 'px';
    node.style.top = Math.max(8, Math.min(anchor.y, innerHeight - node.offsetHeight - 8)) + 'px';
    search.current?.focus({ preventScroll: true });
  }, [anchor.x, anchor.y]);

  useEffect(() => {
    if (selectAll.current) selectAll.current.indeterminate = someChecked;
  }, [someChecked]);

  useEffect(() => {
    function dismiss(event: PointerEvent) {
      if (!panel.current?.contains(event.target as Node)) onCancel();
    }
    document.addEventListener('pointerdown', dismiss);
    return () => document.removeEventListener('pointerdown', dismiss);
  }, [onCancel]);

  function toggle(key: string, checked: boolean) {
    setValuesTouched(true);
    setChosen(current => {
      const next = new Set(current);
      if (checked) next.add(key); else next.delete(key);
      return next;
    });
  }

  function toggleAll() {
    setValuesTouched(true);
    const turnOn = shownSelected < shown.length;
    setChosen(current => {
      const next = new Set(current);
      for (const value of shown) {
        if (turnOn) next.add(value.key); else next.delete(value.key);
      }
      return next;
    });
  }

  function submit(event: FormEvent) {
    event.preventDefault();
    if (!valuesTouched && activeCondition) {
      onApplyCondition(activeCondition);
      return;
    }
    if (selectedCount > 0) onApply([...chosen]);
  }

  const toggleSub = (target: 'sortColor' | 'filterColor' | 'conditions') => {
    setSubmenu(curr => (curr === target ? undefined : target));
  };

  return <div ref={panel} className="filter-dropdown" role="dialog" aria-label={'Filter ' + header}
    onKeyDown={event => {
      if (event.key === 'Escape') {
        event.preventDefault();
        if (submenu) setSubmenu(undefined);
        else onCancel();
      }
    }}>
    <form onSubmit={submit}>
      <button type="button" className="filter-action" onClick={() => onSort(true)}>
        {textColumn ? 'Sort A to Z' : 'Sort Smallest to Largest'}
      </button>
      <button type="button" className="filter-action" onClick={() => onSort(false)}>
        {textColumn ? 'Sort Z to A' : 'Sort Largest to Smallest'}
      </button>
      {hasAnyColor && <button type="button" className="filter-action filter-submenu-trigger"
        aria-expanded={submenu === 'sortColor'} onClick={() => toggleSub('sortColor')}>
        <span>Sort by Color</span><span>▸</span>
      </button>}
      {submenu === 'sortColor' && <div className="filter-submenu" role="menu" aria-label="Sort by Color">
        {colors.fills.map(rgb => <button key={'sf-' + rgb} type="button" role="menuitem"
          onClick={() => onSortByColor('fill', rgb)}>
          <span className="filter-swatch" style={{ backgroundColor: '#' + rgb }} /> Cell Color #{rgb}
        </button>)}
        {colors.fonts.map(rgb => <button key={'sfn-' + rgb} type="button" role="menuitem"
          onClick={() => onSortByColor('font', rgb)}>
          <span className="filter-swatch" style={{ backgroundColor: '#' + rgb }} /> Font Color #{rgb}
        </button>)}
      </div>}
      <hr />
      <button type="button" className="filter-action" disabled={!hasColumnFilter} onClick={onClearColumn}>
        Clear Filter From &quot;{header}&quot;
      </button>
      {hasAnyColor && <button type="button" className="filter-action filter-submenu-trigger"
        aria-expanded={submenu === 'filterColor'} onClick={() => toggleSub('filterColor')}>
        <span>Filter by Color{activeCondition?.kind === 'color' ? ' ✓' : ''}</span><span>▸</span>
      </button>}
      {submenu === 'filterColor' && <div className="filter-submenu" role="menu" aria-label="Filter by Color">
        <button type="button" role="menuitem" onClick={() => onApplyCondition({ kind: 'color', target: 'fill', rgb: '' })}>
          <span className="filter-swatch filter-swatch-empty" /> No Fill
        </button>
        {colors.fills.map(rgb => <button key={'ff-' + rgb} type="button" role="menuitem"
          onClick={() => onApplyCondition({ kind: 'color', target: 'fill', rgb })}>
          <span className="filter-swatch" style={{ backgroundColor: '#' + rgb }} /> Cell Color #{rgb}
        </button>)}
        {colors.fonts.map(rgb => <button key={'ffn-' + rgb} type="button" role="menuitem"
          onClick={() => onApplyCondition({ kind: 'color', target: 'font', rgb })}>
          <span className="filter-swatch" style={{ backgroundColor: '#' + rgb }} /> Font Color #{rgb}
        </button>)}
      </div>}
      <button type="button" className="filter-action filter-submenu-trigger"
        aria-expanded={submenu === 'conditions'} onClick={() => toggleSub('conditions')}>
        <span>{textColumn ? 'Text Filters' : 'Number Filters'}{activeCondition && activeCondition.kind !== 'color' ? ' ✓' : ''}</span>
        <span>▸</span>
      </button>
      {submenu === 'conditions' && <div className="filter-submenu" role="menu" aria-label={textColumn ? 'Text Filters' : 'Number Filters'}>
        {textColumn
          ? <>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('eq')}>Equals...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('neq')}>Does Not Equal...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('beginsWith')}>Begins With...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('endsWith')}>Ends With...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('contains')}>Contains...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('notContains')}>Does Not Contain...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('eq')}>Custom Filter...</button>
            </>
          : <>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('eq')}>Equals...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('neq')}>Does Not Equal...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('gt')}>Greater Than...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('gte')}>Greater Than Or Equal To...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('lt')}>Less Than...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('lte')}>Less Than Or Equal To...</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('gte', 'lte')}>Between...</button>
              <button type="button" role="menuitem" onClick={onOpenTop10Dialog}>Top 10...</button>
              <button type="button" role="menuitem" onClick={() => onApplyCondition({ kind: 'average', above: true })}>Above Average</button>
              <button type="button" role="menuitem" onClick={() => onApplyCondition({ kind: 'average', above: false })}>Below Average</button>
              <button type="button" role="menuitem" onClick={() => onOpenCustomDialog('eq')}>Custom Filter...</button>
            </>}
      </div>}
      <hr />
      <input ref={search} type="search" className="filter-search" placeholder="Search" aria-label="Search filter values"
        value={query} onChange={event => setQuery(event.currentTarget.value)} />
      <div className="filter-values">
        <label className="filter-select-all">
          <input ref={selectAll} type="checkbox" disabled={shown.length === 0}
            checked={allChecked} onChange={toggleAll} /> (Select All)
        </label>
        <div className="filter-list">
          {shown.map(value => <label key={value.key}>
            <input type="checkbox" checked={chosen.has(value.key)}
              onChange={event => toggle(value.key, event.currentTarget.checked)} /> {value.label}
          </label>)}
        </div>
      </div>
      <div className="filter-actions">
        <button type="submit" disabled={selectedCount === 0 && !(activeCondition && !valuesTouched)}>OK</button>
        <button type="button" onClick={onCancel}>Cancel</button>
      </div>
    </form>
  </div>;
}

export function CustomAutoFilterDialog({ header, textColumn, initialCondition, initialFirstOp, initialSecondOp, onSubmit, onCancel }: {
  readonly header: string;
  readonly textColumn: boolean;
  readonly initialCondition?: Extract<FilterCondition, { readonly kind: 'custom' }>;
  readonly initialFirstOp: FilterComparisonOp;
  readonly initialSecondOp?: FilterComparisonOp;
  readonly onSubmit: (condition: Extract<FilterCondition, { readonly kind: 'custom' }>) => void;
  readonly onCancel: () => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => { if (!dialog.current!.open) dialog.current!.showModal(); }, []);

  const [firstOp, setFirstOp] = useState<FilterComparisonOp>(initialCondition?.first.op ?? initialFirstOp);
  const [firstVal, setFirstVal] = useState(() =>
    initialCondition ? String(initialCondition.first.value) : '');
  const [logic, setLogic] = useState<'and' | 'or'>(initialCondition?.logic ?? 'and');
  const [secondOp, setSecondOp] = useState<FilterComparisonOp | ''>(
    initialCondition?.second?.op ?? initialSecondOp ?? '');
  const [secondVal, setSecondVal] = useState(() =>
    initialCondition?.second ? String(initialCondition.second.value) : '');

  const parseValue = (raw: string): string | number => {
    if (!textColumn) {
      const trimmed = raw.trim();
      if (trimmed.length > 0 && !/[*?]/u.test(trimmed) && Number.isFinite(Number(trimmed))) {
        return Number(trimmed);
      }
    }
    return raw;
  };

  const handleSubmit = (event: FormEvent) => {
    event.preventDefault();
    const first: FilterClause = { op: firstOp, value: parseValue(firstVal) };
    const second: FilterClause | undefined = secondOp !== ''
      ? { op: secondOp, value: parseValue(secondVal) }
      : undefined;
    onSubmit({
      kind: 'custom',
      logic,
      first,
      ...(second !== undefined ? { second } : {}),
    });
  };

  return <dialog ref={dialog} className="paste-dialog custom-filter-dialog" aria-label="Custom AutoFilter"
    onCancel={event => { event.preventDefault(); onCancel(); }}>
    <form onSubmit={handleSubmit}>
      <DialogTitleBar><h2>Custom AutoFilter</h2>
        <button type="button" className="format-dialog-close" aria-label="Close Custom AutoFilter" onClick={onCancel}>×</button>
      </DialogTitleBar>
      <p className="custom-filter-caption">Show rows where &quot;{header}&quot;:</p>
      <div className="custom-filter-row">
        <select aria-label="First operator" value={firstOp}
          onChange={e => setFirstOp(e.currentTarget.value as FilterComparisonOp)}>
          {comparisonLabels.map(item => <option key={item.op} value={item.op}>{item.label}</option>)}
        </select>
        <input aria-label="First value" autoFocus value={firstVal}
          onChange={e => setFirstVal(e.currentTarget.value)} />
      </div>
      <div className="custom-filter-logic">
        <label><input type="radio" name="filter-logic" checked={logic === 'and'}
          onChange={() => setLogic('and')} /> And</label>
        <label><input type="radio" name="filter-logic" checked={logic === 'or'}
          onChange={() => setLogic('or')} /> Or</label>
      </div>
      <div className="custom-filter-row">
        <select aria-label="Second operator" value={secondOp}
          onChange={e => setSecondOp(e.currentTarget.value as FilterComparisonOp | '')}>
          <option value="">(none)</option>
          {comparisonLabels.map(item => <option key={item.op} value={item.op}>{item.label}</option>)}
        </select>
        <input aria-label="Second value" disabled={secondOp === ''} value={secondVal}
          onChange={e => setSecondVal(e.currentTarget.value)} />
      </div>
      <p className="custom-filter-hint">Use ? for any single character and * for any series of characters.</p>
      <DialogActions onCancel={onCancel} />
    </form>
  </dialog>;
}

export function Top10AutoFilterDialog({ initialCondition, onSubmit, onCancel }: {
  readonly initialCondition?: Extract<FilterCondition, { readonly kind: 'top10' }>;
  readonly onSubmit: (condition: Extract<FilterCondition, { readonly kind: 'top10' }>) => void;
  readonly onCancel: () => void;
}) {
  const dialog = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => { if (!dialog.current!.open) dialog.current!.showModal(); }, []);

  const [top, setTop] = useState(initialCondition?.top ?? true);
  const [count, setCount] = useState(String(initialCondition?.count ?? 10));
  const [percent, setPercent] = useState(initialCondition?.percent ?? false);

  const parsedCount = Math.max(1, Math.min(500, Math.round(Number(count) || 10)));

  const handleSubmit = (event: FormEvent) => {
    event.preventDefault();
    onSubmit({ kind: 'top10', top, percent, count: parsedCount });
  };

  return <dialog ref={dialog} className="paste-dialog top10-filter-dialog" aria-label="Top 10 AutoFilter"
    onCancel={event => { event.preventDefault(); onCancel(); }}>
    <form onSubmit={handleSubmit}>
      <DialogTitleBar><h2>Top 10 AutoFilter</h2>
        <button type="button" className="format-dialog-close" aria-label="Close Top 10 AutoFilter" onClick={onCancel}>×</button>
      </DialogTitleBar>
      <div className="top10-filter-row">
        <span>Show</span>
        <select aria-label="Top or Bottom" value={top ? 'top' : 'bottom'}
          onChange={e => setTop(e.currentTarget.value === 'top')}>
          <option value="top">Top</option>
          <option value="bottom">Bottom</option>
        </select>
        <input type="number" min={1} max={500} step={1} aria-label="Top 10 count" autoFocus
          value={count} onChange={e => setCount(e.currentTarget.value)} />
        <select aria-label="Items or Percent" value={percent ? 'percent' : 'items'}
          onChange={e => setPercent(e.currentTarget.value === 'percent')}>
          <option value="items">Items</option>
          <option value="percent">Percent</option>
        </select>
      </div>
      <DialogActions onCancel={onCancel} />
    </form>
  </dialog>;
}
