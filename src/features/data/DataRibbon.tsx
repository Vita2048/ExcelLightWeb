import { RibbonFlyout, RibbonGlyph } from '../shell/RibbonFlyout';

export interface FilterCommands {
  readonly active: boolean;
  readonly clearable: boolean;
  readonly reapplyable: boolean;
}
export interface DataRibbonProps {
  readonly filter: FilterCommands;
  readonly onSort: (ascending: boolean, dialog: boolean) => void;
  readonly onToggleFilter: () => void;
  readonly onClearFilter: () => void;
  readonly onReapplyFilter: () => void;
  readonly sortDisabled?: boolean;
  readonly filterToggleDisabled?: boolean;
  readonly filterUseDisabled?: boolean;
}

/** Data → Sort & Filter, in the desktop group order. */
export function DataSortFilterRibbon({
  filter, onSort, onToggleFilter, onClearFilter, onReapplyFilter,
  sortDisabled = false, filterToggleDisabled = false, filterUseDisabled = false,
}: DataRibbonProps) {
  return <fieldset>
    <legend>Sort &amp; Filter</legend>
    <div className="ribbon-stack">
      <button type="button" className="ribbon-command" disabled={sortDisabled} onClick={() => onSort(true, false)}>
        <RibbonGlyph name="Sort A to Z" size={18} />A to Z
      </button>
      <button type="button" className="ribbon-command" disabled={sortDisabled} onClick={() => onSort(false, false)}>
        <RibbonGlyph name="Sort Z to A" size={18} />Z to A
      </button>
    </div>
    <button type="button" className="ribbon-command ribbon-large" disabled={sortDisabled} onClick={() => onSort(true, true)}>
      <RibbonGlyph name="Sort" size={32} />Sort
    </button>
    <button type="button" className="ribbon-command ribbon-large" aria-pressed={filter.active} disabled={filterToggleDisabled}
      onClick={onToggleFilter}>
      <RibbonGlyph name="Filter" size={32} />Filter
    </button>
    <div className="ribbon-stack">
      <button type="button" className="ribbon-command" aria-label="Clear filter" disabled={!filter.clearable || filterUseDisabled}
        onClick={onClearFilter}>
        <RibbonGlyph name="Clear Filter" size={18} />Clear
      </button>
      <button type="button" className="ribbon-command" aria-label="Reapply filter" disabled={!filter.reapplyable || filterUseDisabled}
        onClick={onReapplyFilter}>
        <RibbonGlyph name="Reapply" size={18} />Reapply
      </button>
    </div>
  </fieldset>;
}

/** Home → Editing → Sort & Filter, a large menu with the desktop entries. */
export function SortFilterHomeMenu({
  filter, onSort, onToggleFilter, onClearFilter, onReapplyFilter,
  sortDisabled = false, filterToggleDisabled = false, filterUseDisabled = false,
}: DataRibbonProps) {
  return <RibbonFlyout label="Sort & Filter" caption={<>Sort &amp;<br />Filter</>} icon="Sort & Filter" large items={[
    { label: 'Sort A to Z', icon: 'Sort A to Z', disabled: sortDisabled, select: () => onSort(true, false) },
    { label: 'Sort Z to A', icon: 'Sort Z to A', disabled: sortDisabled, select: () => onSort(false, false) },
    { label: 'Custom Sort...', icon: 'Custom Sort...', disabled: sortDisabled, select: () => onSort(true, true) },
    { label: 'Filter', icon: 'Filter', divider: true, disabled: filterToggleDisabled, select: onToggleFilter },
    { label: 'Clear', icon: 'Clear Filter', disabled: !filter.clearable || filterUseDisabled, select: onClearFilter },
    { label: 'Reapply', icon: 'Reapply', disabled: !filter.reapplyable || filterUseDisabled, select: onReapplyFilter },
  ]} />;
}
