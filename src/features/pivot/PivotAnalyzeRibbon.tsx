import { useEffect, useId, useState } from 'react';
import type { ActivePivotFieldInfo } from '../../calculation/pivot-engine';
import type { PivotTableDocument } from '../../core/pivot';
import { RibbonFlyout, RibbonGlyph } from '../shell/RibbonFlyout';

export interface PivotAnalyzeRibbonProps {
  readonly pivot: PivotTableDocument;
  readonly activeField?: ActivePivotFieldInfo | undefined;
  readonly fieldListOpen: boolean;
  readonly onRename: (name: string) => void;
  readonly onOpenOptions: () => void;
  readonly onOpenFieldSettings: () => void;
  readonly onExpandField: () => void;
  readonly onCollapseField: () => void;
  readonly onRefresh: () => void;
  readonly onRefreshAll: () => void;
  readonly onOpenChangeSource: () => void;
  readonly onClear: (mode: 'all' | 'filters') => void;
  readonly onSelectEntire: () => void;
  readonly onOpenMove: () => void;
  readonly onOpenCalculatedField?: (() => void) | undefined;
  readonly onInsertSlicer?: (() => void) | undefined;
  readonly onInsertTimeline?: (() => void) | undefined;
  readonly onOpenFilterConnections?: (() => void) | undefined;
  readonly onInsertPivotChart?: (() => void) | undefined;
  readonly onToggleFieldList: () => void;
  readonly onToggleButtons: () => void;
  readonly onToggleFieldHeaders: () => void;
}

export function PivotAnalyzeRibbon({
  pivot,
  activeField,
  fieldListOpen,
  onRename,
  onOpenOptions,
  onOpenFieldSettings,
  onExpandField,
  onCollapseField,
  onRefresh,
  onRefreshAll,
  onOpenChangeSource,
  onClear,
  onSelectEntire,
  onOpenMove,
  onOpenCalculatedField,
  onInsertSlicer,
  onInsertTimeline,
  onOpenFilterConnections,
  onInsertPivotChart,
  onToggleFieldList,
  onToggleButtons,
  onToggleFieldHeaders,
}: PivotAnalyzeRibbonProps) {
  const nameId = useId();
  const [nameDraft, setNameDraft] = useState(pivot.name);

  useEffect(() => {
    setNameDraft(pivot.name);
  }, [pivot.id, pivot.name]);

  function commitRename() {
    const trimmed = nameDraft.trim();
    if (!trimmed || trimmed === pivot.name) {
      setNameDraft(pivot.name);
      return;
    }
    onRename(trimmed);
  }

  const canOpenFieldSettings = Boolean(activeField?.axisField || activeField?.valueField);
  const canExpandCollapse = Boolean(activeField?.canExpandCollapse);

  return <>
    <fieldset>
      <legend>PivotTable</legend>
      <div className="pivot-properties-content">
        <label className="pivot-name-label" htmlFor={nameId}>
          <span>PivotTable Name:</span>
          <input
            id={nameId}
            type="text"
            className="pivot-name-input"
            value={nameDraft}
            onChange={event => setNameDraft(event.currentTarget.value)}
            onBlur={commitRename}
            onKeyDown={event => {
              if (event.key === 'Enter') {
                commitRename();
                event.currentTarget.blur();
              } else if (event.key === 'Escape') {
                setNameDraft(pivot.name);
                event.currentTarget.blur();
              }
            }}
          />
        </label>
        <button type="button" className="ribbon-command" onClick={onOpenOptions}>
          <RibbonGlyph name="Pivot Options" size={16} />
          Options
        </button>
      </div>
    </fieldset>

    <fieldset>
      <legend>Active Field</legend>
      <div className="pivot-properties-content">
        <span className="pivot-active-field-readout" aria-label="Active Field" title={activeField?.displayName ?? 'None'}>
          {activeField?.displayName ?? 'None'}
        </span>
        <button
          type="button"
          className="ribbon-command"
          disabled={!canOpenFieldSettings}
          onClick={onOpenFieldSettings}
        >
          <RibbonGlyph name="Field Settings" size={16} />
          Field Settings
        </button>
      </div>
      <div className="pivot-ribbon-stack">
        <button
          type="button"
          className="ribbon-command"
          disabled={!canExpandCollapse}
          onClick={onExpandField}
        >
          <RibbonGlyph name="Expand Field" size={16} />
          Expand Field
        </button>
        <button
          type="button"
          className="ribbon-command"
          disabled={!canExpandCollapse}
          onClick={onCollapseField}
        >
          <RibbonGlyph name="Collapse Field" size={16} />
          Collapse Field
        </button>
      </div>
    </fieldset>

    <fieldset>
      <legend>Data</legend>
      <RibbonFlyout
        label="Refresh"
        icon="Refresh PivotTable"
        large
        items={[
          { label: 'Refresh', icon: 'Refresh PivotTable', select: onRefresh },
          { label: 'Refresh All', icon: 'Refresh All', select: onRefreshAll },
        ]}
      />
      <button
        type="button"
        className="ribbon-command ribbon-large"
        aria-label="Change Data Source"
        onClick={onOpenChangeSource}
      >
        <RibbonGlyph name="Change Data Source" size={30} />
        <span>Change Data<br />Source</span>
      </button>
    </fieldset>

    <fieldset>
      <legend>Actions</legend>
      <RibbonFlyout
        label="Clear"
        icon="Clear PivotTable"
        large
        items={[
          { label: 'Clear All', select: () => onClear('all') },
          { label: 'Clear Filters', select: () => onClear('filters') },
        ]}
      />
      <RibbonFlyout
        label="Select"
        icon="Select PivotTable"
        large
        items={[
          { label: 'Entire PivotTable', select: onSelectEntire },
        ]}
      />
      <button
        type="button"
        className="ribbon-command ribbon-large"
        aria-label="Move PivotTable"
        onClick={onOpenMove}
      >
        <RibbonGlyph name="Move PivotTable" size={30} />
        <span>Move<br />PivotTable</span>
      </button>
    </fieldset>

    <fieldset>
      <legend>Filter</legend>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        aria-label="Insert Slicer"
        onClick={() => onInsertSlicer?.()}
      >
        <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" fill="none" aria-hidden="true">
          <rect x="2" y="3" width="14" height="14" rx="1" stroke="currentColor" strokeWidth="1.3" />
          <rect x="4" y="6" width="10" height="3" fill="#2b579a" stroke="#5b9bd5" strokeWidth="0.9" />
          <rect x="4" y="11" width="6" height="3" fill="#4b5563" />
          <path d="M13 13h9l-3.5 4v4l-2-1v-3L13 13z" fill="var(--bg-elevated, #222)" stroke="currentColor" strokeWidth="1.2" strokeLinejoin="round" />
        </svg>
        <span>Insert<br />Slicer</span>
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        aria-label="Insert Timeline"
        onClick={() => onInsertTimeline?.()}
      >
        <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" fill="none" aria-hidden="true">
          <rect x="2" y="4" width="15" height="12" rx="1" stroke="currentColor" strokeWidth="1.3" />
          <line x1="2" y1="8" x2="17" y2="8" stroke="currentColor" strokeWidth="1.2" />
          <rect x="4" y="10.5" width="3" height="3" fill="#4b5563" />
          <rect x="8" y="10.5" width="3" height="3" fill="#5b9bd5" />
          <rect x="12" y="10.5" width="3" height="3" fill="#4b5563" />
          <path d="M13 13h9l-3.5 4v4l-2-1v-3L13 13z" fill="var(--bg-elevated, #222)" stroke="currentColor" strokeWidth="1.2" strokeLinejoin="round" />
        </svg>
        <span>Insert<br />Timeline</span>
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        aria-label="Filter Connections"
        onClick={() => onOpenFilterConnections?.()}
      >
        <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" fill="none" aria-hidden="true">
          <rect x="3" y="4" width="8" height="10" stroke="currentColor" strokeWidth="1.4" />
          <rect x="12" y="10" width="9" height="10" stroke="#5aa9e6" strokeWidth="1.4" />
          <path d="M12 6h4v2" stroke="#5aa9e6" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
        </svg>
        <span>Filter<br />Connections</span>
      </button>
    </fieldset>

    <fieldset>
      <legend>Calculations</legend>
      <RibbonFlyout
        label="Fields, Items, & Sets"
        icon="Field Settings"
        large
        items={[
          { label: 'Calculated Field...', select: () => onOpenCalculatedField?.() },
        ]}
      />
    </fieldset>

    <fieldset>
      <legend>Tools</legend>
      <button
        type="button"
        className="ribbon-command ribbon-large"
        aria-label="PivotChart"
        onClick={() => onInsertPivotChart?.()}
      >
        <svg className="ribbon-glyph" width={30} height={30} viewBox="0 0 24 24" aria-hidden="true">
          <rect x="3" y="3" width="14" height="14" fill="#1d222b" stroke="#9aa3b2" strokeWidth="1.2" />
          <rect x="5" y="5" width="4" height="3" fill="#a5aab4" />
          <rect x="11" y="5" width="4" height="3" fill="#a5aab4" />
          <rect x="5" y="10" width="3" height="5" fill="#a5aab4" />
          <rect x="11" y="12" width="4" height="9" fill="#4ea1ff" stroke="#1f4e8c" />
          <rect x="16" y="9" width="5" height="12" fill="#f38c4e" stroke="#6c3a14" />
        </svg>
        <span>PivotChart</span>
      </button>
    </fieldset>

    <fieldset>
      <legend>Show</legend>
      <button
        type="button"
        className="ribbon-command ribbon-large pivot-ribbon-toggle"
        aria-label="Field List"
        aria-pressed={fieldListOpen}
        onClick={onToggleFieldList}
      >
        <RibbonGlyph name="Field List" size={30} />
        <span>Field<br />List</span>
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large pivot-ribbon-toggle"
        aria-label="+/- Buttons"
        aria-pressed={pivot.showButtons !== false}
        onClick={onToggleButtons}
      >
        <RibbonGlyph name="Pivot +/- Buttons" size={30} />
        <span>+/-<br />Buttons</span>
      </button>
      <button
        type="button"
        className="ribbon-command ribbon-large pivot-ribbon-toggle"
        aria-label="Field Headers"
        aria-pressed={pivot.showFieldHeaders !== false}
        onClick={onToggleFieldHeaders}
      >
        <RibbonGlyph name="Field Headers" size={30} />
        <span>Field<br />Headers</span>
      </button>
    </fieldset>
  </>;
}
