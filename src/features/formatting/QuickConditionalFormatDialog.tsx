import { useEffect, useLayoutEffect, useRef, useState, type FormEvent } from 'react';
import type { ConditionalFormatRuleInput } from '../../application/conditional-format-commands';
import {
  normalizeDxfStyle,
  type DateTimePeriod,
} from '../../core/conditional-format';
import type { CellExtent, CellStyle } from '../../core/workbook';
import { DialogActions } from '../dialogs/DialogActions';
import { DialogTitleBar } from '../dialogs/DialogTitleBar';
import {
  CUSTOM_FORMAT_PRESET_ID,
  quickFormatStylePresets,
  type QuickConditionalFormatKind,
  type QuickThresholdDefaults,
} from './conditional-format-presets';

export interface QuickConditionalFormatDraft {
  readonly kind: QuickConditionalFormatKind;
  readonly areas: readonly CellExtent[];
  readonly value1: string;
  readonly value2: string;
  readonly stylePresetId: string;
  readonly customDxf?: CellStyle;
  readonly timePeriod: DateTimePeriod;
  readonly duplicateMode: 'duplicate' | 'unique';
  readonly rank: number;
}

export function createInitialQuickDraft(
  kind: QuickConditionalFormatKind,
  areas: readonly CellExtent[],
  defaults: QuickThresholdDefaults,
): QuickConditionalFormatDraft {
  let value1 = defaults.midpoint;
  let value2 = defaults.highQuartile;
  if (kind === 'between') {
    value1 = defaults.lowQuartile;
    value2 = defaults.highQuartile;
  } else if (kind === 'textContains' || (kind === 'equalTo' && !defaults.hasNumbers && defaults.anchorText)) {
    value1 = defaults.anchorText;
  }
  return {
    kind,
    areas,
    value1,
    value2,
    stylePresetId: quickFormatStylePresets[0]!.id,
    timePeriod: 'yesterday',
    duplicateMode: 'duplicate',
    rank: 10,
  };
}

const datePeriodLabels: readonly { readonly value: DateTimePeriod; readonly label: string }[] = [
  { value: 'yesterday', label: 'Yesterday' },
  { value: 'today', label: 'Today' },
  { value: 'tomorrow', label: 'Tomorrow' },
  { value: 'last7Days', label: 'In the Last 7 Days' },
  { value: 'lastWeek', label: 'Last Week' },
  { value: 'thisWeek', label: 'This Week' },
  { value: 'nextWeek', label: 'Next Week' },
  { value: 'lastMonth', label: 'Last Month' },
  { value: 'thisMonth', label: 'This Month' },
  { value: 'nextMonth', label: 'Next Month' },
];

const dialogTitles: Record<QuickConditionalFormatKind, string> = {
  greaterThan: 'Greater Than',
  lessThan: 'Less Than',
  between: 'Between',
  equalTo: 'Equal To',
  textContains: 'Text That Contains',
  dateOccurring: 'A Date Occurring',
  duplicateValues: 'Duplicate Values',
  top10Items: 'Top 10 Items',
  top10Percent: 'Top 10%',
  bottom10Items: 'Bottom 10 Items',
  bottom10Percent: 'Bottom 10%',
  aboveAverage: 'Above Average',
  belowAverage: 'Below Average',
};

export function buildQuickRuleInput(draft: QuickConditionalFormatDraft): ConditionalFormatRuleInput | undefined {
  const dxf = draft.stylePresetId === CUSTOM_FORMAT_PRESET_ID
    ? normalizeDxfStyle(draft.customDxf ?? {})
    : (quickFormatStylePresets.find(p => p.id === draft.stylePresetId) ?? quickFormatStylePresets[0]!).dxf;
  const appliesTo = draft.areas;

  switch (draft.kind) {
    case 'greaterThan':
      if (!draft.value1.trim()) return undefined;
      return { kind: 'cellIs', operator: 'greaterThan', formula1: draft.value1.trim(), appliesTo, dxf };
    case 'lessThan':
      if (!draft.value1.trim()) return undefined;
      return { kind: 'cellIs', operator: 'lessThan', formula1: draft.value1.trim(), appliesTo, dxf };
    case 'equalTo':
      if (!draft.value1.trim()) return undefined;
      return { kind: 'cellIs', operator: 'equal', formula1: draft.value1.trim(), appliesTo, dxf };
    case 'between':
      if (!draft.value1.trim() || !draft.value2.trim()) return undefined;
      return {
        kind: 'cellIs',
        operator: 'between',
        formula1: draft.value1.trim(),
        formula2: draft.value2.trim(),
        appliesTo,
        dxf,
      };
    case 'textContains':
      if (!draft.value1) return undefined;
      return { kind: 'text', operator: 'containsText', text: draft.value1, appliesTo, dxf };
    case 'dateOccurring':
      return { kind: 'dateOccurring', timePeriod: draft.timePeriod, appliesTo, dxf };
    case 'duplicateValues':
      return { kind: 'duplicateUnique', mode: draft.duplicateMode, appliesTo, dxf };
    case 'top10Items':
      return {
        kind: 'topBottom',
        rank: Math.max(1, Math.trunc(draft.rank)),
        bottom: false,
        percent: false,
        appliesTo,
        dxf,
      };
    case 'top10Percent':
      return {
        kind: 'topBottom',
        rank: Math.max(1, Math.min(100, Math.trunc(draft.rank))),
        bottom: false,
        percent: true,
        appliesTo,
        dxf,
      };
    case 'bottom10Items':
      return {
        kind: 'topBottom',
        rank: Math.max(1, Math.trunc(draft.rank)),
        bottom: true,
        percent: false,
        appliesTo,
        dxf,
      };
    case 'bottom10Percent':
      return {
        kind: 'topBottom',
        rank: Math.max(1, Math.min(100, Math.trunc(draft.rank))),
        bottom: true,
        percent: true,
        appliesTo,
        dxf,
      };
    case 'aboveAverage':
      return { kind: 'aboveAverage', above: true, appliesTo, dxf };
    case 'belowAverage':
      return { kind: 'aboveAverage', above: false, appliesTo, dxf };
  }
}

export function QuickConditionalFormatDialog({
  draft,
  suspended = false,
  onChangeDraft,
  onPickRange,
  onOpenCustomFormat,
  onPreviewRule,
  onSubmit,
  onCancel,
}: {
  readonly draft: QuickConditionalFormatDraft;
  readonly suspended?: boolean;
  readonly onChangeDraft: (next: QuickConditionalFormatDraft) => void;
  readonly onPickRange: (field: 'value1' | 'value2', currentValue: string) => void;
  readonly onOpenCustomFormat: () => void;
  readonly onPreviewRule: (rule: ConditionalFormatRuleInput | undefined) => void;
  readonly onSubmit: (rule: ConditionalFormatRuleInput) => void;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [error, setError] = useState('');
  const title = dialogTitles[draft.kind];

  useLayoutEffect(() => {
    const dialog = dialogRef.current!;
    if (suspended) {
      if (dialog.open) dialog.close();
      return;
    }
    if (!dialog.open) dialog.showModal();
    dialog.querySelector<HTMLElement>('input, select')?.focus();
  }, [title, suspended]);

  useEffect(() => {
    onPreviewRule(buildQuickRuleInput(draft));
  }, [draft, onPreviewRule]);

  useEffect(() => () => onPreviewRule(undefined), [onPreviewRule]);

  function handleSubmit(event: FormEvent) {
    event.preventDefault();
    const rule = buildQuickRuleInput(draft);
    if (!rule) {
      setError('Enter a valid value or cell reference.');
      return;
    }
    onSubmit(rule);
  }

  const needsSingleValue = draft.kind === 'greaterThan' || draft.kind === 'lessThan' ||
    draft.kind === 'equalTo' || draft.kind === 'textContains';
  const needsBetween = draft.kind === 'between';
  const needsRank = draft.kind === 'top10Items' || draft.kind === 'top10Percent' ||
    draft.kind === 'bottom10Items' || draft.kind === 'bottom10Percent';
  const isPercent = draft.kind === 'top10Percent' || draft.kind === 'bottom10Percent';

  const promptLabel = draft.kind === 'greaterThan' ? 'Format cells that are GREATER THAN:'
    : draft.kind === 'lessThan' ? 'Format cells that are LESS THAN:'
    : draft.kind === 'between' ? 'Format cells that are BETWEEN:'
    : draft.kind === 'equalTo' ? 'Format cells that are EQUAL TO:'
    : draft.kind === 'textContains' ? 'Format cells that contain the text:'
    : draft.kind === 'dateOccurring' ? 'Format cells that contain a date occurring:'
    : draft.kind === 'duplicateValues' ? 'Format cells that contain:'
    : draft.kind === 'top10Items' || draft.kind === 'top10Percent' ? 'Format cells that rank in the TOP:'
    : draft.kind === 'bottom10Items' || draft.kind === 'bottom10Percent' ? 'Format cells that rank in the BOTTOM:'
    : draft.kind === 'aboveAverage' ? 'Format cells that are ABOVE AVERAGE'
    : 'Format cells that are BELOW AVERAGE';

  const styleSelector = (
    <label className="cf-quick-style-row">
      <span className="cf-quick-connector">{draft.kind === 'duplicateValues' ? 'values with' : 'with'}</span>
      <select
        aria-label="Format style"
        value={draft.stylePresetId}
        onChange={e => {
          const nextId = e.target.value;
          if (nextId === CUSTOM_FORMAT_PRESET_ID) {
            onOpenCustomFormat();
            return;
          }
          onChangeDraft({ ...draft, stylePresetId: nextId });
        }}
      >
        {quickFormatStylePresets.map(preset => (
          <option key={preset.id} value={preset.id}>{preset.label}</option>
        ))}
        <option value={CUSTOM_FORMAT_PRESET_ID}>Custom Format...</option>
      </select>
      {draft.stylePresetId === CUSTOM_FORMAT_PRESET_ID && (
        <button
          type="button"
          className="cf-custom-edit-btn"
          onClick={onOpenCustomFormat}
        >
          Edit...
        </button>
      )}
    </label>
  );

  return (
    <dialog
      ref={dialogRef}
      className="paste-dialog cf-quick-dialog"
      aria-label={title}
      onCancel={event => {
        event.preventDefault();
        if (!suspended) onCancel();
      }}
    >
      <form onSubmit={handleSubmit}>
        <DialogTitleBar>
          <h2>{title}</h2>
          <button type="button" className="format-dialog-close" aria-label={'Close ' + title} onClick={onCancel}>×</button>
        </DialogTitleBar>

        <div className="cf-quick-fields">
          <p className="cf-quick-prompt">{promptLabel}</p>

          {needsBetween ? (
            <>
              <div className="cf-quick-between-grid">
                <div className="range-input-row">
                  <input
                    type="text"
                    aria-label="Minimum value"
                    value={draft.value1}
                    onChange={e => {
                      setError('');
                      onChangeDraft({ ...draft, value1: e.target.value });
                    }}
                    required
                  />
                  <button
                    type="button"
                    className="range-pick-btn"
                    aria-label="Select range from worksheet"
                    title="Select range from worksheet"
                    onClick={() => onPickRange('value1', draft.value1)}
                  >
                    ...
                  </button>
                </div>
                <span className="cf-quick-connector">and</span>
                <div className="range-input-row">
                  <input
                    type="text"
                    aria-label="Maximum value"
                    value={draft.value2}
                    onChange={e => {
                      setError('');
                      onChangeDraft({ ...draft, value2: e.target.value });
                    }}
                    required
                  />
                  <button
                    type="button"
                    className="range-pick-btn"
                    aria-label="Select range from worksheet"
                    title="Select range from worksheet"
                    onClick={() => onPickRange('value2', draft.value2)}
                  >
                    ...
                  </button>
                </div>
              </div>
              {styleSelector}
            </>
          ) : (
            <div className="cf-quick-row">
              {needsSingleValue && (
                <div className="range-input-row">
                  <input
                    type="text"
                    aria-label="Threshold value"
                    value={draft.value1}
                    onChange={e => {
                      setError('');
                      onChangeDraft({ ...draft, value1: e.target.value });
                    }}
                    required
                  />
                  <button
                    type="button"
                    className="range-pick-btn"
                    aria-label="Select range from worksheet"
                    title="Select range from worksheet"
                    onClick={() => onPickRange('value1', draft.value1)}
                  >
                    ...
                  </button>
                </div>
              )}

              {draft.kind === 'dateOccurring' && (
                <select
                  aria-label="Date occurring period"
                  value={draft.timePeriod}
                  onChange={e => onChangeDraft({ ...draft, timePeriod: e.target.value as DateTimePeriod })}
                >
                  {datePeriodLabels.map(opt => (
                    <option key={opt.value} value={opt.value}>{opt.label}</option>
                  ))}
                </select>
              )}

              {draft.kind === 'duplicateValues' && (
                <select
                  aria-label="Duplicate or unique"
                  value={draft.duplicateMode}
                  onChange={e => onChangeDraft({ ...draft, duplicateMode: e.target.value as 'duplicate' | 'unique' })}
                >
                  <option value="duplicate">Duplicate</option>
                  <option value="unique">Unique</option>
                </select>
              )}

              {needsRank && (
                <div className="cf-quick-rank-row">
                  <input
                    type="number"
                    aria-label="Rank"
                    min={1}
                    max={isPercent ? 100 : 1000}
                    step={1}
                    value={draft.rank}
                    onChange={e => {
                      const parsed = Number.parseInt(e.target.value, 10);
                      onChangeDraft({ ...draft, rank: Number.isFinite(parsed) ? parsed : 1 });
                    }}
                  />
                  {isPercent && <span className="cf-quick-connector">%</span>}
                </div>
              )}

              {styleSelector}
            </div>
          )}

          {error && <p className="dialog-error" role="alert">{error}</p>}
        </div>

        <DialogActions confirmLabel="OK" onCancel={onCancel} />
      </form>
    </dialog>
  );
}
