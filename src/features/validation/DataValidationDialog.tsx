import { useId, useLayoutEffect, useRef, useState } from 'react';
import {
  operatorRequiresSecondFormula,
  ruleRequiresOperator,
  type DataValidationErrorStyle,
  type DataValidationOperator,
  type DataValidationRule,
  type DataValidationType,
} from '../../core/data-validation';
import { DialogActions, DialogTabs, ModalDialog } from '../dialogs';
import { ValidationAlertIcon } from './ValidationIcons';

export type DataValidationDialogTab = 'settings' | 'input' | 'error';

export interface DataValidationDraft {
  readonly existingRuleId?: string;
  readonly hasMatchingPeers: boolean;
  readonly type: DataValidationType;
  readonly operator: DataValidationOperator;
  readonly formula1: string;
  readonly formula2: string;
  readonly allowBlank: boolean;
  readonly showDropDown: boolean;
  readonly applyToMatching: boolean;
  readonly showInputMessage: boolean;
  readonly inputTitle: string;
  readonly inputMessage: string;
  readonly showErrorMessage: boolean;
  readonly errorStyle: DataValidationErrorStyle;
  readonly errorTitle: string;
  readonly errorMessage: string;
}

export function createInitialDataValidationDraft(
  existing: DataValidationRule | undefined,
  hasMatchingPeers: boolean,
): DataValidationDraft {
  if (!existing) {
    return {
      hasMatchingPeers: false,
      type: 'any',
      operator: 'between',
      formula1: '',
      formula2: '',
      allowBlank: true,
      showDropDown: true,
      applyToMatching: false,
      showInputMessage: true,
      inputTitle: '',
      inputMessage: '',
      showErrorMessage: true,
      errorStyle: 'stop',
      errorTitle: '',
      errorMessage: '',
    };
  }
  return {
    existingRuleId: existing.id,
    hasMatchingPeers,
    type: existing.type,
    operator: existing.operator ?? 'between',
    formula1: existing.formula1 ?? '',
    formula2: existing.formula2 ?? '',
    allowBlank: existing.allowBlank !== false,
    showDropDown: existing.showDropDown !== false,
    applyToMatching: false,
    showInputMessage: existing.showInputMessage !== false,
    inputTitle: existing.inputTitle ?? '',
    inputMessage: existing.inputMessage ?? '',
    showErrorMessage: existing.showErrorMessage !== false,
    errorStyle: existing.errorStyle ?? 'stop',
    errorTitle: existing.errorTitle ?? '',
    errorMessage: existing.errorMessage ?? '',
  };
}

export function clearDataValidationDraft(draft: DataValidationDraft): DataValidationDraft {
  return {
    ...draft,
    type: 'any',
    operator: 'between',
    formula1: '',
    formula2: '',
    allowBlank: true,
    showDropDown: true,
    showInputMessage: true,
    inputTitle: '',
    inputMessage: '',
    showErrorMessage: true,
    errorStyle: 'stop',
    errorTitle: '',
    errorMessage: '',
  };
}

const allowOptions: readonly { readonly value: DataValidationType; readonly label: string }[] = [
  { value: 'any', label: 'Any value' },
  { value: 'whole', label: 'Whole number' },
  { value: 'decimal', label: 'Decimal' },
  { value: 'list', label: 'List' },
  { value: 'date', label: 'Date' },
  { value: 'time', label: 'Time' },
  { value: 'textLength', label: 'Text length' },
  { value: 'custom', label: 'Custom' },
];

const operatorOptions: readonly { readonly value: DataValidationOperator; readonly label: string }[] = [
  { value: 'between', label: 'between' },
  { value: 'notBetween', label: 'not between' },
  { value: 'equal', label: 'equal to' },
  { value: 'notEqual', label: 'not equal to' },
  { value: 'greaterThan', label: 'greater than' },
  { value: 'lessThan', label: 'less than' },
  { value: 'greaterThanOrEqual', label: 'greater than or equal to' },
  { value: 'lessThanOrEqual', label: 'less than or equal to' },
];

function formulaFieldLabels(type: DataValidationType, operator: DataValidationOperator): {
  readonly first?: string;
  readonly second?: string;
} {
  if (type === 'any') return {};
  if (type === 'list') return { first: 'Source:' };
  if (type === 'custom') return { first: 'Formula:' };
  const two = operatorRequiresSecondFormula(operator);
  if (type === 'date') {
    if (two) return { first: 'Start date:', second: 'End date:' };
    if (operator === 'greaterThan' || operator === 'greaterThanOrEqual') return { first: 'Start date:' };
    if (operator === 'lessThan' || operator === 'lessThanOrEqual') return { first: 'End date:' };
    return { first: 'Date:' };
  }
  if (type === 'time') {
    if (two) return { first: 'Start time:', second: 'End time:' };
    if (operator === 'greaterThan' || operator === 'greaterThanOrEqual') return { first: 'Start time:' };
    if (operator === 'lessThan' || operator === 'lessThanOrEqual') return { first: 'End time:' };
    return { first: 'Time:' };
  }
  if (two) return { first: 'Minimum:', second: 'Maximum:' };
  if (operator === 'greaterThan' || operator === 'greaterThanOrEqual') return { first: 'Minimum:' };
  if (operator === 'lessThan' || operator === 'lessThanOrEqual') return { first: 'Maximum:' };
  return { first: type === 'textLength' ? 'Length:' : 'Value:' };
}

export function DataValidationDialog({
  draft,
  suspended = false,
  onChange,
  onPickFormula,
  onSubmit,
  onCancel,
}: {
  readonly draft: DataValidationDraft;
  readonly suspended?: boolean;
  readonly onChange: (next: DataValidationDraft) => void;
  readonly onPickFormula: (field: 'formula1' | 'formula2') => void;
  readonly onSubmit: (draft: DataValidationDraft) => string | undefined;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const allowRef = useRef<HTMLSelectElement>(null);
  const [tab, setTab] = useState<DataValidationDialogTab>('settings');
  const [error, setError] = useState('');
  const allowId = useId();
  const dataId = useId();
  const f1Id = useId();
  const f2Id = useId();
  const inputTitleId = useId();
  const inputMsgId = useId();
  const errorStyleId = useId();
  const errorTitleId = useId();
  const errorMsgId = useId();

  useLayoutEffect(() => {
    if (!suspended) allowRef.current?.focus();
  }, [suspended]);

  const showDataOperator = draft.type !== 'list' && draft.type !== 'custom';
  const labels = formulaFieldLabels(draft.type, draft.operator);
  const tabs: readonly { readonly id: DataValidationDialogTab; readonly label: string; readonly tabId: string; readonly controls: string }[] = [
    { id: 'settings', label: 'Settings', tabId: 'dv-tab-settings', controls: 'dv-pane-settings' },
    { id: 'input', label: 'Input Message', tabId: 'dv-tab-input', controls: 'dv-pane-input' },
    { id: 'error', label: 'Error Alert', tabId: 'dv-tab-error', controls: 'dv-pane-error' },
  ];

  function validateAndSubmit(event: React.FormEvent) {
    event.preventDefault();
    if (draft.type !== 'any') {
      if (labels.first && !draft.formula1.trim()) {
        setTab('settings');
        setError(`Enter a value for ${labels.first.replace(/:$/u, '')}.`);
        return;
      }
      if (labels.second && !draft.formula2.trim()) {
        setTab('settings');
        setError(`Enter a value for ${labels.second.replace(/:$/u, '')}.`);
        return;
      }
    }
    const err = onSubmit(draft);
    if (err) setError(err);
  }

  return (
    <ModalDialog
      title="Data Validation"
      className="data-validation-dialog"
      dialogRef={dialogRef}
      suspended={suspended}
      rawBody
      onSubmit={validateAndSubmit}
      onCancel={onCancel}
      subHeader={
        <DialogTabs
          ariaLabel="Data Validation tabs"
          activeTab={tab}
          onSelect={setTab}
          tabs={tabs}
        />
      }
      footer={
        <DialogActions
          confirmLabel="OK"
          leftSlot={
            <button
              type="button"
              className="dv-clear-all-btn"
              onClick={() => {
                setError('');
                onChange(clearDataValidationDraft(draft));
              }}
            >
              Clear All
            </button>
          }
          onCancel={onCancel}
        />
      }
    >
      <div
        id={'dv-pane-' + tab}
        role="tabpanel"
        aria-labelledby={'dv-tab-' + tab}
        className="el-dialog-tabpane dv-tabpanel"
      >
          {tab === 'settings' && (
            <div className="dv-settings-pane">
              <div className="dv-section-header">
                <span>Validation criteria</span>
              </div>

              <div className="dv-criteria-grid">
                <div className="dv-field-stack">
                  <label htmlFor={allowId}>Allow:</label>
                  <select
                    ref={allowRef}
                    id={allowId}
                    value={draft.type}
                    onChange={event => {
                      setError('');
                      onChange({ ...draft, type: event.currentTarget.value as DataValidationType });
                    }}
                  >
                    {allowOptions.map(opt => (
                      <option key={opt.value} value={opt.value}>{opt.label}</option>
                    ))}
                  </select>
                </div>

                <div className="dv-checks-stack">
                  <label className="dv-checkbox">
                    <input
                      type="checkbox"
                      checked={draft.allowBlank}
                      disabled={draft.type === 'any'}
                      onChange={event => onChange({ ...draft, allowBlank: event.currentTarget.checked })}
                    />
                    <span>Ignore blank</span>
                  </label>
                  {draft.type === 'list' && (
                    <label className="dv-checkbox">
                      <input
                        type="checkbox"
                        checked={draft.showDropDown}
                        onChange={event => onChange({ ...draft, showDropDown: event.currentTarget.checked })}
                      />
                      <span>In-cell dropdown</span>
                    </label>
                  )}
                </div>
              </div>

              {showDataOperator && (
                <div className="dv-field-stack dv-half-width">
                  <label htmlFor={dataId}>Data:</label>
                  <select
                    id={dataId}
                    value={draft.operator}
                    disabled={!ruleRequiresOperator(draft.type)}
                    onChange={event => {
                      setError('');
                      onChange({ ...draft, operator: event.currentTarget.value as DataValidationOperator });
                    }}
                  >
                    {operatorOptions.map(opt => (
                      <option key={opt.value} value={opt.value}>{opt.label}</option>
                    ))}
                  </select>
                </div>
              )}

              {labels.first && (
                <div className="dv-field-stack">
                  <label htmlFor={f1Id}>{labels.first}</label>
                  <div className="pivot-dialog-range-row">
                    <input
                      id={f1Id}
                      type="text"
                      value={draft.formula1}
                      onChange={event => {
                        setError('');
                        onChange({ ...draft, formula1: event.currentTarget.value });
                      }}
                    />
                    <button
                      type="button"
                      className="refers-control-btn"
                      aria-label={`Pick ${labels.first.replace(/:$/u, '')}`}
                      title="Select range from worksheet"
                      onClick={() => onPickFormula('formula1')}
                    >
                      ...
                    </button>
                  </div>
                </div>
              )}

              {labels.second && (
                <div className="dv-field-stack">
                  <label htmlFor={f2Id}>{labels.second}</label>
                  <div className="pivot-dialog-range-row">
                    <input
                      id={f2Id}
                      type="text"
                      value={draft.formula2}
                      onChange={event => {
                        setError('');
                        onChange({ ...draft, formula2: event.currentTarget.value });
                      }}
                    />
                    <button
                      type="button"
                      className="refers-control-btn"
                      aria-label={`Pick ${labels.second.replace(/:$/u, '')}`}
                      title="Select range from worksheet"
                      onClick={() => onPickFormula('formula2')}
                    >
                      ...
                    </button>
                  </div>
                </div>
              )}

              <label className="dv-checkbox dv-apply-matching">
                <input
                  type="checkbox"
                  checked={draft.applyToMatching}
                  disabled={!draft.hasMatchingPeers}
                  onChange={event => onChange({ ...draft, applyToMatching: event.currentTarget.checked })}
                />
                <span>Apply these changes to all other cells with the same settings</span>
              </label>
            </div>
          )}

          {tab === 'input' && (
            <div className="dv-message-pane">
              <label className="dv-checkbox">
                <input
                  type="checkbox"
                  checked={draft.showInputMessage}
                  onChange={event => onChange({ ...draft, showInputMessage: event.currentTarget.checked })}
                />
                <span>Show input message when cell is selected</span>
              </label>

              <div className="dv-section-header">
                <span>When cell is selected, show this input message:</span>
              </div>

              <div className="dv-field-stack">
                <label htmlFor={inputTitleId}>Title:</label>
                <input
                  id={inputTitleId}
                  type="text"
                  maxLength={255}
                  disabled={!draft.showInputMessage}
                  value={draft.inputTitle}
                  onChange={event => onChange({ ...draft, inputTitle: event.currentTarget.value })}
                />
              </div>

              <div className="dv-field-stack">
                <label htmlFor={inputMsgId}>Input message:</label>
                <textarea
                  id={inputMsgId}
                  rows={5}
                  maxLength={1024}
                  disabled={!draft.showInputMessage}
                  value={draft.inputMessage}
                  onChange={event => onChange({ ...draft, inputMessage: event.currentTarget.value })}
                />
              </div>
            </div>
          )}

          {tab === 'error' && (
            <div className="dv-error-pane">
              <label className="dv-checkbox">
                <input
                  type="checkbox"
                  checked={draft.showErrorMessage}
                  onChange={event => onChange({ ...draft, showErrorMessage: event.currentTarget.checked })}
                />
                <span>Show error alert after invalid data is entered</span>
              </label>

              <div className="dv-section-header">
                <span>When user enters invalid data, show this error alert:</span>
              </div>

              <div className="dv-error-layout">
                <div className="dv-error-style-col">
                  <div className="dv-field-stack">
                    <label htmlFor={errorStyleId}>Style:</label>
                    <select
                      id={errorStyleId}
                      disabled={!draft.showErrorMessage}
                      value={draft.errorStyle}
                      onChange={event => onChange({ ...draft, errorStyle: event.currentTarget.value as DataValidationErrorStyle })}
                    >
                      <option value="stop">Stop</option>
                      <option value="warning">Warning</option>
                      <option value="information">Information</option>
                    </select>
                  </div>
                  <div className="dv-error-icon-preview">
                    <ValidationAlertIcon style={draft.errorStyle} size={38} />
                  </div>
                </div>

                <div className="dv-error-fields-col">
                  <div className="dv-field-stack">
                    <label htmlFor={errorTitleId}>Title:</label>
                    <input
                      id={errorTitleId}
                      type="text"
                      maxLength={255}
                      disabled={!draft.showErrorMessage}
                      value={draft.errorTitle}
                      onChange={event => onChange({ ...draft, errorTitle: event.currentTarget.value })}
                    />
                  </div>
                  <div className="dv-field-stack">
                    <label htmlFor={errorMsgId}>Error message:</label>
                    <textarea
                      id={errorMsgId}
                      rows={5}
                      maxLength={1024}
                      disabled={!draft.showErrorMessage}
                      value={draft.errorMessage}
                      onChange={event => onChange({ ...draft, errorMessage: event.currentTarget.value })}
                    />
                  </div>
                </div>
              </div>
            </div>
          )}
      </div>

      {error && <p className="el-dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
