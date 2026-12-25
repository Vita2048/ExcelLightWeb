import { useState, type KeyboardEvent } from 'react';
import type { CalculationMode } from '../../calculation/native-scheduler';
import { fontFamilies, fontSizes } from '../../core/formats/appearance';
import type { SheetViewMode } from '../../core/page-setup';
import { defaultWorkbookFontFamily, defaultWorkbookFontSize, defaultWorkbookSheetCount } from '../../core/workbook';
import type { LocalWorkspacePreferences, RecoveryRecord } from '../../persistence/local';
import type { ExchangeIssue } from '../../persistence/xlsx';
import { DialogActions, ModalDialog } from '../dialogs';
import { ColorControl } from '../formatting/ColorControl';
import { RibbonGlyph } from '../shell/RibbonFlyout';

export type OptionsCategory = 'general' | 'formulas';
const optionsCategories: readonly { readonly id: OptionsCategory; readonly label: string }[] = [
  { id: 'general', label: 'General' },
  { id: 'formulas', label: 'Formulas' },
];

export interface OptionsApplyPayload {
  readonly nativeCalculation: CalculationMode;
  readonly pythonCalculation: CalculationMode;
  readonly backgroundErrorChecking: boolean;
  readonly errorIndicatorColor: string;
  readonly defaultFontFamily: string;
  readonly defaultFontSize: number;
  readonly defaultSheetView: SheetViewMode;
  readonly defaultSheetCount: number;
}

export type ReplacementChoice = 'save' | 'discard' | 'cancel';
export type ReportChoice = 'continue' | 'cancel';

export function UnsavedChangesDialog({ name, onChoice }: {
  readonly name: string;
  readonly onChoice: (choice: ReplacementChoice) => void;
}) {
  return (
    <ModalDialog
      title={`Save changes to ${name}?`}
      titleId="unsaved-title"
      className="file-modal unsaved-dialog"
      showClose={false}
      onCancel={() => onChoice('cancel')}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-primary" onClick={() => onChoice('save')}>Save</button>
          <button type="button" onClick={() => onChoice('discard')}>Don't Save</button>
          <button type="button" onClick={() => onChoice('cancel')}>Cancel</button>
        </div>
      }
    >
      <p>Your changes will be lost if you don't save them.</p>
    </ModalDialog>
  );
}

export function RecoveryDialog({ recovery, onChoice }: {
  readonly recovery: RecoveryRecord;
  readonly onChoice: (choice: 'recover' | 'discard') => void;
}) {
  const time = new Intl.DateTimeFormat(undefined, { dateStyle: 'medium', timeStyle: 'short' }).format(recovery.savedAt);
  return (
    <ModalDialog
      title="Recover your workbook?"
      titleId="recovery-title"
      className="file-modal recovery-dialog"
      showClose={false}
      onCancel={() => onChoice('discard')}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-primary" onClick={() => onChoice('recover')}>Recover</button>
          <button type="button" onClick={() => onChoice('discard')}>Discard</button>
        </div>
      }
    >
      <p>A local recovery copy of <strong>{recovery.name}</strong> was saved {time}.</p>
      <p>Recover opens that copy with its unsaved changes. Discard removes the recovery copy.</p>
    </ModalDialog>
  );
}

export function OptionsDialog({
  preferences,
  initialCategory = 'general',
  ignoredErrorCount = 0,
  onResetIgnoredErrors,
  onApply,
  onCancel,
}: {
  readonly preferences: LocalWorkspacePreferences;
  readonly initialCategory?: OptionsCategory;
  readonly ignoredErrorCount?: number;
  readonly onResetIgnoredErrors?: () => void;
  readonly onApply: (options: OptionsApplyPayload) => void;
  readonly onCancel: () => void;
}) {
  const [category, setCategory] = useState<OptionsCategory>(initialCategory);
  const [mode, setMode] = useState<CalculationMode>(preferences.nativeCalculation);
  const [pythonMode, setPythonMode] = useState<CalculationMode>(preferences.pythonCalculation);
  const [bgErrorChecking, setBgErrorChecking] = useState<boolean>(preferences.backgroundErrorChecking ?? true);
  const [errorColor, setErrorColor] = useState<string>(preferences.errorIndicatorColor ?? '00B050');
  const [defaultFontFamily, setDefaultFontFamily] = useState<string>(preferences.defaultFontFamily ?? defaultWorkbookFontFamily);
  const [defaultFontSize, setDefaultFontSize] = useState<number>(preferences.defaultFontSize ?? defaultWorkbookFontSize);
  const [defaultSheetView, setDefaultSheetView] = useState<SheetViewMode>(preferences.defaultSheetView ?? 'normal');
  const [defaultSheetCountText, setDefaultSheetCountText] = useState<string>(String(preferences.defaultSheetCount ?? defaultWorkbookSheetCount));
  const [error, setError] = useState('');

  const availableFonts = fontFamilies.includes(defaultFontFamily as typeof fontFamilies[number])
    ? fontFamilies
    : [defaultFontFamily, ...fontFamilies];
  const availableSizes = fontSizes.includes(defaultFontSize as typeof fontSizes[number])
    ? fontSizes
    : [...fontSizes, defaultFontSize].sort((a, b) => a - b);

  function handleSidebarKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    const index = optionsCategories.findIndex(item => item.id === category);
    let nextIndex = index;
    if (event.key === 'ArrowDown') nextIndex = (index + 1) % optionsCategories.length;
    else if (event.key === 'ArrowUp') nextIndex = (index - 1 + optionsCategories.length) % optionsCategories.length;
    else if (event.key === 'Home') nextIndex = 0;
    else if (event.key === 'End') nextIndex = optionsCategories.length - 1;
    else return;
    event.preventDefault();
    const next = optionsCategories[nextIndex]!;
    setCategory(next.id);
    const buttons = event.currentTarget.querySelectorAll<HTMLButtonElement>('[role="option"]');
    buttons[nextIndex]?.focus();
  }

  return (
    <ModalDialog
      title="Excel-Lite Options"
      titleId="options-title"
      className="file-modal options-dialog"
      bodyClassName="options-body"
      onSubmit={event => {
        event.preventDefault();
        const trimmed = defaultSheetCountText.trim();
        const parsedCount = /^\d+$/u.test(trimmed) ? Number(trimmed) : NaN;
        if (!Number.isInteger(parsedCount) || parsedCount < 1 || parsedCount > 255) {
          setCategory('general');
          setError('Enter a whole number of sheets between 1 and 255.');
          return;
        }
        onApply({
          nativeCalculation: mode,
          pythonCalculation: pythonMode,
          backgroundErrorChecking: bgErrorChecking,
          errorIndicatorColor: errorColor,
          defaultFontFamily,
          defaultFontSize,
          defaultSheetView,
          defaultSheetCount: parsedCount,
        });
      }}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} />}
    >
      <div className="options-layout">
        <div
          className="options-sidebar"
          role="listbox"
          aria-label="Options categories"
          onKeyDown={handleSidebarKeyDown}
        >
          {optionsCategories.map(item => (
            <button
              key={item.id}
              type="button"
              role="option"
              aria-selected={category === item.id}
              className={'options-sidebar-item' + (category === item.id ? ' active' : '')}
              onClick={() => setCategory(item.id)}
            >
              {item.label}
            </button>
          ))}
        </div>
        <div className="options-content">
          {category === 'general' ? (
            <>
              <div className="options-pane-banner">
                <RibbonGlyph name="General Options" size={26} />
                <span>General options for working with Excel-Lite.</span>
              </div>
              <section className="options-pane" aria-label="When creating new workbooks">
                <h3 className="options-section-heading">When creating new workbooks</h3>
                <div className="options-form-grid">
                  <label htmlFor="options-default-font">Use this as the default font:</label>
                  <select
                    id="options-default-font"
                    className="options-select options-select-wide"
                    value={defaultFontFamily}
                    onChange={event => setDefaultFontFamily(event.currentTarget.value)}
                  >
                    {availableFonts.map(font => (
                      <option key={font} value={font}>{font}</option>
                    ))}
                  </select>
                  <label htmlFor="options-default-font-size">Font size:</label>
                  <select
                    id="options-default-font-size"
                    className="options-select options-select-compact"
                    value={String(defaultFontSize)}
                    onChange={event => setDefaultFontSize(Number(event.currentTarget.value))}
                  >
                    {availableSizes.map(size => (
                      <option key={size} value={String(size)}>{size}</option>
                    ))}
                  </select>
                  <label htmlFor="options-default-view">Default view for new sheets:</label>
                  <select
                    id="options-default-view"
                    className="options-select options-select-wide"
                    value={defaultSheetView}
                    onChange={event => setDefaultSheetView(event.currentTarget.value as SheetViewMode)}
                  >
                    <option value="normal">Normal View</option>
                    <option value="pageBreakPreview">Page Break Preview</option>
                    <option value="pageLayout">Page Layout View</option>
                  </select>
                  <label htmlFor="options-default-sheet-count">Include this many sheets:</label>
                  <input
                    id="options-default-sheet-count"
                    type="number"
                    className="options-number-input"
                    min={1}
                    max={255}
                    step={1}
                    value={defaultSheetCountText}
                    onChange={event => {
                      setDefaultSheetCountText(event.currentTarget.value);
                      setError('');
                    }}
                  />
                </div>
                {error && <p className="dialog-error" role="alert">{error}</p>}
              </section>
            </>
          ) : (
            <>
              <div className="options-pane-banner">
                <RibbonGlyph name="Formulas Options" size={26} />
                <span>Change options related to formula calculation and error handling.</span>
              </div>
              <section className="options-pane" aria-label="Calculation options">
                <h3 className="options-section-heading">Calculation options</h3>
                <div className="options-calc-grid">
                  <fieldset className="option-group">
                    <legend>Workbook Calculation</legend>
                    <label><input type="radio" name="native-calculation" value="automatic"
                      checked={mode === 'automatic'} onChange={() => setMode('automatic')} /> Automatic</label>
                    <label><input type="radio" name="native-calculation" value="manual"
                      checked={mode === 'manual'} onChange={() => setMode('manual')} /> Manual</label>
                  </fieldset>
                  <fieldset className="option-group python-option-group">
                    <legend>Python Calculation</legend>
                    <label><input type="radio" value="automatic" checked={pythonMode === 'automatic'} name="python-calculation"
                      onChange={() => setPythonMode('automatic')} /> Automatic</label>
                    <label><input type="radio" value="manual" checked={pythonMode === 'manual'} name="python-calculation"
                      onChange={() => setPythonMode('manual')} /> Manual</label>
                  </fieldset>
                </div>
                <p className="options-python-note">Automatic runs Python cells when a workbook opens and after relevant edits. Python code runs locally and can access the network if it requests it. Choose Manual to run code only when you select Run.</p>
              </section>
              <section className="options-pane" aria-label="Error Checking">
                <h3 className="options-section-heading">Error Checking</h3>
                <label className="options-check">
                  <input
                    type="checkbox"
                    checked={bgErrorChecking}
                    onChange={event => setBgErrorChecking(event.currentTarget.checked)}
                  />
                  <span>Enable background error checking</span>
                </label>
                <div className="options-error-row">
                  <span className="options-error-color-label">Indicate errors using this color:</span>
                  <ColorControl
                    label="Indicate errors using this color"
                    value={errorColor}
                    display="bar"
                    disabled={!bgErrorChecking}
                    onChange={next => { if (next) setErrorColor(next); }}
                  />
                  <button
                    type="button"
                    className="options-reset-btn"
                    disabled={ignoredErrorCount === 0}
                    onClick={() => onResetIgnoredErrors?.()}
                  >
                    Reset Ignored Errors
                  </button>
                </div>
              </section>
            </>
          )}
        </div>
      </div>
    </ModalDialog>
  );
}

export function SaveAsDialog({ initialName, purpose, onSave, onCancel }: {
  readonly initialName: string;
  readonly purpose: 'browser-save' | 'local-save-as';
  readonly onSave: (name: string) => void;
  readonly onCancel: () => void;
}) {
  const [name, setName] = useState(initialName);
  const [error, setError] = useState('');
  const title = purpose === 'browser-save' ? 'Save to this browser' : 'Save As';
  const description = purpose === 'browser-save' ?
    'This saves the workbook in this browser, not to a disk folder. Use Export when you want an .exlt file on disk.' :
    'This saves in this browser under the name shown. It does not write to a disk folder; use Export to download an .exlt file.';
  return (
    <ModalDialog
      title={title}
      titleId="saveas-title"
      className="file-modal save-as-dialog"
      onSubmit={event => {
        event.preventDefault();
        const clean = name.trim();
        if (!clean || clean.length > 120 || /[\\/\0]/u.test(clean)) { setError('Enter a workbook name without path separators.'); return; }
        onSave(clean);
      }}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} confirmLabel="Save" />}
    >
      <p className="save-as-explanation">{description}</p>
      <label className="save-as-name">Workbook name
        <input autoFocus value={name} maxLength={120} onChange={event => { setName(event.currentTarget.value); setError(''); }} />
      </label>
      <p className={error ? 'file-dialog-error' : 'file-dialog-hint'} role="status">{error || 'Choose the name shown in File → Home → Recent.'}</p>
    </ModalDialog>
  );
}

export function RemoveWorkspaceDialog({ name, onChoice }: {
  readonly name: string;
  readonly onChoice: (remove: boolean) => void;
}) {
  return (
    <ModalDialog
      title={`Remove ${name} from this browser?`}
      titleId="remove-workspace-title"
      className="file-modal remove-workspace-dialog"
      showClose={false}
      onCancel={() => onChoice(false)}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-danger" autoFocus onClick={() => onChoice(true)}>Remove</button>
          <button type="button" onClick={() => onChoice(false)}>Cancel</button>
        </div>
      }
    >
      <p>This deletes the browser-local saved copy and its recovery data.</p>
      <p>It does not delete an .exlt file in Downloads or any file on disk.</p>
    </ModalDialog>
  );
}

export function XlsxReportDialog({ title, issues, onChoice }: {
  readonly title: string;
  readonly issues: readonly ExchangeIssue[];
  readonly onChoice: (choice: ReportChoice) => void;
}) {
  return (
    <ModalDialog
      title={title}
      titleId="xlsx-report-title"
      className="file-modal xlsx-report-dialog"
      showClose={false}
      onCancel={() => onChoice('cancel')}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-primary" autoFocus onClick={() => onChoice('continue')}>Continue</button>
          <button type="button" onClick={() => onChoice('cancel')}>Cancel</button>
        </div>
      }
    >
      <p>Review the unsupported content below. Continue keeps everything ExcelLight supports; Cancel leaves your current workbook unchanged.</p>
      <ul className="xlsx-report-list">
        {issues.map(issue => <li key={issue.code}>
          <strong>{issue.code}</strong><span>{issue.detail}</span>
        </li>)}
      </ul>
    </ModalDialog>
  );
}

export function FileMessageDialog({ title, message, onClose }: {
  readonly title: string;
  readonly message: string;
  readonly onClose: () => void;
}) {
  return (
    <ModalDialog
      title={title}
      titleId="file-message-title"
      className="file-modal file-message-dialog"
      onCancel={onClose}
      footer={
        <div className="dialog-actions">
          <button type="button" className="file-primary" autoFocus onClick={onClose}>Close</button>
        </div>
      }
    >
      <p>{message}</p>
    </ModalDialog>
  );
}
