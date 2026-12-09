import { useState } from 'react';
import type { CalculationMode } from '../../calculation/native-scheduler';
import type { LocalWorkspacePreferences, RecoveryRecord } from '../../persistence/local';
import type { ExchangeIssue } from '../../persistence/xlsx';
import { DialogActions, ModalDialog } from '../dialogs';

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

export function OptionsDialog({ preferences, onApply, onCancel }: {
  readonly preferences: LocalWorkspacePreferences;
  readonly onApply: (options: { readonly nativeCalculation: CalculationMode; readonly pythonCalculation: CalculationMode }) => void;
  readonly onCancel: () => void;
}) {
  const [mode, setMode] = useState<CalculationMode>(preferences.nativeCalculation);
  const [pythonMode, setPythonMode] = useState<CalculationMode>(preferences.pythonCalculation);
  return (
    <ModalDialog
      title="Excel-Lite Options"
      titleId="options-title"
      className="file-modal options-dialog"
      bodyClassName="options-body"
      onSubmit={event => { event.preventDefault(); onApply({ nativeCalculation: mode, pythonCalculation: pythonMode }); }}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} />}
    >
        <section className="options-pane" aria-label="Calculation options">
          <h3>Calculation options</h3>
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
          <p>Automatic runs Python cells when a workbook opens and after relevant edits. Python code runs locally and can access the network if it requests it. Choose Manual to run code only when you select Run.</p>
        </section>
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
