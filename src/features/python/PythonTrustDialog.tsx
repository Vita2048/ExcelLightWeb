import { ModalDialog } from '../dialogs';

export function PythonTrustDialog({ all = false, onRunOnce, onTrustSession, onCancel }: {
  readonly all?: boolean;
  readonly onRunOnce: () => void;
  readonly onTrustSession: () => void;
  readonly onCancel: () => void;
}) {
  return (
    <ModalDialog
      title="Run Python in this workbook?"
      titleId="python-trust-title"
      ariaDescribedBy="python-trust-description"
      className="python-trust-dialog"
      showClose={false}
      onCancel={onCancel}
      footer={
        <div className="dialog-actions python-trust-actions">
          <button type="button" className="file-primary" autoFocus onClick={onRunOnce}>{all ? 'Run All once' : 'Run once'}</button>
          <button type="button" className="file-secondary" onClick={onTrustSession}>{all ? 'Trust this session and Run All' : 'Trust this session and Run'}</button>
          <button type="button" className="file-secondary" onClick={onCancel}>Cancel</button>
        </div>
      }
    >
      <p id="python-trust-description">{all ? 'Every Python cell and its prerequisites in this workbook will run locally in your browser using the bundled Python runtime.' :
        'This source and its prerequisites will run locally in your browser using the bundled Python runtime.'} Python code can access the network if the source requests it.</p>
    </ModalDialog>
  );
}
