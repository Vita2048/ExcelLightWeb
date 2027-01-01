import { DialogActions, ModalDialog } from '../dialogs';

export interface FormulaCorrectionDialogProps {
  readonly proposed: string;
  readonly onAccept: () => void;
  readonly onReject: () => void;
}

export function FormulaCorrectionDialog({
  proposed,
  onAccept,
  onReject,
}: FormulaCorrectionDialogProps) {
  return (
    <ModalDialog
      title="Formula Typo"
      role="alertdialog"
      size="sm"
      onCancel={onReject}
      onSubmit={event => {
        event.preventDefault();
        onAccept();
      }}
      footer={
        <DialogActions
          confirmLabel="Yes"
          cancelLabel="No"
          onCancel={onReject}
        />
      }
    >
      <p>We found a typo in your formula and tried to correct it to:</p>
      <pre className="formula-correction-preview">{proposed}</pre>
      <p>Do you want to accept this correction?</p>
    </ModalDialog>
  );
}
