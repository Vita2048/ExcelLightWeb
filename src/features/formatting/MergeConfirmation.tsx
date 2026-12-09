import { useState } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

export function MergeConfirmation({ onConfirm, onCancel }: {
  onConfirm: () => void; onCancel: () => void;
}) {
  const [error, setError] = useState('');
  return (
    <ModalDialog
      title="Merge cells"
      size="sm"
      className="merge-confirmation"
      onSubmit={event => {
        event.preventDefault();
        try { onConfirm(); } catch (err) { setError(err instanceof Error ? err.message : 'The merge failed.'); }
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <p>Each merged area keeps the leftmost value in its first populated row. Other values in that area will be discarded.</p>
      {error && <p role="alert">{error}</p>}
    </ModalDialog>
  );
}
