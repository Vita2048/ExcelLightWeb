import { useState, type FormEvent } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

export function PictureAltTextDialog({
  initialName,
  initialAltText,
  initialDecorative,
  onSubmit,
  onCancel,
}: {
  readonly initialName: string;
  readonly initialAltText: string;
  readonly initialDecorative: boolean;
  readonly onSubmit: (values: { readonly name: string; readonly altText: string; readonly decorative: boolean }) => void;
  readonly onCancel: () => void;
}) {
  const [altText, setAltText] = useState(initialAltText);
  const [decorative, setDecorative] = useState(initialDecorative);

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    onSubmit({ name: initialName, altText: altText.trim(), decorative });
  }

  return (
    <ModalDialog
      title="Alt Text"
      size="sm"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          onCancel={onCancel}
        />
      }
    >
      <div className="picture-alt-text-fields">
        <label className="dialog-field">
          <span>Description (Alt Text)</span>
          <textarea
            rows={4}
            maxLength={2000}
            value={altText}
            autoFocus
            disabled={decorative}
            placeholder={decorative ? 'Marked as decorative' : 'Describe this picture for accessibility'}
            onChange={event => setAltText(event.currentTarget.value)}
          />
        </label>
        <label className="picture-decorative-check">
          <input
            type="checkbox"
            checked={decorative}
            onChange={event => setDecorative(event.currentTarget.checked)}
          />
          <span>Mark as decorative</span>
        </label>
      </div>
    </ModalDialog>
  );
}
