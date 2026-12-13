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
  const [name, setName] = useState(initialName);
  const [altText, setAltText] = useState(initialAltText);
  const [decorative, setDecorative] = useState(initialDecorative);
  const trimmedName = name.trim();

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!trimmedName) return;
    onSubmit({ name: trimmedName, altText: altText.trim(), decorative });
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
          disabled={trimmedName.length === 0}
          onCancel={onCancel}
        />
      }
    >
      <div className="picture-alt-text-fields">
        <label className="dialog-field">
          <span>Name</span>
          <input
            type="text"
            value={name}
            maxLength={255}
            autoFocus
            onChange={event => setName(event.currentTarget.value)}
          />
        </label>
        <label className="dialog-field">
          <span>Description (Alt Text)</span>
          <textarea
            rows={4}
            maxLength={2000}
            value={altText}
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
