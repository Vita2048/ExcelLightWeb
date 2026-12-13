import { useState, type FormEvent } from 'react';
import { DialogActions, ModalDialog } from '../dialogs';

export type CompressResolutionChoice = 'default' | 'high' | '330' | '220' | '150' | '96';

export interface CompressPicturesSubmit {
  readonly applyToThisOnly: boolean;
  readonly deleteCropped: boolean;
  readonly resolution: CompressResolutionChoice;
}

export function CompressPicturesDialog({
  onSubmit,
  onCancel,
}: {
  readonly onSubmit: (payload: CompressPicturesSubmit) => void;
  readonly onCancel: () => void;
}) {
  const [applyToThisOnly, setApplyToThisOnly] = useState(true);
  const [deleteCropped, setDeleteCropped] = useState(true);
  const [resolution, setResolution] = useState<CompressResolutionChoice>('default');

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    onSubmit({ applyToThisOnly, deleteCropped, resolution });
  }

  return (
    <ModalDialog
      title="Compress Pictures"
      size="sm"
      className="compress-pictures-dialog"
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <div className="compress-pictures-body">
        <fieldset className="compress-section">
          <legend>Compression options:</legend>
          <label className="compress-check">
            <input
              type="checkbox"
              checked={applyToThisOnly}
              onChange={event => setApplyToThisOnly(event.currentTarget.checked)}
            />
            <span>Apply only to this picture</span>
          </label>
          <label className="compress-check">
            <input
              type="checkbox"
              checked={deleteCropped}
              onChange={event => setDeleteCropped(event.currentTarget.checked)}
            />
            <span>Delete cropped areas of pictures</span>
          </label>
        </fieldset>

        <fieldset className="compress-section">
          <legend>Resolution:</legend>
          {(
            [
              ['high', 'High fidelity: preserves quality of the original picture'],
              ['330', 'HD (330 ppi): good quality for high-definition (HD) displays'],
              ['220', 'Print (220 ppi): excellent quality on most printers and screens'],
              ['150', 'Web (150 ppi): good for web pages and projectors'],
              ['96', 'E-mail (96 ppi): minimize document size for sharing'],
              ['default', 'Use default resolution'],
            ] as const
          ).map(([value, label]) => (
            <label key={value} className="compress-radio">
              <input
                type="radio"
                name="compress-resolution"
                value={value}
                checked={resolution === value}
                onChange={() => setResolution(value)}
              />
              <span>{label}</span>
            </label>
          ))}
        </fieldset>
      </div>
    </ModalDialog>
  );
}
