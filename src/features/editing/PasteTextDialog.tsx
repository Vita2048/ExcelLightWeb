import { useId, useLayoutEffect, useRef, useState } from 'react';
import type { PasteMode } from '../../application/editing-commands';
import { DialogActions, ModalDialog } from '../dialogs';

const modeTitles: Record<PasteMode, string> = {
  all: 'Paste text',
  values: 'Paste Values',
  formulas: 'Paste Formulas',
  formats: 'Paste Formats',
  comments: 'Paste Comments',
  validation: 'Paste Validation',
  allExceptBorders: 'Paste All Except Borders',
  columnWidths: 'Paste Column Widths',
  formulasAndNumberFormats: 'Paste Formulas and Number Formats',
  valuesAndNumberFormats: 'Paste Values and Number Formats',
  valuesAndSourceFormatting: 'Paste Values and Source Formatting',
  link: 'Paste Link',
};

export function PasteTextDialog({ mode, error, onSubmit, onClose }: {
  mode: PasteMode;
  error: string;
  onSubmit: (text: string) => void;
  onClose: () => void;
}) {
  const input = useRef<HTMLTextAreaElement>(null);
  const id = useId();
  const [text, setText] = useState('');
  useLayoutEffect(() => {
    input.current?.focus();
  }, []);
  const title = modeTitles[mode] ?? 'Paste text';
  return (
    <ModalDialog
      title={title}
      titleId={id}
      showClose={false}
      onSubmit={event => { event.preventDefault(); onSubmit(text); }}
      onCancel={onClose}
      footer={<DialogActions confirmLabel="Paste" onCancel={onClose} />}
    >
      <label>Paste clipboard text here<textarea ref={input} value={text} rows={5}
        onChange={event => setText(event.currentTarget.value)} /></label>
      {error && <p role="status">{error}</p>}
    </ModalDialog>
  );
}
