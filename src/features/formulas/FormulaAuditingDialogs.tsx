import { useId, useLayoutEffect, useRef, useState } from 'react';
import type { AuditArea, CrossSheetLink } from '../../calculation/formula-auditing';
import { parseFormula, referenceBox } from '../../core/formula-references';
import { documentLimits, type DocumentId, type WorkbookDocument } from '../../core/workbook';
import { resolveWorkbookName } from '../../core/workbook-names';
import { ordinalNameKey } from '../../core/workbook-validation';
import { DialogActions, ModalDialog } from '../dialogs';

export interface AddWatchDialogProps {
  readonly document: WorkbookDocument;
  readonly activeSheetId: DocumentId;
  readonly initialReference: string;
  readonly onConfirm: (area: AuditArea) => void;
  readonly onCancel: () => void;
}

function parseWatchArea(
  document: WorkbookDocument,
  activeSheetId: DocumentId,
  rawText: string,
): AuditArea | undefined {
  const trimmed = rawText.trim().replace(/^=/, '');
  if (!trimmed) return undefined;
  let parsed: ReturnType<typeof parseFormula>;
  try {
    parsed = parseFormula('=' + trimmed);
  } catch {
    return undefined;
  }
  const expr = parsed.expression;
  if (expr.kind === 'reference') {
    if (expr.reference.endSheet !== undefined) return undefined;
    const sheet = expr.reference.sheet === undefined
      ? document.sheets.find(s => s.id === activeSheetId)
      : document.sheets.find(s => ordinalNameKey(s.name) === ordinalNameKey(expr.reference.sheet!));
    if (!sheet) return undefined;
    const box = referenceBox(expr.reference);
    if (box.bottom > documentLimits.rows || box.right > documentLimits.columns) return undefined;
    return { sheetId: sheet.id, ...box };
  }
  if (expr.kind === 'name') {
    const resolved = resolveWorkbookName(document, expr.name, activeSheetId);
    if (!resolved || resolved.invalid) return undefined;
    return {
      sheetId: resolved.sheetId,
      top: resolved.row,
      left: resolved.column,
      bottom: resolved.row + resolved.rows - 1,
      right: resolved.column + resolved.columns - 1,
    };
  }
  return undefined;
}

/** Modal dialog for adding one or more cells to the Watch Window. */
export function AddWatchDialog({
  document,
  activeSheetId,
  initialReference,
  onConfirm,
  onCancel,
}: AddWatchDialogProps) {
  const inputId = useId();
  const inputRef = useRef<HTMLInputElement>(null);
  const [reference, setReference] = useState(initialReference);
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    inputRef.current?.focus();
    inputRef.current?.select();
  }, []);

  function submit() {
    const area = parseWatchArea(document, activeSheetId, reference);
    if (!area) {
      setError('Enter a valid cell, range, or defined name reference.');
      return;
    }
    const cellCount = (area.bottom - area.top + 1) * (area.right - area.left + 1);
    if (cellCount > 500) {
      setError('Select 500 or fewer cells to watch.');
      return;
    }
    onConfirm(area);
  }

  return (
    <ModalDialog
      title="Add Watch"
      className="add-watch-dialog"
      size="sm"
      onSubmit={event => {
        event.preventDefault();
        submit();
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="Add" onCancel={onCancel} />}
    >
      <label className="add-watch-label" htmlFor={inputId}>
        Select the cells that you would like to watch the value of:
      </label>
      <input
        ref={inputRef}
        id={inputId}
        type="text"
        className="add-watch-input"
        value={reference}
        onChange={event => {
          setReference(event.currentTarget.value);
          if (error) setError('');
        }}
      />
      {error && <p className="el-dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}

export interface AuditJumpDialogProps {
  readonly links: readonly CrossSheetLink[];
  readonly onSelect: (link: CrossSheetLink) => void;
  readonly onCancel: () => void;
}

/** Go To dialog shown when double-clicking a cross-sheet auditing badge with multiple destinations. */
export function AuditJumpDialog({
  links,
  onSelect,
  onCancel,
}: AuditJumpDialogProps) {
  const [selectedIndex, setSelectedIndex] = useState(0);
  const current = links[selectedIndex] ?? links[0];

  return (
    <ModalDialog
      title="Go To"
      className="audit-jump-dialog"
      size="sm"
      onSubmit={event => {
        event.preventDefault();
        if (current) onSelect(current);
      }}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" disabled={!current} onCancel={onCancel} />}
    >
      <p className="audit-jump-label">Go to:</p>
      <div className="audit-jump-list" role="listbox" aria-label="Cross-sheet references">
        {links.map((link, index) => (
          <button
            key={`${link.sheetId}:${link.top}:${link.left}:${link.bottom}:${link.right}`}
            type="button"
            role="option"
            aria-selected={index === selectedIndex}
            className={index === selectedIndex ? 'selected' : undefined}
            onClick={() => setSelectedIndex(index)}
            onDoubleClick={() => onSelect(link)}
          >
            {link.addressLabel}
          </button>
        ))}
      </div>
    </ModalDialog>
  );
}

/** Warning dialog displayed when a newly entered formula creates a circular reference. */
export function CircularReferenceDialog({ onClose }: { readonly onClose: () => void }) {
  return (
    <ModalDialog
      title="Circular Reference Warning"
      className="circular-warning-dialog"
      size="sm"
      onSubmit={event => {
        event.preventDefault();
        onClose();
      }}
      onCancel={onClose}
      footer={
        <div className="dialog-actions">
          <button type="submit" data-variant="primary">OK</button>
        </div>
      }
    >
      <div className="circular-warning-body">
        <svg className="circular-warning-icon" width="28" height="28" viewBox="0 0 24 24" aria-hidden="true">
          <path d="M12 3 L2 21 H22 Z" fill="#e5a93c" stroke="#1e1e1e" strokeWidth="1.4" strokeLinejoin="round" />
          <path d="M12 9.5 V14.5" stroke="#1e1e1e" strokeWidth="2" strokeLinecap="round" />
          <circle cx="12" cy="17.5" r="1.2" fill="#1e1e1e" />
        </svg>
        <div className="circular-warning-copy">
          <p>
            There are one or more circular references where a formula refers to its own cell either directly or indirectly. This might cause them to calculate incorrectly.
          </p>
          <p>
            Try removing or changing these references, or moving the formulas to different cells.
          </p>
        </div>
      </div>
    </ModalDialog>
  );
}
