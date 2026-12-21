import { useLayoutEffect, useRef, useState, type FormEvent } from 'react';
import { columnLetters, parseFormula, referenceBox } from '../../core/formula-references';
import {
  protectionLimits,
  type ProtectedRange,
} from '../../core/protection';
import type { CellExtent, DocumentId } from '../../core/workbook';
import { validateExtent } from '../../core/workbook-validation';
import { DialogActions, ModalDialog } from '../dialogs';

export function formatProtectedRangeSqref(areas: readonly CellExtent[]): string {
  return areas.map(area => {
    const start = `${columnLetters(area.column)}${area.row}`;
    if (area.rows === 1 && area.columns === 1) return start;
    const end = `${columnLetters(area.column + area.columns - 1)}${area.row + area.rows - 1}`;
    return `${start}:${end}`;
  }).join(',');
}

export function parseProtectedRangeInput(raw: string): { readonly sqref: CellExtent[]; readonly error?: string } {
  const cleaned = raw.trim().replace(/^=/u, '').trim();
  if (!cleaned) {
    return { sqref: [], error: 'Enter at least one cell or range reference.' };
  }
  const tokens = cleaned.split(/[,;\s]+/u).filter(Boolean);
  if (tokens.length === 0) {
    return { sqref: [], error: 'Enter at least one cell or range reference.' };
  }
  if (tokens.length > protectionLimits.maxAreasPerProtectedRange) {
    return {
      sqref: [],
      error: `At most ${protectionLimits.maxAreasPerProtectedRange} cell areas are allowed per range.`,
    };
  }
  const sqref: CellExtent[] = [];
  for (const token of tokens) {
    const bang = token.lastIndexOf('!');
    const body = bang >= 0 ? token.slice(bang + 1) : token;
    const source = '=' + body;
    let parsed: ReturnType<typeof parseFormula> | undefined;
    try { parsed = parseFormula(source); } catch { /* ignore */ }
    const ref = parsed?.expression.kind === 'reference' ? parsed.expression.reference : undefined;
    if (
      !ref ||
      ref.first.row === undefined ||
      ref.first.column === undefined ||
      source.slice(1, ref.start).trim() !== '' ||
      source.slice(ref.end).trim() !== ''
    ) {
      return { sqref: [], error: `Invalid cell reference: "${token}".` };
    }
    const box = referenceBox(ref);
    const extent: CellExtent = {
      row: box.top,
      column: box.left,
      rows: box.bottom - box.top + 1,
      columns: box.right - box.left + 1,
    };
    try {
      validateExtent(extent);
      sqref.push(extent);
    } catch (err) {
      return { sqref: [], error: err instanceof Error ? err.message : `Invalid range: "${token}".` };
    }
  }
  return { sqref };
}

export interface StagedProtectedRangeDraft {
  readonly id?: DocumentId;
  readonly title: string;
  readonly sqrefText: string;
  readonly password: string;
  readonly removePassword: boolean;
}

export type AllowEditRangeOp =
  | { readonly kind: 'add'; readonly localId: DocumentId; readonly title: string; readonly sqref: readonly CellExtent[]; readonly password?: string }
  | { readonly kind: 'update'; readonly id: DocumentId; readonly title: string; readonly sqref: readonly CellExtent[]; readonly password?: string | null }
  | { readonly kind: 'delete'; readonly id: DocumentId };

export function AllowEditRangesDialog({
  ranges,
  defaultRefText,
  pickedRefText,
  suspended = false,
  onClearPickedRef,
  onPickRange,
  onApplyOps,
  onProtectSheet,
  onCancel,
}: {
  readonly ranges: readonly ProtectedRange[];
  readonly defaultRefText: string;
  readonly pickedRefText?: string | undefined;
  readonly suspended?: boolean;
  readonly onClearPickedRef: () => void;
  readonly onPickRange: (current: string) => void;
  readonly onApplyOps: (ops: readonly AllowEditRangeOp[]) => string | undefined;
  readonly onProtectSheet: (ops: readonly AllowEditRangeOp[]) => string | undefined;
  readonly onCancel: () => void;
}) {
  const [step, setStep] = useState<'list' | 'edit' | 'confirm-password'>('list');
  const [items, setItems] = useState<readonly (ProtectedRange & { readonly hasPassword: boolean })[]>(() =>
    ranges.map(r => ({ ...r, hasPassword: Boolean(r.password) })),
  );
  const [pendingOps, setPendingOps] = useState<AllowEditRangeOp[]>([]);
  const [selectedId, setSelectedId] = useState<DocumentId | undefined>(ranges[0]?.id);
  const [draft, setDraft] = useState<StagedProtectedRangeDraft | undefined>();
  const [editingHasPassword, setEditingHasPassword] = useState(false);
  const [confirmPassword, setConfirmPassword] = useState('');
  const [error, setError] = useState('');
  const tempIdSeq = useRef(1);
  const titleInputRef = useRef<HTMLInputElement>(null);
  const confirmInputRef = useRef<HTMLInputElement>(null);

  useLayoutEffect(() => {
    if (pickedRefText !== undefined && draft) {
      setDraft(prev => prev ? { ...prev, sqrefText: pickedRefText } : prev);
      setError('');
      onClearPickedRef();
    }
  }, [pickedRefText, draft, onClearPickedRef]);

  useLayoutEffect(() => {
    if (suspended) return;
    if (step === 'edit') {
      titleInputRef.current?.focus({ preventScroll: true });
    } else if (step === 'confirm-password') {
      confirmInputRef.current?.focus({ preventScroll: true });
    }
  }, [step, suspended]);

  function openNew() {
    const nextIndex = items.length + 1;
    let title = `Range${nextIndex}`;
    const existingKeys = new Set(items.map(i => i.title.trim().toLowerCase()));
    let suffix = nextIndex;
    while (existingKeys.has(title.toLowerCase())) {
      suffix++;
      title = `Range${suffix}`;
    }
    setDraft({
      title,
      sqrefText: defaultRefText,
      password: '',
      removePassword: false,
    });
    setEditingHasPassword(false);
    setConfirmPassword('');
    setError('');
    setStep('edit');
  }

  function openModify() {
    const current = items.find(i => i.id === selectedId);
    if (!current) return;
    setDraft({
      id: current.id,
      title: current.title,
      sqrefText: formatProtectedRangeSqref(current.sqref),
      password: '',
      removePassword: false,
    });
    setEditingHasPassword(current.hasPassword);
    setConfirmPassword('');
    setError('');
    setStep('edit');
  }

  function handleDelete() {
    const current = items.find(i => i.id === selectedId);
    if (!current) return;
    const nextItems = items.filter(i => i.id !== current.id);
    setItems(nextItems);
    setPendingOps(ops => [...ops, { kind: 'delete', id: current.id }]);
    setSelectedId(nextItems[0]?.id);
    setError('');
  }

  function commitDraftToStage(currentDraft: StagedProtectedRangeDraft, sqref: readonly CellExtent[]) {
    const title = currentDraft.title.trim();
    if (!currentDraft.id) {
      const localId = `staged-range-${tempIdSeq.current++}`;
      const password = currentDraft.password.length > 0 ? currentDraft.password : undefined;
      setItems(prev => [
        ...prev,
        {
          id: localId,
          title,
          sqref,
          hasPassword: Boolean(password),
        },
      ]);
      setPendingOps(ops => [
        ...ops,
        { kind: 'add', localId, title, sqref, ...(password !== undefined ? { password } : {}) },
      ]);
      setSelectedId(localId);
    } else {
      const id = currentDraft.id;
      const passwordUpdate: string | null | undefined = currentDraft.removePassword
        ? null
        : currentDraft.password.length > 0
          ? currentDraft.password
          : undefined;
      setItems(prev => prev.map(item => {
        if (item.id !== id) return item;
        const nextHasPw = passwordUpdate === undefined ? item.hasPassword : passwordUpdate !== null;
        return { ...item, title, sqref, hasPassword: nextHasPw };
      }));
      setPendingOps(ops => [
        ...ops,
        { kind: 'update', id, title, sqref, ...(passwordUpdate !== undefined ? { password: passwordUpdate } : {}) },
      ]);
    }
    setDraft(undefined);
    setConfirmPassword('');
    setError('');
    setStep('list');
  }

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setError('');

    if (step === 'list') {
      const msg = onApplyOps(pendingOps);
      if (msg) setError(msg);
      return;
    }

    if (!draft) {
      setStep('list');
      return;
    }

    const title = draft.title.trim();
    if (!title) {
      setError('Enter a title for the range.');
      return;
    }
    if (title.length > protectionLimits.maxProtectedRangeTitleLength) {
      setError(`Title must be at most ${protectionLimits.maxProtectedRangeTitleLength} characters.`);
      return;
    }
    const duplicate = items.find(
      item => item.id !== draft.id && item.title.trim().toLowerCase() === title.toLowerCase(),
    );
    if (duplicate) {
      setError(`A range titled "${title}" already exists.`);
      return;
    }
    const parsed = parseProtectedRangeInput(draft.sqrefText);
    if (parsed.error) {
      setError(parsed.error);
      return;
    }
    if (!draft.removePassword && draft.password.length > protectionLimits.maxPasswordLength) {
      setError(`Password must be at most ${protectionLimits.maxPasswordLength} characters.`);
      return;
    }

    if (step === 'edit') {
      if (!draft.removePassword && draft.password.length > 0) {
        setConfirmPassword('');
        setStep('confirm-password');
        return;
      }
      commitDraftToStage(draft, parsed.sqref);
      return;
    }

    if (confirmPassword !== draft.password) {
      setError('The password you reentered does not match. Verify that the CAPS LOCK key is off and be sure to use the correct capitalization.');
      confirmInputRef.current?.focus({ preventScroll: true });
      confirmInputRef.current?.select();
      return;
    }
    commitDraftToStage(draft, parsed.sqref);
  }

  function handleSubCancel() {
    setError('');
    if (step === 'confirm-password') {
      setStep('edit');
    } else if (step === 'edit') {
      setDraft(undefined);
      setStep('list');
    } else {
      onCancel();
    }
  }

  const title = step === 'confirm-password'
    ? 'Confirm Password'
    : step === 'edit'
      ? (draft?.id ? 'Modify Range' : 'New Range')
      : 'Allow Users to Edit Ranges';

  if (suspended) return null;

  return (
    <ModalDialog
      title={title}
      className="allow-edit-ranges-dialog"
      onSubmit={handleSubmit}
      onCancel={handleSubCancel}
      footer={
        <DialogActions
          confirmLabel="OK"
          onCancel={handleSubCancel}
          leftSlot={step === 'list' ? (
            <button
              type="button"
              onClick={() => {
                const msg = onProtectSheet(pendingOps);
                if (msg) setError(msg);
              }}
            >
              Protect Sheet…
            </button>
          ) : undefined}
        />
      }
    >
      {step === 'list' ? (
        <div className="allow-edit-ranges-layout">
          <div className="allow-edit-ranges-main">
            <div className="allow-edit-ranges-header">Ranges unlocked by a password when sheet is protected:</div>
            <div className="allow-edit-ranges-list" role="listbox" aria-label="Allow Edit Ranges">
              {items.length === 0 ? (
                <div className="allow-edit-ranges-empty">No ranges configured.</div>
              ) : (
                items.map(item => (
                  <div
                    key={item.id}
                    role="option"
                    aria-selected={item.id === selectedId}
                    tabIndex={0}
                    className={`allow-edit-ranges-item${item.id === selectedId ? ' selected' : ''}`}
                    onClick={() => setSelectedId(item.id)}
                    onDoubleClick={() => {
                      setSelectedId(item.id);
                      setDraft({
                        id: item.id,
                        title: item.title,
                        sqrefText: formatProtectedRangeSqref(item.sqref),
                        password: '',
                        removePassword: false,
                      });
                      setEditingHasPassword(item.hasPassword);
                      setError('');
                      setStep('edit');
                    }}
                    onKeyDown={event => {
                      if (event.key === 'Enter' || event.key === ' ') {
                        event.preventDefault();
                        setSelectedId(item.id);
                      }
                    }}
                  >
                    <span className="allow-edit-ranges-title">{item.title}</span>
                    <span className="allow-edit-ranges-ref">{formatProtectedRangeSqref(item.sqref)}</span>
                    <span className="allow-edit-ranges-badge">
                      {item.hasPassword ? 'Password' : 'No password'}
                    </span>
                  </div>
                ))
              )}
            </div>
          </div>
          <div className="allow-edit-ranges-actions">
            <button type="button" onClick={openNew}>New…</button>
            <button type="button" disabled={!selectedId} onClick={openModify}>Modify…</button>
            <button type="button" disabled={!selectedId} onClick={handleDelete}>Delete</button>
          </div>
        </div>
      ) : step === 'confirm-password' ? (
        <div className="protect-dialog-fields">
          <label htmlFor="confirm-range-password">Reenter password to proceed:</label>
          <input
            ref={confirmInputRef}
            id="confirm-range-password"
            type="password"
            autoFocus
            value={confirmPassword}
            onChange={event => { setConfirmPassword(event.currentTarget.value); setError(''); }}
          />
        </div>
      ) : (
        <div className="protect-dialog-fields">
          <label htmlFor="allow-range-title">Title:</label>
          <input
            ref={titleInputRef}
            id="allow-range-title"
            type="text"
            value={draft?.title ?? ''}
            onChange={event => {
              const value = event.currentTarget.value;
              setDraft(prev => prev ? { ...prev, title: value } : prev);
              setError('');
            }}
          />
          <label htmlFor="allow-range-ref">Refers to cells:</label>
          <div className="allow-range-ref-row">
            <input
              id="allow-range-ref"
              type="text"
              value={draft?.sqrefText ?? ''}
              onChange={event => {
                const value = event.currentTarget.value;
                setDraft(prev => prev ? { ...prev, sqrefText: value } : prev);
                setError('');
              }}
            />
            <button
              type="button"
              className="range-pick-trigger"
              aria-label="Pick cell range"
              title="Pick cell range"
              onClick={() => onPickRange(draft?.sqrefText ?? '')}
            >...</button>
          </div>
          <label htmlFor="allow-range-password">
            {editingHasPassword && !draft?.removePassword ? 'New range password (leave blank to keep current):' : 'Range password:'}
          </label>
          <input
            id="allow-range-password"
            type="password"
            disabled={Boolean(draft?.removePassword)}
            value={draft?.password ?? ''}
            onChange={event => {
              const value = event.currentTarget.value;
              setDraft(prev => prev ? { ...prev, password: value } : prev);
              setError('');
            }}
          />
          {editingHasPassword && (
            <label className="protect-contents-toggle">
              <input
                type="checkbox"
                checked={Boolean(draft?.removePassword)}
                onChange={event => {
                  const checked = event.currentTarget.checked;
                  setDraft(prev => prev ? { ...prev, removePassword: checked, password: '' } : prev);
                  setError('');
                }}
              />
              <span>Remove password from this range</span>
            </label>
          )}
        </div>
      )}
      {error && <p className="dialog-error" role="alert">{error}</p>}
    </ModalDialog>
  );
}
