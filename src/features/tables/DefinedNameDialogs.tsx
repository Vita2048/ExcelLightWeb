import { useEffect, useId, useLayoutEffect, useMemo, useRef, useState, type FormEvent, type KeyboardEvent } from 'react';
import type { ApplyNamesOptions } from '../../application/table-commands';
import type { WorkbookName } from '../../core/workbook';
import type { CreateFromSelectionOptions, CreateNameCandidate } from '../../core/workbook-names';
import { DialogActions } from '../dialogs/DialogActions';
import { DialogTitleBar } from '../dialogs/DialogTitleBar';

function sortDefinedNames(names: readonly WorkbookName[]): readonly WorkbookName[] {
  return names
    .filter(n => !n.isTable)
    .slice()
    .sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
}

export function ApplyNamesDialog({
  names,
  onSubmit,
  onCancel,
}: {
  readonly names: readonly WorkbookName[];
  readonly onSubmit: (options: ApplyNamesOptions) => string | undefined;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const listboxId = useId();
  const sortedNames = useMemo(() => sortDefinedNames(names), [names]);
  const [selectedIds, setSelectedIds] = useState<ReadonlySet<string>>(() => new Set(sortedNames.map(n => n.id)));
  const [focusedIndex, setFocusedIndex] = useState(0);
  const [ignoreRelativeAbsolute, setIgnoreRelativeAbsolute] = useState(true);
  const [useRowAndColumnNames, setUseRowAndColumnNames] = useState(true);
  const [showOptions, setShowOptions] = useState(false);
  const [omitColumnNameIfSameColumn, setOmitColumnNameIfSameColumn] = useState(true);
  const [omitRowNameIfSameRow, setOmitRowNameIfSameRow] = useState(true);
  const [nameOrder, setNameOrder] = useState<'rowColumn' | 'columnRow'>('rowColumn');
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    const dialog = dialogRef.current!;
    if (!dialog.open) dialog.showModal();
  }, []);

  function toggleId(id: string) {
    setSelectedIds(current => {
      const next = new Set(current);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
    setError('');
  }

  function handleListKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (sortedNames.length === 0) return;
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      setFocusedIndex(i => Math.min(sortedNames.length - 1, i + 1));
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      setFocusedIndex(i => Math.max(0, i - 1));
    } else if (event.key === 'Home') {
      event.preventDefault();
      setFocusedIndex(0);
    } else if (event.key === 'End') {
      event.preventDefault();
      setFocusedIndex(sortedNames.length - 1);
    } else if (event.key === ' ') {
      event.preventDefault();
      const target = sortedNames[focusedIndex];
      if (target) toggleId(target.id);
    }
  }

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const err = onSubmit({
      nameIds: sortedNames.filter(n => selectedIds.has(n.id)).map(n => n.id),
      ignoreRelativeAbsolute,
      useRowAndColumnNames,
      omitColumnNameIfSameColumn,
      omitRowNameIfSameRow,
      nameOrder,
    });
    if (err) setError(err);
  }

  const activeDescendant = sortedNames[focusedIndex] ? `${listboxId}-${focusedIndex}` : undefined;

  return (
    <dialog
      ref={dialogRef}
      className="paste-dialog apply-names-dialog"
      aria-label="Apply Names"
      onCancel={event => { event.preventDefault(); onCancel(); }}
    >
      <form onSubmit={handleSubmit}>
        <DialogTitleBar>
          <h2>Apply Names</h2>
          <button type="button" className="format-dialog-close" aria-label="Close Apply Names" onClick={onCancel}>×</button>
        </DialogTitleBar>

        <div className="defined-name-dialog-body">
          <div className="defined-name-field">
            <span id={`${listboxId}-label`} className="defined-name-label">Apply names:</span>
            <div
              role="listbox"
              aria-labelledby={`${listboxId}-label`}
              aria-multiselectable="true"
              aria-activedescendant={activeDescendant}
              tabIndex={0}
              className="defined-name-listbox"
              onKeyDown={handleListKeyDown}
            >
              {sortedNames.map((entry, index) => {
                const selected = selectedIds.has(entry.id);
                return (
                  <div
                    key={entry.id}
                    id={`${listboxId}-${index}`}
                    role="option"
                    aria-selected={selected}
                    className={`defined-name-option${focusedIndex === index ? ' active' : ''}`}
                    onClick={() => {
                      setFocusedIndex(index);
                      toggleId(entry.id);
                    }}
                  >
                    {entry.name}
                  </div>
                );
              })}
            </div>
          </div>

          <label className="defined-name-check">
            <input
              type="checkbox"
              checked={ignoreRelativeAbsolute}
              onChange={e => setIgnoreRelativeAbsolute(e.target.checked)}
            />
            <span>Ignore Relative/Absolute</span>
          </label>

          <div className="apply-names-row-col-header">
            <label className="defined-name-check">
              <input
                type="checkbox"
                checked={useRowAndColumnNames}
                onChange={e => setUseRowAndColumnNames(e.target.checked)}
              />
              <span>Use row and column names</span>
            </label>
            <button
              type="button"
              className="name-manager-btn"
              disabled={showOptions}
              onClick={() => setShowOptions(true)}
            >
              Options &gt;&gt;
            </button>
          </div>

          {showOptions && (
            <div className="apply-names-options">
              <label className="defined-name-check">
                <input
                  type="checkbox"
                  disabled={!useRowAndColumnNames}
                  checked={omitColumnNameIfSameColumn}
                  onChange={e => setOmitColumnNameIfSameColumn(e.target.checked)}
                />
                <span>Omit column name if same column</span>
              </label>
              <label className="defined-name-check">
                <input
                  type="checkbox"
                  disabled={!useRowAndColumnNames}
                  checked={omitRowNameIfSameRow}
                  onChange={e => setOmitRowNameIfSameRow(e.target.checked)}
                />
                <span>Omit row name if same row</span>
              </label>
              <fieldset className="apply-names-order" disabled={!useRowAndColumnNames}>
                <legend>Name order</legend>
                <label className="defined-name-radio">
                  <input
                    type="radio"
                    name="nameOrder"
                    checked={nameOrder === 'rowColumn'}
                    onChange={() => setNameOrder('rowColumn')}
                  />
                  <span>Row column</span>
                </label>
                <label className="defined-name-radio">
                  <input
                    type="radio"
                    name="nameOrder"
                    checked={nameOrder === 'columnRow'}
                    onChange={() => setNameOrder('columnRow')}
                  />
                  <span>Column row</span>
                </label>
              </fieldset>
            </div>
          )}

          {error && <p className="dialog-error" role="alert">{error}</p>}
        </div>

        <DialogActions confirmLabel="OK" disabled={selectedIds.size === 0} onCancel={onCancel} />
      </form>
    </dialog>
  );
}

export function CreateFromSelectionDialog({
  defaults,
  onPlan,
  onCommit,
  onCancel,
}: {
  readonly defaults: CreateFromSelectionOptions;
  readonly onPlan: (
    options: CreateFromSelectionOptions,
  ) => { readonly ok: true; readonly candidates: readonly CreateNameCandidate[] } | { readonly ok: false; readonly error: string };
  readonly onCommit: (candidates: readonly CreateNameCandidate[]) => string | undefined;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const [options, setOptions] = useState<CreateFromSelectionOptions>(defaults);
  const [error, setError] = useState('');
  const [pendingPlan, setPendingPlan] = useState<{
    readonly candidates: readonly CreateNameCandidate[];
    readonly index: number;
    readonly accepted: readonly CreateNameCandidate[];
  } | null>(null);

  useEffect(() => {
    setOptions(defaults);
    setPendingPlan(null);
    setError('');
  }, [defaults]);

  useLayoutEffect(() => {
    const dialog = dialogRef.current!;
    if (!dialog.open) dialog.showModal();
  }, []);

  function advancePlan(
    candidates: readonly CreateNameCandidate[],
    startIndex: number,
    accepted: readonly CreateNameCandidate[],
  ) {
    let idx = startIndex;
    const nextAccepted = [...accepted];
    while (idx < candidates.length && !candidates[idx]!.existing) {
      nextAccepted.push(candidates[idx]!);
      idx++;
    }
    if (idx >= candidates.length) {
      if (nextAccepted.length === 0) {
        onCancel();
        return;
      }
      const err = onCommit(nextAccepted);
      if (err) {
        setPendingPlan(null);
        setError(err);
      }
      return;
    }
    setPendingPlan({ candidates, index: idx, accepted: nextAccepted });
  }

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    setError('');
    const result = onPlan(options);
    if (!result.ok) {
      setError(result.error);
      return;
    }
    advancePlan(result.candidates, 0, []);
  }

  function handleReplaceOne() {
    if (!pendingPlan) return;
    const current = pendingPlan.candidates[pendingPlan.index]!;
    advancePlan(pendingPlan.candidates, pendingPlan.index + 1, [...pendingPlan.accepted, current]);
  }

  function handleReplaceAll() {
    if (!pendingPlan) return;
    const all = [...pendingPlan.accepted, ...pendingPlan.candidates.slice(pendingPlan.index)];
    const err = onCommit(all);
    if (err) {
      setPendingPlan(null);
      setError(err);
    }
  }

  function handleSkip() {
    if (!pendingPlan) return;
    advancePlan(pendingPlan.candidates, pendingPlan.index + 1, pendingPlan.accepted);
  }

  const conflictCandidate = pendingPlan?.candidates[pendingPlan.index];

  return (
    <dialog
      ref={dialogRef}
      className={`paste-dialog create-from-selection-dialog${conflictCandidate ? ' has-conflict' : ''}`}
      aria-label="Create Names from Selection"
      onCancel={event => { event.preventDefault(); onCancel(); }}
    >
      {conflictCandidate ? (
        <div>
          <DialogTitleBar>
            <h2>Create Names from Selection</h2>
            <button type="button" className="format-dialog-close" aria-label="Close Create Names from Selection" onClick={onCancel}>×</button>
          </DialogTitleBar>
          <div className="defined-name-dialog-body">
            <p className="defined-name-confirm-text">
              Replace existing definition of &lsquo;{conflictCandidate.name}&rsquo;?
            </p>
          </div>
          <div className="dialog-actions">
            <button type="button" data-variant="primary" onClick={handleReplaceOne}>Replace</button>
            <button type="button" onClick={handleReplaceAll}>Replace All</button>
            <button type="button" onClick={handleSkip}>Skip</button>
            <button type="button" onClick={onCancel}>Cancel</button>
          </div>
        </div>
      ) : (
        <form onSubmit={handleSubmit}>
          <DialogTitleBar>
            <h2>Create Names from Selection</h2>
            <button type="button" className="format-dialog-close" aria-label="Close Create Names from Selection" onClick={onCancel}>×</button>
          </DialogTitleBar>

          <div className="defined-name-dialog-body">
            <p className="defined-name-section-heading">Create names from values in the:</p>
            <div className="create-selection-checks">
              <label className="defined-name-check">
                <input
                  type="checkbox"
                  checked={options.topRow}
                  onChange={e => setOptions(o => ({ ...o, topRow: e.target.checked }))}
                />
                <span>Top row</span>
              </label>
              <label className="defined-name-check">
                <input
                  type="checkbox"
                  checked={options.leftColumn}
                  onChange={e => setOptions(o => ({ ...o, leftColumn: e.target.checked }))}
                />
                <span>Left column</span>
              </label>
              <label className="defined-name-check">
                <input
                  type="checkbox"
                  checked={options.bottomRow}
                  onChange={e => setOptions(o => ({ ...o, bottomRow: e.target.checked }))}
                />
                <span>Bottom row</span>
              </label>
              <label className="defined-name-check">
                <input
                  type="checkbox"
                  checked={options.rightColumn}
                  onChange={e => setOptions(o => ({ ...o, rightColumn: e.target.checked }))}
                />
                <span>Right column</span>
              </label>
            </div>
            {error && <p className="dialog-error" role="alert">{error}</p>}
          </div>

          <DialogActions confirmLabel="OK" onCancel={onCancel} />
        </form>
      )}
    </dialog>
  );
}

export function PasteNameDialog({
  names,
  isEditingFormula,
  onPasteName,
  onPasteList,
  onCancel,
}: {
  readonly names: readonly WorkbookName[];
  readonly isEditingFormula: boolean;
  readonly onPasteName: (name: string) => void;
  readonly onPasteList: () => string | undefined;
  readonly onCancel: () => void;
}) {
  const dialogRef = useRef<HTMLDialogElement>(null);
  const listboxRef = useRef<HTMLDivElement>(null);
  const listboxId = useId();
  const sortedNames = useMemo(() => sortDefinedNames(names), [names]);
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [error, setError] = useState('');

  useLayoutEffect(() => {
    const dialog = dialogRef.current!;
    if (!dialog.open) dialog.showModal();
    listboxRef.current?.focus();
  }, []);

  const selectedEntry = sortedNames[selectedIndex];

  function handleListKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (sortedNames.length === 0) return;
    if (event.key === 'ArrowDown') {
      event.preventDefault();
      setSelectedIndex(i => Math.min(sortedNames.length - 1, i + 1));
    } else if (event.key === 'ArrowUp') {
      event.preventDefault();
      setSelectedIndex(i => Math.max(0, i - 1));
    } else if (event.key === 'Home') {
      event.preventDefault();
      setSelectedIndex(0);
    } else if (event.key === 'End') {
      event.preventDefault();
      setSelectedIndex(sortedNames.length - 1);
    } else if (event.key === 'Enter' && selectedEntry) {
      event.preventDefault();
      onPasteName(selectedEntry.name);
    }
  }

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!selectedEntry) return;
    onPasteName(selectedEntry.name);
  }

  function handlePasteList() {
    const err = onPasteList();
    if (err) setError(err);
  }

  return (
    <dialog
      ref={dialogRef}
      className="paste-dialog paste-name-dialog"
      aria-label="Paste Name"
      onCancel={event => { event.preventDefault(); onCancel(); }}
    >
      <form onSubmit={handleSubmit}>
        <DialogTitleBar>
          <h2>Paste Name</h2>
          <button type="button" className="format-dialog-close" aria-label="Close Paste Name" onClick={onCancel}>×</button>
        </DialogTitleBar>

        <div className="defined-name-dialog-body">
          <div className="defined-name-field">
            <span id={`${listboxId}-label`} className="defined-name-label">Paste name</span>
            <div
              ref={listboxRef}
              role="listbox"
              aria-labelledby={`${listboxId}-label`}
              aria-activedescendant={selectedEntry ? `${listboxId}-${selectedIndex}` : undefined}
              tabIndex={0}
              className="defined-name-listbox"
              onKeyDown={handleListKeyDown}
            >
              {sortedNames.map((entry, index) => (
                <div
                  key={entry.id}
                  id={`${listboxId}-${index}`}
                  role="option"
                  aria-selected={index === selectedIndex}
                  className="defined-name-option"
                  onClick={() => setSelectedIndex(index)}
                  onDoubleClick={() => onPasteName(entry.name)}
                >
                  {entry.name}
                </div>
              ))}
            </div>
          </div>
          {error && <p className="dialog-error" role="alert">{error}</p>}
        </div>

        <DialogActions
          confirmLabel="OK"
          disabled={!selectedEntry}
          leftSlot={
            <button type="button" disabled={isEditingFormula || sortedNames.length === 0} onClick={handlePasteList}>
              Paste List
            </button>
          }
          onCancel={onCancel}
        />
      </form>
    </dialog>
  );
}
