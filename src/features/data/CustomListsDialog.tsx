import { useState, type FormEvent } from 'react';
import { builtinCustomSortLists } from '../../application/data-commands';
import { DialogActions, ModalDialog } from '../dialogs';

export type CustomListImportResult =
  | { readonly ok: true; readonly entries: readonly string[] }
  | { readonly ok: false; readonly error: string };

function sameCustomList(left: readonly string[], right: readonly string[]): boolean {
  return left.length === right.length && left.every((val, idx) => val === right[idx]);
}

function parseCustomEntries(text: string): string[] {
  return text
    .split(/[\r\n,]+/u)
    .map(item => item.trim())
    .filter(item => item.length > 0 && item.length <= 256);
}

const maxCustomLists = 50;

export function CustomListsDialog({
  currentValues,
  customLists,
  importRangeText: controlledImportText,
  onImportRangeTextChange,
  onPickImportRange,
  onImportRange,
  suspended = false,
  onSaveCustomLists,
  onSelect,
  onCancel,
}: {
  readonly currentValues?: readonly string[] | undefined;
  readonly customLists: readonly (readonly string[])[];
  readonly importRangeText?: string | undefined;
  readonly onImportRangeTextChange?: ((next: string) => void) | undefined;
  readonly onPickImportRange?: (() => void) | undefined;
  readonly onImportRange?: ((rangeText: string) => CustomListImportResult) | undefined;
  readonly suspended?: boolean | undefined;
  readonly onSaveCustomLists: (next: readonly (readonly string[])[]) => void;
  readonly onSelect?: ((values: readonly string[] | undefined) => void) | undefined;
  readonly onCancel: () => void;
}) {
  const initialBuiltinIdx = currentValues
    ? builtinCustomSortLists.findIndex(item => sameCustomList(item.values, currentValues))
    : -1;
  const initialUserIdx = initialBuiltinIdx === -1 && currentValues
    ? customLists.findIndex(item => sameCustomList(item, currentValues))
    : -1;

  const [selectedKey, setSelectedKey] = useState<string>(() => {
    if (initialBuiltinIdx >= 0) return `builtin:${initialBuiltinIdx}`;
    if (initialUserIdx >= 0) return `user:${initialUserIdx}`;
    return 'new';
  });
  const [draftText, setDraftText] = useState<string>(() => {
    if (initialBuiltinIdx >= 0) return builtinCustomSortLists[initialBuiltinIdx]!.values.join('\n');
    if (initialUserIdx >= 0) return customLists[initialUserIdx]!.join('\n');
    return '';
  });
  const [uncontrolledImportText, setUncontrolledImportText] = useState('');
  const [importError, setImportError] = useState('');

  const importRangeText = controlledImportText ?? uncontrolledImportText;
  const setImportRangeText = (next: string) => {
    setImportError('');
    if (onImportRangeTextChange) onImportRangeTextChange(next);
    else setUncontrolledImportText(next);
  };

  const isBuiltin = selectedKey.startsWith('builtin:');
  const userIndex = selectedKey.startsWith('user:') ? Number(selectedKey.slice(5)) : -1;
  const isUserList = userIndex >= 0 && userIndex < customLists.length;
  const parsedEntries = parseCustomEntries(draftText);

  const selectEntry = (key: string, entries: string) => {
    setSelectedKey(key);
    setDraftText(entries);
    setImportError('');
  };

  const handleAdd = () => {
    if (isBuiltin || parsedEntries.length < 2) return;
    if (isUserList) {
      const next = customLists.map((list, idx) => (idx === userIndex ? parsedEntries : list));
      onSaveCustomLists(next);
      return;
    }
    const existingIdx = customLists.findIndex(list => sameCustomList(list, parsedEntries));
    if (existingIdx >= 0) {
      selectEntry(`user:${existingIdx}`, parsedEntries.join('\n'));
      return;
    }
    if (customLists.length >= maxCustomLists) {
      setImportError(`You can save up to ${maxCustomLists} custom lists.`);
      return;
    }
    const next = [...customLists, parsedEntries];
    onSaveCustomLists(next);
    selectEntry(`user:${next.length - 1}`, parsedEntries.join('\n'));
  };

  const handleDelete = () => {
    if (!isUserList) return;
    const next = customLists.filter((_, idx) => idx !== userIndex);
    onSaveCustomLists(next);
    selectEntry('new', '');
  };

  const handleImport = () => {
    if (!onImportRange) return;
    const result = onImportRange(importRangeText);
    if (!result.ok) {
      setImportError(result.error);
      return;
    }
    const existingIdx = customLists.findIndex(list => sameCustomList(list, result.entries));
    if (existingIdx >= 0) {
      selectEntry(`user:${existingIdx}`, result.entries.join('\n'));
      return;
    }
    if (customLists.length >= maxCustomLists) {
      setImportError(`You can save up to ${maxCustomLists} custom lists.`);
      return;
    }
    const next = [...customLists, result.entries];
    onSaveCustomLists(next);
    selectEntry(`user:${next.length - 1}`, result.entries.join('\n'));
  };

  const handleSubmit = (event: FormEvent) => {
    event.preventDefault();
    if (isBuiltin) {
      const idx = Number(selectedKey.slice(8));
      if (onSelect) onSelect(builtinCustomSortLists[idx]?.values);
      else onCancel();
      return;
    }
    if (isUserList) {
      if (parsedEntries.length >= 2 && !sameCustomList(parsedEntries, customLists[userIndex]!)) {
        const next = customLists.map((list, idx) => (idx === userIndex ? parsedEntries : list));
        onSaveCustomLists(next);
        if (onSelect) onSelect(parsedEntries);
        else onCancel();
      } else {
        if (onSelect) onSelect(customLists[userIndex]);
        else onCancel();
      }
      return;
    }
    if (parsedEntries.length >= 2) {
      const existingIdx = customLists.findIndex(list => sameCustomList(list, parsedEntries));
      if (existingIdx === -1) {
        if (customLists.length >= maxCustomLists) {
          setImportError(`You can save up to ${maxCustomLists} custom lists.`);
          return;
        }
        onSaveCustomLists([...customLists, parsedEntries]);
      }
      if (onSelect) onSelect(parsedEntries);
      else onCancel();
      return;
    }
    onCancel();
  };

  return (
    <ModalDialog
      title="Custom Lists"
      className="custom-lists-dialog"
      stopCancelPropagation
      stopSubmitPropagation
      suspended={suspended}
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions onCancel={onCancel} />}
    >
      <div className="custom-lists-body">
        <div className="custom-lists-pane">
          <span className="custom-lists-heading">Custom lists:</span>
          <div className="custom-lists-items" role="listbox" aria-label="Custom lists">
            <button
              type="button"
              role="option"
              aria-selected={selectedKey === 'new'}
              className={'custom-list-item' + (selectedKey === 'new' ? ' selected' : '')}
              onClick={() => selectEntry('new', '')}
            >
              NEW LIST
            </button>
            {builtinCustomSortLists.map((item, idx) => (
              <button
                key={item.id}
                type="button"
                role="option"
                aria-selected={selectedKey === `builtin:${idx}`}
                className={'custom-list-item' + (selectedKey === `builtin:${idx}` ? ' selected' : '')}
                onClick={() => selectEntry(`builtin:${idx}`, item.values.join('\n'))}
              >
                {item.label}
              </button>
            ))}
            {customLists.map((list, idx) => (
              <button
                key={'user-' + idx}
                type="button"
                role="option"
                aria-selected={selectedKey === `user:${idx}`}
                className={'custom-list-item' + (selectedKey === `user:${idx}` ? ' selected' : '')}
                onClick={() => selectEntry(`user:${idx}`, list.join('\n'))}
              >
                {list.join(', ')}
              </button>
            ))}
          </div>
        </div>
        <div className="custom-lists-pane">
          <span className="custom-lists-heading">List entries:</span>
          <textarea
            className="custom-lists-preview"
            aria-label="List entries"
            disabled={isBuiltin}
            placeholder="Type each entry on a new line..."
            value={draftText}
            onChange={event => {
              setDraftText(event.currentTarget.value);
              setImportError('');
            }}
          />
        </div>
        <div className="custom-lists-side-actions">
          <button type="button" disabled={isBuiltin || parsedEntries.length < 2} onClick={handleAdd}>Add</button>
          <button type="button" disabled={!isUserList} onClick={handleDelete}>Delete</button>
        </div>
      </div>
      <p className="custom-lists-hint">Press Enter to separate list entries.</p>
      {onImportRange && (
        <div className="custom-lists-import-row">
          <label htmlFor="custom-lists-import-range">Import list from cells:</label>
          <div className="custom-lists-import-field">
            <input
              id="custom-lists-import-range"
              type="text"
              value={importRangeText}
              onChange={event => setImportRangeText(event.currentTarget.value)}
            />
            {onPickImportRange && (
              <button
                type="button"
                className="range-pick-trigger"
                aria-label="Select cells to import"
                title="Select cells to import"
                onClick={onPickImportRange}
              >
                ...
              </button>
            )}
          </div>
          <button
            type="button"
            disabled={!importRangeText.trim()}
            onClick={handleImport}
          >
            Import
          </button>
        </div>
      )}
      {importError && <p className="dialog-error" role="alert">{importError}</p>}
    </ModalDialog>
  );
}
