import { useLayoutEffect, useRef, useState, type FormEvent, type RefObject } from 'react';
import type { SheetDocument, SortLevel, SortOn, WorkbookDocument } from '../../core/workbook';
import { builtinCustomSortLists, sortColumnColors, sortColumnIcons, sortKeyFor } from '../../application/data-commands';
import { columnLetters } from '../../core/formula-references';
import { lastColumn, lastRow } from '../../core/workbook-names';
import { DialogTitleBar } from '../dialogs/DialogTitleBar';
import { DialogActions } from '../dialogs/DialogActions';

export interface SortDraft {
  readonly levels: readonly SortLevel[];
  readonly header: boolean;
  readonly caseSensitive: boolean;
}
export interface SortExtent {
  readonly row: number;
  readonly column: number;
  readonly rows: number;
  readonly columns: number;
}

function useModal(): RefObject<HTMLDialogElement | null> {
  const dialog = useRef<HTMLDialogElement>(null);
  useLayoutEffect(() => { if (!dialog.current!.open) dialog.current!.showModal(); }, []);
  return dialog;
}

function headerLabel(sheet: SheetDocument, row: number, column: number): string {
  const cell = sheet.cells.find(item => item.row === row && item.column === column);
  return cell?.content.kind === 'text' && cell.content.value.length > 0 ? cell.content.value : 'Column ' + columnLetters(column);
}

function isTextColumn(sheet: SheetDocument, range: SortExtent, column: number, header: boolean): boolean {
  const first = header ? range.row + 1 : range.row;
  const last = lastRow(range);
  let allText = true;
  let anyValue = false;
  for (const cell of sheet.cells) {
    if (cell.row < first || cell.row > last || cell.column !== column) continue;
    const key = sortKeyFor(cell, cell.row);
    if (key.kind === 'blank') continue;
    anyValue = true;
    if (key.kind !== 'text') allText = false;
  }
  return anyValue && allText;
}

function sameCustomList(left: readonly string[], right: readonly string[]): boolean {
  return left.length === right.length && left.every((val, idx) => val === right[idx]);
}

function parseCustomEntries(text: string): string[] {
  return text
    .split(/[\r\n,]+/u)
    .map(item => item.trim())
    .filter(item => item.length > 0 && item.length <= 256);
}

function CustomListsDialog({ currentValues, customLists, onSaveCustomLists, onSelect, onCancel }: {
  readonly currentValues: readonly string[] | undefined;
  readonly customLists: readonly (readonly string[])[];
  readonly onSaveCustomLists: (next: readonly (readonly string[])[]) => void;
  readonly onSelect: (values: readonly string[] | undefined) => void;
  readonly onCancel: () => void;
}) {
  const dialog = useModal();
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

  const isBuiltin = selectedKey.startsWith('builtin:');
  const userIndex = selectedKey.startsWith('user:') ? Number(selectedKey.slice(5)) : -1;
  const isUserList = userIndex >= 0 && userIndex < customLists.length;
  const parsedEntries = parseCustomEntries(draftText);

  const selectEntry = (key: string, entries: string) => {
    setSelectedKey(key);
    setDraftText(entries);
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

  const handleSubmit = (event: FormEvent) => {
    event.preventDefault();
    if (isBuiltin) {
      const idx = Number(selectedKey.slice(8));
      onSelect(builtinCustomSortLists[idx]?.values);
      return;
    }
    if (isUserList) {
      if (parsedEntries.length >= 2 && !sameCustomList(parsedEntries, customLists[userIndex]!)) {
        const next = customLists.map((list, idx) => (idx === userIndex ? parsedEntries : list));
        onSaveCustomLists(next);
        onSelect(parsedEntries);
      } else {
        onSelect(customLists[userIndex]);
      }
      return;
    }
    if (parsedEntries.length >= 2) {
      const existingIdx = customLists.findIndex(list => sameCustomList(list, parsedEntries));
      if (existingIdx === -1) onSaveCustomLists([...customLists, parsedEntries]);
      onSelect(parsedEntries);
      return;
    }
    onCancel();
  };

  return <dialog ref={dialog} className="paste-dialog custom-lists-dialog" aria-label="Custom Lists"
    onCancel={event => { event.preventDefault(); onCancel(); }}>
    <form onSubmit={handleSubmit}>
      <DialogTitleBar><h2>Custom Lists</h2>
        <button type="button" className="format-dialog-close" aria-label="Close Custom Lists" onClick={onCancel}>×</button>
      </DialogTitleBar>
      <div className="custom-lists-body">
        <div className="custom-lists-pane">
          <span className="custom-lists-heading">Custom lists:</span>
          <div className="custom-lists-items" role="listbox" aria-label="Custom lists">
            <button type="button" role="option" aria-selected={selectedKey === 'new'}
              className={'custom-list-item' + (selectedKey === 'new' ? ' selected' : '')}
              onClick={() => selectEntry('new', '')}>NEW LIST</button>
            {builtinCustomSortLists.map((item, idx) => <button key={item.id} type="button" role="option"
              aria-selected={selectedKey === `builtin:${idx}`}
              className={'custom-list-item' + (selectedKey === `builtin:${idx}` ? ' selected' : '')}
              onClick={() => selectEntry(`builtin:${idx}`, item.values.join('\n'))}>{item.label}</button>)}
            {customLists.map((list, idx) => <button key={'user-' + idx} type="button" role="option"
              aria-selected={selectedKey === `user:${idx}`}
              className={'custom-list-item' + (selectedKey === `user:${idx}` ? ' selected' : '')}
              onClick={() => selectEntry(`user:${idx}`, list.join('\n'))}>{list.join(', ')}</button>)}
          </div>
        </div>
        <div className="custom-lists-pane">
          <span className="custom-lists-heading">List entries:</span>
          <textarea className="custom-lists-preview" aria-label="List entries"
            disabled={isBuiltin}
            placeholder="Type each entry on a new line..."
            value={draftText}
            onChange={event => setDraftText(event.currentTarget.value)} />
        </div>
        <div className="custom-lists-side-actions">
          <button type="button" disabled={isBuiltin || parsedEntries.length < 2} onClick={handleAdd}>Add</button>
          <button type="button" disabled={!isUserList} onClick={handleDelete}>Delete</button>
        </div>
      </div>
      <DialogActions onCancel={onCancel} />
    </form>
  </dialog>;
}

/** The desktop multi-level Sort, Sort Options and Sort Warning dialogs. */
export function SortDialog({ document, sheet, range, draft, customLists, onSaveCustomLists, onSubmit, onOptions, onCancel }: {
  document: WorkbookDocument;
  sheet: SheetDocument;
  range: SortExtent;
  draft: SortDraft;
  customLists: readonly (readonly string[])[];
  onSaveCustomLists: (next: readonly (readonly string[])[]) => void;
  onSubmit: (draft: SortDraft) => void;
  onOptions: (draft: SortDraft) => void;
  onCancel: () => void;
}) {
  const dialog = useModal();
  const [levels, setLevels] = useState<readonly SortLevel[]>(() => draft.levels);
  const [activeIndex, setActiveIndex] = useState(0);
  const [header, setHeader] = useState(draft.header);
  const [customModalIndex, setCustomModalIndex] = useState<number>();

  const maxCol = lastColumn(range);
  const labels = new Map<number, string>();
  const used = new Map<string, number>();
  for (let index = range.column; index <= maxCol; index++) {
    const label = header ? headerLabel(sheet, range.row, index) : 'Column ' + columnLetters(index);
    labels.set(index, label);
    used.set(label.toLowerCase(), (used.get(label.toLowerCase()) ?? 0) + 1);
  }

  const updateLevel = (index: number, patch: Partial<SortLevel>) => {
    setLevels(current => current.map((item, idx) => (idx === index ? { ...item, ...patch } : item)));
  };

  const handleChangeColumn = (index: number, nextColumn: number) => {
    const item = levels[index]!;
    if (item.on === 'values') {
      updateLevel(index, { column: nextColumn });
      return;
    }
    if (item.on === 'icon') {
      const icons = sortColumnIcons(document, sheet, range, nextColumn, header);
      updateLevel(index, { column: nextColumn, icon: icons[0]?.key ?? '' });
      return;
    }
    const colors = sortColumnColors(sheet, range, nextColumn, header, document);
    const list = item.on === 'cellColor' ? colors.fills : colors.fonts;
    updateLevel(index, { column: nextColumn, color: list[0] ?? '' });
  };

  const handleChangeSortOn = (index: number, nextOn: SortOn) => {
    const item = levels[index]!;
    if (nextOn === 'values') {
      setLevels(current => current.map((entry, idx) =>
        idx === index ? { column: entry.column, on: 'values', ascending: entry.ascending } : entry));
      return;
    }
    if (nextOn === 'icon') {
      const icons = sortColumnIcons(document, sheet, range, item.column, header);
      setLevels(current => current.map((entry, idx) =>
        idx === index ? { column: entry.column, on: 'icon', ascending: true, icon: icons[0]?.key ?? '' } : entry));
      return;
    }
    const colors = sortColumnColors(sheet, range, item.column, header, document);
    const list = nextOn === 'cellColor' ? colors.fills : colors.fonts;
    setLevels(current => current.map((entry, idx) =>
      idx === index ? { column: entry.column, on: nextOn, ascending: true, color: list[0] ?? '' } : entry));
  };

  const addLevel = () => {
    const usedCols = new Set(levels.map(l => l.column));
    let nextColumn = range.column;
    for (let col = range.column; col <= maxCol; col++) {
      if (!usedCols.has(col)) { nextColumn = col; break; }
    }
    const next: SortLevel = { column: nextColumn, on: 'values', ascending: true };
    setLevels(current => [...current, next]);
    setActiveIndex(levels.length);
  };

  const deleteLevel = () => {
    if (levels.length === 0) return;
    setLevels(current => current.filter((_, idx) => idx !== activeIndex));
    setActiveIndex(idx => Math.max(0, Math.min(idx, levels.length - 2)));
  };

  const copyLevel = () => {
    if (levels.length === 0) return;
    const chosen = levels[activeIndex] ?? levels[0]!;
    const copy: SortLevel = { ...chosen };
    setLevels(current => [...current.slice(0, activeIndex + 1), copy, ...current.slice(activeIndex + 1)]);
    setActiveIndex(activeIndex + 1);
  };

  const moveLevel = (delta: -1 | 1) => {
    const target = activeIndex + delta;
    if (target < 0 || target >= levels.length) return;
    setLevels(current => {
      const next = [...current];
      const [moved] = next.splice(activeIndex, 1);
      next.splice(target, 0, moved!);
      return next;
    });
    setActiveIndex(target);
  };

  const submit = (event: FormEvent) => {
    event.preventDefault();
    onSubmit({ levels, header, caseSensitive: draft.caseSensitive });
  };

  return <>
    <dialog ref={dialog} className="paste-dialog sort-dialog" aria-label="Sort"
      onCancel={event => { event.preventDefault(); onCancel(); }}>
      <form onSubmit={submit}>
        <DialogTitleBar><h2>Sort</h2>
          <button type="button" className="format-dialog-close" aria-label="Close Sort" onClick={onCancel}>×</button>
        </DialogTitleBar>
        <div className="sort-tools">
          <div className="sort-tool-buttons">
            <button type="button" onClick={addLevel}>Add Level</button>
            <button type="button" disabled={levels.length === 0} onClick={deleteLevel}>Delete Level</button>
            <button type="button" disabled={levels.length === 0} onClick={copyLevel}>Copy Level</button>
            <button type="button" aria-label="Move Up" title="Move Up" disabled={levels.length <= 1 || activeIndex <= 0} onClick={() => moveLevel(-1)}>▲</button>
            <button type="button" aria-label="Move Down" title="Move Down" disabled={levels.length <= 1 || activeIndex >= levels.length - 1} onClick={() => moveLevel(1)}>▼</button>
            <button type="button" className="sort-options" onClick={() => onOptions({ levels, header, caseSensitive: draft.caseSensitive })}>Options...</button>
          </div>
          <label><input type="checkbox" aria-label="My data has headers" checked={header}
            onChange={event => setHeader(event.currentTarget.checked)} /> My data has headers</label>
        </div>
        <div className="sort-grid">
          <span />
          <span>Column</span><span>Sort On</span><span>Order</span>
          {levels.map((level, index) => {
            const suffix = index === 0 ? '' : ' ' + (index + 1);
            const textOrder = isTextColumn(sheet, range, level.column, header);
            const colors = level.on === 'cellColor' || level.on === 'fontColor'
              ? sortColumnColors(sheet, range, level.column, header, document)
              : undefined;
            const icons = level.on === 'icon'
              ? sortColumnIcons(document, sheet, range, level.column, header)
              : undefined;
            const palette = level.on === 'cellColor' ? (colors?.fills ?? []) : (colors?.fonts ?? []);
            const activeCustom = level.customList && level.customList.length >= 2 ? level.customList : undefined;
            const builtinLabel = activeCustom
              ? builtinCustomSortLists.find(list => sameCustomList(list.values, activeCustom))?.label
              : undefined;
            const customLabel = activeCustom ? (builtinLabel ?? activeCustom.join(', ')) : undefined;
            const customReverseLabel = activeCustom ? [...activeCustom].reverse().join(', ') : undefined;

            return <div key={index} className={'sort-level-row' + (index === activeIndex ? ' sort-level-active' : '')}
              onClick={() => setActiveIndex(index)}>
              <span className="sort-row-label">{index === 0 ? 'Sort by' : 'Then by'}</span>
              <select aria-label={'Sort column' + suffix} value={level.column} autoFocus={index === 0}
                onFocus={() => setActiveIndex(index)}
                onChange={event => handleChangeColumn(index, Number(event.currentTarget.value))}>
                {[...labels].map(([colIdx, label]) => <option key={colIdx} value={colIdx}>
                  {(used.get(label.toLowerCase()) ?? 0) > 1 ? label + ' (' + columnLetters(colIdx) + ')' : label}
                </option>)}
              </select>
              <select aria-label={'Sort on' + suffix} value={level.on}
                onFocus={() => setActiveIndex(index)}
                onChange={event => handleChangeSortOn(index, event.currentTarget.value as SortOn)}>
                <option value="values">Cell Values</option>
                <option value="cellColor">Cell Color</option>
                <option value="fontColor">Font Color</option>
                <option value="icon">Conditional Formatting Icon</option>
              </select>
              {level.on === 'values'
                ? <select aria-label={'Sort order' + suffix}
                    value={activeCustom ? (level.ascending ? 'custom-asc' : 'custom-desc') : (level.ascending ? 'asc' : 'desc')}
                    onFocus={() => setActiveIndex(index)}
                    onChange={event => {
                      const val = event.currentTarget.value;
                      if (val === 'custom') {
                        setCustomModalIndex(index);
                        return;
                      }
                      if (val === 'asc' || val === 'desc') {
                        setLevels(current => current.map((entry, idx) => {
                          if (idx !== index) return entry;
                          const { customList: _removed, ...rest } = entry;
                          return { ...rest, ascending: val === 'asc' };
                        }));
                        return;
                      }
                      updateLevel(index, { ascending: val === 'custom-asc' });
                    }}>
                    {activeCustom
                      ? <>
                          <option value="custom-asc">{customLabel}</option>
                          <option value="custom-desc">{customReverseLabel}</option>
                          <option value="asc">{textOrder ? 'A to Z' : 'Smallest to Largest'}</option>
                          <option value="desc">{textOrder ? 'Z to A' : 'Largest to Smallest'}</option>
                        </>
                      : <>
                          <option value="asc">{textOrder ? 'A to Z' : 'Smallest to Largest'}</option>
                          <option value="desc">{textOrder ? 'Z to A' : 'Largest to Smallest'}</option>
                        </>}
                    <option value="custom">Custom List...</option>
                  </select>
                : level.on === 'icon'
                  ? <div className="sort-color-order-cell">
                      <select aria-label={'Sort icon' + suffix} value={level.icon ?? ''}
                        onFocus={() => setActiveIndex(index)}
                        onChange={event => updateLevel(index, { icon: event.currentTarget.value })}>
                        <option value="">No Cell Icon</option>
                        {(icons ?? []).map(opt => <option key={opt.key} value={opt.key}>{opt.label}</option>)}
                      </select>
                      <select aria-label={'Sort order' + suffix} value={level.ascending ? 'asc' : 'desc'}
                        onFocus={() => setActiveIndex(index)}
                        onChange={event => updateLevel(index, { ascending: event.currentTarget.value === 'asc' })}>
                        <option value="asc">On Top</option>
                        <option value="desc">On Bottom</option>
                      </select>
                    </div>
                  : <div className="sort-color-order-cell">
                      <select aria-label={'Sort color' + suffix} value={level.color ?? ''}
                        onFocus={() => setActiveIndex(index)}
                        onChange={event => updateLevel(index, { color: event.currentTarget.value })}>
                        <option value="">{level.on === 'cellColor' ? 'No Fill' : 'Automatic'}</option>
                        {palette.map(rgb => <option key={rgb} value={rgb}>#{rgb}</option>)}
                      </select>
                      <select aria-label={'Sort order' + suffix} value={level.ascending ? 'asc' : 'desc'}
                        onFocus={() => setActiveIndex(index)}
                        onChange={event => updateLevel(index, { ascending: event.currentTarget.value === 'asc' })}>
                        <option value="asc">On Top</option>
                        <option value="desc">On Bottom</option>
                      </select>
                    </div>}
            </div>;
          })}
        </div>
        <DialogActions onCancel={onCancel} />
      </form>
    </dialog>
    {customModalIndex !== undefined && <CustomListsDialog
      currentValues={levels[customModalIndex]?.customList}
      customLists={customLists}
      onSaveCustomLists={onSaveCustomLists}
      onSelect={values => {
        const target = customModalIndex;
        setCustomModalIndex(undefined);
        setLevels(current => current.map((entry, idx) => {
          if (idx !== target) return entry;
          if (!values) {
            const { customList: _removed, ...rest } = entry;
            return rest;
          }
          return { ...entry, customList: values, ascending: true };
        }));
      }}
      onCancel={() => setCustomModalIndex(undefined)}
    />}
  </>;
}

export function SortOptionsDialog({ caseSensitive, onSubmit, onCancel }: {
  caseSensitive: boolean;
  onSubmit: (caseSensitive: boolean) => void;
  onCancel: () => void;
}) {
  const dialog = useModal();
  const [sensitive, setSensitive] = useState(caseSensitive);
  return <dialog ref={dialog} className="paste-dialog sort-options-dialog" aria-label="Sort Options"
    onCancel={event => { event.preventDefault(); onCancel(); }}>
    <form onSubmit={event => { event.preventDefault(); onSubmit(sensitive); }}>
      <DialogTitleBar><h2>Sort Options</h2>
        <button type="button" className="format-dialog-close" aria-label="Close Sort Options" onClick={onCancel}>×</button>
      </DialogTitleBar>
      <label className="sort-check"><input type="checkbox" aria-label="Case sensitive" checked={sensitive}
        onChange={event => setSensitive(event.currentTarget.checked)} /> Case sensitive</label>
      <h3 className="sort-heading">Orientation</h3>
      <label className="sort-check"><input type="radio" name="sort-orientation" aria-label="Sort top to bottom"
        defaultChecked /> Sort top to bottom</label>
      <DialogActions onCancel={onCancel} />
    </form>
  </dialog>;
}

export function SortWarningDialog({ selection, region, onChoose, onCancel }: {
  selection: SortExtent;
  region: SortExtent;
  onChoose: (expand: boolean) => void;
  onCancel: () => void;
}) {
  const dialog = useModal();
  const [expand, setExpand] = useState(true);
  const selectionBox = columnLetters(selection.column) + selection.row + ':' +
    columnLetters(lastColumn(selection)) + lastRow(selection);
  const regionBox = columnLetters(region.column) + region.row + ':' + columnLetters(lastColumn(region)) + lastRow(region);
  return <dialog ref={dialog} className="paste-dialog sort-warning-dialog" aria-label="Sort Warning"
    onCancel={event => { event.preventDefault(); onCancel(); }}>
    <form onSubmit={event => { event.preventDefault(); onChoose(expand); }}>
      <DialogTitleBar><h2>Sort Warning</h2>
        <button type="button" className="format-dialog-close" aria-label="Close Sort Warning" onClick={onCancel}>×</button>
      </DialogTitleBar>
      <p>There is data next to {selectionBox}. Choose which data to sort.</p>
      <label className="sort-check"><input type="radio" name="sort-range" aria-label="Expand the selection"
        checked={expand} onChange={() => setExpand(true)} /> Expand the selection</label>
      <label className="sort-check"><input type="radio" name="sort-range" aria-label="Continue with the current selection"
        checked={!expand} onChange={() => setExpand(false)} /> Continue with the current selection</label>
      <p className="sort-preview">{expand ? 'Sort range: ' + regionBox :
        'Sort range: ' + selectionBox + '. Adjacent columns will stay in place.'}</p>
      <DialogActions confirmLabel="Sort" onCancel={onCancel} />
    </form>
  </dialog>;
}
