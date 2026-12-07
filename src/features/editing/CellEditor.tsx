import { useEffect, useId, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import type { WorkbookDocument } from '../../core/workbook';
import type { TextSelection } from '../formulas/reference-pick';
import { applyAutoComplete, formulaAutoComplete, type AutoCompleteItem, type AutoCompleteKind, type AutoCompleteResult } from './formula-autocomplete';
import { formulaHint } from './formula-hints';
import type { AfterEditKey, EditSurface } from './useWorksheetEditing';

export interface CellEditorHighlight {
  readonly start: number;
  readonly end: number;
  readonly color: string;
}

export interface CellEditorProps {
  readonly surface: EditSurface;
  readonly active: boolean;
  readonly value: string;
  readonly label: string;
  readonly onStart: () => void;
  readonly onChange: (text: string) => void;
  readonly onCommit: (move?: AfterEditKey, reverse?: boolean) => void;
  readonly onBlur: () => void;
  readonly onCancel: () => void;
  readonly onComposition: (active: boolean) => void;
  readonly isComposing: () => boolean;
  readonly direct: boolean;
  readonly functionDraft?: boolean;
  readonly selectText?: TextSelection;
  readonly separator: ',' | ';';
  readonly textFormat: boolean;
  readonly highlights?: readonly CellEditorHighlight[] | undefined;
  readonly document?: WorkbookDocument;
  readonly targetLocation?: { readonly sheetId: string; readonly row: number; readonly column: number };
  readonly onKeepCaret: () => void;
  readonly onPasteName?: () => void;
}

function AutoCompleteGlyph({ kind }: { readonly kind: AutoCompleteKind }) {
  if (kind === 'function') {
    return <span className="formula-autocomplete-icon formula-autocomplete-icon-fx" aria-hidden="true">fx</span>;
  }
  if (kind === 'column') {
    return <span className="formula-autocomplete-icon formula-autocomplete-icon-col" aria-hidden="true">(…)</span>;
  }
  if (kind === 'specifier') {
    return <span className="formula-autocomplete-icon" aria-hidden="true" />;
  }
  return (
    <span className="formula-autocomplete-icon" aria-hidden="true">
      <svg width="14" height="12" viewBox="0 0 14 12" fill="none" stroke="currentColor" strokeWidth="1.1">
        <rect x="0.75" y="0.75" width="12.5" height="10.5" rx="1" />
        <path d="M0.75 4.5h12.5M4.75 0.75v10.5M9.25 0.75v10.5" />
        {kind === 'name'
          ? <rect x="4.75" y="4.5" width="4.5" height="3.75" fill="#5ca8ff" stroke="none" />
          : <rect x="1" y="1" width="12" height="3.2" fill="#5ca8ff" stroke="none" />}
      </svg>
    </span>
  );
}

export function CellEditor(props: CellEditorProps) {
  const node = useRef<HTMLTextAreaElement>(null);
  const backdrop = useRef<HTMLDivElement>(null);
  const tip = useRef<HTMLDivElement>(null);
  const popupRef = useRef<HTMLDivElement>(null);
  const itemRefs = useRef<(HTMLLIElement | null)[]>([]);
  const pendingCaretRef = useRef<number | null>(null);
  const tipId = useId();
  const listId = useId();
  const [caret, setCaret] = useState<number | null>(null);
  const [selectedIndex, setSelectedIndex] = useState(0);
  const [dismissedKey, setDismissedKey] = useState<string | null>(null);
  const hint = props.active && caret !== null && !props.textFormat ? formulaHint(props.value, caret, props.separator) : undefined;
  const rawAutoComplete = useMemo(
    () => (props.active && caret !== null && !props.textFormat && props.document
      ? formulaAutoComplete(props.value, caret, props.document, props.targetLocation)
      : undefined),
    [props.active, caret, props.textFormat, props.document, props.value, props.targetLocation],
  );
  const currentKey = `${props.value}\0${caret ?? -1}`;
  const autoComplete = rawAutoComplete && dismissedKey !== currentKey ? rawAutoComplete : undefined;
  const clampedIndex = autoComplete ? Math.min(selectedIndex, autoComplete.items.length - 1) : 0;
  const itemsSignature = autoComplete?.items.map(i => `${i.kind}:${i.label}`).join('\n') ?? '';

  useEffect(() => {
    setSelectedIndex(0);
  }, [itemsSignature]);

  useLayoutEffect(() => {
    if (!autoComplete) return;
    itemRefs.current[clampedIndex]?.scrollIntoView({ block: 'nearest' });
  }, [autoComplete, clampedIndex]);

  const activeHighlights = useMemo(
    () => (props.active && !props.textFormat && props.highlights?.length ? props.highlights : []),
    [props.active, props.textFormat, props.highlights],
  );

  useLayoutEffect(() => {
    if (props.surface !== 'inline' && !props.functionDraft) return;
    const input = node.current!;
    input.focus({ preventScroll: true });
    const position = input.value.length - (props.functionDraft ? 1 : 0);
    input.setSelectionRange(position, position);
    setCaret(input.selectionStart);
  }, [props.surface, props.functionDraft]);

  useLayoutEffect(() => {
    if (!props.selectText) return;
    const input = node.current!;
    input.focus({ preventScroll: true });
    input.setSelectionRange(props.selectText.start, props.selectText.end);
    setCaret(props.selectText.start);
  }, [props.selectText]);

  useLayoutEffect(() => {
    const pos = pendingCaretRef.current;
    if (pos !== null && node.current) {
      pendingCaretRef.current = null;
      node.current.focus({ preventScroll: true });
      node.current.setSelectionRange(pos, pos);
      setCaret(pos);
    }
    if (backdrop.current && node.current) {
      backdrop.current.scrollLeft = node.current.scrollLeft;
    }
  }, [props.value, activeHighlights, props.selectText]);

  useLayoutEffect(() => {
    if (!hint && !autoComplete) return;
    const input = node.current!;
    const clip = input.closest('.inline-editor-layer');
    function position() {
      const editor = input.getBoundingClientRect();
      const viewport = document.documentElement;
      const visible = (clip ?? viewport).getBoundingClientRect();
      const editorVisible = editor.bottom > visible.top && editor.top < visible.bottom &&
        editor.right > visible.left && editor.left < visible.right;

      let popupTop = editor.bottom + 2;
      const hintEl = tip.current;
      if (hint && hintEl) {
        hintEl.style.visibility = editorVisible ? 'visible' : 'hidden';
        hintEl.style.left = Math.max(4, Math.min(editor.left, viewport.clientWidth - hintEl.offsetWidth - 4)) + 'px';
        const below = editor.bottom + 2;
        const placedTop = below + hintEl.offsetHeight <= viewport.clientHeight - 4
          ? below : Math.max(4, editor.top - hintEl.offsetHeight - 2);
        hintEl.style.top = placedTop + 'px';
        if (placedTop >= editor.bottom) {
          popupTop = placedTop + hintEl.offsetHeight + 2;
        }
      }

      const acEl = popupRef.current;
      if (autoComplete && acEl) {
        acEl.style.visibility = editorVisible ? 'visible' : 'hidden';
        acEl.style.left = Math.max(4, Math.min(editor.left, viewport.clientWidth - acEl.offsetWidth - 4)) + 'px';
        const fitsBelow = popupTop + acEl.offsetHeight <= viewport.clientHeight - 4;
        const finalTop = fitsBelow
          ? popupTop
          : Math.max(4, (hint && hintEl ? parseFloat(hintEl.style.top) : editor.top) - acEl.offsetHeight - 2);
        acEl.style.top = finalTop + 'px';
      }
    }
    position();
    let frame = 0;
    function schedule() {
      cancelAnimationFrame(frame);
      frame = requestAnimationFrame(position);
    }
    window.addEventListener('resize', schedule);
    window.addEventListener('scroll', schedule, true);
    return () => {
      cancelAnimationFrame(frame);
      window.removeEventListener('resize', schedule);
      window.removeEventListener('scroll', schedule, true);
    };
  }, [hint, autoComplete, clampedIndex]);

  function trackCaret(input: HTMLTextAreaElement) {
    if (document.activeElement === input && !props.isComposing()) setCaret(input.selectionStart);
  }

  function acceptAutoComplete(result: AutoCompleteResult, item: AutoCompleteItem) {
    const next = applyAutoComplete(props.value, result, item);
    pendingCaretRef.current = next.caret;
    setDismissedKey(null);
    props.onChange(next.text);
    setCaret(next.caret);
  }

  function keyDown(event: KeyboardEvent<HTMLTextAreaElement>) {
    const key = event.key;
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if (props.isComposing()) {
      if (key === 'Enter' || key === 'Tab' || key === 'Escape') event.preventDefault();
      return;
    }
    if (autoComplete && !event.ctrlKey && !event.metaKey && !event.altKey) {
      if (key === 'ArrowDown') {
        event.preventDefault();
        setSelectedIndex(i => (i + 1) % autoComplete.items.length);
        return;
      }
      if (key === 'ArrowUp') {
        event.preventDefault();
        setSelectedIndex(i => (i - 1 + autoComplete.items.length) % autoComplete.items.length);
        return;
      }
      if (key === 'Tab') {
        event.preventDefault();
        const chosen = autoComplete.items[clampedIndex] ?? autoComplete.items[0]!;
        acceptAutoComplete(autoComplete, chosen);
        return;
      }
      if (key === 'Escape') {
        event.preventDefault();
        setDismissedKey(currentKey);
        return;
      }
    }
    if (key === 'Escape') {
      event.preventDefault();
      props.onCancel();
    } else if (key === 'Enter' || key === 'Tab') {
      event.preventDefault();
      props.onCommit(key, event.shiftKey);
    } else if (props.direct && key === 'F2') {
      event.preventDefault();
      props.onKeepCaret();
    } else if (props.direct && !event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey &&
        (key === 'ArrowUp' || key === 'ArrowDown' || key === 'ArrowLeft' || key === 'ArrowRight')) {
      event.preventDefault();
      props.onCommit(key);
    } else if (key === 'F3' && !event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey && props.onPasteName) {
      event.preventDefault();
      props.onPasteName();
    }
  }

  const hasHighlights = activeHighlights.length > 0;
  const renderedTokens = useMemo<ReactNode>(() => {
    if (!hasHighlights) return null;
    const parts: ReactNode[] = [];
    let cursor = 0;
    const sorted = [...activeHighlights].sort((a, b) => a.start - b.start);
    for (let i = 0; i < sorted.length; i++) {
      const span = sorted[i]!;
      const start = Math.max(cursor, Math.min(span.start, props.value.length));
      const end = Math.max(start, Math.min(span.end, props.value.length));
      if (start > cursor) parts.push(props.value.slice(cursor, start));
      if (end > start) {
        parts.push(
          <span key={`${start}-${end}-${i}`} className="formula-highlight-token" style={{ color: span.color }}>
            {props.value.slice(start, end)}
          </span>,
        );
      }
      cursor = end;
    }
    if (cursor < props.value.length) parts.push(props.value.slice(cursor));
    return parts;
  }, [hasHighlights, activeHighlights, props.value]);

  const activeAutoCompleteItem = autoComplete?.items[clampedIndex];

  return <>
    <div className={props.surface === 'inline' ? 'inline-cell-editor-wrap' : 'formula-editor-wrap'}>
      {props.surface === 'inline' && (
        <span key="sizer" className="inline-cell-sizer" aria-hidden="true">{props.value || ' '}</span>
      )}
      {hasHighlights && <div key="backdrop" ref={backdrop} className="formula-highlight-backdrop" aria-hidden="true">{renderedTokens}</div>}
      <textarea key="editor" ref={node} rows={1}
        className={(props.surface === 'inline' ? 'inline-cell-input' : 'formula-value') + (hasHighlights ? ' has-highlights' : '')}
        aria-label={props.label}
        aria-describedby={hint ? tipId : undefined}
        aria-controls={autoComplete ? listId : undefined}
        aria-activedescendant={autoComplete ? `${listId}-opt-${clampedIndex}` : undefined}
        aria-autocomplete={autoComplete ? 'list' : undefined}
        data-cell-editor={props.surface} spellCheck={false}
        value={props.value} onFocus={event => { props.onStart(); trackCaret(event.currentTarget); }}
        onSelect={event => trackCaret(event.currentTarget)}
        onScroll={event => { if (backdrop.current) backdrop.current.scrollLeft = event.currentTarget.scrollLeft; }}
        onChange={event => { props.onChange(event.currentTarget.value); trackCaret(event.currentTarget); }}
        onKeyDown={keyDown} onBlur={event => {
          setCaret(null);
          if (!(event.relatedTarget instanceof HTMLElement) || !event.relatedTarget.dataset.cellEditor) props.onBlur();
        }} onCompositionStart={() => { props.onComposition(true); setCaret(null); }}
        onCompositionEnd={event => {
          props.onChange(event.currentTarget.value);
          props.onComposition(false);
          trackCaret(event.currentTarget);
        }} />
    </div>
    {hint && createPortal(
      <div ref={tip} id={tipId} role="tooltip" className="formula-hint">
        {hint.name}(
        {hint.parameters.map((parameter, index) => <span key={parameter}>
          {index > 0 && props.separator + ' '}
          {index === hint.active ? <strong>{parameter}</strong> : parameter}
        </span>)}
        {hint.variadic && props.separator + ' …'})
      </div>,
      document.body,
    )}
    {autoComplete && createPortal(
      <div ref={popupRef} className="formula-autocomplete">
        <ul id={listId} role="listbox" aria-label="Formula suggestions" className="formula-autocomplete-list">
          {autoComplete.items.map((item, idx) => (
            <li
              key={`${item.kind}:${item.label}`}
              id={`${listId}-opt-${idx}`}
              ref={el => { itemRefs.current[idx] = el; }}
              role="option"
              aria-selected={idx === clampedIndex}
              className={'formula-autocomplete-item' + (idx === clampedIndex ? ' selected' : '')}
              onMouseDown={event => event.preventDefault()}
              onClick={() => acceptAutoComplete(autoComplete, item)}
            >
              <AutoCompleteGlyph kind={item.kind} />
              <span className="formula-autocomplete-label">{item.label}</span>
            </li>
          ))}
        </ul>
        {activeAutoCompleteItem?.description && (
          <div className="formula-autocomplete-desc">{activeAutoCompleteItem.description}</div>
        )}
      </div>,
      document.body,
    )}
  </>;
}
