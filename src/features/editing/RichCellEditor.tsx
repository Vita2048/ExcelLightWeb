import { useLayoutEffect, useRef, type KeyboardEvent as ReactKeyboardEvent } from 'react';
import type { CellTextRun } from '../../core/rich-text';
import type { CellStyle } from '../../core/workbook';
import type { TextSelection } from '../formulas/reference-pick';
import {
  readEditorPlainText,
  readEditorSelectionOffsets,
  restoreEditorSelectionOffsets,
} from '../shared/contenteditable-selection';
import { leavesCellEditor, renderCellRuns } from './rich-cell-editor-dom';
import type { AfterEditKey, EditSurface } from './useWorksheetEditing';

export interface RichCellEditorProps {
  readonly surface: EditSurface;
  readonly active: boolean;
  readonly value: string;
  readonly runs?: readonly CellTextRun[] | undefined;
  readonly baseStyle?: CellStyle | undefined;
  readonly label: string;
  readonly selectText?: TextSelection | undefined;
  readonly direct: boolean;
  readonly onStart: () => void;
  readonly onEdit: (text: string, selection: TextSelection) => void;
  readonly onSelection: (selection: TextSelection, keepTyping: boolean) => void;
  readonly onCommit: (move?: AfterEditKey, reverse?: boolean, cse?: boolean) => void;
  readonly onBlur: () => void;
  readonly onCancel: () => void;
  readonly onComposition: (active: boolean) => void;
  readonly isComposing: () => boolean;
  readonly onFontKey: (key: 'b' | 'i' | 'u') => void;
  readonly onFormatFont: () => void;
  readonly onKeepCaret: () => void;
  readonly onWordSelect?: (selection: TextSelection, rect: DOMRect) => void;
}

export function RichCellEditor(props: RichCellEditorProps) {
  const node = useRef<HTMLDivElement>(null);
  const fromInput = useRef(false);
  const rendered = useRef('');

  useLayoutEffect(() => {
    const editor = node.current;
    if (!editor) return;
    const sig = `${props.value}\n${JSON.stringify(props.runs ?? null)}\n${JSON.stringify(props.baseStyle ?? null)}`;
    const focused = document.activeElement === editor;
    const selection = props.selectText ?? (focused ? readEditorSelectionOffsets(editor) : undefined);
    if (rendered.current !== sig || readEditorPlainText(editor) !== props.value) {
      renderCellRuns(editor, props.value, props.runs, props.baseStyle);
      rendered.current = sig;
    }
    if (!props.active) return;
    if (props.surface === 'inline' && document.activeElement !== editor && props.selectText) {
      editor.focus({ preventScroll: true });
    }
    if (selection && (document.activeElement === editor || props.selectText)) {
      if (props.selectText && document.activeElement !== editor) editor.focus({ preventScroll: true });
      restoreEditorSelectionOffsets(editor, selection.start, selection.end);
    }
  }, [props.value, props.runs, props.baseStyle, props.selectText, props.active, props.surface]);

  useLayoutEffect(() => {
    const editor = node.current;
    if (!editor) return;
    function onSelectionChange() {
      if (document.activeElement !== editor) return;
      const selection = readEditorSelectionOffsets(editor!);
      const keepTyping = fromInput.current;
      fromInput.current = false;
      props.onSelection(selection, keepTyping);
    }
    function onMouseDown(event: MouseEvent) {
      const target = event.target;
      if (!(target instanceof Element) || !target.closest('.ribbon, .ribbon-flyout, .ribbon-palette')) return;
      if (document.activeElement !== editor) return;
      props.onSelection(readEditorSelectionOffsets(editor!), true);
    }
    document.addEventListener('selectionchange', onSelectionChange);
    document.addEventListener('mousedown', onMouseDown, true);
    return () => {
      document.removeEventListener('selectionchange', onSelectionChange);
      document.removeEventListener('mousedown', onMouseDown, true);
    };
  }, [props.onSelection]);

  function keyDown(event: ReactKeyboardEvent<HTMLDivElement>) {
    const key = event.key;
    if (event.nativeEvent.isComposing || event.nativeEvent.keyCode === 229) return;
    if (props.isComposing()) {
      if (key === 'Enter' || key === 'Tab' || key === 'Escape') event.preventDefault();
      return;
    }
    const control = event.ctrlKey || event.metaKey;
    if (control && !event.altKey && !event.shiftKey && (key === 'b' || key === 'i' || key === 'u')) {
      event.preventDefault();
      event.stopPropagation();
      props.onFontKey(key);
      return;
    }
    if (control && !event.altKey && !event.shiftKey && key === '1') {
      event.preventDefault();
      event.stopPropagation();
      props.onFormatFont();
      return;
    }
    if (key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      props.onCancel();
    } else if (key === 'Enter' || key === 'Tab') {
      event.preventDefault();
      event.stopPropagation();
      const isCse = key === 'Enter' && (event.ctrlKey || event.metaKey) && event.shiftKey;
      props.onCommit(key, event.shiftKey, isCse);
    } else if (props.direct && key === 'F2') {
      event.preventDefault();
      props.onKeepCaret();
    } else if (props.direct && !event.shiftKey && !control && !event.altKey &&
        (key === 'ArrowUp' || key === 'ArrowDown' || key === 'ArrowLeft' || key === 'ArrowRight')) {
      event.preventDefault();
      event.stopPropagation();
      props.onCommit(key);
    }
  }

  const base = props.baseStyle;
  return <div
    ref={node}
    role="textbox"
    aria-multiline="true"
    aria-label={props.label}
    data-cell-editor={props.surface}
    data-rich-editor="true"
    contentEditable
    suppressContentEditableWarning
    spellCheck={false}
    className={'rich-cell-editor ' + (props.surface === 'inline' ? 'inline-cell-input' : 'formula-value')}
    style={{
      ...(base?.fontFamily !== undefined && { fontFamily: base.fontFamily }),
      fontSize: `${base?.fontSize ?? 11}pt`,
      fontWeight: base?.bold ? 700 : 400,
      fontStyle: base?.italic ? 'italic' : 'normal',
      ...(base?.textRgb !== undefined && { color: `#${base.textRgb}` }),
      ...(props.surface === 'inline' && base?.alignment && ['left', 'center', 'right', 'justify'].includes(base.alignment) && {
        textAlign: base.alignment as 'left' | 'center' | 'right' | 'justify',
      }),
    }}
    onFocus={() => props.onStart()}
    onInput={event => {
      if (props.isComposing()) return;
      const editor = event.currentTarget;
      fromInput.current = true;
      props.onEdit(readEditorPlainText(editor), readEditorSelectionOffsets(editor));
    }}
    onKeyDown={keyDown}
    onDoubleClick={event => {
      event.stopPropagation();
      const editor = event.currentTarget;
      const selection = readEditorSelectionOffsets(editor);
      const domSelection = window.getSelection();
      const rect = domSelection && domSelection.rangeCount > 0 && !domSelection.isCollapsed
        ? domSelection.getRangeAt(0).getBoundingClientRect()
        : editor.getBoundingClientRect();
      props.onWordSelect?.(selection, rect);
    }}
    onBlur={event => {
      if (!event.currentTarget.isConnected) return;
      if (leavesCellEditor(event.relatedTarget)) props.onBlur();
    }}
    onCompositionStart={() => props.onComposition(true)}
    onCompositionEnd={event => {
      props.onComposition(false);
      const editor = event.currentTarget;
      fromInput.current = true;
      props.onEdit(readEditorPlainText(editor), readEditorSelectionOffsets(editor));
    }}
  />;
}
