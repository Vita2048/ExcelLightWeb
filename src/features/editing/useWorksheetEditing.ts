import { useEffect, useRef, useState } from 'react';
import {
  commitValidatedCellEdit,
  validatePendingCellEdit,
  type PendingValidationOutcome,
} from '../../application/data-validation-commands';
import { updatePivotLayout } from '../../application/pivot-commands';
import { resolvePivotHeaderCaptionTarget } from '../../calculation/pivot-engine';
import { autoSum, captureClipboard, clear, clipboardText, commitCseArrayFormula, editorEntryText, expandMerges, fill, parseEntry, pasteBlock, pasteText,
  type Aggregate, type ClearMode, type ClipboardBlock, type EditRange, type FillDirection, type PasteMode, type PasteOperation, type PasteSpecialOptions,
} from '../../application/editing-commands';
import { isExcelHtmlTable, parseExcelHtmlClipboard } from '../../persistence/clipboard';
import type { WorkbookSession } from '../../application/workbook-session';
import type { WorkbookSnapshot } from '../../application/workbook-protocol';
import { equalDto } from '../../core/workbook-delta';
import { analyzeFormulaCorrection } from '../../core/formula-autocorrect';
import { stepFontSizeValue, type AppearancePatch } from '../../core/formats/appearance';
import {
  applyStyleToCellTextRange,
  cellRunStyleKeys,
  fontAppearanceToRunPatch,
  normalizeCellTextRuns,
  queryCellRunStyle,
  stepFontSizeInCellTextRange,
  updateCellTextPreservingRuns,
  type CellRunStyle,
  type CellRunStylePatch,
  type CellRunStyleQuery,
  type CellTextRun,
} from '../../core/rich-text';
import {
  findLockedProtectedRangeForCell,
  isCellEditableOnProtectedSheet,
  PROTECTED_SHEET_MESSAGE,
  type ProtectedRange,
} from '../../core/protection';
import { findMultiCellCseAnchorAt } from '../../core/cse-arrays';
import { documentLimits, findReferencedCell, resolvedCellStyle, type CellDocument, type CellExtent, type CellReference, type CellStyle, type Coordinate, type SheetDocument, type WorkbookDocument } from '../../core/workbook';
import { matchingTableStructuredReference, visibleDefinedNames } from '../../core/workbook-names';
import { formulaAddress, quoteSheet, type ReferenceBox } from '../../core/formula-references';
import { requireDocument } from '../../core/workbook-validation';
import { presentFormula } from '../formulas/formula-presentation';
import { referenceSlot, type TextSelection } from '../formulas/reference-pick';

export type EditSurface = 'inline' | 'formula';
export type AfterEditKey = 'Enter' | 'Tab' | 'ArrowUp' | 'ArrowDown' | 'ArrowLeft' | 'ArrowRight';
export type EditAction =
  | { kind: 'copy' | 'cut' }
  | { kind: 'paste'; mode: PasteMode; operation?: PasteOperation; skipBlanks?: boolean; transpose?: boolean }
  | { kind: 'clear'; mode: ClearMode }
  | { kind: 'fill'; direction: FillDirection }
  | { kind: 'autosum'; aggregate: Aggregate };

interface Draft {
  readonly surface: EditSurface;
  readonly sessionId: string;
  readonly target: CellReference;
  readonly original: CellDocument | undefined;
  readonly originalStyle: CellStyle | undefined;
  readonly text: string;
  readonly direct: boolean;
  readonly functionDraft: boolean;
  readonly runs?: readonly CellTextRun[] | undefined;
  readonly formatted: boolean;
  readonly typingStyle?: CellRunStyle | undefined;
  readonly selection: TextSelection;
  readonly pick?: TextSelection & { readonly sheetId: string; readonly area: ReferenceBox; readonly anchor: Coordinate };
  readonly selectText?: TextSelection;
}

interface LocalClipboard {
  readonly token: string;
  readonly block: ClipboardBlock;
  readonly text: string;
  readonly wroteSystemClipboard: boolean;
}
interface ManualPaste {
  readonly basis: WorkbookSnapshot;
  readonly range: EditRange;
  readonly options: PasteSpecialOptions;
}

const clipboardType = 'application/x-excellight-cells';
const fontKeySet = new Set<string>(cellRunStyleKeys);

function draftIsFormula(text: string, style: CellStyle | undefined): boolean {
  return style?.numberFormat !== '@' && text.startsWith('=');
}

function clampSelection(selection: TextSelection, length: number): TextSelection {
  const start = Math.max(0, Math.min(length, Math.min(selection.start, selection.end)));
  const end = Math.max(start, Math.min(length, Math.max(selection.start, selection.end)));
  return { start, end };
}

export type ValidationViolationHandlers = {
  readonly violation: Extract<PendingValidationOutcome, { readonly allowed: false }>;
  readonly retry: () => void;
  readonly accept: () => void;
  readonly cancel: () => void;
};

export type FormulaCorrectionPrompt = {
  readonly proposed: string;
  readonly accept: () => void;
  readonly reject: () => void;
};

export function useWorksheetEditing(
  session: WorkbookSession, changed: (compound: boolean, history?: boolean) => void, separator: ',' | ';', locale: string,
  makeId: () => string, focusGrid: () => void, focusEditor: (surface: EditSurface, reset?: boolean) => void,
  onValidationViolation?: (handlers: ValidationViolationHandlers) => void,
  onRequestUnlockRange?: (sheetId: string, range: ProtectedRange, resume: () => void) => void,
  autoDecimalPlaces?: number,
  numberSeparators?: import('../../core/formats/cell-format').NumberSeparators,
  allowCanonicalDot?: boolean,
  onFormulaCorrection?: (prompt: FormulaCorrectionPrompt) => void,
) {
  const liveDraft = useRef<Draft | null>(null);
  const composing = useRef(false);
  const validationAlertOpen = useRef(false);
  const blurSuspended = useRef(false);
  const [draft, renderDraft] = useState<Draft | null>(null);
  const [status, setStatus] = useState('');
  const localClipboard = useRef<LocalClipboard | null>(null);
  const [clipboardSource, setClipboardSource] = useState<{ readonly sessionId: string; readonly range: EditRange } | null>(null);
  const [externalClipboard, setExternalClipboard] = useState<'unknown' | 'text' | 'html' | 'empty' | 'incompatible'>('unknown');
  const [manualPaste, setManualPaste] = useState<ManualPaste | null>(null);
  const intent = useRef(0);

  function cancelInWorkbookClipboard() {
    if (!localClipboard.current) return;
    localClipboard.current = null;
    setClipboardSource(null);
    setExternalClipboard('empty');
    if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText) {
      void navigator.clipboard.writeText('').catch(() => {});
    }
  }

  useEffect(() => {
    async function probeSystemClipboard(fromFocus: boolean) {
      if (typeof navigator === 'undefined') return;
      try {
        const permission = await navigator.permissions?.query({ name: 'clipboard-read' as PermissionName });
        if (permission?.state !== 'granted') {
          if (fromFocus && !localClipboard.current) {
            setExternalClipboard(current => (current === 'empty' || current === 'incompatible' ? 'unknown' : current));
          }
          return;
        }
        const rich = localClipboard.current;
        if (typeof navigator.clipboard?.read === 'function') {
          const items = await navigator.clipboard.read();
          if (items.length === 0) {
            if (rich && (!fromFocus || rich.wroteSystemClipboard)) {
              localClipboard.current = null;
              setClipboardSource(null);
            }
            setExternalClipboard('empty');
            return;
          }
          const textItem = items.find(item => item.types.includes('text/plain'));
          const htmlItem = items.find(item => item.types.includes('text/html'));
          if (!textItem && !htmlItem) {
            if (rich && (!fromFocus || rich.wroteSystemClipboard)) {
              localClipboard.current = null;
              setClipboardSource(null);
            }
            setExternalClipboard('incompatible');
            return;
          }
          const text = textItem ? await (await textItem.getType('text/plain')).text() : '';
          const html = htmlItem ? await (await htmlItem.getType('text/html')).text() : '';
          const hasExcelHtml = isExcelHtmlTable(html);
          if (text === '' && !hasExcelHtml) {
            if (rich && (!fromFocus || rich.wroteSystemClipboard)) {
              localClipboard.current = null;
              setClipboardSource(null);
            }
            setExternalClipboard('empty');
            return;
          }
          if (rich && rich.wroteSystemClipboard && text.replaceAll('\r\n', '\n') !== rich.text.replaceAll('\r\n', '\n')) {
            localClipboard.current = null;
            setClipboardSource(null);
          }
          setExternalClipboard(hasExcelHtml && !(rich && rich.wroteSystemClipboard && text.replaceAll('\r\n', '\n') === rich.text.replaceAll('\r\n', '\n')) ? 'html' : 'text');
          return;
        }
        if (typeof navigator.clipboard?.readText === 'function') {
          const text = await navigator.clipboard.readText();
          if (text === '') {
            if (rich && (!fromFocus || rich.wroteSystemClipboard)) {
              localClipboard.current = null;
              setClipboardSource(null);
            }
            setExternalClipboard('empty');
            return;
          }
          if (rich && rich.wroteSystemClipboard && text.replaceAll('\r\n', '\n') !== rich.text.replaceAll('\r\n', '\n')) {
            localClipboard.current = null;
            setClipboardSource(null);
          }
          setExternalClipboard('text');
        }
      } catch {
        // Ignore clipboard probe failures when permission or clipboard API is unavailable.
      }
    }
    void probeSystemClipboard(false);
    function onWindowFocus() {
      void probeSystemClipboard(true);
    }
    function onDocumentCopyOrCut(event: ClipboardEvent) {
      const target = event.target;
      if (target instanceof Element && target.closest('[role="grid"]') && !target.matches('input, textarea, [contenteditable]')) {
        return;
      }
      if (localClipboard.current) {
        localClipboard.current = null;
        setClipboardSource(null);
      }
      const hasSelectedText = target instanceof HTMLInputElement || target instanceof HTMLTextAreaElement
        ? target.selectionStart !== target.selectionEnd
        : Boolean(window.getSelection()?.toString());
      setExternalClipboard(hasSelectedText ? 'text' : 'empty');
    }
    window.addEventListener('focus', onWindowFocus);
    document.addEventListener('copy', onDocumentCopyOrCut);
    document.addEventListener('cut', onDocumentCopyOrCut);
    return () => {
      window.removeEventListener('focus', onWindowFocus);
      document.removeEventListener('copy', onDocumentCopyOrCut);
      document.removeEventListener('cut', onDocumentCopyOrCut);
    };
  }, []);

  function showDraft(next: Draft | null) {
    liveDraft.current = next;
    renderDraft(next);
  }

  function resolvedStyleAt(document = session.active, target: CellReference, cell: CellDocument | undefined): CellStyle | undefined {
    const sheet = document.sheets.find(item => item.id === target.sheetId);
    return sheet ? resolvedCellStyle(sheet, target, cell) : cell?.style;
  }

  function editorText(cell: CellDocument | undefined, style: CellStyle | undefined = cell?.style) {
    const source = editorEntryText(cell, locale, style, numberSeparators);
    return cell?.content.kind === 'formula' ? presentFormula(source, ',', separator) : source;
  }

  function begin(target: CellReference, surface: EditSurface, replacement?: string, functionDraft = false, initialSelectText?: TextSelection) {
    const existing = liveDraft.current;
    if (existing) {
      if (surface !== existing.surface) {
        const { selectText: _selection, ...rest } = existing;
        showDraft({ ...rest, surface });
      }
      return;
    }
    const targetSheet = session.active.sheets.find(s => s.id === target.sheetId);
    const original = findReferencedCell(session.active, target);
    const cseAnchor = targetSheet && replacement === undefined ? findMultiCellCseAnchorAt(targetSheet, target) : undefined;
    const effectiveOriginal = cseAnchor && cseAnchor.id !== original?.id ? cseAnchor : original;
    const unlockedIds = session.unlockedProtectedRanges(target.sheetId);
    if (targetSheet && !isCellEditableOnProtectedSheet(targetSheet, target, original, unlockedIds)) {
      const lockedRange = findLockedProtectedRangeForCell(targetSheet, target, original, unlockedIds);
      if (lockedRange && onRequestUnlockRange) {
        onRequestUnlockRange(target.sheetId, lockedRange, () => {
          begin(target, surface, replacement, functionDraft, initialSelectText);
        });
        return;
      }
      setStatus(PROTECTED_SHEET_MESSAGE);
      return;
    }
    intent.current++;
    cancelInWorkbookClipboard();
    setStatus('');
    const originalStyle = resolvedStyleAt(session.active, target, original);
    const text = replacement ?? (original?.spillKind === 'formula' && !cseAnchor ? '' : editorText(effectiveOriginal, originalStyle));
    const sameText = replacement === undefined || replacement === (original?.content.kind === 'text' ? original.content.value : text);
    const runs = original?.content.kind === 'text' && original.richText?.length && sameText ? original.richText : undefined;
    // F2 and double-click place the caret at the end of the existing content, matching Excel.
    const selectText = initialSelectText ?? (surface === 'inline' && replacement === undefined
      ? { start: text.length, end: text.length } : undefined);
    showDraft({ surface, sessionId: session.sessionId, target, original, originalStyle, text,
      direct: surface === 'inline' && replacement !== undefined && !functionDraft && !initialSelectText, functionDraft,
      runs, formatted: Boolean(runs), selection: selectText ?? { start: text.length, end: text.length },
      ...(selectText && { selectText }) });
  }

  function canFormatRuns(): boolean {
    const current = liveDraft.current;
    return !!current && !draftIsFormula(current.text, current.originalStyle);
  }

  function withRuns(current: Draft, text: string, keepTyping: boolean): {
    readonly text: string;
    readonly runs?: readonly CellTextRun[];
    readonly formatted: boolean;
    readonly typingStyle?: CellRunStyle;
  } {
    if (draftIsFormula(text, current.originalStyle)) return { text, formatted: false };
    const runs = current.formatted || current.runs?.length || current.typingStyle
      ? updateCellTextPreservingRuns(current.text, current.runs, text, current.originalStyle, current.typingStyle)
      : undefined;
    return {
      text,
      formatted: current.formatted || Boolean(runs) || Boolean(current.typingStyle),
      ...(runs ? { runs } : {}),
      ...(keepTyping && current.typingStyle ? { typingStyle: current.typingStyle } : {}),
    };
  }

  function insertText(text: string, selection?: TextSelection) {
    const current = liveDraft.current;
    if (!current) return;
    const start = Math.max(0, Math.min(selection?.start ?? current.text.length, current.text.length));
    const end = Math.max(start, Math.min(selection?.end ?? start, current.text.length));
    const nextText = current.text.slice(0, start) + text + current.text.slice(end);
    const nextPos = start + text.length;
    const { pick: _pick, ...rest } = current;
    const written = withRuns({ ...current, selection: { start, end } }, nextText, true);
    showDraft({
      ...rest,
      ...written,
      direct: false,
      selection: { start: nextPos, end: nextPos },
      selectText: { start: nextPos, end: nextPos },
    });
  }

  function update(text: string) {
    const current = liveDraft.current;
    if (!current || current.text === text) return;
    const { pick: _pick, selectText: _selection, runs: _runs, typingStyle: _typing, ...rest } = current;
    showDraft({ ...rest, ...withRuns(current, text, true) });
  }

  function editRichText(text: string, selection: TextSelection) {
    const current = liveDraft.current;
    if (!current) return;
    const nextSelection = clampSelection(selection, text.length);
    const { pick: _pick, selectText: _select, runs: _runs, typingStyle: _typing, ...rest } = current;
    const switchToFormula = draftIsFormula(text, current.originalStyle) && !draftIsFormula(current.text, current.originalStyle);
    showDraft({
      ...rest,
      ...withRuns(current, text, true),
      selection: nextSelection,
      ...(switchToFormula && { selectText: nextSelection }),
    });
  }

  function setEditorSelection(selection: TextSelection, keepTyping = false) {
    const current = liveDraft.current;
    if (!current) return;
    const next = clampSelection(selection, current.text.length);
    if (current.selection.start === next.start && current.selection.end === next.end && (keepTyping || !current.typingStyle)) return;
    const { selectText: _select, typingStyle: _typing, ...rest } = current;
    showDraft({
      ...rest,
      selection: next,
      ...(keepTyping && current.typingStyle ? { typingStyle: current.typingStyle } : {}),
    });
  }

  /** Re-reads the edited cell after a style-only command ran mid-edit so commit does not see a conflict. */
  function refreshOriginal() {
    const current = liveDraft.current;
    if (!current) return;
    const original = findReferencedCell(session.active, current.target);
    const originalStyle = resolvedStyleAt(session.active, current.target, original);
    showDraft({ ...current, sessionId: session.sessionId, original, originalStyle });
  }

  function restoreEditor() {
    const current = liveDraft.current;
    if (!current) return;
    focusEditor(current.surface);
    requestAnimationFrame(() => {
      if (liveDraft.current?.surface === current.surface) focusEditor(current.surface);
    });
  }

  function richPresentation(): CellRunStyleQuery | undefined {
    const current = liveDraft.current;
    if (!current || draftIsFormula(current.text, current.originalStyle)) return undefined;
    return queryCellRunStyle(current.text, current.runs, current.originalStyle, current.selection.start, current.selection.end, current.typingStyle);
  }

  function applyRunStyle(patch: CellRunStylePatch): boolean {
    const current = liveDraft.current;
    if (!current || draftIsFormula(current.text, current.originalStyle)) return false;
    const selection = clampSelection(current.selection, current.text.length);
    if (selection.start !== selection.end) {
      const runs = applyStyleToCellTextRange(current.text, current.runs, selection.start, selection.end, patch, current.originalStyle);
      const { typingStyle: _typing, runs: _previous, ...rest } = current;
      showDraft({
        ...rest,
        ...(runs ? { runs } : {}),
        formatted: true,
        selection,
        selectText: selection,
      });
      return true;
    }
    const typingStyle: CellRunStyle = { ...current.typingStyle };
    for (const key of cellRunStyleKeys) {
      if (!Object.prototype.hasOwnProperty.call(patch, key)) continue;
      const value = patch[key];
      if (value === undefined) delete (typingStyle as Record<string, unknown>)[key];
      else (typingStyle as Record<string, unknown>)[key] = value;
    }
    showDraft({
      ...current,
      formatted: true,
      typingStyle,
      selection,
      selectText: selection,
    });
    return true;
  }

  function applyFontAppearance(patch: AppearancePatch): boolean {
    if (!canFormatRuns()) return false;
    const keys = Object.keys(patch);
    if (keys.some(key => !fontKeySet.has(key))) return false;
    if (keys.length === 0) return true;
    return applyRunStyle(fontAppearanceToRunPatch(patch));
  }

  function stepRunFontSize(direction: 1 | -1): boolean {
    const current = liveDraft.current;
    if (!current || draftIsFormula(current.text, current.originalStyle)) return false;
    const selection = clampSelection(current.selection, current.text.length);
    if (selection.start !== selection.end) {
      const runs = stepFontSizeInCellTextRange(current.text, current.runs, current.originalStyle, selection.start, selection.end, direction);
      const { typingStyle: _typing, runs: _previous, ...rest } = current;
      showDraft({ ...rest, ...(runs ? { runs } : {}), formatted: true, selection, selectText: selection });
      return true;
    }
    const at = queryCellRunStyle(current.text, current.runs, current.originalStyle, selection.start, selection.end, current.typingStyle);
    const nextSize = stepFontSizeValue(at.style.fontSize ?? current.originalStyle?.fontSize ?? 11, direction);
    return applyRunStyle({ fontSize: nextSize });
  }

  function pickSlot(selection: TextSelection) {
    const current = liveDraft.current;
    if (!current || composing.current || current.originalStyle?.numberFormat === '@') return;
    const last = current.pick;
    return referenceSlot(current.text, last && selection.start === last.end && selection.end === last.end ? last : selection);
  }

  function matchingDefinedName(
    document: WorkbookDocument,
    sheetId: string,
    range: CellExtent,
    formulaSheetId: string,
  ): string | undefined {
    const visible = visibleDefinedNames(document, formulaSheetId);
    const match =
      visible.find(entry =>
        entry.scopeSheetId !== undefined &&
        !entry.area.invalid &&
        entry.area.sheetId === sheetId &&
        entry.area.row === range.row &&
        entry.area.column === range.column &&
        entry.area.rows === range.rows &&
        entry.area.columns === range.columns,
      ) ??
      visible.find(entry =>
        !entry.area.invalid &&
        entry.area.sheetId === sheetId &&
        entry.area.row === range.row &&
        entry.area.column === range.column &&
        entry.area.rows === range.rows &&
        entry.area.columns === range.columns,
      );
    return match?.name;
  }

  function beginReferencePick(
    selection: TextSelection,
    sheet: SheetDocument,
    modifiers?: { readonly shift?: boolean; readonly ctrl?: boolean },
  ) {
    const original = liveDraft.current;
    if (!original || composing.current || original.originalStyle?.numberFormat === '@') return;
    const last = original.pick;
    const atLastEnd = !!last && selection.start === last.end && selection.end === last.end;
    const isCtrlAppend = !!modifiers?.ctrl && atLastEnd;
    const isShiftExtend = !!modifiers?.shift && atLastEnd && last.sheetId === sheet.id;
    const slot = isCtrlAppend ? { start: last.end, end: last.end } : pickSlot(selection);
    if (!slot) return;
    const prefix = isCtrlAppend ? separator : '';
    const inheritedAnchor = isShiftExtend ? last.anchor : undefined;
    let latest = original;
    return {
      ...(inheritedAnchor && { anchor: inheritedAnchor }),
      update(area: ReferenceBox, pickAnchor?: Coordinate) {
        if (liveDraft.current !== latest) return;
        const range = expandMerges({ sheetId: sheet.id, row: area.top, column: area.left,
          rows: area.bottom - area.top + 1, columns: area.right - area.left + 1 }, sheet);
        const bottom = range.row + range.rows - 1, right = range.column + range.columns - 1;
        const first = formulaAddress(range);
        const lastAddr = range.rows === 1 && range.columns === 1 ? '' : ':' + formulaAddress({ row: bottom, column: right });
        const matchedName = matchingDefinedName(session.active, sheet.id, range, original.target.sheetId)
          ?? matchingTableStructuredReference(session.active, sheet.id, range);
        const reference = matchedName ?? ((sheet.id === original.target.sheetId ? '' : quoteSheet(sheet.name)) + first + lastAddr);
        const inserted = prefix + reference;
        const text = original.text.slice(0, slot.start) + inserted + original.text.slice(slot.end);
        if (text.length > documentLimits.formulaLength || latest.text === text && latest !== original) return;
        const refStart = slot.start + prefix.length;
        const end = slot.start + inserted.length;
        const anchor = pickAnchor ?? inheritedAnchor ?? { row: area.top, column: area.left };
        latest = { ...original, text, pick: { start: refStart, end, sheetId: sheet.id,
          area: { top: range.row, left: range.column, bottom, right }, anchor }, selectText: { start: end, end } };
        showDraft(latest);
      },
      cancel() {
        if (liveDraft.current === latest) showDraft({ ...original, selectText: { ...selection } });
      },
    };
  }

  function showCrossSheetDraft(selection: TextSelection) {
    const current = liveDraft.current;
    if (current?.surface === 'inline') showDraft({ ...current, surface: 'formula', direct: false, selectText: selection });
  }

  function reject(error: unknown) {
    setStatus(error instanceof Error ? error.message : 'Worksheet command failed.');
  }

  function commit(): boolean {
    const current = liveDraft.current;
    if (!current) return true;
    if (composing.current) return false;
    try {
      const basis = session.capture();
      const actual = findReferencedCell(basis.document, current.target);
      const actualStyle = resolvedStyleAt(basis.document, current.target, actual);
      let canonical = actualStyle?.numberFormat === '@' ? current.text : presentFormula(current.text, separator, ',');
      if (actualStyle?.numberFormat !== '@') {
        const correction = analyzeFormulaCorrection(canonical);
        if (correction?.silent) {
          canonical = correction.corrected;
        } else if (correction && !correction.silent && onFormulaCorrection) {
          const corrected = correction.corrected;
          validationAlertOpen.current = true;
          onFormulaCorrection({
            proposed: presentFormula(corrected, ',', separator),
            accept: () => {
              validationAlertOpen.current = false;
              try {
                const freshBasis = session.capture();
                const res = commitValidatedCellEdit(freshBasis, current.target, corrected, makeId, {
                  locale,
                  replaceRichText: true,
                  ...(autoDecimalPlaces !== undefined ? { autoDecimalPlaces } : {}),
                  ...(numberSeparators !== undefined ? { numberSeparators } : {}),
                  ...(allowCanonicalDot !== undefined ? { allowCanonicalDot } : {}),
                });
                if (!res.ok) {
                  if (onValidationViolation) {
                    validationAlertOpen.current = true;
                    onValidationViolation({
                      violation: res.violation,
                      retry: () => {
                        requestAnimationFrame(() => {
                          focusEditor(current.surface, true);
                          validationAlertOpen.current = false;
                        });
                      },
                      accept: () => {
                        validationAlertOpen.current = false;
                        try {
                          const forcedBasis = session.capture();
                          const forced = commitValidatedCellEdit(forcedBasis, current.target, corrected, makeId, {
                            locale,
                            confirmWarning: true,
                            replaceRichText: true,
                            ...(autoDecimalPlaces !== undefined ? { autoDecimalPlaces } : {}),
                            ...(numberSeparators !== undefined ? { numberSeparators } : {}),
                            ...(allowCanonicalDot !== undefined ? { allowCanonicalDot } : {}),
                          });
                          if (forced.ok) {
                            const outcome = session.execute(forced.command);
                            if (outcome.changed) changed(false);
                          }
                          showDraft(null);
                          setStatus('');
                          requestAnimationFrame(focusGrid);
                        } catch (err) {
                          reject(err);
                        }
                      },
                      cancel: () => {
                        validationAlertOpen.current = false;
                        showDraft(null);
                        setStatus('');
                        requestAnimationFrame(focusGrid);
                      },
                    });
                    return;
                  }
                  setStatus(res.violation.message);
                  return;
                }
                const outcome = session.execute(res.command);
                if (outcome.changed) {
                  if (localClipboard.current?.block.cut) {
                    localClipboard.current = null;
                    setClipboardSource(null);
                  }
                  changed(false);
                }
                showDraft(null);
                setStatus('');
                requestAnimationFrame(focusGrid);
              } catch (err) {
                reject(err);
              }
            },
            reject: () => {
              validationAlertOpen.current = false;
              requestAnimationFrame(() => focusEditor(current.surface));
            },
          });
          return false;
        }
      }
      const formula = draftIsFormula(current.text, current.originalStyle);
      const nextRuns = formula ? undefined : normalizeCellTextRuns(current.runs ?? [], current.originalStyle);
      const originalRuns = current.original?.content.kind === 'text' ? current.original.richText : undefined;
      const runsChanged = !equalDto(nextRuns, originalRuns);
      if (current.text !== editorText(current.original, current.originalStyle) || runsChanged) {
        const captionTarget = resolvePivotHeaderCaptionTarget(basis.document, current.target);
        if (captionTarget) {
          const outcome = session.execute(updatePivotLayout(
            basis,
            captionTarget.pivotId,
            captionTarget.axis === 'row'
              ? { rowHeaderCaption: current.text.trim() }
              : { colHeaderCaption: current.text.trim() },
            makeId,
          ));
          showDraft(null);
          setStatus('');
          if (outcome.changed) changed(true);
          return true;
        }
        requireDocument(current.sessionId === basis.sessionId && actual?.id === current.original?.id &&
          equalDto(actual?.content, current.original?.content) && equalDto(actual?.style, current.original?.style) &&
          equalDto(actualStyle, current.originalStyle),
        'The cell changed while you were editing it.');
        const validated = commitValidatedCellEdit(basis, current.target, canonical, makeId, {
          locale,
          replaceRichText: true,
          ...(nextRuns ? { richText: nextRuns } : {}),
          ...(autoDecimalPlaces !== undefined ? { autoDecimalPlaces } : {}),
          ...(numberSeparators !== undefined ? { numberSeparators } : {}),
          ...(allowCanonicalDot !== undefined ? { allowCanonicalDot } : {}),
        });
        if (!validated.ok) {
          if (onValidationViolation) {
            validationAlertOpen.current = true;
            onValidationViolation({
              violation: validated.violation,
              retry: () => {
                requestAnimationFrame(() => {
                  focusEditor(current.surface, true);
                  validationAlertOpen.current = false;
                });
              },
              accept: () => {
                validationAlertOpen.current = false;
                try {
                  const freshBasis = session.capture();
                  const forced = commitValidatedCellEdit(freshBasis, current.target, canonical, makeId, {
                    locale,
                    confirmWarning: true,
                    replaceRichText: true,
                    ...(nextRuns ? { richText: nextRuns } : {}),
                    ...(autoDecimalPlaces !== undefined ? { autoDecimalPlaces } : {}),
                    ...(numberSeparators !== undefined ? { numberSeparators } : {}),
                    ...(allowCanonicalDot !== undefined ? { allowCanonicalDot } : {}),
                  });
                  if (forced.ok) {
                    const outcome = session.execute(forced.command);
                    if (outcome.changed) {
                      if (localClipboard.current?.block.cut) {
                        localClipboard.current = null;
                        setClipboardSource(null);
                      }
                      changed(false);
                    }
                  }
                  showDraft(null);
                  setStatus('');
                  requestAnimationFrame(focusGrid);
                } catch (err) {
                  reject(err);
                  validationAlertOpen.current = true;
                  requestAnimationFrame(() => {
                    focusEditor(current.surface);
                    validationAlertOpen.current = false;
                  });
                }
              },
              cancel: () => {
                validationAlertOpen.current = false;
                cancel();
                requestAnimationFrame(focusGrid);
              },
            });
            return false;
          }
          throw new Error(validated.violation.message);
        }
        const outcome = session.execute(validated.command);
        if (outcome.changed) {
          if (localClipboard.current?.block.cut) {
            localClipboard.current = null;
            setClipboardSource(null);
          }
          changed(false);
        }
      } else {
        const validation = validatePendingCellEdit(basis.document, current.target.sheetId, current.target, canonical, { locale });
        if (!validation.allowed) {
          if (onValidationViolation) {
            validationAlertOpen.current = true;
            onValidationViolation({
              violation: validation,
              retry: () => {
                requestAnimationFrame(() => {
                  focusEditor(current.surface, true);
                  validationAlertOpen.current = false;
                });
              },
              accept: () => {
                validationAlertOpen.current = false;
                showDraft(null);
                setStatus('');
                requestAnimationFrame(focusGrid);
              },
              cancel: () => {
                validationAlertOpen.current = false;
                cancel();
                requestAnimationFrame(focusGrid);
              },
            });
            return false;
          }
          throw new Error(validation.message);
        }
      }
      showDraft(null);
      blurSuspended.current = false;
      setStatus('');
      return true;
    } catch (error) {
      reject(error);
      queueMicrotask(() => focusEditor(current.surface));
      return false;
    }
  }

  function commitFormula(target: CellReference, localizedFormula: string): boolean {
    try {
      const basis = session.capture();
      const canonical = presentFormula(localizedFormula, separator, ',');
      const validated = commitValidatedCellEdit(basis, target, canonical, makeId, { locale });
      if (!validated.ok) {
        if (onValidationViolation) {
          validationAlertOpen.current = true;
          onValidationViolation({
            violation: validated.violation,
            retry: () => {
              validationAlertOpen.current = false;
              requestAnimationFrame(focusGrid);
            },
            accept: () => {
              validationAlertOpen.current = false;
              try {
                const forced = commitValidatedCellEdit(session.capture(), target, canonical, makeId, {
                  locale,
                  confirmWarning: true,
                });
                if (forced.ok) {
                  const outcome = session.execute(forced.command);
                  if (outcome.changed) {
                    if (localClipboard.current?.block.cut) {
                      localClipboard.current = null;
                      setClipboardSource(null);
                    }
                    changed(false);
                  }
                }
                setStatus('');
                requestAnimationFrame(focusGrid);
              } catch (err) {
                reject(err);
              }
            },
            cancel: () => {
              validationAlertOpen.current = false;
              setStatus('');
              requestAnimationFrame(focusGrid);
            },
          });
          return false;
        }
        throw new Error(validated.violation.message);
      }
      const outcome = session.execute(validated.command);
      if (outcome.changed) {
        if (localClipboard.current?.block.cut) {
          localClipboard.current = null;
          setClipboardSource(null);
        }
        changed(false);
      }
      setStatus('');
      return true;
    } catch (error) {
      reject(error);
      return false;
    }
  }

  function cancel() {
    validationAlertOpen.current = false;
    blurSuspended.current = false;
    composing.current = false;
    showDraft(null);
    setStatus('');
    focusGrid();
  }

  function moveHistory(undo: boolean) {
    if (!commit()) return;
    intent.current++;
    if (undo ? session.undo() : session.redo()) changed(true, true);
    setStatus('');
    focusGrid();
  }

  function onlyRange(ranges: readonly EditRange[]): EditRange {
    requireDocument(ranges.length === 1, 'This command requires one contiguous selection.');
    return ranges[0]!;
  }

  function paste(basis: WorkbookSnapshot, range: EditRange, options: PasteSpecialOptions, rich: LocalClipboard | null, text?: string) {
    const operation = rich ? pasteBlock(basis, range, rich.block, options, makeId) :
      pasteText(basis, range, text ?? '', options, locale, makeId);
    const outcome = session.execute(operation);
    if (rich?.block.cut && localClipboard.current === rich) {
      localClipboard.current = null;
      setClipboardSource(null);
    }
    if (outcome.changed) changed(outcome.delta.kind !== 'cells' || outcome.delta.changes.length > 1);
  }

  function closeManualPaste() {
    setManualPaste(null);
    setStatus('');
    requestAnimationFrame(focusGrid);
  }

  function submitManualPaste(text: string) {
    if (!manualPaste) return;
    try {
      requireDocument(session.isCurrentAuthored(manualPaste.basis), 'The worksheet changed before the paste completed.');
      paste(session.capture(), manualPaste.range, manualPaste.options, null, text);
      closeManualPaste();
    } catch (error) { reject(error); }
  }

  type ResolvedClipboard =
    | { readonly kind: 'rich'; readonly rich: LocalClipboard }
    | { readonly kind: 'external-html'; readonly block: ClipboardBlock }
    | { readonly kind: 'text'; readonly text: string | undefined; readonly denied: boolean };

  async function resolveClipboardForPaste(basis: WorkbookSnapshot, targetSheetId: string, richCandidate: LocalClipboard | null): Promise<ResolvedClipboard> {
    const rich = richCandidate && richCandidate.block.sessionId === basis.sessionId ? richCandidate : null;
    if (rich && !rich.wroteSystemClipboard) {
      return { kind: 'rich', rich };
    }
    let text: string | undefined;
    let html: string | undefined;
    let denied = false;
    try {
      if (rich) {
        // Firefox and WebKit may show a browser paste prompt for programmatic reads.
        const permission = await navigator.permissions.query({ name: 'clipboard-read' as PermissionName });
        if (permission.state !== 'granted') throw new Error('System clipboard permission is unavailable.');
      }
      if (typeof navigator.clipboard?.read === 'function') {
        const items = await navigator.clipboard.read();
        const textItem = items.find(item => item.types.includes('text/plain'));
        const htmlItem = items.find(item => item.types.includes('text/html'));
        if (textItem) text = await (await textItem.getType('text/plain')).text();
        if (htmlItem) html = await (await htmlItem.getType('text/html')).text();
      } else {
        text = await navigator.clipboard.readText();
      }
    } catch {
      denied = true;
    }
    if (rich && (denied || (text !== undefined && text.replaceAll('\r\n', '\n') === rich.text.replaceAll('\r\n', '\n')))) {
      return { kind: 'rich', rich };
    }
    if (rich && localClipboard.current === rich) {
      localClipboard.current = null;
      setClipboardSource(null);
    }
    if (!denied && html) {
      const parsed = parseExcelHtmlClipboard(html, {
        sessionId: basis.sessionId,
        authoredRevision: basis.authoredRevision,
        sheetId: targetSheetId,
        locale,
        makeId,
        ...(numberSeparators ? { numberSeparators } : {}),
      });
      if (parsed) {
        setExternalClipboard('html');
        return { kind: 'external-html', block: parsed };
      }
    }
    return { kind: 'text', text, denied };
  }

  async function pasteSpecial(options: PasteSpecialOptions, ranges: readonly EditRange[]): Promise<{ readonly ok: true } | { readonly ok: false; readonly error: string }> {
    if (!commit()) return { ok: false, error: 'Commit the active cell edit before pasting.' };
    const serial = ++intent.current;
    const basis = session.capture();
    setStatus('');
    try {
      const range = onlyRange(ranges);
      const resolved = await resolveClipboardForPaste(basis, range.sheetId, localClipboard.current);
      if (serial !== intent.current || !session.isCurrentAuthored(basis)) {
        return { ok: false, error: 'The worksheet changed before the paste completed.' };
      }
      if (resolved.kind === 'rich') {
        paste(session.capture(), range, options, resolved.rich);
        focusGrid();
        return { ok: true };
      }
      if (resolved.kind === 'external-html') {
        const outcome = session.execute(pasteBlock(session.capture(), range, resolved.block, options, makeId));
        if (outcome.changed) changed(outcome.delta.kind !== 'cells' || outcome.delta.changes.length > 1);
        focusGrid();
        return { ok: true };
      }
      if (options.mode === 'link') {
        return { ok: false, error: 'Paste Link requires an in-workbook clipboard selection.' };
      }
      if (options.mode === 'formats' || options.mode === 'comments' || options.mode === 'validation' || options.mode === 'columnWidths') {
        return { ok: false, error: 'This Paste Special mode requires an in-workbook clipboard selection.' };
      }
      if (resolved.denied || resolved.text === undefined) {
        setManualPaste({ basis, range, options });
        return { ok: true };
      }
      requireDocument(resolved.text !== '', 'The system clipboard contains no worksheet text.');
      paste(session.capture(), range, options, null, resolved.text);
      focusGrid();
      return { ok: true };
    } catch (error) {
      return { ok: false, error: error instanceof Error ? error.message : 'Paste Special failed.' };
    }
  }

  async function run(action: EditAction, ranges: readonly EditRange[], event?: DataTransfer): Promise<CellReference | undefined> {
    if (!commit()) return;
    const serial = ++intent.current;
    const basis = session.capture();
    setStatus('');
    try {
      if (action.kind === 'cut' || action.kind === 'copy') {
        const block = captureClipboard(basis, onlyRange(ranges), action.kind === 'cut');
        const text = clipboardText(block);
        const token = crypto.randomUUID();
        const entry: LocalClipboard = { text, block, token, wroteSystemClipboard: Boolean(event) };
        localClipboard.current = entry;
        setClipboardSource({ sessionId: basis.sessionId, range: block.range });
        setExternalClipboard('text');
        if (block.cut) setStatus('Cut selection. Paste to move it.');
        if (event) {
          event.setData('text/plain', text);
          try { event.setData(clipboardType, token); } catch { /* Plain text is already available. */ }
        } else {
          focusGrid();
          try {
            await navigator.clipboard.writeText(text);
            if (localClipboard.current?.token === token) {
              localClipboard.current = { ...entry, wroteSystemClipboard: true };
            }
          } catch {
            if (serial === intent.current) setStatus(block.cut ? 'Cut selection. Use the ribbon to paste it.' :
              'Copied to this workbook. System clipboard access is unavailable.');
          }
        }
      } else if (action.kind === 'paste') {
        const range = onlyRange(ranges);
        const options: PasteSpecialOptions = {
          mode: action.mode,
          ...(action.operation !== undefined && { operation: action.operation }),
          ...(action.skipBlanks !== undefined && { skipBlanks: action.skipBlanks }),
          ...(action.transpose !== undefined && { transpose: action.transpose }),
        };
        const rich = localClipboard.current;
        if (event) {
          const text = event.getData('text/plain');
          const html = event.getData('text/html');
          const token = event.getData(clipboardType);
          // Browsers may strip custom formats. An exact plain-text match preserves the in-page block.
          if (rich && (token === rich.token || !rich.block.cut && !token &&
              text.replaceAll('\r\n', '\n') === rich.text.replaceAll('\r\n', '\n'))) {
            setExternalClipboard('text');
            paste(basis, range, options, rich);
          } else {
            const externalBlock = html ? parseExcelHtmlClipboard(html, {
              sessionId: basis.sessionId,
              authoredRevision: basis.authoredRevision,
              sheetId: range.sheetId,
              locale,
              makeId,
              ...(numberSeparators ? { numberSeparators } : {}),
            }) : null;
            if (externalBlock) {
              if (rich) {
                localClipboard.current = null;
                setClipboardSource(null);
              }
              setExternalClipboard('html');
              const outcome = session.execute(pasteBlock(basis, range, externalBlock, options, makeId));
              if (outcome.changed) changed(outcome.delta.kind !== 'cells' || outcome.delta.changes.length > 1);
            } else if (text || Array.from(event.types).includes('text/plain')) {
              if (rich) {
                localClipboard.current = null;
                setClipboardSource(null);
              }
              setExternalClipboard(text ? 'text' : 'empty');
              paste(basis, range, options, null, text);
            } else {
              setExternalClipboard('incompatible');
              requireDocument(false, 'The clipboard contains no worksheet text.');
            }
          }
        } else {
          const resolved = await resolveClipboardForPaste(basis, range.sheetId, rich);
          if (serial !== intent.current || !session.isCurrentAuthored(basis)) return;
          if (resolved.kind === 'rich') {
            paste(session.capture(), range, options, resolved.rich);
          } else if (resolved.kind === 'external-html') {
            const outcome = session.execute(pasteBlock(session.capture(), range, resolved.block, options, makeId));
            if (outcome.changed) changed(outcome.delta.kind !== 'cells' || outcome.delta.changes.length > 1);
          } else if (resolved.denied || resolved.text === undefined) {
            setManualPaste({ basis, range, options });
          } else {
            requireDocument(resolved.text !== '', 'The system clipboard contains no worksheet text.');
            paste(session.capture(), range, options, null, resolved.text);
          }
        }
      } else if (action.kind === 'clear') {
        if (session.execute(clear(basis, ranges, action.mode)).changed) {
          if (localClipboard.current?.block.cut) {
            localClipboard.current = null;
            setClipboardSource(null);
          }
          changed(true);
        }
      } else if (action.kind === 'fill') {
        if (session.execute(fill(basis, onlyRange(ranges), action.direction, makeId)).changed) {
          if (localClipboard.current?.block.cut) {
            localClipboard.current = null;
            setClipboardSource(null);
          }
          changed(true);
        }
      } else if (action.kind === 'autosum') {
        const result = autoSum(basis, onlyRange(ranges), action.aggregate);
        if (session.execute(result.command).changed) {
          if (localClipboard.current?.block.cut) {
            localClipboard.current = null;
            setClipboardSource(null);
          }
          changed(false);
        }
        return result.target;
      }
    } catch (error) { reject(error); }
    finally { if (serial === intent.current) focusGrid(); }
  }

  function commitCse(range: EditRange): boolean {
    const current = liveDraft.current;
    if (!current) return true;
    if (composing.current) return false;
    try {
      const basis = session.capture();
      const canonical = presentFormula(current.text, separator, ',');
      const cmd = commitCseArrayFormula(basis, range, canonical);
      const outcome = session.execute(cmd);
      showDraft(null);
      setStatus('');
      if (outcome.changed) changed(true);
      return true;
    } catch (error) {
      reject(error);
      return false;
    }
  }

  return {
    draft, status, begin, update, editRichText, setEditorSelection, insertText, commit, commitCse, commitFormula, cancel, moveHistory, run, pasteSpecial, manualPaste, closeManualPaste, submitManualPaste,
    canFormatRuns, richPresentation, applyFontAppearance, stepRunFontSize, restoreEditor, refreshOriginal,
    clipboardRange: clipboardSource?.sessionId === session.sessionId ? clipboardSource.range : null,
    hasExternalHtmlClipboard: externalClipboard === 'html',
    canPaste: (clipboardSource?.sessionId === session.sessionId) || externalClipboard === 'text' || externalClipboard === 'html' || externalClipboard === 'unknown',
    pickSlot, beginReferencePick, showCrossSheetDraft,
    suspendBlur: (suspended: boolean) => { blurSuspended.current = suspended; },
    blur: (surface: EditSurface) => {
      if (!validationAlertOpen.current && !blurSuspended.current && liveDraft.current?.surface === surface) commit();
    },
    editorText, reject, report: (message: string) => setStatus(message), clearStatus: () => setStatus(''),
    composing: () => composing.current,
    compose: (active: boolean) => { composing.current = active; },
    keepCaret: () => { if (liveDraft.current?.direct) showDraft({ ...liveDraft.current, direct: false }); },
    selectionChanged: () => { validationAlertOpen.current = false; intent.current++; },
    clearCut: () => {
      if (localClipboard.current?.block.cut) localClipboard.current = null;
      setClipboardSource(null);
    },
    clearClipboard: () => {
      cancelInWorkbookClipboard();
    },
  };
}
