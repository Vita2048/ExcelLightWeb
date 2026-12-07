import { useRef, useState } from 'react';
import {
  commitValidatedCellEdit,
  validatePendingCellEdit,
  type PendingValidationOutcome,
} from '../../application/data-validation-commands';
import { autoSum, captureClipboard, clear, clipboardText, editorEntryText, expandMerges, fill, parseEntry, pasteBlock, pasteText,
  type Aggregate, type ClearMode, type ClipboardBlock, type EditRange, type FillDirection, type PasteMode,
} from '../../application/editing-commands';
import type { WorkbookSession } from '../../application/workbook-session';
import type { WorkbookSnapshot } from '../../application/workbook-protocol';
import { equalDto } from '../../core/workbook-delta';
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
  | { kind: 'paste'; mode: PasteMode }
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
  readonly pick?: TextSelection & { readonly sheetId: string; readonly area: ReferenceBox; readonly anchor: Coordinate };
  readonly selectText?: TextSelection;
}

interface LocalClipboard {
  readonly token: string;
  readonly block: ClipboardBlock;
  readonly text: string;
}
interface ManualPaste {
  readonly basis: WorkbookSnapshot;
  readonly range: EditRange;
  readonly mode: PasteMode;
}

const clipboardType = 'application/x-excellight-cells';

export type ValidationViolationHandlers = {
  readonly violation: Extract<PendingValidationOutcome, { readonly allowed: false }>;
  readonly retry: () => void;
  readonly accept: () => void;
  readonly cancel: () => void;
};

export function useWorksheetEditing(
  session: WorkbookSession, changed: (compound: boolean, history?: boolean) => void, separator: ',' | ';', locale: string,
  makeId: () => string, focusGrid: () => void, focusEditor: (surface: EditSurface, reset?: boolean) => void,
  onValidationViolation?: (handlers: ValidationViolationHandlers) => void,
) {
  const liveDraft = useRef<Draft | null>(null);
  const composing = useRef(false);
  const validationAlertOpen = useRef(false);
  const blurSuspended = useRef(false);
  const [draft, renderDraft] = useState<Draft | null>(null);
  const [status, setStatus] = useState('');
  const localClipboard = useRef<LocalClipboard | null>(null);
  const [manualPaste, setManualPaste] = useState<ManualPaste | null>(null);
  const intent = useRef(0);

  function showDraft(next: Draft | null) {
    liveDraft.current = next;
    renderDraft(next);
  }

  function resolvedStyleAt(document = session.active, target: CellReference, cell: CellDocument | undefined): CellStyle | undefined {
    const sheet = document.sheets.find(item => item.id === target.sheetId);
    return sheet ? resolvedCellStyle(sheet, target, cell) : cell?.style;
  }

  function editorText(cell: CellDocument | undefined, style: CellStyle | undefined = cell?.style) {
    const source = editorEntryText(cell, locale, style);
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
    intent.current++;
    setStatus('');
    const original = findReferencedCell(session.active, target);
    const originalStyle = resolvedStyleAt(session.active, target, original);
    const text = replacement ?? editorText(original, originalStyle);
    // F2 and double-click open the existing content selected, matching the desktop grid editor.
    const selectText = initialSelectText ?? (surface === 'inline' && replacement === undefined && text.length > 0
      ? { start: 0, end: text.length } : undefined);
    showDraft({ surface, sessionId: session.sessionId, target, original, originalStyle, text,
      direct: surface === 'inline' && replacement !== undefined && !functionDraft && !initialSelectText, functionDraft, ...(selectText && { selectText }) });
  }

  function insertText(text: string, selection?: TextSelection) {
    const current = liveDraft.current;
    if (!current) return;
    const start = Math.max(0, Math.min(selection?.start ?? current.text.length, current.text.length));
    const end = Math.max(start, Math.min(selection?.end ?? start, current.text.length));
    const nextText = current.text.slice(0, start) + text + current.text.slice(end);
    const nextPos = start + text.length;
    const { pick: _pick, ...rest } = current;
    showDraft({
      ...rest,
      text: nextText,
      direct: false,
      selectText: { start: nextPos, end: nextPos },
    });
  }

  function update(text: string) {
    const current = liveDraft.current;
    if (current && current.text !== text) {
      const { pick: _pick, selectText: _selection, ...rest } = current;
      showDraft({ ...rest, text });
    }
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
      const canonical = actualStyle?.numberFormat === '@' ? current.text : presentFormula(current.text, separator, ',');
      if (current.text !== editorText(current.original, current.originalStyle)) {
        requireDocument(current.sessionId === basis.sessionId && actual?.id === current.original?.id &&
          equalDto(actual?.content, current.original?.content) && equalDto(actual?.style, current.original?.style) &&
          equalDto(actualStyle, current.originalStyle),
        'The cell changed while you were editing it.');
        const validated = commitValidatedCellEdit(basis, current.target, canonical, makeId, { locale });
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
        if (outcome.changed) changed(false);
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
                  if (outcome.changed) changed(false);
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
      if (outcome.changed) changed(false);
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

  function paste(basis: WorkbookSnapshot, range: EditRange, mode: PasteMode, rich: LocalClipboard | null, text?: string) {
    const operation = rich ? pasteBlock(basis, range, rich.block, mode, makeId) :
      pasteText(basis, range, text ?? '', mode, locale, makeId);
    const outcome = session.execute(operation);
    if (rich?.block.cut && localClipboard.current === rich) localClipboard.current = null;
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
      paste(session.capture(), manualPaste.range, manualPaste.mode, null, text);
      closeManualPaste();
    } catch (error) { reject(error); }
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
        localClipboard.current = { text, block, token };
        if (block.cut) setStatus('Cut selection. Paste to move it.');
        if (event) {
          event.setData('text/plain', text);
          try { event.setData(clipboardType, token); } catch { /* Plain text is already available. */ }
        } else {
          focusGrid();
          try { await navigator.clipboard.writeText(text); }
          catch {
            if (serial === intent.current) setStatus(block.cut ? 'Cut selection. Use the ribbon to paste it.' :
              'Copied to this workbook. System clipboard access is unavailable.');
          }
        }
      } else if (action.kind === 'paste') {
        const range = onlyRange(ranges);
        const rich = localClipboard.current;
        if (event) {
          const text = event.getData('text/plain');
          const token = event.getData(clipboardType);
          // Browsers may strip custom formats. An exact plain-text match preserves the in-page block.
          if (rich && (token === rich.token || !rich.block.cut && !token &&
              text.replaceAll('\r\n', '\n') === rich.text.replaceAll('\r\n', '\n'))) {
            paste(basis, range, action.mode, rich);
          } else if (text || Array.from(event.types).includes('text/plain')) {
            paste(basis, range, action.mode, null, text);
          } else requireDocument(false, 'The clipboard contains no worksheet text.');
        } else {
          let text: string | undefined;
          let denied = false;
          // Base the completion on the original selection and revision.
          try {
            if (rich) {
              // Firefox and WebKit may show a browser paste prompt for programmatic reads.
              const permission = await navigator.permissions.query({ name: 'clipboard-read' as PermissionName });
              if (permission.state !== 'granted') throw new Error('System clipboard permission is unavailable.');
            }
            text = await navigator.clipboard.readText();
          }
          catch { denied = true; }
          if (serial !== intent.current || !session.isCurrentAuthored(basis)) return;
          if (rich && (denied || text?.replaceAll('\r\n', '\n') === rich.text.replaceAll('\r\n', '\n'))) {
            paste(session.capture(), range, action.mode, rich);
          } else {
            if (denied || text === undefined) setManualPaste({ basis, range, mode: action.mode });
            else {
              requireDocument(text !== '', 'The system clipboard contains no worksheet text.');
              paste(session.capture(), range, action.mode, null, text);
            }
          }
        }
      } else if (action.kind === 'clear') {
        if (session.execute(clear(basis, ranges, action.mode)).changed) changed(true);
      } else if (action.kind === 'fill') {
        if (session.execute(fill(basis, onlyRange(ranges), action.direction, makeId)).changed) changed(true);
      } else if (action.kind === 'autosum') {
        const result = autoSum(basis, onlyRange(ranges), action.aggregate);
        if (session.execute(result.command).changed) changed(false);
        return result.target;
      }
    } catch (error) { reject(error); }
    finally { if (serial === intent.current) focusGrid(); }
  }

  return {
    draft, status, begin, update, insertText, commit, commitFormula, cancel, moveHistory, run, manualPaste, closeManualPaste, submitManualPaste,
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
    clearCut: () => { if (localClipboard.current?.block.cut) localClipboard.current = null; },
  };
}
