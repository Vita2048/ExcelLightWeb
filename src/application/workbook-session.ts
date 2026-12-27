import {
  CSE_PARTIAL_EDIT_MESSAGE,
  cseExtentOf,
  extentContainsPoint,
  isMultiCellCseAnchor,
} from '../core/cse-arrays';
import {
  INVALID_PROTECTION_PASSWORD_MESSAGE,
  ProtectionError,
  verifyProtectionPassword,
} from '../core/protection';
import { type CellComment } from '../core/comment';
import { type ConditionalFormatRule } from '../core/conditional-format';
import { type DataValidationRule } from '../core/data-validation';
import { type CellHyperlink } from '../core/hyperlink';
import { type InkStroke } from '../core/ink';
import { type CellTextRun } from '../core/rich-text';
import { type SparklineGroup } from '../core/sparkline';
import {
  applyCellChanges, applyDelta, diffWorkbook, equalDto, estimateDtoBytes, invertDelta,
  sameAuthoredCell, sameAuthoredWorkbook, type CellChange, type WorkbookDelta,
} from '../core/workbook-delta';
import {
  cellKey, DocumentError, documentLimits, findReferencedCell, inRange, ownDto, type CellContent, type CellReference,
  type CellExtent, type CellStyle, type DocumentId, type IdFactory, type WorkbookDocument, type WorkbookName,
} from '../core/workbook';
import {
  requireDocument, validateCellValue, validateId, validateTarget, validateWorkbook,
} from '../core/workbook-validation';
import {
  applyFormulaSpillUpdates, removeOrphanedFormulaSpillCells, removeOrphanedPythonSpillCells,
} from '../core/python-spills';
import {
  workbookProtocolVersion, type NativeCalculationRequest, type NativeCalculationReply,
  type SnapshotBasis, type WorkerBasis, type WorkbookSnapshot,
} from './workbook-protocol';

export interface CellEdit {
  readonly target: CellReference;
  readonly content: CellContent;
  readonly style?: CellStyle;
  /** Preserve by default. Set false to replace style or remove it by omitting style. */
  readonly preserveStyle?: boolean;
  readonly richText?: readonly CellTextRun[];
  /** Preserve by default on matching text content. Set false to replace or clear richText. */
  readonly preserveRichText?: boolean;
  readonly cellId?: DocumentId;
  readonly requiresExternalCalculation?: boolean;
  readonly resetCache?: boolean;
}
export interface SetCellsCommand {
  readonly kind: 'set-cells';
  readonly edits: readonly CellEdit[];
  readonly label?: string;
  readonly names?: readonly WorkbookName[];
  readonly merges?: readonly { readonly sheetId: DocumentId; readonly ranges: readonly CellExtent[] }[];
  readonly conditionalFormats?: readonly { readonly sheetId: DocumentId; readonly rules: readonly ConditionalFormatRule[] }[];
  readonly sparklineGroups?: readonly { readonly sheetId: DocumentId; readonly groups: readonly SparklineGroup[] }[];
  readonly dataValidations?: readonly { readonly sheetId: DocumentId; readonly rules: readonly DataValidationRule[] }[];
  readonly comments?: readonly { readonly sheetId: DocumentId; readonly comments: readonly CellComment[] }[];
  readonly hyperlinks?: readonly { readonly sheetId: DocumentId; readonly hyperlinks: readonly CellHyperlink[] }[];
  readonly inkStrokes?: readonly { readonly sheetId: DocumentId; readonly inkStrokes: readonly InkStroke[] }[];
}
export interface StructureCommand {
  readonly kind: 'structure';
  readonly document: WorkbookDocument;
  readonly label: string;
  readonly edits?: readonly CellEdit[];
}
export type WorkbookCommand = SetCellsCommand | StructureCommand;
export interface CommandOutcome {
  readonly changed: boolean;
  readonly revision: number;
  readonly delta: WorkbookDelta;
}

interface HistoryBudget {
  readonly transactions: number;
  readonly bytes: number;
}
export const defaultHistoryBudget: HistoryBudget = Object.freeze({ transactions: 100, bytes: 64 * 1024 * 1024 });
export interface SessionOptions {
  readonly makeId: IdFactory;
  readonly initiallySaved?: boolean;
  readonly budget?: Partial<HistoryBudget>;
}

interface HistoryEntry {
  readonly forward: WorkbookDelta;
  readonly inverse: WorkbookDelta;
  readonly before: string;
  readonly after: string;
  readonly bytes: number;
}

function matchesBasis(left: SnapshotBasis, right: SnapshotBasis): boolean {
  return left.sessionId === right.sessionId && left.revision === right.revision &&
    left.generation === right.generation && left.sourceFingerprint === right.sourceFingerprint;
}

const emptyDelta: WorkbookDelta = ownDto({ kind: 'cells', changes: [] });

/** Owns the active workbook. All state transitions are synchronous between detached I/O tasks. */
export class WorkbookSession {
  readonly #makeId: IdFactory;
  readonly #budget: HistoryBudget;
  readonly #undo: HistoryEntry[] = [];
  readonly #redo: HistoryEntry[] = [];
  #issuedSnapshots = new WeakSet<WorkbookSnapshot>();
  #active: WorkbookSnapshot;
  #saved: WorkbookSnapshot | undefined;
  #dirty: boolean;
  #historyBytes = 0;
  #requestSerial = 0;
  #nativeRequest: WorkerBasis | undefined;
  #unlockedProtectedRanges = new Map<DocumentId, Set<DocumentId>>();
  #unlockedPasswordHashes = new Map<DocumentId, string>();

  constructor(document: WorkbookDocument, options: SessionOptions) {
    this.#makeId = options.makeId;
    this.#budget = { ...defaultHistoryBudget, ...options.budget };
    requireDocument(Number.isSafeInteger(this.#budget.transactions) && this.#budget.transactions > 0 &&
      this.#budget.transactions <= defaultHistoryBudget.transactions &&
      Number.isSafeInteger(this.#budget.bytes) && this.#budget.bytes > 0 && this.#budget.bytes <= defaultHistoryBudget.bytes,
    'Invalid history budget.');
    const owned = ownDto(document);
    validateWorkbook(owned);
    this.#active = this.#newSnapshot(owned, 0, 0);
    this.#saved = options.initiallySaved === false ? undefined : this.#active;
    this.#dirty = !this.#saved;
  }

  get active() { return this.#active.document; }
  get sessionId() { return this.#active.sessionId; }
  get revision() { return this.#active.revision; }
  get sourceFingerprint() { return this.#active.sourceFingerprint; }
  get savedIdentity() { return this.#saved?.sourceFingerprint; }
  get isDirty() { return this.#dirty; }
  get canUndo() { return this.#undo.length > 0; }
  get canRedo() { return this.#redo.length > 0; }
  get undoCount() { return this.#undo.length; }
  get historyBytes() { return this.#historyBytes; }

  capture(): WorkbookSnapshot {
    let snapshot = this.#active;
    if (this.#unlockedProtectedRanges.size > 0) {
      const unlocked: Record<DocumentId, readonly DocumentId[]> = {};
      for (const [sheetId, ids] of this.#unlockedProtectedRanges) {
        if (ids.size > 0) unlocked[sheetId] = [...ids];
      }
      if (Object.keys(unlocked).length > 0) {
        snapshot = ownDto({ ...snapshot, unlockedProtectedRanges: unlocked });
      }
    }
    this.#issuedSnapshots.add(snapshot);
    return snapshot;
  }

  unlockedProtectedRanges(sheetId: DocumentId): ReadonlySet<DocumentId> {
    const ids = this.#unlockedProtectedRanges.get(sheetId);
    return ids ? new Set(ids) : new Set();
  }

  isProtectedRangeUnlocked(sheetId: DocumentId, rangeId: DocumentId): boolean {
    return this.#unlockedProtectedRanges.get(sheetId)?.has(rangeId) ?? false;
  }

  unlockProtectedRange(sheetId: DocumentId, rangeId: DocumentId, password: string): boolean {
    const sheet = this.active.sheets.find(s => s.id === sheetId);
    requireDocument(sheet, 'The worksheet no longer exists.');
    const range = sheet.protectedRanges?.find(r => r.id === rangeId);
    requireDocument(range, 'The Allow Edit Range no longer exists.');
    if (range.password) {
      if (!verifyProtectionPassword(password, range.password)) {
        throw new ProtectionError(INVALID_PROTECTION_PASSWORD_MESSAGE);
      }
    }
    let set = this.#unlockedProtectedRanges.get(sheetId);
    if (!set) {
      set = new Set<DocumentId>();
      this.#unlockedProtectedRanges.set(sheetId, set);
    }
    set.add(rangeId);
    if (range.password) {
      this.#unlockedPasswordHashes.set(rangeId, `${range.password.algorithm}:${range.password.hash}:${range.password.salt ?? ''}:${range.password.spinCount ?? ''}`);
    }
    return true;
  }

  clearUnlockedProtectedRanges(sheetId?: DocumentId): void {
    if (sheetId === undefined) {
      this.#unlockedProtectedRanges.clear();
      this.#unlockedPasswordHashes.clear();
      return;
    }
    const existing = this.#unlockedProtectedRanges.get(sheetId);
    if (existing) {
      for (const id of existing) this.#unlockedPasswordHashes.delete(id);
      this.#unlockedProtectedRanges.delete(sheetId);
    }
  }

  isCurrent(basis: SnapshotBasis): boolean {
    return matchesBasis(basis, this.#active);
  }

  isCurrentAuthored(basis: WorkbookSnapshot): boolean {
    return basis.sessionId === this.sessionId && basis.authoredRevision === this.#active.authoredRevision;
  }

  adopt(document: WorkbookDocument, saved = true): void {
    const owned = ownDto(document);
    validateWorkbook(owned);
    const snapshot = this.#newSnapshot(owned, this.revision + 1, this.#active.generation + 1);
    this.#active = snapshot;
    this.#issuedSnapshots = new WeakSet();
    this.#saved = saved ? snapshot : undefined;
    this.#dirty = !saved;
    this.#nativeRequest = undefined;
    this.#unlockedProtectedRanges.clear();
    this.#unlockedPasswordHashes.clear();
    this.#undo.length = 0;
    this.#redo.length = 0;
    this.#historyBytes = 0;
  }

  tryAdopt(basis: SnapshotBasis, document: WorkbookDocument, saved = true): boolean {
    if (!this.isCurrent(basis)) return false;
    this.adopt(document, saved);
    return true;
  }

  markSaved(snapshot: WorkbookSnapshot): boolean {
    if (!this.#issuedSnapshots.has(snapshot) || snapshot.sessionId !== this.sessionId) return false;
    const dirty = !sameAuthoredWorkbook(snapshot.document, this.active);
    this.#saved = snapshot;
    this.#dirty = dirty;
    return true;
  }

  execute(command: WorkbookCommand): CommandOutcome {
    const label = command.kind === 'set-cells' ? command.label ?? 'Edit cells' : command.label;
    requireDocument(typeof label === 'string' && label.length <= 256, 'Invalid command label.');
    let candidate: WorkbookDocument;
    switch (command.kind) {
      case 'structure':
        candidate = ownDto(command.document);
        requireDocument(candidate?.id === this.active.id, 'Structure cannot replace workbook identity.');
        if (command.edits) candidate = this.#editCells(command.edits, candidate);
        break;
      case 'set-cells':
        candidate = this.#editCells(command.edits);
        if (command.names || command.merges || command.conditionalFormats || command.sparklineGroups || command.dataValidations || command.comments || command.hyperlinks || command.inkStrokes) {
          const merges = new Map(command.merges?.map(item => [item.sheetId, item.ranges]));
          const cfs = new Map(command.conditionalFormats?.map(item => [item.sheetId, item.rules]));
          const sparklines = new Map(command.sparklineGroups?.map(item => [item.sheetId, item.groups]));
          const validations = new Map(command.dataValidations?.map(item => [item.sheetId, item.rules]));
          const sheetComments = new Map(command.comments?.map(item => [item.sheetId, item.comments]));
          const sheetHyperlinks = new Map(command.hyperlinks?.map(item => [item.sheetId, item.hyperlinks]));
          const sheetInkStrokes = new Map(command.inkStrokes?.map(item => [item.sheetId, item.inkStrokes]));
          requireDocument(merges.size === (command.merges?.length ?? 0) &&
            [...merges.keys()].every(id => candidate.sheets.some(sheet => sheet.id === id)), 'Invalid merge update sheets.');
          requireDocument(cfs.size === (command.conditionalFormats?.length ?? 0) &&
            [...cfs.keys()].every(id => candidate.sheets.some(sheet => sheet.id === id)), 'Invalid conditional format update sheets.');
          requireDocument(sparklines.size === (command.sparklineGroups?.length ?? 0) &&
            [...sparklines.keys()].every(id => candidate.sheets.some(sheet => sheet.id === id)), 'Invalid sparkline update sheets.');
          requireDocument(validations.size === (command.dataValidations?.length ?? 0) &&
            [...validations.keys()].every(id => candidate.sheets.some(sheet => sheet.id === id)), 'Invalid data validation update sheets.');
          requireDocument(sheetComments.size === (command.comments?.length ?? 0) &&
            [...sheetComments.keys()].every(id => candidate.sheets.some(sheet => sheet.id === id)), 'Invalid comment update sheets.');
          requireDocument(sheetHyperlinks.size === (command.hyperlinks?.length ?? 0) &&
            [...sheetHyperlinks.keys()].every(id => candidate.sheets.some(sheet => sheet.id === id)), 'Invalid hyperlink update sheets.');
          requireDocument(sheetInkStrokes.size === (command.inkStrokes?.length ?? 0) &&
            [...sheetInkStrokes.keys()].every(id => candidate.sheets.some(sheet => sheet.id === id)), 'Invalid ink update sheets.');
          candidate = ownDto({
            ...candidate,
            names: command.names ?? candidate.names,
            sheets: candidate.sheets.map(sheet => {
              let next = merges.has(sheet.id) ? { ...sheet, merges: merges.get(sheet.id)! } : sheet;
              if (cfs.has(sheet.id)) {
                const rules = cfs.get(sheet.id)!;
                const { conditionalFormats: _prev, ...rest } = next;
                next = rules.length > 0 ? { ...rest, conditionalFormats: rules } : rest;
              }
              if (sparklines.has(sheet.id)) {
                const groups = sparklines.get(sheet.id)!;
                const { sparklineGroups: _prev, ...rest } = next;
                next = groups.length > 0 ? { ...rest, sparklineGroups: groups } : rest;
              }
              if (validations.has(sheet.id)) {
                const rules = validations.get(sheet.id)!;
                const { dataValidations: _prev, ...rest } = next;
                next = rules.length > 0 ? { ...rest, dataValidations: rules } : rest;
              }
              if (sheetComments.has(sheet.id)) {
                const items = sheetComments.get(sheet.id)!;
                const { comments: _prev, ...rest } = next;
                next = items.length > 0 ? { ...rest, comments: items } : rest;
              }
              if (sheetHyperlinks.has(sheet.id)) {
                const items = sheetHyperlinks.get(sheet.id)!;
                const { hyperlinks: _prev, ...rest } = next;
                next = items.length > 0 ? { ...rest, hyperlinks: items } : rest;
              }
              if (sheetInkStrokes.has(sheet.id)) {
                const items = sheetInkStrokes.get(sheet.id)!;
                const { inkStrokes: _prev, ...rest } = next;
                next = items.length > 0 ? { ...rest, inkStrokes: items } : rest;
              }
              return next;
            }),
          });
        }
        {
          const sheetsById = new Map(candidate.sheets.map(sheet => [sheet.id, sheet]));
          for (const edit of command.edits) {
            if (edit.content.kind === 'blank') continue;
            const sheet = sheetsById.get(edit.target.sheetId);
            if (!sheet || sheet.merges.length === 0) continue;
            const isCovered = sheet.merges.some(m =>
              edit.target.row >= m.row && edit.target.row < m.row + m.rows &&
              edit.target.column >= m.column && edit.target.column < m.column + m.columns &&
              !(edit.target.row === m.row && edit.target.column === m.column));
            if (!isCovered) continue;
            const prior = findReferencedCell(this.active, edit.target);
            requireDocument(prior !== undefined && equalDto(prior.content, edit.content),
              'Cannot put this cell in a merged range.');
          }
        }
        break;
      default:
        throw new DocumentError('Unsupported workbook command.');
    }
    candidate = removeOrphanedFormulaSpillCells(removeOrphanedPythonSpillCells(candidate));
    if (candidate === this.active) return { changed: false, revision: this.revision, delta: emptyDelta };
    validateWorkbook(candidate);
    const delta = diffWorkbook(this.active, candidate);
    const authoredChanged = delta.kind !== 'cells' ? !sameAuthoredWorkbook(this.active, candidate) :
      delta.changes.some(change => !change.before || !change.after || !sameAuthoredCell(change.before, change.after));
    if (!authoredChanged) return { changed: false, revision: this.revision, delta: emptyDelta };

    const after = this.#nextIdentity(candidate);
    const bytes = 256 + 2 * label.length + 2 * estimateDtoBytes(delta);
    requireDocument(bytes <= this.#budget.bytes, 'Edit exceeds the Undo budget. Split it into smaller edits.');
    const entry = { forward: delta, inverse: invertDelta(delta), before: this.sourceFingerprint, after, bytes };
    for (const old of this.#redo) this.#historyBytes -= old.bytes;
    this.#redo.length = 0;
    while (this.#undo.length >= this.#budget.transactions || this.#historyBytes + bytes > this.#budget.bytes) {
      this.#historyBytes -= this.#undo.shift()!.bytes;
    }
    this.#undo.push(entry);
    this.#historyBytes += bytes;
    this.#advance(candidate, after, after !== this.savedIdentity);
    return { changed: true, revision: this.revision, delta };
  }

  tryExecute(basis: SnapshotBasis, command: WorkbookCommand): boolean {
    if (!this.isCurrent(basis)) return false;
    this.execute(command);
    return true;
  }

  /** Atomically accepts a detached calculation generation, retaining history only for authored output changes. */
  tryCommitGeneration(basis: SnapshotBasis, document: WorkbookDocument, label: string): boolean {
    if (!this.isCurrent(basis)) return false;
    requireDocument(typeof label === 'string' && label.length <= 256, 'Invalid command label.');
    const candidate = removeOrphanedFormulaSpillCells(removeOrphanedPythonSpillCells(ownDto(document)));
    requireDocument(candidate?.id === this.active.id, 'Calculation generation cannot replace workbook identity.');
    validateWorkbook(candidate);
    if (equalDto(candidate, this.active)) return true;
    if (!sameAuthoredWorkbook(this.active, candidate)) {
      this.execute({ kind: 'structure', document: candidate, label });
      return true;
    }
    this.#advance(candidate, this.sourceFingerprint, this.#dirty, false);
    return true;
  }

  undo(): boolean { return this.#moveHistory(this.#undo, this.#redo, true); }
  redo(): boolean { return this.#moveHistory(this.#redo, this.#undo, false); }

  beginNativeCalculation(runtimeFingerprint: string): NativeCalculationRequest {
    requireDocument(typeof runtimeFingerprint === 'string' && runtimeFingerprint.length > 0 &&
      runtimeFingerprint.length <= 128, 'Invalid calculation runtime fingerprint.');
    const { authoredRevision: _authoredRevision, ...basis } = this.#active;
    const request = ownDto<NativeCalculationRequest>({
      ...basis, kind: 'calculate-native', protocolVersion: workbookProtocolVersion,
      requestId: String(++this.#requestSerial), runtimeFingerprint,
    });
    this.#nativeRequest = request;
    return request;
  }

  cancelNativeCalculation(): void {
    this.#nativeRequest = undefined;
  }

  tryCommitNativeCalculation(reply: NativeCalculationReply): boolean {
    const expected = this.#nativeRequest;
    if (!expected || reply?.kind !== 'native-calculated' || reply.protocolVersion !== expected.protocolVersion ||
        reply.requestId !== expected.requestId || reply.runtimeFingerprint !== expected.runtimeFingerprint ||
        !matchesBasis(reply, expected) || !this.isCurrent(expected)) return false;

    requireDocument(Array.isArray(reply.updates) && reply.updates.length <= documentLimits.formulas, 'Invalid calculation batch size.');
    const sheetIds = new Set(this.active.sheets.map(sheet => sheet.id));
    const seen = new Set<string>();
    let hasSpillPayload = false;
    for (const update of reply.updates) {
      requireDocument(update?.target, 'Missing calculation target.');
      const { target, cache, spill } = update;
      const key = this.#validateTarget(target, sheetIds, seen);
      seen.add(key);
      const cell = findReferencedCell(this.active, target);
      requireDocument(cell?.content.kind === 'formula', 'Calculation can update only existing native formula caches.');
      if (cache !== undefined) validateCellValue(cache, true);
      if (spill !== undefined) {
        hasSpillPayload = true;
        requireDocument(inRange(spill.rows, 1, documentLimits.rows) && inRange(spill.columns, 1, documentLimits.columns) &&
          spill.rows * spill.columns <= 100_000 && Array.isArray(spill.cells) && spill.cells.length === spill.rows * spill.columns,
          'Invalid formula spill payload.');
        for (const item of spill.cells) {
          if (item !== null) validateCellValue(item, true);
        }
      }
    }
    const candidate = applyFormulaSpillUpdates(this.active, reply.updates, this.#makeId);
    if (hasSpillPayload) validateWorkbook(candidate);
    if (candidate !== this.active) this.#advance(candidate, this.sourceFingerprint, this.isDirty, false);
    this.#nativeRequest = undefined;
    return true;
  }

  #newSnapshot(document: WorkbookDocument, revision: number, generation: number): WorkbookSnapshot {
    const sessionId = this.#makeId();
    validateId(sessionId);
    requireDocument(sessionId !== this.#active?.sessionId, 'A new workbook session needs a fresh identity.');
    return ownDto({ document, sessionId, revision, generation, authoredRevision: revision, sourceFingerprint: `${sessionId}:${revision}` });
  }

  #nextIdentity(document: WorkbookDocument): string {
    if (this.#saved && sameAuthoredWorkbook(document, this.#saved.document)) return this.#saved.sourceFingerprint;
    return `${this.sessionId}:${this.revision + 1}`;
  }

  #isDirtyAt(document: WorkbookDocument, identity: string): boolean {
    return !this.#saved || identity !== this.#saved.sourceFingerprint &&
      !sameAuthoredWorkbook(document, this.#saved.document);
  }

  #advance(document: WorkbookDocument, sourceFingerprint: string, dirty: boolean, authored = true): void {
    this.#active = ownDto({
      document, sessionId: this.sessionId, revision: this.revision + 1,
      generation: this.#active.generation + 1, sourceFingerprint,
      authoredRevision: authored ? this.revision + 1 : this.#active.authoredRevision,
    });
    this.#dirty = dirty;
    this.#nativeRequest = undefined;
    this.#pruneUnlockedProtectedRanges();
  }

  #pruneUnlockedProtectedRanges(): void {
    if (this.#unlockedProtectedRanges.size === 0) return;
    for (const [sheetId, ids] of [...this.#unlockedProtectedRanges]) {
      const sheet = this.active.sheets.find(s => s.id === sheetId);
      if (!sheet || !sheet.protection?.enabled) {
        for (const id of ids) this.#unlockedPasswordHashes.delete(id);
        this.#unlockedProtectedRanges.delete(sheetId);
        continue;
      }
      const rangeMap = new Map((sheet.protectedRanges ?? []).map(r => [r.id, r]));
      for (const id of [...ids]) {
        const range = rangeMap.get(id);
        if (!range) {
          ids.delete(id);
          this.#unlockedPasswordHashes.delete(id);
          continue;
        }
        const expectedHash = this.#unlockedPasswordHashes.get(id);
        const currentHash = range.password
          ? `${range.password.algorithm}:${range.password.hash}:${range.password.salt ?? ''}:${range.password.spinCount ?? ''}`
          : undefined;
        if (expectedHash !== currentHash) {
          ids.delete(id);
          this.#unlockedPasswordHashes.delete(id);
        }
      }
      if (ids.size === 0) this.#unlockedProtectedRanges.delete(sheetId);
    }
  }

  #moveHistory(from: HistoryEntry[], to: HistoryEntry[], undo: boolean): boolean {
    const entry = from.at(-1);
    if (!entry) return false;
    requireDocument(this.sourceFingerprint === (undo ? entry.after : entry.before), 'History does not match the workbook.');
    const document = removeOrphanedFormulaSpillCells(applyDelta(this.active, undo ? entry.inverse : entry.forward));
    validateWorkbook(document);
    const identity = undo ? entry.before : entry.after;
    const dirty = this.#isDirtyAt(document, identity);
    from.pop();
    to.push(entry);
    this.#advance(document, identity, dirty);
    return true;
  }

  #validateTarget(target: CellReference, sheetIds: ReadonlySet<string>, seen: ReadonlySet<string>): string {
    validateTarget(target, sheetIds);
    const key = `${target.sheetId}:${cellKey(target)}`;
    requireDocument(!seen.has(key), 'Duplicate target in workbook transaction.');
    return key;
  }

  #editCells(edits: readonly CellEdit[], document = this.active): WorkbookDocument {
    requireDocument(Array.isArray(edits), 'Missing cell edits.');
    const sheetIds = new Set(document.sheets.map(sheet => sheet.id));
    const seen = new Set<string>();
    // Guard against partial mutations of multi-cell legacy CSE array blocks.
    const editedBySheet = new Map<string, Map<number, CellEdit>>();
    for (const edit of edits) {
      if (!edit?.target) continue;
      let map = editedBySheet.get(edit.target.sheetId);
      if (!map) editedBySheet.set(edit.target.sheetId, map = new Map());
      map.set(cellKey(edit.target), edit);
    }
    for (const [sheetId, editedCells] of editedBySheet) {
      const sheet = document.sheets.find(s => s.id === sheetId);
      if (!sheet) continue;
      for (const cell of sheet.cells) {
        if (!isMultiCellCseAnchor(cell)) continue;
        const cseBox = cseExtentOf(cell)!;
        const anchorKey = cellKey(cell);
        let touchesBlock = false;
        let touchesChild = false;
        let allCellsEdited = true;
        for (let r = cseBox.row; r < cseBox.row + cseBox.rows; r++) {
          for (let c = cseBox.column; c < cseBox.column + cseBox.columns; c++) {
            const key = cellKey({ row: r, column: c });
            const edit = editedCells.get(key);
            if (!edit) {
              allCellsEdited = false;
              continue;
            }
            if (key === anchorKey) {
              if (!equalDto(edit.content, cell.content)) touchesBlock = true;
            } else {
              const priorChild = findReferencedCell(document, { sheetId, row: r, column: c });
              if (!priorChild || !equalDto(edit.content, priorChild.content)) {
                touchesBlock = true;
                touchesChild = true;
              }
            }
          }
        }
        if (touchesBlock && !allCellsEdited) {
          // Allow replacing the anchor formula itself ONLY if no partial child edits exist.
          const anchorEdit = editedCells.get(anchorKey);
          const anchorKeepsSameCse =
            anchorEdit !== undefined &&
            anchorEdit.content.kind === 'formula' &&
            equalDto(anchorEdit.content.arrayExtent, cell.content.kind === 'formula' ? cell.content.arrayExtent : undefined);
          if (!anchorKeepsSameCse || touchesChild) {
            throw new DocumentError(CSE_PARTIAL_EDIT_MESSAGE);
          }
        }
      }
    }
    const changes: CellChange[] = [];
    for (const edit of edits) {
      requireDocument(edit?.target, 'Missing edit target.');
      const { target, content } = edit;
      seen.add(this.#validateTarget(target, sheetIds, seen));
      validateCellValue(content);
      if (edit.cellId !== undefined) validateId(edit.cellId);
      const prior = findReferencedCell(document, target);
      requireDocument(!prior?.spillOwner || prior.spillKind === 'formula' || equalDto(content, prior.content),
        'Generated cell is read-only; edit its Python anchor instead.');
      const style = edit.preserveStyle === false ? edit.style : prior?.style;
      const sameContent = equalDto(content, prior?.content);
      const richText =
        content.kind !== 'text'
          ? undefined
          : edit.preserveRichText === false
            ? (edit.richText?.length ? edit.richText : undefined)
            : edit.richText !== undefined
              ? (edit.richText.length ? edit.richText : undefined)
              : sameContent
                ? prior?.richText
                : undefined;
      const external = edit.requiresExternalCalculation || sameContent && prior?.requiresExternalCalculation;
      requireDocument(!external || content.kind === 'formula', 'External calculation requires a formula.');
      const cache = !edit.resetCache && (sameContent || content.kind === 'formula') ? prior?.cache : undefined;
      if (content.kind === 'blank' && style === undefined && !(sameContent && !edit.resetCache && prior?.spillOwner)) {
        if (prior) changes.push({ target });
        continue;
      }
      const after = {
        id: edit.cellId ?? prior?.id ?? this.#makeId(), row: target.row, column: target.column, content,
        ...(style !== undefined && { style }),
        ...(richText !== undefined && { richText }),
        ...(cache && { cache }),
        ...(external && { requiresExternalCalculation: true }),
        ...(sameContent && !edit.resetCache && prior?.spillOwner && { spillOwner: prior.spillOwner }),
        ...(sameContent && !edit.resetCache && prior?.spillKind && { spillKind: prior.spillKind }),
        ...(sameContent && !edit.resetCache && prior?.spillExtent && { spillExtent: prior.spillExtent }),
      };
      if (!equalDto(prior, after)) changes.push({ target, after });
    }
    return applyCellChanges(document, changes);
  }
}
