import {
  createProtectionPassword,
  defaultSheetProtectionOptions,
  INVALID_PROTECTION_PASSWORD_MESSAGE,
  isCellHidden,
  isCellLocked,
  isSheetProtected,
  PROTECTED_SHEET_MESSAGE,
  protectionLimits,
  ProtectionError,
  verifyProtectionPassword,
  type ProtectedRange,
  type SheetProtection,
  type SheetProtectionPermissions,
  type WorkbookProtection,
} from '../core/protection';
import {
  documentLimits,
  findColumnStyle,
  findRowStyle,
  ownDto,
  type CellExtent,
  type DocumentId,
  type IdFactory,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { requireDocument, validateWorkbook } from '../core/workbook-validation';
import { rangeSpanKind, type EditRange } from './editing-commands';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { StructureCommand } from './workbook-session';

function sheetOrThrow(document: WorkbookDocument, sheetId: DocumentId): SheetDocument {
  const sheet = document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  return sheet;
}

export function protectSheet(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  options: Partial<SheetProtectionPermissions> = {},
  password?: string,
  salt?: Uint8Array,
): StructureCommand {
  const sheet = sheetOrThrow(basis.document, sheetId);
  if (password !== undefined && password.length > 0) {
    requireDocument(
      password.length <= protectionLimits.maxPasswordLength,
      `Password must be at most ${protectionLimits.maxPasswordLength} characters.`,
    );
  }
  const perms: SheetProtectionPermissions = { ...defaultSheetProtectionOptions(), ...options };
  const protection: SheetProtection = {
    enabled: true,
    ...(password !== undefined && password.length > 0
      ? { password: createProtectionPassword(password, salt) }
      : {}),
    selectLockedCells: Boolean(perms.selectLockedCells),
    selectUnlockedCells: Boolean(perms.selectUnlockedCells),
    formatCells: Boolean(perms.formatCells),
    formatColumns: Boolean(perms.formatColumns),
    formatRows: Boolean(perms.formatRows),
    insertColumns: Boolean(perms.insertColumns),
    insertRows: Boolean(perms.insertRows),
    insertHyperlinks: Boolean(perms.insertHyperlinks),
    deleteColumns: Boolean(perms.deleteColumns),
    deleteRows: Boolean(perms.deleteRows),
    sort: Boolean(perms.sort),
    autoFilter: Boolean(perms.autoFilter),
    pivotTables: Boolean(perms.pivotTables),
    objects: Boolean(perms.objects),
    scenarios: Boolean(perms.scenarios),
  };
  const nextSheet: SheetDocument = { ...sheet, protection };
  const nextDoc = ownDto({
    ...basis.document,
    sheets: basis.document.sheets.map(s => (s.id === sheetId ? nextSheet : s)),
  });
  validateWorkbook(nextDoc);
  return { kind: 'structure', label: 'Protect Sheet', document: nextDoc };
}

export function unprotectSheet(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  password?: string,
): StructureCommand {
  const sheet = sheetOrThrow(basis.document, sheetId);
  if (!sheet.protection?.enabled) {
    return { kind: 'structure', label: 'Unprotect Sheet', document: basis.document };
  }
  if (sheet.protection.password) {
    if (!verifyProtectionPassword(password ?? '', sheet.protection.password)) {
      throw new ProtectionError(INVALID_PROTECTION_PASSWORD_MESSAGE);
    }
  }
  const { protection: _removed, ...rest } = sheet;
  const nextDoc = ownDto({
    ...basis.document,
    sheets: basis.document.sheets.map(s => (s.id === sheetId ? rest : s)),
  });
  validateWorkbook(nextDoc);
  return { kind: 'structure', label: 'Unprotect Sheet', document: nextDoc };
}

export function protectWorkbook(
  basis: WorkbookSnapshot,
  password?: string,
  salt?: Uint8Array,
): StructureCommand {
  if (password !== undefined && password.length > 0) {
    requireDocument(
      password.length <= protectionLimits.maxPasswordLength,
      `Password must be at most ${protectionLimits.maxPasswordLength} characters.`,
    );
  }
  const protection: WorkbookProtection = {
    lockStructure: true,
    ...(password !== undefined && password.length > 0
      ? { password: createProtectionPassword(password, salt) }
      : {}),
  };
  const nextDoc = ownDto({ ...basis.document, protection });
  validateWorkbook(nextDoc);
  return { kind: 'structure', label: 'Protect Workbook', document: nextDoc };
}

export function unprotectWorkbook(
  basis: WorkbookSnapshot,
  password?: string,
): StructureCommand {
  if (!basis.document.protection?.lockStructure) {
    return { kind: 'structure', label: 'Unprotect Workbook', document: basis.document };
  }
  if (basis.document.protection.password) {
    if (!verifyProtectionPassword(password ?? '', basis.document.protection.password)) {
      throw new ProtectionError(INVALID_PROTECTION_PASSWORD_MESSAGE);
    }
  }
  const { protection: _removed, ...rest } = basis.document;
  const nextDoc = ownDto(rest);
  validateWorkbook(nextDoc);
  return { kind: 'structure', label: 'Unprotect Workbook', document: nextDoc };
}

export interface ProtectedRangeInput {
  readonly title: string;
  readonly sqref: readonly CellExtent[];
  readonly password?: string;
}

export interface ProtectedRangeUpdateInput {
  readonly title?: string;
  readonly sqref?: readonly CellExtent[];
  /** `undefined` preserves existing password; `null` or `''` clears it; non-empty hashes a new password. */
  readonly password?: string | null;
}

function validateRangePasswordInput(password: string | undefined): void {
  if (password !== undefined && password.length > 0) {
    requireDocument(
      password.length <= protectionLimits.maxPasswordLength,
      `Password must be at most ${protectionLimits.maxPasswordLength} characters.`,
    );
  }
}

function replaceSheetProtectedRanges(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  ranges: readonly ProtectedRange[],
  label: string,
): StructureCommand {
  const sheet = sheetOrThrow(basis.document, sheetId);
  const { protectedRanges: _prev, ...rest } = sheet;
  const nextSheet: SheetDocument = ranges.length > 0
    ? { ...rest, protectedRanges: ranges }
    : rest;
  const nextDoc = ownDto({
    ...basis.document,
    sheets: basis.document.sheets.map(s => (s.id === sheetId ? nextSheet : s)),
  });
  validateWorkbook(nextDoc);
  return { kind: 'structure', label, document: nextDoc };
}

export function addProtectedRange(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  input: ProtectedRangeInput,
  makeId: IdFactory,
  salt?: Uint8Array,
): StructureCommand {
  const sheet = sheetOrThrow(basis.document, sheetId);
  if (isSheetProtected(sheet)) {
    throw new ProtectionError(PROTECTED_SHEET_MESSAGE);
  }
  validateRangePasswordInput(input.password);
  const title = input.title.trim();
  const nextRange: ProtectedRange = {
    id: makeId(),
    title,
    sqref: input.sqref,
    ...(input.password !== undefined && input.password.length > 0
      ? { password: createProtectionPassword(input.password, salt) }
      : {}),
  };
  const nextRanges = [...(sheet.protectedRanges ?? []), nextRange];
  return replaceSheetProtectedRanges(basis, sheetId, nextRanges, 'Add Allow Edit Range');
}

export function updateProtectedRange(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  rangeId: DocumentId,
  input: ProtectedRangeUpdateInput,
  salt?: Uint8Array,
): StructureCommand {
  const sheet = sheetOrThrow(basis.document, sheetId);
  if (isSheetProtected(sheet)) {
    throw new ProtectionError(PROTECTED_SHEET_MESSAGE);
  }
  const existing = sheet.protectedRanges ?? [];
  const index = existing.findIndex(r => r.id === rangeId);
  requireDocument(index >= 0, 'The Allow Edit Range no longer exists.');
  const current = existing[index]!;
  if (typeof input.password === 'string') validateRangePasswordInput(input.password);
  const password = input.password === undefined
    ? current.password
    : input.password === null || input.password === ''
      ? undefined
      : createProtectionPassword(input.password, salt);
  const { password: _oldPw, ...base } = current;
  const updated: ProtectedRange = {
    ...base,
    title: input.title !== undefined ? input.title.trim() : current.title,
    sqref: input.sqref ?? current.sqref,
    ...(password ? { password } : {}),
  };
  const nextRanges = existing.map((r, i) => (i === index ? updated : r));
  return replaceSheetProtectedRanges(basis, sheetId, nextRanges, 'Modify Allow Edit Range');
}

export function deleteProtectedRange(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  rangeId: DocumentId,
): StructureCommand {
  const sheet = sheetOrThrow(basis.document, sheetId);
  if (isSheetProtected(sheet)) {
    throw new ProtectionError(PROTECTED_SHEET_MESSAGE);
  }
  const existing = sheet.protectedRanges ?? [];
  const nextRanges = existing.filter(r => r.id !== rangeId);
  if (nextRanges.length === existing.length) {
    return { kind: 'structure', label: 'Delete Allow Edit Range', document: basis.document };
  }
  return replaceSheetProtectedRanges(basis, sheetId, nextRanges, 'Delete Allow Edit Range');
}

export function setProtectedRanges(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  ranges: readonly ProtectedRange[],
): StructureCommand {
  const sheet = sheetOrThrow(basis.document, sheetId);
  if (isSheetProtected(sheet)) {
    throw new ProtectionError(PROTECTED_SHEET_MESSAGE);
  }
  return replaceSheetProtectedRanges(basis, sheetId, ranges, 'Update Allow Edit Ranges');
}

export interface SelectionProtectionState {
  readonly locked: boolean | 'mixed';
  readonly hidden: boolean | 'mixed';
}

/**
 * Computes tri-state Locked / Hidden checkbox state for `Format Cells → Protection`
 * across cell and axis selections without enumerating 1,048,576 rows.
 */
export function querySelectionProtection(
  sheet: SheetDocument,
  ranges: readonly EditRange[],
): SelectionProtectionState {
  let seenLockedTrue = false;
  let seenLockedFalse = false;
  let seenHiddenTrue = false;
  let seenHiddenFalse = false;

  const record = (locked: boolean, hidden: boolean) => {
    if (locked) seenLockedTrue = true;
    else seenLockedFalse = true;
    if (hidden) seenHiddenTrue = true;
    else seenHiddenFalse = true;
  };

  for (const range of ranges) {
    if (seenLockedTrue && seenLockedFalse && seenHiddenTrue && seenHiddenFalse) break;
    const span = rangeSpanKind(range);
    const r1 = range.row;
    const r2 = range.row + range.rows - 1;
    const c1 = range.column;
    const c2 = range.column + range.columns - 1;

    if (span === 'cells' && range.rows * range.columns <= 10_000) {
      for (let r = r1; r <= r2; r++) {
        for (let c = c1; c <= c2; c++) {
          record(isCellLocked(sheet, { row: r, column: c }), isCellHidden(sheet, { row: r, column: c }));
          if (seenLockedTrue && seenLockedFalse && seenHiddenTrue && seenHiddenFalse) break;
        }
        if (seenLockedTrue && seenLockedFalse && seenHiddenTrue && seenHiddenFalse) break;
      }
      continue;
    }

    if (span === 'sheet') {
      // Unstyled sheet cells default to locked: true, hidden: false.
      const styledColCount = sheet.columns.filter(d => d.style !== undefined).length;
      if (styledColCount < documentLimits.columns) {
        record(true, false);
      }
      for (const dim of sheet.columns) {
        if (dim.style !== undefined) record(dim.style.locked ?? true, dim.style.hidden ?? false);
      }
      for (const dim of sheet.rows) {
        if (dim.style !== undefined) record(dim.style.locked ?? true, dim.style.hidden ?? false);
      }
      for (const cell of sheet.cells) {
        if (cell.style !== undefined) record(cell.style.locked ?? true, cell.style.hidden ?? false);
      }
      continue;
    }

    if (span === 'columns') {
      for (let c = c1; c <= c2; c++) {
        const s = findColumnStyle(sheet, c);
        record(s?.locked ?? true, s?.hidden ?? false);
      }
      for (const dim of sheet.rows) {
        if (dim.style !== undefined) record(dim.style.locked ?? true, dim.style.hidden ?? false);
      }
      for (const cell of sheet.cells) {
        if (cell.column >= c1 && cell.column <= c2 && cell.style !== undefined) {
          record(cell.style.locked ?? true, cell.style.hidden ?? false);
        }
      }
      continue;
    }

    if (span === 'rows') {
      for (let r = r1; r <= r2; r++) {
        const s = findRowStyle(sheet, r);
        record(s?.locked ?? true, s?.hidden ?? false);
      }
      for (const cell of sheet.cells) {
        if (cell.row >= r1 && cell.row <= r2 && cell.style !== undefined) {
          record(cell.style.locked ?? true, cell.style.hidden ?? false);
        }
      }
      continue;
    }

    // Large bounded cell rectangle
    let sampledDefault = false;
    for (const cell of sheet.cells) {
      if (cell.row >= r1 && cell.row <= r2 && cell.column >= c1 && cell.column <= c2 && cell.style !== undefined) {
        record(cell.style.locked ?? true, cell.style.hidden ?? false);
      }
    }
    for (let r = r1; r <= r2 && !sampledDefault; r++) {
      const rs = findRowStyle(sheet, r);
      if (rs !== undefined) record(rs.locked ?? true, rs.hidden ?? false);
      else sampledDefault = true;
    }
    if (sampledDefault) {
      for (let c = c1; c <= c2; c++) {
        const cs = findColumnStyle(sheet, c);
        record(cs?.locked ?? true, cs?.hidden ?? false);
      }
    }
  }

  const locked: boolean | 'mixed' = seenLockedTrue && seenLockedFalse
    ? 'mixed'
    : seenLockedFalse ? false : true;
  const hidden: boolean | 'mixed' = seenHiddenTrue && seenHiddenFalse
    ? 'mixed'
    : seenHiddenTrue ? true : false;
  return { locked, hidden };
}
