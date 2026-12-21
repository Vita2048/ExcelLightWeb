import { describe, expect, it } from 'vitest';
import {
  bytesToBase64,
  base64ToBytes,
  canSelectCell,
  createProtectionPassword,
  defaultSheetProtectionOptions,
  findFirstSelectableCell,
  findLockedProtectedRangeForCell,
  findLockedProtectedRangeForExtent,
  findNextSelectableCell,
  isCellEditableOnProtectedSheet,
  isCellFormulaHidden,
  isCellHidden,
  isCellLocked,
  legacyExcelPasswordHash,
  rangeHasLockedCell,
  sha256,
  sha512,
  verifyProtectionPassword,
  type ProtectedRange,
} from '../../src/core/protection';
import { documentLimits, emptySheet, newWorkbook, type SheetDocument, type WorkbookDocument } from '../../src/core/workbook';
import { diffWorkbook, sameAuthoredWorkbook } from '../../src/core/workbook-delta';
import { validateWorkbook } from '../../src/core/workbook-validation';

let idSeq = 1;
const makeId = () => `00000000-0000-4000-8000-${String(idSeq++).padStart(12, '0')}`;

function hex(bytes: Uint8Array): string {
  return Array.from(bytes, b => b.toString(16).padStart(2, '0')).join('');
}

describe('protection hashing', () => {
  it('computes FIPS 180-4 SHA-256 and SHA-512 vectors accurately', () => {
    const abc = new TextEncoder().encode('abc');
    expect(hex(sha256(abc))).toBe(
      'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad',
    );
    expect(hex(sha512(abc))).toBe(
      'ddaf35a193617abacc417349ae20413112e6fa4e89a97ea20a9eeee64b55d39a' +
      '2192992a274fc1a836ba3c23a3feebbd454d4423643ce80e2a9ac94fa54ca49f',
    );
  });

  it('round-trips base64 encoding and decoding', () => {
    const sample = new Uint8Array([0, 1, 2, 127, 128, 254, 255]);
    expect(Array.from(base64ToBytes(bytesToBase64(sample)))).toEqual(Array.from(sample));
  });

  it('creates and verifies salted SHA-512 password hashes', () => {
    const salt = new Uint8Array(16).fill(7);
    const stored = createProtectionPassword('Secret123!', salt, 100);
    expect(stored.algorithm).toBe('SHA-512');
    expect(stored.spinCount).toBe(100);
    expect(verifyProtectionPassword('Secret123!', stored)).toBe(true);
    expect(verifyProtectionPassword('secret123!', stored)).toBe(false);
    expect(verifyProtectionPassword('', stored)).toBe(false);
  });

  it('computes and verifies legacy Excel 16-bit XOR password hash', () => {
    const hash = legacyExcelPasswordHash('VelvetSweatshop');
    expect(hash).toMatch(/^[0-9A-F]{4}$/u);
    expect(verifyProtectionPassword('VelvetSweatshop', { algorithm: 'legacy-xor', hash })).toBe(true);
    expect(verifyProtectionPassword('wrong', { algorithm: 'legacy-xor', hash })).toBe(false);
  });

  it('rejects excessive spinCount during verification', () => {
    expect(verifyProtectionPassword('x', {
      algorithm: 'SHA-512',
      hash: 'AAAA',
      salt: 'AAAA',
      spinCount: 99_999_999,
    })).toBe(false);
  });
});

describe('cell protection flags and inheritance', () => {
  it('defaults cells to locked=true and hidden=false, respecting cell > row > column precedence', () => {
    const sheet: SheetDocument = {
      ...emptySheet(makeId(), 'Sheet1'),
      columns: [{ index: 2, style: { locked: false, hidden: true } }],
      rows: [{ index: 3, style: { locked: true, hidden: false } }],
      cells: [
        { id: makeId(), row: 3, column: 2, content: { kind: 'number', value: 1 }, style: { locked: false, hidden: true } },
        { id: makeId(), row: 5, column: 2, content: { kind: 'formula', source: '=1+1' } },
      ],
      protection: { enabled: true, ...defaultSheetProtectionOptions() },
    };

    expect(isCellLocked(sheet, { row: 1, column: 1 })).toBe(true);
    expect(isCellHidden(sheet, { row: 1, column: 1 })).toBe(false);
    expect(isCellLocked(sheet, { row: 1, column: 2 })).toBe(false);
    expect(isCellHidden(sheet, { row: 1, column: 2 })).toBe(true);
    expect(isCellFormulaHidden(sheet, { row: 5, column: 2 })).toBe(true);
    // Row overrides column
    expect(isCellLocked(sheet, { row: 3, column: 5 })).toBe(true);
    expect(isCellHidden(sheet, { row: 3, column: 5 })).toBe(false);
    // Cell overrides row & column
    expect(isCellLocked(sheet, { row: 3, column: 2 })).toBe(false);
    expect(isCellHidden(sheet, { row: 3, column: 2 })).toBe(true);
  });

  it('handles rangeHasLockedCell for bounded and axis spans without full-grid iteration', () => {
    const sheet: SheetDocument = {
      ...emptySheet(makeId(), 'Sheet1'),
      columns: [{ index: 2, style: { locked: false } }],
      cells: [
        { id: makeId(), row: 2, column: 2, content: { kind: 'text', value: 'ok' } },
      ],
    };
    expect(rangeHasLockedCell(sheet, { row: 1, column: 2, rows: documentLimits.rows, columns: 1 })).toBe(false);
    expect(rangeHasLockedCell(sheet, { row: 1, column: 1, rows: documentLimits.rows, columns: 1 })).toBe(true);
    expect(rangeHasLockedCell(sheet, { row: 1, column: 1, rows: documentLimits.rows, columns: documentLimits.columns })).toBe(true);

    const withLockedCell: SheetDocument = {
      ...sheet,
      cells: [
        { id: makeId(), row: 10, column: 2, content: { kind: 'text', value: 'locked' }, style: { locked: true } },
      ],
    };
    expect(rangeHasLockedCell(withLockedCell, { row: 1, column: 2, rows: documentLimits.rows, columns: 1 })).toBe(true);
  });
});

describe('selection gating', () => {
  it('restricts selection to unlocked cells when selectLockedCells is false', () => {
    const sheet: SheetDocument = {
      ...emptySheet(makeId(), 'Sheet1'),
      cells: [
        { id: makeId(), row: 2, column: 3, content: { kind: 'text', value: 'editable' }, style: { locked: false } },
      ],
      protection: {
        enabled: true,
        ...defaultSheetProtectionOptions(),
        selectLockedCells: false,
        selectUnlockedCells: true,
      },
    };
    expect(canSelectCell(sheet, { row: 1, column: 1 })).toBe(false);
    expect(canSelectCell(sheet, { row: 2, column: 3 })).toBe(true);
    expect(findFirstSelectableCell(sheet)).toEqual({ row: 2, column: 3 });
    expect(findNextSelectableCell(sheet, { row: 1, column: 1 }, 0, 1)).toEqual({ row: 2, column: 3 });
  });
});

describe('validation and workbook delta detection', () => {
  it('rejects invalid sheet/workbook protection DTOs', () => {
    const wb = newWorkbook(makeId);
    const badSheet = {
      ...wb,
      sheets: [{ ...wb.sheets[0]!, protection: { enabled: false, ...defaultSheetProtectionOptions() } }],
    } as unknown as WorkbookDocument;
    expect(() => validateWorkbook(badSheet)).toThrow();

    const badWorkbook = {
      ...wb,
      protection: { lockStructure: false },
    } as unknown as WorkbookDocument;
    expect(() => validateWorkbook(badWorkbook)).toThrow();
  });

  it('detects WorkbookDocument.protection changes in sameAuthoredWorkbook and diffWorkbook', () => {
    const before = newWorkbook(makeId);
    const after: WorkbookDocument = { ...before, protection: { lockStructure: true } };
    expect(sameAuthoredWorkbook(before, after)).toBe(false);
    const delta = diffWorkbook(before, after);
    expect(delta.kind).toBe('structure');
  });

  it('validates ProtectedRange rules and evaluates editability on protected sheets', () => {
    const wb = newWorkbook(makeId);
    const pw = createProtectionPassword('range-pw', new Uint8Array(16).fill(3), 10);
    const openRange: ProtectedRange = {
      id: makeId(),
      title: 'OpenInputs',
      sqref: [{ row: 2, column: 2, rows: 2, columns: 2 }],
    };
    const pwRange: ProtectedRange = {
      id: makeId(),
      title: 'ProtectedInputs',
      sqref: [{ row: 5, column: 1, rows: 1, columns: 2 }],
      password: pw,
    };
    const validDoc: WorkbookDocument = {
      ...wb,
      sheets: [{
        ...wb.sheets[0]!,
        protection: { enabled: true, ...defaultSheetProtectionOptions() },
        protectedRanges: [openRange, pwRange],
      }],
    };
    expect(() => validateWorkbook(validDoc)).not.toThrow();

    // Duplicate title (case-insensitive) is rejected
    const dupDoc: WorkbookDocument = {
      ...validDoc,
      sheets: [{
        ...validDoc.sheets[0]!,
        protectedRanges: [openRange, { ...pwRange, title: 'openinputs' }],
      }],
    };
    expect(() => validateWorkbook(dupDoc)).toThrow(/Duplicate Allow Edit Range title/i);

    // Empty sqref is rejected
    const emptySqrefDoc: WorkbookDocument = {
      ...validDoc,
      sheets: [{
        ...validDoc.sheets[0]!,
        protectedRanges: [{ ...openRange, sqref: [] }],
      }],
    };
    expect(() => validateWorkbook(emptySqrefDoc)).toThrow(/at least one cell range/i);

    const sheet = validDoc.sheets[0]!;
    expect(isCellEditableOnProtectedSheet(sheet, { row: 1, column: 1 })).toBe(false);
    expect(isCellEditableOnProtectedSheet(sheet, { row: 2, column: 2 })).toBe(true);
    expect(rangeHasLockedCell(sheet, { row: 2, column: 2, rows: 2, columns: 2 })).toBe(false);
    expect(rangeHasLockedCell(sheet, { row: 1, column: 1, rows: 2, columns: 2 })).toBe(true);

    // Password-protected range requires unlock
    expect(isCellEditableOnProtectedSheet(sheet, { row: 5, column: 1 })).toBe(false);
    expect(findLockedProtectedRangeForCell(sheet, { row: 5, column: 1 })?.id).toBe(pwRange.id);
    expect(findLockedProtectedRangeForExtent(sheet, { row: 5, column: 1, rows: 1, columns: 2 })?.id).toBe(pwRange.id);
    expect(findLockedProtectedRangeForExtent(sheet, { row: 1, column: 1, rows: 5, columns: 2 })).toBeUndefined();

    const unlocked = new Set([pwRange.id]);
    expect(isCellEditableOnProtectedSheet(sheet, { row: 5, column: 1 }, undefined, unlocked)).toBe(true);
    expect(rangeHasLockedCell(sheet, { row: 5, column: 1, rows: 1, columns: 2 }, unlocked)).toBe(false);
    expect(findLockedProtectedRangeForCell(sheet, { row: 5, column: 1 }, undefined, unlocked)).toBeUndefined();

    // Workbook delta detects protectedRanges changes
    const withoutRanges: WorkbookDocument = {
      ...wb,
      sheets: [{ ...wb.sheets[0]!, protection: { enabled: true, ...defaultSheetProtectionOptions() } }],
    };
    expect(sameAuthoredWorkbook(withoutRanges, validDoc)).toBe(false);
  });
});
