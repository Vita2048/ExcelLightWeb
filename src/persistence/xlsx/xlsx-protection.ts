import type { Element } from '@xmldom/xmldom';
import {
  protectionLimits,
  type ProtectionPassword,
  type SheetPermissionKey,
  type SheetProtection,
  type WorkbookProtection,
} from '../../core/protection';
import { exchangeCodes, type XlsxReport } from './xlsx-report';
import { attr, escapeAttribute, firstChild, isTruthyAttribute } from './xlsx-xml';

/**
 * ECMA-376 Part 1 (18.3.1.85) `<sheetProtection>` stores permissions with inverted semantics:
 * - `"1"` / `"true"` means the action is protected (disallowed).
 * - `"0"` / `"false"` means the action is allowed.
 *
 * Default-allowed attributes (default `"0"` when omitted in OOXML):
 *   `selectLockedCells`, `selectUnlockedCells`, `objects`, `scenarios`.
 * Default-disallowed attributes (default `"1"` when omitted in OOXML):
 *   `formatCells`, `formatColumns`, `formatRows`, `insertColumns`, `insertRows`,
 *   `insertHyperlinks`, `deleteColumns`, `deleteRows`, `sort`, `autoFilter`, `pivotTables`.
 */
const defaultAllowedKeys: readonly SheetPermissionKey[] = [
  'objects',
  'scenarios',
  'selectLockedCells',
  'selectUnlockedCells',
];

const defaultDisallowedKeys: readonly SheetPermissionKey[] = [
  'formatCells',
  'formatColumns',
  'formatRows',
  'insertColumns',
  'insertRows',
  'insertHyperlinks',
  'deleteColumns',
  'deleteRows',
  'sort',
  'autoFilter',
  'pivotTables',
];

const invalidPasswordMessage =
  'Unsupported or invalid protection password hash was omitted; protection remains active without a password.';

function isExplicitlyFalse(el: Element, name: string): boolean {
  const value = attr(el, name);
  return value === '0' || value === 'false';
}

interface PasswordAttrNames {
  readonly algorithm: string;
  readonly hash: string;
  readonly salt: string;
  readonly spinCount: string;
  readonly legacy: string;
}

const sheetPasswordAttrs: PasswordAttrNames = {
  algorithm: 'algorithmName',
  hash: 'hashValue',
  salt: 'saltValue',
  spinCount: 'spinCount',
  legacy: 'password',
};

const workbookPrefixedPasswordAttrs: PasswordAttrNames = {
  algorithm: 'workbookAlgorithmName',
  hash: 'workbookHashValue',
  salt: 'workbookSaltValue',
  spinCount: 'workbookSpinCount',
  legacy: 'workbookPassword',
};

function hasAnyAttr(el: Element, names: PasswordAttrNames): boolean {
  return (
    attr(el, names.algorithm) !== undefined ||
    attr(el, names.hash) !== undefined ||
    attr(el, names.salt) !== undefined ||
    attr(el, names.spinCount) !== undefined ||
    attr(el, names.legacy) !== undefined
  );
}

function readOoxmlPassword(
  el: Element,
  names: PasswordAttrNames,
  report: XlsxReport,
): ProtectionPassword | undefined {
  const rawAlgo = attr(el, names.algorithm);
  const rawHash = attr(el, names.hash);
  const rawSalt = attr(el, names.salt);
  const rawSpin = attr(el, names.spinCount);
  const rawLegacy = attr(el, names.legacy);

  if (rawAlgo !== undefined || rawHash !== undefined || rawSalt !== undefined || rawSpin !== undefined) {
    const upperAlgo = rawAlgo?.trim().toUpperCase();
    const algorithm =
      upperAlgo === 'SHA-512' ? 'SHA-512' :
      upperAlgo === 'SHA-256' ? 'SHA-256' :
      undefined;
    if (!algorithm || !rawHash || rawHash.length > protectionLimits.maxHashLength) {
      report.add(exchangeCodes.protection, invalidPasswordMessage);
      return undefined;
    }
    if (rawSalt !== undefined && rawSalt.length > protectionLimits.maxSaltLength) {
      report.add(exchangeCodes.protection, invalidPasswordMessage);
      return undefined;
    }
    let spinCount: number | undefined;
    if (rawSpin !== undefined) {
      if (!/^[0-9]+$/u.test(rawSpin)) {
        report.add(exchangeCodes.protection, invalidPasswordMessage);
        return undefined;
      }
      const parsed = Number(rawSpin);
      if (!Number.isInteger(parsed) || parsed < 0 || parsed > protectionLimits.maxSpinCount) {
        report.add(exchangeCodes.protection, invalidPasswordMessage);
        return undefined;
      }
      spinCount = parsed;
    }
    return {
      algorithm,
      hash: rawHash,
      ...(rawSalt !== undefined ? { salt: rawSalt } : {}),
      ...(spinCount !== undefined ? { spinCount } : {}),
    };
  }

  if (rawLegacy !== undefined) {
    if (!/^[0-9A-Fa-f]{4}$/u.test(rawLegacy)) {
      report.add(exchangeCodes.protection, invalidPasswordMessage);
      return undefined;
    }
    return {
      algorithm: 'legacy-xor',
      hash: rawLegacy.toUpperCase(),
    };
  }

  return undefined;
}

function writeOoxmlPasswordAttrs(
  password: ProtectionPassword | undefined,
  names: PasswordAttrNames,
): string[] {
  if (!password) return [];
  if (password.algorithm === 'legacy-xor') {
    return [`${names.legacy}="${escapeAttribute(password.hash.toUpperCase())}"`];
  }
  const attrs: string[] = [
    `${names.algorithm}="${escapeAttribute(password.algorithm)}"`,
    `${names.hash}="${escapeAttribute(password.hash)}"`,
  ];
  if (password.salt !== undefined) {
    attrs.push(`${names.salt}="${escapeAttribute(password.salt)}"`);
  }
  if (password.spinCount !== undefined) {
    attrs.push(`${names.spinCount}="${password.spinCount}"`);
  }
  return attrs;
}

export function readSheetProtection(raw: Element, report: XlsxReport): SheetProtection | undefined {
  if (firstChild(raw, 'protectedRanges')) {
    report.add(exchangeCodes.protection, 'Allow Edit Ranges (protectedRanges) are not supported and were omitted.');
  }
  const el = firstChild(raw, 'sheetProtection');
  if (!el || !isTruthyAttribute(el, 'sheet')) return undefined;

  const password = readOoxmlPassword(el, sheetPasswordAttrs, report);
  return {
    enabled: true,
    ...(password ? { password } : {}),
    selectLockedCells: !isTruthyAttribute(el, 'selectLockedCells'),
    selectUnlockedCells: !isTruthyAttribute(el, 'selectUnlockedCells'),
    objects: !isTruthyAttribute(el, 'objects'),
    scenarios: !isTruthyAttribute(el, 'scenarios'),
    formatCells: isExplicitlyFalse(el, 'formatCells'),
    formatColumns: isExplicitlyFalse(el, 'formatColumns'),
    formatRows: isExplicitlyFalse(el, 'formatRows'),
    insertColumns: isExplicitlyFalse(el, 'insertColumns'),
    insertRows: isExplicitlyFalse(el, 'insertRows'),
    insertHyperlinks: isExplicitlyFalse(el, 'insertHyperlinks'),
    deleteColumns: isExplicitlyFalse(el, 'deleteColumns'),
    deleteRows: isExplicitlyFalse(el, 'deleteRows'),
    sort: isExplicitlyFalse(el, 'sort'),
    autoFilter: isExplicitlyFalse(el, 'autoFilter'),
    pivotTables: isExplicitlyFalse(el, 'pivotTables'),
  };
}

export function readWorkbookProtection(workbookRoot: Element, report: XlsxReport): WorkbookProtection | undefined {
  if (firstChild(workbookRoot, 'fileSharing')) {
    report.add(
      exchangeCodes.protection,
      'Workbook file sharing / write-reservation protection (fileSharing) is not supported and was omitted.',
    );
  }
  const el = firstChild(workbookRoot, 'workbookProtection');
  if (!el) return undefined;
  if (isTruthyAttribute(el, 'lockWindows')) {
    report.add(
      exchangeCodes.protection,
      'Workbook window protection (lockWindows) is not supported and was omitted.',
    );
  }
  if (!isTruthyAttribute(el, 'lockStructure')) return undefined;

  const attrs = hasAnyAttr(el, workbookPrefixedPasswordAttrs)
    ? workbookPrefixedPasswordAttrs
    : sheetPasswordAttrs;
  const password = readOoxmlPassword(el, attrs, report);
  return {
    lockStructure: true,
    ...(password ? { password } : {}),
  };
}

export function writeSheetProtectionXml(protection: SheetProtection | undefined): string {
  if (!protection?.enabled) return '';
  const attrs: string[] = [
    ...writeOoxmlPasswordAttrs(protection.password, sheetPasswordAttrs),
    'sheet="1"',
  ];
  for (const key of defaultAllowedKeys) {
    if (!protection[key]) attrs.push(`${key}="1"`);
  }
  for (const key of defaultDisallowedKeys) {
    if (protection[key]) attrs.push(`${key}="0"`);
  }
  return `<sheetProtection ${attrs.join(' ')}/>`;
}

export function writeWorkbookProtectionXml(protection: WorkbookProtection | undefined): string {
  if (!protection?.lockStructure) return '';
  const attrs: string[] = [
    ...writeOoxmlPasswordAttrs(protection.password, workbookPrefixedPasswordAttrs),
    'lockStructure="1"',
  ];
  return `<workbookProtection ${attrs.join(' ')}/>`;
}
