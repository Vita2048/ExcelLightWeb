import {
  documentLimits,
  findCell,
  findColumnStyle,
  findRowStyle,
  inRange,
  resolvedCellStyle,
  type CellDocument,
  type CellExtent,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from './workbook';

export type ProtectionHashAlgorithm = 'SHA-512' | 'SHA-256' | 'legacy-xor';

export interface ProtectionPassword {
  readonly algorithm: ProtectionHashAlgorithm;
  readonly hash: string;
  readonly salt?: string;
  readonly spinCount?: number;
}

export const sheetPermissionKeys = [
  'selectLockedCells',
  'selectUnlockedCells',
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
  'objects',
  'scenarios',
] as const;

export type SheetPermissionKey = typeof sheetPermissionKeys[number];

export type SheetProtectionPermissions = {
  readonly [K in SheetPermissionKey]: boolean;
};

export interface SheetProtection extends SheetProtectionPermissions {
  readonly enabled: true;
  readonly password?: ProtectionPassword;
}

export interface WorkbookProtection {
  readonly lockStructure: true;
  readonly password?: ProtectionPassword;
}

export interface ProtectedRange {
  readonly id: DocumentId;
  readonly title: string;
  readonly sqref: readonly CellExtent[];
  readonly password?: ProtectionPassword;
}

export const protectionLimits = Object.freeze({
  maxSpinCount: 1_000_000,
  defaultSpinCount: 1_000,
  maxHashLength: 512,
  maxSaltLength: 256,
  maxPasswordLength: 255,
  maxProtectedRangesPerSheet: 256,
  maxAreasPerProtectedRange: 64,
  maxProtectedRangeTitleLength: 255,
});

export const PROTECTED_SHEET_MESSAGE =
  "The cell or chart you're trying to change is on a protected sheet. To make a change, unprotect the sheet. You might be requested to enter a password.";

export const PROTECTED_WORKBOOK_MESSAGE =
  'Workbook is protected and cannot be changed.';

export const INVALID_PROTECTION_PASSWORD_MESSAGE =
  'The password you supplied is not correct. Verify that the CAPS LOCK key is off and be sure to use the correct capitalization.';

export class ProtectionError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'ProtectionError';
  }
}

export function defaultSheetProtectionOptions(): SheetProtectionPermissions {
  return {
    selectLockedCells: true,
    selectUnlockedCells: true,
    formatCells: false,
    formatColumns: false,
    formatRows: false,
    insertColumns: false,
    insertRows: false,
    insertHyperlinks: false,
    deleteColumns: false,
    deleteRows: false,
    sort: false,
    autoFilter: false,
    pivotTables: false,
    objects: false,
    scenarios: false,
  };
}

// ---------------------------------------------------------------------------
// Pure ES2022 Base64, UTF-16LE, SHA-256, SHA-512, and legacy Excel XOR hash
// (Zero DOM / Node / WebCrypto dependencies — satisfies tsconfig.model.json)
// ---------------------------------------------------------------------------

const BASE64_CHARS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

export function bytesToBase64(bytes: Uint8Array): string {
  let out = '';
  const len = bytes.length;
  for (let i = 0; i < len; i += 3) {
    const b0 = bytes[i]!;
    const b1 = i + 1 < len ? bytes[i + 1]! : 0;
    const b2 = i + 2 < len ? bytes[i + 2]! : 0;
    const triplet = (b0 << 16) | (b1 << 8) | b2;
    out += BASE64_CHARS[(triplet >>> 18) & 0x3f];
    out += BASE64_CHARS[(triplet >>> 12) & 0x3f];
    out += i + 1 < len ? BASE64_CHARS[(triplet >>> 6) & 0x3f] : '=';
    out += i + 2 < len ? BASE64_CHARS[triplet & 0x3f] : '=';
  }
  return out;
}

export function base64ToBytes(encoded: string): Uint8Array {
  const clean = encoded.replace(/[\r\n\t ]+/gu, '');
  if (clean.length === 0) return new Uint8Array(0);
  if (clean.length % 4 !== 0) {
    throw new Error('Invalid base64 string.');
  }
  const padding = clean.endsWith('==') ? 2 : clean.endsWith('=') ? 1 : 0;
  const outLen = (clean.length / 4) * 3 - padding;
  const out = new Uint8Array(outLen);
  let outIdx = 0;
  for (let i = 0; i < clean.length; i += 4) {
    const c0 = BASE64_CHARS.indexOf(clean[i]!);
    const c1 = BASE64_CHARS.indexOf(clean[i + 1]!);
    const ch2 = clean[i + 2]!;
    const ch3 = clean[i + 3]!;
    const c2 = ch2 === '=' ? 0 : BASE64_CHARS.indexOf(ch2);
    const c3 = ch3 === '=' ? 0 : BASE64_CHARS.indexOf(ch3);
    if (c0 < 0 || c1 < 0 || (ch2 !== '=' && c2 < 0) || (ch3 !== '=' && c3 < 0)) {
      throw new Error('Invalid base64 character.');
    }
    const triplet = (c0 << 18) | (c1 << 12) | (c2 << 6) | c3;
    if (outIdx < outLen) out[outIdx++] = (triplet >>> 16) & 0xff;
    if (outIdx < outLen) out[outIdx++] = (triplet >>> 8) & 0xff;
    if (outIdx < outLen) out[outIdx++] = triplet & 0xff;
  }
  return out;
}

export function encodeUtf16Le(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2);
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i);
    out[i * 2] = code & 0xff;
    out[i * 2 + 1] = (code >>> 8) & 0xff;
  }
  return out;
}

function concatBytes(a: Uint8Array, b: Uint8Array): Uint8Array {
  const out = new Uint8Array(a.length + b.length);
  out.set(a, 0);
  out.set(b, a.length);
  return out;
}

function uint32Le(value: number): Uint8Array {
  const out = new Uint8Array(4);
  out[0] = value & 0xff;
  out[1] = (value >>> 8) & 0xff;
  out[2] = (value >>> 16) & 0xff;
  out[3] = (value >>> 24) & 0xff;
  return out;
}

// SHA-256 constants (FIPS 180-4)
const SHA256_K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

function rotr32(x: number, n: number): number {
  return (x >>> n) | (x << (32 - n));
}

export function sha256(bytes: Uint8Array): Uint8Array {
  const len = bytes.length;
  const bitLen = len * 8;
  const padLen = ((len + 9 + 63) & ~63);
  const msg = new Uint8Array(padLen);
  msg.set(bytes, 0);
  msg[len] = 0x80;
  const view = new DataView(msg.buffer);
  view.setUint32(padLen - 8, Math.floor(bitLen / 0x1_0000_0000), false);
  view.setUint32(padLen - 4, bitLen >>> 0, false);

  let h0 = 0x6a09e667;
  let h1 = 0xbb67ae85;
  let h2 = 0x3c6ef372;
  let h3 = 0xa54ff53a;
  let h4 = 0x510e527f;
  let h5 = 0x9b05688c;
  let h6 = 0x1f83d9ab;
  let h7 = 0x5be0cd19;

  const w = new Uint32Array(64);
  for (let offset = 0; offset < padLen; offset += 64) {
    for (let i = 0; i < 16; i++) {
      w[i] = view.getUint32(offset + i * 4, false);
    }
    for (let i = 16; i < 64; i++) {
      const s0 = rotr32(w[i - 15]!, 7) ^ rotr32(w[i - 15]!, 18) ^ (w[i - 15]! >>> 3);
      const s1 = rotr32(w[i - 2]!, 17) ^ rotr32(w[i - 2]!, 19) ^ (w[i - 2]! >>> 10);
      w[i] = (w[i - 16]! + s0 + w[i - 7]! + s1) >>> 0;
    }

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    let f = h5;
    let g = h6;
    let h = h7;

    for (let i = 0; i < 64; i++) {
      const S1 = rotr32(e, 6) ^ rotr32(e, 11) ^ rotr32(e, 25);
      const ch = (e & f) ^ (~e & g);
      const temp1 = (h + S1 + ch + SHA256_K[i]! + w[i]!) >>> 0;
      const S0 = rotr32(a, 2) ^ rotr32(a, 13) ^ rotr32(a, 22);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (S0 + maj) >>> 0;

      h = g;
      g = f;
      f = e;
      e = (d + temp1) >>> 0;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) >>> 0;
    }

    h0 = (h0 + a) >>> 0;
    h1 = (h1 + b) >>> 0;
    h2 = (h2 + c) >>> 0;
    h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0;
    h5 = (h5 + f) >>> 0;
    h6 = (h6 + g) >>> 0;
    h7 = (h7 + h) >>> 0;
  }

  const out = new Uint8Array(32);
  const outView = new DataView(out.buffer);
  outView.setUint32(0, h0, false);
  outView.setUint32(4, h1, false);
  outView.setUint32(8, h2, false);
  outView.setUint32(12, h3, false);
  outView.setUint32(16, h4, false);
  outView.setUint32(20, h5, false);
  outView.setUint32(24, h6, false);
  outView.setUint32(28, h7, false);
  return out;
}

// SHA-512 constants (FIPS 180-4) using BigInt for exact 64-bit arithmetic in ES2022
const U64_MASK = 0xffffffffffffffffn;
const SHA512_K: readonly bigint[] = [
  0x428a2f98d728ae22n, 0x7137449123ef65cdn, 0xb5c0fbcfec4d3b2fn, 0xe9b5dba58189dbbcn,
  0x3956c25bf348b538n, 0x59f111f1b605d019n, 0x923f82a4af194f9bn, 0xab1c5ed5da6d8118n,
  0xd807aa98a3030242n, 0x12835b0145706fben, 0x243185be4ee4b28cn, 0x550c7dc3d5ffb4e2n,
  0x72be5d74f27b896fn, 0x80deb1fe3b1696b1n, 0x9bdc06a725c71235n, 0xc19bf174cf692694n,
  0xe49b69c19ef14ad2n, 0xefbe4786384f25e3n, 0x0fc19dc68b8cd5b5n, 0x240ca1cc77ac9c65n,
  0x2de92c6f592b0275n, 0x4a7484aa6ea6e483n, 0x5cb0a9dcbd41fbd4n, 0x76f988da831153b5n,
  0x983e5152ee66dfabn, 0xa831c66d2db43210n, 0xb00327c898fb213fn, 0xbf597fc7beef0ee4n,
  0xc6e00bf33da88fc2n, 0xd5a79147930aa725n, 0x06ca6351e003826fn, 0x142929670a0e6e70n,
  0x27b70a8546d22ffcn, 0x2e1b21385c26c926n, 0x4d2c6dfc5ac42aedn, 0x53380d139d95b3dfn,
  0x650a73548baf63den, 0x766a0abb3c77b2a8n, 0x81c2c92e47edaee6n, 0x92722c851482353bn,
  0xa2bfe8a14cf10364n, 0xa81a664bbc423001n, 0xc24b8b70d0f89791n, 0xc76c51a30654be30n,
  0xd192e819d6ef5218n, 0xd69906245565a910n, 0xf40e35855771202an, 0x106aa07032bbd1b8n,
  0x19a4c116b8d2d0c8n, 0x1e376c085141ab53n, 0x2748774cdf8eeb99n, 0x34b0bcb5e19b48a8n,
  0x391c0cb3c5c95a63n, 0x4ed8aa4ae3418acbn, 0x5b9cca4f7763e373n, 0x682e6ff3d6b2b8a3n,
  0x748f82ee5defb2fcn, 0x78a5636f43172f60n, 0x84c87814a1f0ab72n, 0x8cc702081a6439ecn,
  0x90befffa23631e28n, 0xa4506cebde82bde9n, 0xbef9a3f7b2c67915n, 0xc67178f2e372532bn,
  0xca273eceea26619cn, 0xd186b8c721c0c207n, 0xeada7dd6cde0eb1en, 0xf57d4f7fee6ed178n,
  0x06f067aa72176fban, 0x0a637dc5a2c898a6n, 0x113f9804bef90daen, 0x1b710b35131c471bn,
  0x28db77f523047d84n, 0x32caab7b40c72493n, 0x3c9ebe0a15c9bebcn, 0x431d67c49c100d4cn,
  0x4cc5d4becb3e42b6n, 0x597f299cfc657e2an, 0x5fcb6fab3ad6faecn, 0x6c44198c4a475817n,
];

function rotr64(x: bigint, n: bigint): bigint {
  return ((x >> n) | (x << (64n - n))) & U64_MASK;
}

export function sha512(bytes: Uint8Array): Uint8Array {
  const len = bytes.length;
  const bitLen = BigInt(len) * 8n;
  const padLen = Math.ceil((len + 17) / 128) * 128;
  const msg = new Uint8Array(padLen);
  msg.set(bytes, 0);
  msg[len] = 0x80;
  const view = new DataView(msg.buffer);
  const hiLen = (bitLen >> 64n) & U64_MASK;
  const loLen = bitLen & U64_MASK;
  view.setBigUint64(padLen - 16, hiLen, false);
  view.setBigUint64(padLen - 8, loLen, false);

  let h0 = 0x6a09e667f3bcc908n;
  let h1 = 0xbb67ae8584caa73bn;
  let h2 = 0x3c6ef372fe94f82bn;
  let h3 = 0xa54ff53a5f1d36f1n;
  let h4 = 0x510e527fade682d1n;
  let h5 = 0x9b05688c2b3e6c1fn;
  let h6 = 0x1f83d9abfb41bd6bn;
  let h7 = 0x5be0cd19137e2179n;

  const w = new Array<bigint>(80).fill(0n);
  for (let offset = 0; offset < padLen; offset += 128) {
    for (let i = 0; i < 16; i++) {
      w[i] = view.getBigUint64(offset + i * 8, false);
    }
    for (let i = 16; i < 80; i++) {
      const w15 = w[i - 15]!;
      const w2 = w[i - 2]!;
      const s0 = rotr64(w15, 1n) ^ rotr64(w15, 8n) ^ (w15 >> 7n);
      const s1 = rotr64(w2, 19n) ^ rotr64(w2, 61n) ^ (w2 >> 6n);
      w[i] = (w[i - 16]! + s0 + w[i - 7]! + s1) & U64_MASK;
    }

    let a = h0;
    let b = h1;
    let c = h2;
    let d = h3;
    let e = h4;
    let f = h5;
    let g = h6;
    let h = h7;

    for (let i = 0; i < 80; i++) {
      const S1 = rotr64(e, 14n) ^ rotr64(e, 18n) ^ rotr64(e, 41n);
      const ch = (e & f) ^ ((~e & U64_MASK) & g);
      const temp1 = (h + S1 + ch + SHA512_K[i]! + w[i]!) & U64_MASK;
      const S0 = rotr64(a, 28n) ^ rotr64(a, 34n) ^ rotr64(a, 39n);
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const temp2 = (S0 + maj) & U64_MASK;

      h = g;
      g = f;
      f = e;
      e = (d + temp1) & U64_MASK;
      d = c;
      c = b;
      b = a;
      a = (temp1 + temp2) & U64_MASK;
    }

    h0 = (h0 + a) & U64_MASK;
    h1 = (h1 + b) & U64_MASK;
    h2 = (h2 + c) & U64_MASK;
    h3 = (h3 + d) & U64_MASK;
    h4 = (h4 + e) & U64_MASK;
    h5 = (h5 + f) & U64_MASK;
    h6 = (h6 + g) & U64_MASK;
    h7 = (h7 + h) & U64_MASK;
  }

  const out = new Uint8Array(64);
  const outView = new DataView(out.buffer);
  outView.setBigUint64(0, h0, false);
  outView.setBigUint64(8, h1, false);
  outView.setBigUint64(16, h2, false);
  outView.setBigUint64(24, h3, false);
  outView.setBigUint64(32, h4, false);
  outView.setBigUint64(40, h5, false);
  outView.setBigUint64(48, h6, false);
  outView.setBigUint64(56, h7, false);
  return out;
}

/** Legacy 16-bit Excel XOR hash (ECMA-376 Part 1, 18.3.1.85). */
export function legacyExcelPasswordHash(password: string): string {
  let verifier = 0;
  for (let i = password.length - 1; i >= 0; i--) {
    const c = password.charCodeAt(i) & 0xff;
    verifier = ((verifier >> 14) & 0x01) | ((verifier << 1) & 0x7fff);
    verifier ^= c;
  }
  verifier = ((verifier >> 14) & 0x01) | ((verifier << 1) & 0x7fff);
  verifier ^= password.length;
  verifier ^= 0xce4b;
  return verifier.toString(16).toUpperCase().padStart(4, '0');
}

function randomSaltBytes(length = 16): Uint8Array {
  const out = new Uint8Array(length);
  for (let i = 0; i < length; i++) {
    out[i] = Math.floor(Math.random() * 256) & 0xff;
  }
  return out;
}

function hashIteratively(
  password: string,
  salt: Uint8Array,
  spinCount: number,
  algorithm: 'SHA-512' | 'SHA-256',
): Uint8Array {
  const digest = algorithm === 'SHA-512' ? sha512 : sha256;
  let value = digest(concatBytes(salt, encodeUtf16Le(password)));
  const iter = new Uint8Array(4);
  const input = new Uint8Array(value.length + 4);
  for (let i = 0; i < spinCount; i++) {
    iter[0] = i & 0xff;
    iter[1] = (i >>> 8) & 0xff;
    iter[2] = (i >>> 16) & 0xff;
    iter[3] = (i >>> 24) & 0xff;
    input.set(value, 0);
    input.set(iter, value.length);
    value = digest(input);
  }
  return value;
}

function constantTimeEqual(a: string, b: string): boolean {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) {
    diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  }
  return diff === 0;
}

export function createProtectionPassword(
  password: string,
  saltBytes?: Uint8Array,
  spinCount: number = protectionLimits.defaultSpinCount,
): ProtectionPassword {
  const salt = saltBytes ?? randomSaltBytes(16);
  const clampedSpin = Math.max(1, Math.min(protectionLimits.maxSpinCount, Math.trunc(spinCount)));
  const hash = hashIteratively(password, salt, clampedSpin, 'SHA-512');
  return {
    algorithm: 'SHA-512',
    hash: bytesToBase64(hash),
    salt: bytesToBase64(salt),
    spinCount: clampedSpin,
  };
}

export function verifyProtectionPassword(password: string, stored: ProtectionPassword): boolean {
  if (stored.algorithm === 'legacy-xor') {
    return constantTimeEqual(legacyExcelPasswordHash(password), stored.hash.toUpperCase());
  }
  const spinCount = stored.spinCount ?? protectionLimits.defaultSpinCount;
  if (!Number.isInteger(spinCount) || spinCount < 0 || spinCount > protectionLimits.maxSpinCount) {
    return false;
  }
  let salt: Uint8Array;
  try {
    salt = stored.salt ? base64ToBytes(stored.salt) : new Uint8Array(0);
  } catch {
    return false;
  }
  const computed = bytesToBase64(hashIteratively(password, salt, spinCount, stored.algorithm));
  return constantTimeEqual(computed, stored.hash);
}

// ---------------------------------------------------------------------------
// Query & Enforcement Helpers
// ---------------------------------------------------------------------------

export function isSheetProtected(sheet: SheetDocument | undefined): boolean {
  return Boolean(sheet?.protection?.enabled);
}

export function isWorkbookStructureProtected(document: WorkbookDocument | undefined): boolean {
  return Boolean(document?.protection?.lockStructure);
}

export function isCellLocked(sheet: SheetDocument, point: Coordinate, cell?: CellDocument): boolean {
  return resolvedCellStyle(sheet, point, cell)?.locked ?? true;
}

export function isCellHidden(sheet: SheetDocument, point: Coordinate, cell?: CellDocument): boolean {
  return resolvedCellStyle(sheet, point, cell)?.hidden ?? false;
}

export function isCellFormulaHidden(sheet: SheetDocument, point: Coordinate, cell?: CellDocument): boolean {
  return isSheetProtected(sheet) && isCellHidden(sheet, point, cell);
}

export function hasSheetPermission(sheet: SheetDocument, permission: SheetPermissionKey): boolean {
  if (!sheet.protection?.enabled) return true;
  return Boolean(sheet.protection[permission]);
}

export function canSelectCell(sheet: SheetDocument, point: Coordinate, cell?: CellDocument): boolean {
  if (!sheet.protection?.enabled) return true;
  return isCellLocked(sheet, point, cell)
    ? sheet.protection.selectLockedCells
    : sheet.protection.selectUnlockedCells;
}

export function pointInExtent(point: Coordinate, extent: CellExtent): boolean {
  return (
    point.row >= extent.row &&
    point.row < extent.row + extent.rows &&
    point.column >= extent.column &&
    point.column < extent.column + extent.columns
  );
}

export function extentContainedIn(inner: CellExtent, outer: CellExtent): boolean {
  return (
    inner.row >= outer.row &&
    inner.column >= outer.column &&
    inner.row + inner.rows <= outer.row + outer.rows &&
    inner.column + inner.columns <= outer.column + outer.columns
  );
}

export function pointInProtectedRange(point: Coordinate, range: ProtectedRange): boolean {
  return range.sqref.some(extent => pointInExtent(point, extent));
}

function activeAllowedExtents(sheet: SheetDocument, unlockedRangeIds?: ReadonlySet<string>): CellExtent[] {
  const ranges = sheet.protectedRanges;
  if (!ranges || ranges.length === 0) return [];
  const allowed: CellExtent[] = [];
  for (const range of ranges) {
    if (!range.password || unlockedRangeIds?.has(range.id)) {
      for (const extent of range.sqref) allowed.push(extent);
    }
  }
  return allowed;
}

function pointCoveredByExtents(point: Coordinate, extents: readonly CellExtent[]): boolean {
  for (const extent of extents) {
    if (pointInExtent(point, extent)) return true;
  }
  return false;
}

export function isCellEditableByProtectedRange(
  sheet: SheetDocument,
  point: Coordinate,
  unlockedRangeIds?: ReadonlySet<string>,
): boolean {
  const ranges = sheet.protectedRanges;
  if (!ranges || ranges.length === 0) return false;
  for (const range of ranges) {
    if (!range.password || unlockedRangeIds?.has(range.id)) {
      if (pointInProtectedRange(point, range)) return true;
    }
  }
  return false;
}

export function isCellEditableOnProtectedSheet(
  sheet: SheetDocument,
  point: Coordinate,
  cell?: CellDocument,
  unlockedRangeIds?: ReadonlySet<string>,
): boolean {
  if (!isSheetProtected(sheet)) return true;
  if (!isCellLocked(sheet, point, cell)) return true;
  return isCellEditableByProtectedRange(sheet, point, unlockedRangeIds);
}

export function findLockedProtectedRangeForCell(
  sheet: SheetDocument,
  point: Coordinate,
  cell?: CellDocument,
  unlockedRangeIds?: ReadonlySet<string>,
): ProtectedRange | undefined {
  if (!isSheetProtected(sheet)) return undefined;
  if (!isCellLocked(sheet, point, cell)) return undefined;
  if (isCellEditableByProtectedRange(sheet, point, unlockedRangeIds)) return undefined;
  const ranges = sheet.protectedRanges;
  if (!ranges || ranges.length === 0) return undefined;
  for (const range of ranges) {
    if (range.password && !unlockedRangeIds?.has(range.id) && pointInProtectedRange(point, range)) {
      return range;
    }
  }
  return undefined;
}

export function findLockedProtectedRangeForExtent(
  sheet: SheetDocument,
  extent: CellExtent,
  unlockedRangeIds?: ReadonlySet<string>,
): ProtectedRange | undefined {
  if (!isSheetProtected(sheet)) return undefined;
  const ranges = sheet.protectedRanges;
  if (!ranges || ranges.length === 0) return undefined;
  if (!rangeHasLockedCell(sheet, extent, unlockedRangeIds)) return undefined;
  const lockedRanges = ranges.filter(r => r.password && !unlockedRangeIds?.has(r.id));
  if (lockedRanges.length === 0) return undefined;

  const area = extent.rows * extent.columns;
  if (area > 10_000) {
    return findLockedProtectedRangeForCell(sheet, { row: extent.row, column: extent.column }, undefined, unlockedRangeIds);
  }

  const allowed = activeAllowedExtents(sheet, unlockedRangeIds);
  const r1 = extent.row;
  const r2 = extent.row + extent.rows - 1;
  const c1 = extent.column;
  const c2 = extent.column + extent.columns - 1;
  let candidate: ProtectedRange | undefined;
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) {
      const pt = { row: r, column: c };
      if (!isCellLocked(sheet, pt)) continue;
      if (pointCoveredByExtents(pt, allowed)) continue;
      const match = lockedRanges.find(range => pointInProtectedRange(pt, range));
      if (!match) return undefined;
      if (!candidate) candidate = match;
      else if (candidate.id !== match.id && !pointInProtectedRange(pt, candidate)) {
        return undefined;
      }
    }
  }
  return candidate;
}

/**
 * Returns true if any coordinate in `extent` resolves to a locked cell.
 * Handles whole-row, whole-column, and whole-sheet spans in O(sparse cells + styled dims)
 * without iterating 1,048,576 rows.
 */
export function rangeHasLockedCell(
  sheet: SheetDocument,
  extent: CellExtent,
  unlockedRangeIds?: ReadonlySet<string>,
): boolean {
  const allowedExtents = activeAllowedExtents(sheet, unlockedRangeIds);
  if (allowedExtents.some(allowed => extentContainedIn(extent, allowed))) {
    return false;
  }

  const r1 = extent.row;
  const r2 = extent.row + extent.rows - 1;
  const c1 = extent.column;
  const c2 = extent.column + extent.columns - 1;

  // Whole-sheet span
  if (extent.rows === documentLimits.rows && extent.columns === documentLimits.columns) {
    let unlockedAllRows = sheet.rows.length === documentLimits.rows;
    if (unlockedAllRows) {
      for (const dim of sheet.rows) {
        if (dim.style?.locked !== false) {
          unlockedAllRows = false;
          break;
        }
      }
    }
    let unlockedAllCols = false;
    if (!unlockedAllRows) {
      unlockedAllCols = sheet.columns.length === documentLimits.columns;
      if (unlockedAllCols) {
        for (const dim of sheet.columns) {
          if (dim.style?.locked !== false) {
            unlockedAllCols = false;
            break;
          }
        }
      }
    }
    if (!unlockedAllRows && !unlockedAllCols) return true;
    for (const dim of sheet.rows) {
      if (dim.style !== undefined && (dim.style.locked ?? true)) return true;
    }
    for (const cell of sheet.cells) {
      if (cell.style !== undefined && (cell.style.locked ?? true)) return true;
    }
    return false;
  }

  // Whole-column span
  if (extent.rows === documentLimits.rows) {
    for (let c = c1; c <= c2; c++) {
      if (findColumnStyle(sheet, c)?.locked !== false) return true;
    }
    for (const dim of sheet.rows) {
      if (dim.style !== undefined && (dim.style.locked ?? true)) return true;
    }
    for (const cell of sheet.cells) {
      if (cell.column >= c1 && cell.column <= c2 && cell.style !== undefined && (cell.style.locked ?? true)) {
        return true;
      }
    }
    return false;
  }

  // Whole-row span
  if (extent.columns === documentLimits.columns) {
    for (let r = r1; r <= r2; r++) {
      const rowStyle = findRowStyle(sheet, r);
      if (rowStyle?.locked === false) continue;
      if (rowStyle !== undefined) return true;
      // Default row without explicit row style: requires every column to be unlocked.
      return true;
    }
    for (const cell of sheet.cells) {
      if (cell.row >= r1 && cell.row <= r2 && cell.style !== undefined && (cell.style.locked ?? true)) {
        return true;
      }
    }
    return false;
  }

  const area = extent.rows * extent.columns;
  if (area <= 10_000) {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const pt = { row: r, column: c };
        if (isCellLocked(sheet, pt) && !pointCoveredByExtents(pt, allowedExtents)) return true;
      }
    }
    return false;
  }

  // Large bounded rectangle: check axis styles first, then sparse cells.
  let allRowsUnlocked = true;
  for (let r = r1; r <= r2; r++) {
    if (findRowStyle(sheet, r)?.locked !== false) {
      allRowsUnlocked = false;
      break;
    }
  }
  if (!allRowsUnlocked) {
    for (let r = r1; r <= r2; r++) {
      const rs = findRowStyle(sheet, r);
      if (rs !== undefined && (rs.locked ?? true)) return true;
    }
    for (let c = c1; c <= c2; c++) {
      if (findColumnStyle(sheet, c)?.locked !== false) return true;
    }
  }
  for (const cell of sheet.cells) {
    if (cell.row >= r1 && cell.row <= r2 && cell.column >= c1 && cell.column <= c2) {
      if (cell.style !== undefined && (cell.style.locked ?? true)) return true;
    }
  }
  return false;
}

export function assertSheetUnlockedForEdit(
  sheet: SheetDocument,
  extent: CellExtent,
  messageOrUnlocked?: string | ReadonlySet<string>,
  messageArg?: string,
): void {
  if (!isSheetProtected(sheet)) return;
  const unlockedRangeIds = typeof messageOrUnlocked === 'string' ? undefined : messageOrUnlocked;
  const message = typeof messageOrUnlocked === 'string'
    ? messageOrUnlocked
    : messageArg ?? PROTECTED_SHEET_MESSAGE;
  if (rangeHasLockedCell(sheet, extent, unlockedRangeIds)) {
    throw new ProtectionError(message);
  }
}

export function assertSheetPermission(
  sheet: SheetDocument,
  permission: SheetPermissionKey,
  message: string = PROTECTED_SHEET_MESSAGE,
): void {
  if (!hasSheetPermission(sheet, permission)) {
    throw new ProtectionError(message);
  }
}

export function assertWorkbookStructureUnlocked(document: WorkbookDocument): void {
  if (isWorkbookStructureProtected(document)) {
    throw new ProtectionError(PROTECTED_WORKBOOK_MESSAGE);
  }
}

export function findFirstSelectableCell(sheet: SheetDocument): Coordinate | undefined {
  if (!sheet.protection?.enabled) return { row: 1, column: 1 };
  if (sheet.protection.selectLockedCells) {
    if (sheet.protection.selectUnlockedCells) return { row: 1, column: 1 };
    const candidate = { row: 1, column: 1 };
    if (isCellLocked(sheet, candidate)) return candidate;
  }
  if (!sheet.protection.selectUnlockedCells && !sheet.protection.selectLockedCells) {
    return undefined;
  }

  // Search unlocked (or locked) cells from materialized cells and axis dims first.
  const wantLocked = sheet.protection.selectLockedCells && !sheet.protection.selectUnlockedCells;
  let best: Coordinate | undefined;
  const consider = (pt: Coordinate) => {
    if (!inRange(pt.row, 1, documentLimits.rows) || !inRange(pt.column, 1, documentLimits.columns)) return;
    if (isCellLocked(sheet, pt) !== wantLocked) return;
    if (!best || pt.row < best.row || (pt.row === best.row && pt.column < best.column)) {
      best = pt;
    }
  };
  for (const cell of sheet.cells) {
    consider({ row: cell.row, column: cell.column });
  }
  for (const dim of sheet.rows) {
    if ((dim.style?.locked ?? true) === wantLocked) consider({ row: dim.index, column: 1 });
  }
  for (const dim of sheet.columns) {
    if ((dim.style?.locked ?? true) === wantLocked) consider({ row: 1, column: dim.index });
  }
  return best;
}

export function findNextSelectableCell(
  sheet: SheetDocument,
  from: Coordinate,
  dRow: number,
  dCol: number,
): Coordinate | undefined {
  if (!sheet.protection?.enabled) {
    const row = Math.max(1, Math.min(documentLimits.rows, from.row + dRow));
    const column = Math.max(1, Math.min(documentLimits.columns, from.column + dCol));
    return { row, column };
  }
  if (!sheet.protection.selectLockedCells && !sheet.protection.selectUnlockedCells) {
    return undefined;
  }
  if (sheet.protection.selectLockedCells && sheet.protection.selectUnlockedCells) {
    const row = Math.max(1, Math.min(documentLimits.rows, from.row + dRow));
    const column = Math.max(1, Math.min(documentLimits.columns, from.column + dCol));
    return { row, column };
  }

  // Step along direction up to a reasonable local bound, then fall back to sparse candidates.
  const stepR = Math.sign(dRow);
  const stepC = Math.sign(dCol);
  if (stepR !== 0 || stepC !== 0) {
    let r = from.row + stepR;
    let c = from.column + stepC;
    let steps = 0;
    while (inRange(r, 1, documentLimits.rows) && inRange(c, 1, documentLimits.columns) && steps < 256) {
      if (canSelectCell(sheet, { row: r, column: c })) return { row: r, column: c };
      r += stepR;
      c += stepC;
      steps++;
    }
  }

  // Sparse search in the requested direction across materialized cells.
  const wantLocked = sheet.protection.selectLockedCells && !sheet.protection.selectUnlockedCells;
  let best: Coordinate | undefined;
  let bestDist = Infinity;
  for (const cell of sheet.cells) {
    if (cell.row === from.row && cell.column === from.column) continue;
    if (isCellLocked(sheet, cell) !== wantLocked) continue;
    const dr = cell.row - from.row;
    const dc = cell.column - from.column;
    if (stepR !== 0 && Math.sign(dr) !== stepR) continue;
    if (stepC !== 0 && Math.sign(dc) !== stepC) continue;
    const dist = Math.abs(dr) + Math.abs(dc);
    if (dist < bestDist) {
      bestDist = dist;
      best = { row: cell.row, column: cell.column };
    }
  }
  return best;
}

// Suppress unused import warning when tree-shaking
void uint32Le;
