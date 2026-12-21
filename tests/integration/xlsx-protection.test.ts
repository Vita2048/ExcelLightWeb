import { describe, expect, it } from 'vitest';
import {
  bytesToBase64,
  createProtectionPassword,
  defaultSheetProtectionOptions,
  legacyExcelPasswordHash,
  sha256,
  verifyProtectionPassword,
  encodeUtf16Le,
  type SheetProtection,
} from '../../src/core/protection';
import { findCell, newWorkbook, type WorkbookDocument } from '../../src/core/workbook';

let nextId = 1;
const makeId = () => `id-${nextId++}`;
const createEmptyWorkbook = () => newWorkbook(makeId);
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';

const contentTypes = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
  '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
  '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
  '</Types>';

const workbookRels = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
  '</Relationships>';

const baseStyles = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>' +
  '</styleSheet>';

const encode = (xml: string): Uint8Array<ArrayBuffer> => Uint8Array.from(new TextEncoder().encode(xml));
const decode = (bytes: Uint8Array | undefined): string => bytes ? new TextDecoder().decode(bytes) : '';

async function packageOf(parts: Record<string, string>): Promise<Blob> {
  return writeProbeParts(new Map(Object.entries(parts).map(([k, v]) => [k, encode(v)])));
}

function makeWorkbookXml(extra = '', workbookProtection = ''): string {
  return '<?xml version="1.0" encoding="UTF-8"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<workbookPr date1904="0"/>' +
    workbookProtection +
    extra +
    '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>' +
    '</workbook>';
}

function makeSheetXml(rows: string, afterSheetData = ''): string {
  return '<?xml version="1.0" encoding="UTF-8"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<sheetData>${rows}</sheetData>` +
    afterSheetData +
    '</worksheet>';
}

describe('OOXML protection round-trip', () => {
  it('round-trips cell and axis <protection> flags and ignores applyProtection="0"', async () => {
    const styles = '<?xml version="1.0" encoding="UTF-8"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellXfs count="6">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection locked="0"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection hidden="1"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyAlignment="1" applyProtection="1">' +
      '<alignment horizontal="center"/><protection locked="0" hidden="1"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="0"><protection locked="0" hidden="1"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection locked="1" hidden="0"/></xf>' +
      '</cellXfs></styleSheet>';

    const sheetXml = '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<cols><col min="2" max="2" style="1"/></cols>' +
      '<sheetData>' +
      '<row r="1">' +
      '<c r="A1" s="1"><v>1</v></c>' +
      '<c r="B1" s="2"><f>1+2</f><v>3</v></c>' +
      '<c r="C1" s="3"><v>4</v></c>' +
      '<c r="D1" s="4"><v>5</v></c>' +
      '<c r="E1" s="5"><v>6</v></c>' +
      '</row>' +
      '<row r="2" s="1" customFormat="1"><c r="A2"><v>7</v></c></row>' +
      '</sheetData></worksheet>';

    const imported = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml(),
      'xl/styles.xml': styles,
      'xl/worksheets/sheet1.xml': sheetXml,
    }));

    expect(imported.report.has('protection')).toBe(false);
    const s = imported.document.sheets[0]!;
    expect(findCell(s, { row: 1, column: 1 })?.style).toEqual({ locked: false });
    expect(findCell(s, { row: 1, column: 2 })?.style).toEqual({ hidden: true });
    expect(findCell(s, { row: 1, column: 3 })?.style).toEqual({ alignment: 'center', locked: false, hidden: true });
    expect(findCell(s, { row: 1, column: 4 })?.style).toBeUndefined();
    expect(findCell(s, { row: 1, column: 5 })?.style).toBeUndefined();
    expect(s.columns.find(c => c.index === 2)?.style).toEqual({ locked: false });
    expect(s.rows.find(r => r.index === 2)?.style).toEqual({ locked: false });

    const exported = await writeXlsx(imported.document);
    const parts = await readProbeParts(exported.blob);
    const exportedStyles = decode(parts.get('xl/styles.xml'));
    expect(exportedStyles).toContain('applyProtection="1"');
    expect(exportedStyles).toContain('<alignment horizontal="center"/><protection locked="0" hidden="1"/>');

    const reimported = await importXlsx(exported.blob);
    expect(reimported.report.has('protection')).toBe(false);
    const s2 = reimported.document.sheets[0]!;
    expect(findCell(s2, { row: 1, column: 1 })?.style).toEqual({ locked: false });
    expect(findCell(s2, { row: 1, column: 2 })?.style).toEqual({ hidden: true });
    expect(findCell(s2, { row: 1, column: 3 })?.style).toEqual({ alignment: 'center', locked: false, hidden: true });
    expect(s2.columns.find(c => c.index === 2)?.style).toEqual({ locked: false });
    expect(s2.rows.find(r => r.index === 2)?.style).toEqual({ locked: false });
  });

  it('round-trips <sheetProtection> defaults, minimal sheet="1", all 15 inverted flags, and ignores sheet="0"', async () => {
    const doc = createEmptyWorkbook();
    const baseSheet = doc.sheets[0]!;

    // Default Excel-style protection: objects and scenarios disallowed, select locked/unlocked allowed
    const defaultProtected: WorkbookDocument = {
      ...doc,
      sheets: [{
        ...baseSheet,
        protection: { enabled: true, ...defaultSheetProtectionOptions() },
      }],
    };
    const expDefault = await writeXlsx(defaultProtected);
    const defaultParts = await readProbeParts(expDefault.blob);
    const defaultSheetXml = decode(defaultParts.get('xl/worksheets/sheet1.xml'));
    expect(defaultSheetXml).toContain('</sheetData><sheetProtection sheet="1" objects="1" scenarios="1"/>');

    const reDefault = await importXlsx(expDefault.blob);
    expect(reDefault.report.has('protection')).toBe(false);
    expect(reDefault.document.sheets[0]!.protection).toEqual({
      enabled: true,
      ...defaultSheetProtectionOptions(),
    });

    // Inverted flags: all 15 permissions toggled opposite of default
    const toggledProtection: SheetProtection = {
      enabled: true,
      selectLockedCells: false,
      selectUnlockedCells: false,
      objects: true,
      scenarios: true,
      formatCells: true,
      formatColumns: true,
      formatRows: true,
      insertColumns: true,
      insertRows: true,
      insertHyperlinks: true,
      deleteColumns: true,
      deleteRows: true,
      sort: true,
      autoFilter: true,
      pivotTables: true,
    };
    const expToggled = await writeXlsx({
      ...doc,
      sheets: [{
        ...baseSheet,
        protection: toggledProtection,
        filter: { row: 1, column: 1, rows: 2, columns: 1, criteria: [] },
      }],
    });
    const toggledParts = await readProbeParts(expToggled.blob);
    const toggledSheetXml = decode(toggledParts.get('xl/worksheets/sheet1.xml'));
    expect(toggledSheetXml).toMatch(/<\/sheetData><sheetProtection [^>]*\/><autoFilter /);
    expect(toggledSheetXml).toContain('selectLockedCells="1"');
    expect(toggledSheetXml).toContain('selectUnlockedCells="1"');
    expect(toggledSheetXml).toContain('formatCells="0"');
    expect(toggledSheetXml).toContain('autoFilter="0"');
    expect(toggledSheetXml).toContain('pivotTables="0"');

    const reToggled = await importXlsx(expToggled.blob);
    expect(reToggled.report.has('protection')).toBe(false);
    expect(reToggled.document.sheets[0]!.protection).toEqual(toggledProtection);

    // Minimal <sheetProtection sheet="1"/> -> objects & scenarios default allowed (0) in OOXML
    const minimal = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml(),
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': makeSheetXml('', '<sheetProtection sheet="1"/>'),
    }));
    expect(minimal.report.has('protection')).toBe(false);
    expect(minimal.document.sheets[0]!.protection).toEqual({
      enabled: true,
      ...defaultSheetProtectionOptions(),
      objects: true,
      scenarios: true,
    });

    // Disabled sheet="0" or omitted sheet attribute does not activate protection
    const disabled = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml(),
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': makeSheetXml('', '<sheetProtection sheet="0" formatCells="0"/>'),
    }));
    expect(disabled.report.has('protection')).toBe(false);
    expect(disabled.document.sheets[0]!.protection).toBeUndefined();
  });

  it('round-trips SHA-512, SHA-256, and legacy XOR passwords for sheets and workbooks', async () => {
    const salt = new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8]);
    const sha512Pw = createProtectionPassword('secret512', salt, 10);
    const legacyHash = legacyExcelPasswordHash('legacy123');

    // Compute a valid SHA-256 salted hash with 0 spins (hash = SHA256(salt || UTF16LE(pw)))
    const pwBytes = encodeUtf16Le('secret256');
    const combined = new Uint8Array(salt.length + pwBytes.length);
    combined.set(salt, 0);
    combined.set(pwBytes, salt.length);
    const sha256Pw = {
      algorithm: 'SHA-256' as const,
      hash: bytesToBase64(sha256(combined)),
      salt: bytesToBase64(salt),
      spinCount: 0,
    };

    const doc = createEmptyWorkbook();
    const withSha512: WorkbookDocument = {
      ...doc,
      protection: { lockStructure: true, password: sha512Pw },
      sheets: [{
        ...doc.sheets[0]!,
        protection: { enabled: true, password: sha512Pw, ...defaultSheetProtectionOptions() },
      }],
    };
    const exp512 = await writeXlsx(withSha512);
    const parts512 = await readProbeParts(exp512.blob);
    const wbXml512 = decode(parts512.get('xl/workbook.xml'));
    expect(wbXml512).toMatch(/<workbookPr date1904="0"\/><workbookProtection [^>]*workbookAlgorithmName="SHA-512"[^>]*lockStructure="1"\/><bookViews>/);

    const re512 = await importXlsx(exp512.blob);
    expect(re512.report.has('protection')).toBe(false);
    expect(verifyProtectionPassword('secret512', re512.document.protection!.password!)).toBe(true);
    expect(verifyProtectionPassword('wrong', re512.document.protection!.password!)).toBe(false);
    expect(verifyProtectionPassword('secret512', re512.document.sheets[0]!.protection!.password!)).toBe(true);

    // SHA-256 on sheet + unprefixed fallback on workbook
    const imported256 = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml(
        '',
        `<workbookProtection lockStructure="1" algorithmName="SHA-256" hashValue="${sha256Pw.hash}" saltValue="${sha256Pw.salt}" spinCount="0"/>`,
      ),
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': makeSheetXml(
        '',
        `<sheetProtection sheet="1" algorithmName="SHA-256" hashValue="${sha256Pw.hash}" saltValue="${sha256Pw.salt}" spinCount="0"/>`,
      ),
    }));
    expect(imported256.report.has('protection')).toBe(false);
    expect(verifyProtectionPassword('secret256', imported256.document.protection!.password!)).toBe(true);
    expect(verifyProtectionPassword('secret256', imported256.document.sheets[0]!.protection!.password!)).toBe(true);

    // Legacy XOR on sheet + workbook
    const importedLegacy = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml(
        '',
        `<workbookProtection lockStructure="1" workbookPassword="${legacyHash}"/>`,
      ),
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': makeSheetXml(
        '',
        `<sheetProtection sheet="1" password="${legacyHash}"/>`,
      ),
    }));
    expect(importedLegacy.report.has('protection')).toBe(false);
    expect(verifyProtectionPassword('legacy123', importedLegacy.document.protection!.password!)).toBe(true);
    expect(verifyProtectionPassword('legacy123', importedLegacy.document.sheets[0]!.protection!.password!)).toBe(true);

    const expLegacy = await writeXlsx(importedLegacy.document);
    const partsLegacy = await readProbeParts(expLegacy.blob);
    expect(decode(partsLegacy.get('xl/workbook.xml'))).toContain(`workbookPassword="${legacyHash}"`);
    expect(decode(partsLegacy.get('xl/worksheets/sheet1.xml'))).toContain(`password="${legacyHash}"`);
  });

  it('reports unsupported protection extensions while retaining supported locks and protectedRanges', async () => {
    const sha512Pw = createProtectionPassword('range512', new Uint8Array(16).fill(1), 50);
    const salt256 = new Uint8Array(16).fill(2);
    const pwBytes256 = encodeUtf16Le('range256');
    const combined256 = new Uint8Array(salt256.length + pwBytes256.length);
    combined256.set(salt256, 0);
    combined256.set(pwBytes256, salt256.length);
    const sha256Pw = {
      algorithm: 'SHA-256' as const,
      hash: bytesToBase64(sha256(combined256)),
      salt: bytesToBase64(salt256),
      spinCount: 0,
    };
    const legacyHash = legacyExcelPasswordHash('rng123');

    const withProtectedRanges = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml(),
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': makeSheetXml(
        '',
        '<sheetProtection sheet="1"/>' +
        '<protectedRanges>' +
        '<protectedRange sqref="A1:B2 D4" name="OpenRange"/>' +
        `<protectedRange algorithmName="SHA-512" hashValue="${sha512Pw.hash}" saltValue="${sha512Pw.salt}" spinCount="50" sqref="C1:C5" name="Pw512"/>` +
        `<protectedRange algorithmName="SHA-256" hashValue="${sha256Pw.hash}" saltValue="${sha256Pw.salt}" spinCount="0" sqref="E1:E2" name="Pw256"/>` +
        `<protectedRange password="${legacyHash}" sqref="F1" name="PwLegacy"/>` +
        '</protectedRanges>',
      ),
    }));
    expect(withProtectedRanges.report.has('protection')).toBe(false);
    const importedSheet = withProtectedRanges.document.sheets[0]!;
    expect(importedSheet.protection?.enabled).toBe(true);
    expect(importedSheet.protectedRanges).toHaveLength(4);
    expect(importedSheet.protectedRanges![0]!.title).toBe('OpenRange');
    expect(importedSheet.protectedRanges![0]!.sqref).toEqual([
      { row: 1, column: 1, rows: 2, columns: 2 },
      { row: 4, column: 4, rows: 1, columns: 1 },
    ]);
    expect(verifyProtectionPassword('range512', importedSheet.protectedRanges![1]!.password!)).toBe(true);
    expect(verifyProtectionPassword('range256', importedSheet.protectedRanges![2]!.password!)).toBe(true);
    expect(verifyProtectionPassword('rng123', importedSheet.protectedRanges![3]!.password!)).toBe(true);

    // Export and re-import round-trip preserves order and passwords without warnings
    const expRanges = await writeXlsx(withProtectedRanges.document);
    const expParts = await readProbeParts(expRanges.blob);
    const sheetXml = decode(expParts.get('xl/worksheets/sheet1.xml'));
    expect(sheetXml).toMatch(/<sheetProtection[^>]*\/><protectedRanges>.*<\/protectedRanges>/);
    const reRanges = await importXlsx(expRanges.blob);
    expect(reRanges.report.has('protection')).toBe(false);
    expect(reRanges.document.sheets[0]!.protectedRanges).toHaveLength(4);
    expect(verifyProtectionPassword('range512', reRanges.document.sheets[0]!.protectedRanges![1]!.password!)).toBe(true);
    expect(verifyProtectionPassword('rng123', reRanges.document.sheets[0]!.protectedRanges![3]!.password!)).toBe(true);

    // Windows/AD securityDescriptor still emits protection notice
    const withSecurityDescriptor = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml(),
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': makeSheetXml(
        '',
        '<sheetProtection sheet="1"/><protectedRanges><protectedRange name="AclRange" sqref="A1:A2" securityDescriptor="O:BAG:BAD:"/></protectedRanges>',
      ),
    }));
    expect(withSecurityDescriptor.report.has('protection')).toBe(true);
    expect(withSecurityDescriptor.document.sheets[0]!.protectedRanges).toHaveLength(1);

    const withFileSharing = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml('<fileSharing userName="Alice"/>'),
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': makeSheetXml(''),
    }));
    expect(withFileSharing.report.has('protection')).toBe(true);

    const withLockWindows = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml('', '<workbookProtection lockWindows="1" lockStructure="1"/>'),
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': makeSheetXml(''),
    }));
    expect(withLockWindows.report.has('protection')).toBe(true);
    expect(withLockWindows.document.protection?.lockStructure).toBe(true);

    const withUnsupportedAlgo = await importXlsx(await packageOf({
      '[Content_Types].xml': contentTypes,
      'xl/_rels/workbook.xml.rels': workbookRels,
      'xl/workbook.xml': makeWorkbookXml(),
      'xl/styles.xml': baseStyles,
      'xl/worksheets/sheet1.xml': makeSheetXml(
        '',
        '<sheetProtection sheet="1" algorithmName="SHA-1" hashValue="AAAA"/>',
      ),
    }));
    expect(withUnsupportedAlgo.report.has('protection')).toBe(true);
    expect(withUnsupportedAlgo.document.sheets[0]!.protection?.enabled).toBe(true);
    expect(withUnsupportedAlgo.document.sheets[0]!.protection?.password).toBeUndefined();
  });
});
