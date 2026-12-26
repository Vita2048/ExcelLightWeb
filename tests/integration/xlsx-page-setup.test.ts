import { describe, expect, it } from 'vitest';
import { setOutlineSettings } from '../../src/application/outline-commands';
import { setPageSetup } from '../../src/application/page-setup-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { newWorkbook } from '../../src/core/workbook';
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';
import {
  formatOoxmlHeaderFooterString,
  parseOoxmlHeaderFooterString,
  splitUnionParts,
} from '../../src/persistence/xlsx/xlsx-page-setup';
import { XlsxReport } from '../../src/persistence/xlsx/xlsx-report';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

const encodeXml = (xml: string): Uint8Array<ArrayBuffer> =>
  Uint8Array.from(new TextEncoder().encode(xml));

async function packageOf(entries: Record<string, string>): Promise<Blob> {
  const parts = new Map<string, Uint8Array<ArrayBuffer>>();
  for (const [path, xml] of Object.entries(entries)) {
    parts.set(path, encodeXml(xml));
  }
  return writeProbeParts(parts);
}

const baseContentTypes =
  '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
  '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
  '</Types>';

const baseWorkbookRels =
  '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
  '</Relationships>';

const baseWorkbookXml = (sheets = '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>', extra = '') =>
  '<?xml version="1.0" encoding="UTF-8"?>' +
  '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  `<sheets>${sheets}</sheets>${extra}</workbook>`;

const wrapWorksheet = (inner: string) =>
  '<?xml version="1.0" encoding="UTF-8"?>' +
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
  inner +
  '</worksheet>';

describe('OOXML page setup helpers', () => {
  it('parses and formats header/footer codes, stripping inline formatting and escaping literal &', () => {
    const report = new XlsxReport();
    const parsed = parseOoxmlHeaderFooterString(
      'Intro&L&"Calibri,Bold"&12&KFF0000&B&I&U R&D&CPage &P of &N&R&A - &F',
      report,
    );
    expect(report.issues).toEqual([]);
    expect(parsed).toEqual({
      left: ' R&[Date]',
      center: 'IntroPage &[Page] of &[Pages]',
      right: '&[Tab] - &[File]',
    });

    const formatted = formatOoxmlHeaderFooterString({
      left: 'R&D & &[Tab]',
      center: 'Page &[Page] of &[Pages]',
      right: '&[Date] &[Time] &[File]',
    });
    expect(formatted).toBe('&LR&&D && &A&CPage &P of &N&R&D &T &F');

    const roundTripped = parseOoxmlHeaderFooterString(formatted, report);
    expect(roundTripped).toEqual({
      left: 'R&D & &[Tab]',
      center: 'Page &[Page] of &[Pages]',
      right: '&[Date] &[Time] &[File]',
    });
  });

  it('splits union references without splitting commas inside single-quoted sheet names', () => {
    expect(splitUnionParts("'Q1, Sales'!$A:$B,'Q1, Sales'!$1:$2")).toEqual([
      "'Q1, Sales'!$A:$B",
      "'Q1, Sales'!$1:$2",
    ]);
    expect(splitUnionParts("'Bob''s, Sheet'!$A$1:$C$5")).toEqual([
      "'Bob''s, Sheet'!$A$1:$C$5",
    ]);
  });
});

describe('XLSX page setup OOXML import and export', () => {
  it('round-trips complete page setup, breaks, header/footer, print area, and print titles in strict ECMA-376 order', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetName = "Bob's, Report";
    const doc = {
      ...base,
      sheets: base.sheets.map((s, i) => (i === 0 ? { ...s, name: sheetName } : s)),
    };
    const session = new WorkbookSession(doc, { makeId });
    const sheetId = doc.sheets[0]!.id;

    session.execute(setOutlineSettings(session.capture(), sheetId, { summaryBelow: false, summaryRight: true })!);
    session.execute(setPageSetup(session.capture(), sheetId, {
      orientation: 'landscape',
      paperSize: 'a4',
      margins: { top: 0.5, bottom: 0.6, left: 0.4, right: 0.45, header: 0.2, footer: 0.25 },
      scaleMode: { kind: 'fitTo', width: 2, height: 0 },
      printQualityDpi: 300,
      firstPageNumber: 5,
      printArea: { row: 2, column: 2, rows: 15, columns: 6 },
      printTitles: { repeatRows: { start: 1, end: 2 }, repeatColumns: { start: 1, end: 1 } },
      rowBreaks: [6, 12],
      colBreaks: [4],
      headerFooter: {
        differentOddEven: true,
        differentFirst: true,
        scaleWithDoc: false,
        alignWithMargins: false,
        oddHeader: { left: 'A&B', center: 'Page &[Page] of &[Pages]', right: '&[Tab]' },
        oddFooter: { center: '&[Date] &[Time] &[File]' },
        evenHeader: { right: 'Even &[Page]' },
        evenFooter: { left: 'Even Footer' },
        firstHeader: { center: 'Cover' },
        firstFooter: { right: 'First Footer' },
      },
      sheetOptions: {
        printGridlines: true,
        printHeadings: true,
        centerHorizontally: true,
        centerVertically: true,
        pageOrder: 'overThenDown',
        blackAndWhite: true,
        draftQuality: true,
        printComments: 'atEnd',
        cellErrorsAs: 'na',
      },
    })!);

    const exported = await writeXlsx(session.active);
    const parts = await readProbeParts(exported.blob);
    const sheetXml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml')!);
    const wbXml = new TextDecoder().decode(parts.get('xl/workbook.xml')!);

    // Verify strict ECMA-376 worksheet element order
    expect(sheetXml).toContain('<sheetPr><outlinePr summaryBelow="0"/><pageSetUpPr fitToPage="1"/></sheetPr>');
    const order = [
      '<printOptions ',
      '<pageMargins ',
      '<pageSetup ',
      '<headerFooter ',
      '<rowBreaks ',
      '<colBreaks ',
    ];
    let prevPos = -1;
    for (const marker of order) {
      const pos = sheetXml.indexOf(marker);
      expect(pos, `missing ${marker}`).toBeGreaterThan(prevPos);
      prevPos = pos;
    }

    // Verify OOXML off-by-one manual breaks: model [6, 12] -> id="5", id="11"; col [4] -> id="3"
    expect(sheetXml).toContain('<rowBreaks count="2" manualBreakCount="2"><brk id="5" max="16383" man="1"/><brk id="11" max="16383" man="1"/></rowBreaks>');
    expect(sheetXml).toContain('<colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>');
    expect(sheetXml).toContain('errors="NA"');
    expect(sheetXml).toContain('useFirstPageNumber="1"');
    expect(sheetXml).toContain('firstPageNumber="5"');

    // Verify workbook.xml element order: sheets -> definedNames -> calcPr
    const sheetsEnd = wbXml.indexOf('</sheets>');
    const definedNamesStart = wbXml.indexOf('<definedNames>');
    const calcPrStart = wbXml.indexOf('<calcPr ');
    expect(definedNamesStart).toBeGreaterThan(sheetsEnd);
    expect(calcPrStart).toBeGreaterThan(definedNamesStart);
    expect(wbXml).toContain('name="_xlnm.Print_Area" localSheetId="0"');
    expect(wbXml).toContain('name="_xlnm.Print_Titles" localSheetId="0"');

    // Round-trip import
    const imported = await importXlsx(exported.blob, { makeId: makeGuidFactory() });
    expect(imported.report.issues).toEqual([]);
    expect(imported.document.sheets[0]!.pageSetup).toEqual(session.active.sheets[0]!.pageSetup);

    // Round-trip full pageSetup (including printQualityDpi, firstPageNumber, scaleWithDoc, alignWithMargins,
    // draftQuality, printComments, cellErrorsAs) through native .exlt v1
    const { loadNativePackage, saveNativePackage } = await import('../../src/persistence/native');
    const nativeBlob = await saveNativePackage(imported.document);
    const loadedNative = await loadNativePackage(nativeBlob);
    expect(loadedNative.sheets[0]!.pageSetup).toEqual(session.active.sheets[0]!.pageSetup);
  });

  it('round-trips percent scale mode cleanly and leaves default sheets without pageSetup XML', async () => {
    const makeId = makeGuidFactory();
    const doc = newWorkbook(makeId);
    const defaultExport = await writeXlsx(doc);
    const defaultParts = await readProbeParts(defaultExport.blob);
    const defaultSheetXml = new TextDecoder().decode(defaultParts.get('xl/worksheets/sheet1.xml')!);
    const defaultWbXml = new TextDecoder().decode(defaultParts.get('xl/workbook.xml')!);
    expect(defaultSheetXml).not.toContain('<pageMargins');
    expect(defaultWbXml).not.toContain('<definedNames');

    const session = new WorkbookSession(doc, { makeId });
    session.execute(setPageSetup(session.capture(), doc.sheets[0]!.id, {
      scaleMode: { kind: 'percent', percent: 75 },
      printTitles: { repeatRows: { start: 1, end: 1 } },
    })!);
    const exported = await writeXlsx(session.active);
    const imported = await importXlsx(exported.blob, { makeId: makeGuidFactory() });
    expect(imported.report.issues).toEqual([]);
    expect(imported.document.sheets[0]!.pageSetup).toEqual({
      scaleMode: { kind: 'percent', percent: 75 },
      printTitles: { repeatRows: { start: 1, end: 1 } },
    });
  });

  it('handles Excel-authored edge cases without spurious warnings', async () => {
    const blob = await packageOf({
      '[Content_Types].xml': baseContentTypes,
      'xl/_rels/workbook.xml.rels': baseWorkbookRels,
      'xl/workbook.xml': baseWorkbookXml(),
      'xl/worksheets/sheet1.xml': wrapWorksheet(
        '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' +
        '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' +
        '<pageSetup firstPageNumber="9" horizontalDpi="0" verticalDpi="4294967295"/>' +
        '<headerFooter><oddHeader>Centered&amp;"Arial,Regular"&amp;10 Text&amp;RRight</oddHeader></headerFooter>' +
        '<rowBreaks count="2" manualBreakCount="1">' +
          '<brk id="3" max="16383"/>' +
          '<brk id="7" max="16383" man="0"/>' +
          '<brk id="10" max="16383" man="1"/>' +
        '</rowBreaks>',
      ),
    });

    const { document, report } = await importXlsx(blob, { makeId: makeGuidFactory() });
    expect(report.issues).toEqual([]);
    const ps = document.sheets[0]!.pageSetup!;
    expect(ps.scaleMode).toEqual({ kind: 'fitTo', width: 1, height: 1 });
    expect(ps.firstPageNumber).toBeUndefined();
    expect(ps.printQualityDpi).toBeUndefined();
    expect(ps.rowBreaks).toEqual([11]);
    expect(ps.headerFooter?.oddHeader).toEqual({ center: 'Centered Text', right: 'Right' });
  });

  it('reports unsupported page-setup constructs explicitly in XlsxReport', async () => {
    const blob = await packageOf({
      '[Content_Types].xml': baseContentTypes,
      'xl/_rels/workbook.xml.rels': baseWorkbookRels,
      'xl/workbook.xml': baseWorkbookXml(
        undefined,
        '<definedNames>' +
          '<definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$C$5,Sheet1!$E$1:$G$5</definedName>' +
          '<definedName name="_xlnm.Print_Titles" localSheetId="0">Sheet1!$1:$2,Sheet1!$5:$6</definedName>' +
        '</definedNames>',
      ),
      'xl/worksheets/sheet1.xml': wrapWorksheet(
        '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' +
        '<pageSetup paperSize="99"/>' +
        '<headerFooter><oddHeader>&amp;GTitle</oddHeader></headerFooter>' +
        '<legacyDrawingHF r:id="rId1"/>',
      ),
    });

    const { document, report } = await importXlsx(blob, { makeId: makeGuidFactory() });
    expect(report.has('page-setup')).toBe(true);
    const ps = document.sheets[0]!.pageSetup!;
    // Multi-area Print_Area keeps first area; unsupported paperSize defaults to letter (normalized away)
    expect(ps.printArea).toEqual({ row: 1, column: 1, rows: 5, columns: 3 });
    expect(ps.paperSize).toBeUndefined();
    expect(ps.printTitles).toEqual({ repeatRows: { start: 1, end: 2 } });
    expect(ps.headerFooter?.oddHeader).toEqual({ center: 'Title' });
  });

  it('round-trips <sheetView view="pageLayout"> and <sheetView view="pageBreakPreview"> through XLSX and .exlt v1', async () => {
    const { loadNativePackage, saveNativePackage } = await import('../../src/persistence/native');
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const session = new WorkbookSession(base, { makeId });
    session.execute(setPageSetup(session.capture(), base.sheets[0]!.id, {
      viewMode: 'pageLayout',
    })!);

    const exported = await writeXlsx(session.active);
    const parts = await readProbeParts(exported.blob);
    const sheetXml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml')!);
    expect(sheetXml).toContain('<sheetView view="pageLayout" workbookViewId="0"/>');

    const imported = await importXlsx(exported.blob, { makeId: makeGuidFactory() });
    expect(imported.report.issues).toEqual([]);
    expect(imported.document.sheets[0]!.pageSetup?.viewMode).toBe('pageLayout');

    // Also verify .exlt v1 round-trip
    const nativeBlob = await saveNativePackage(imported.document);
    const loadedNative = await loadNativePackage(nativeBlob);
    expect(loadedNative.sheets[0]!.pageSetup?.viewMode).toBe('pageLayout');

    // And pageBreakPreview
    session.execute(setPageSetup(session.capture(), base.sheets[0]!.id, {
      viewMode: 'pageBreakPreview',
      zoomScale: 60,
    })!);
    const pbpExport = await writeXlsx(session.active);
    const pbpParts = await readProbeParts(pbpExport.blob);
    expect(new TextDecoder().decode(pbpParts.get('xl/worksheets/sheet1.xml')!)).toContain('<sheetView view="pageBreakPreview" zoomScale="60" workbookViewId="0"/>');
    const pbpImport = await importXlsx(pbpExport.blob, { makeId: makeGuidFactory() });
    expect(pbpImport.document.sheets[0]!.pageSetup?.viewMode).toBe('pageBreakPreview');
    expect(pbpImport.document.sheets[0]!.pageSetup?.zoomScale).toBe(60);

    const pbpNative = await loadNativePackage(await saveNativePackage(pbpImport.document));
    expect(pbpNative.sheets[0]!.pageSetup?.zoomScale).toBe(60);
  });

  it('round-trips per-worksheet display options through XLSX and native .exlt v1', async () => {
    const { loadNativePackage, saveNativePackage } = await import('../../src/persistence/native');
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const session = new WorkbookSession(base, { makeId });
    session.execute(setPageSetup(session.capture(), base.sheets[0]!.id, {
      showRowColHeaders: false,
      showFormulas: true,
      showGridlines: false,
      gridlineColor: '3366CC',
    })!);

    const exported = await writeXlsx(session.active);
    const parts = await readProbeParts(exported.blob);
    const sheetXml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml')!);
    expect(sheetXml).toContain('showGridLines="0"');
    expect(sheetXml).toContain('showRowColHeaders="0"');
    expect(sheetXml).toContain('showFormulas="1"');

    const imported = await importXlsx(exported.blob, { makeId: makeGuidFactory() });
    expect(imported.document.sheets[0]!.pageSetup?.showRowColHeaders).toBe(false);
    expect(imported.document.sheets[0]!.pageSetup?.showFormulas).toBe(true);
    expect(imported.document.sheets[0]!.pageSetup?.showGridlines).toBe(false);

    const nativeLoaded = await loadNativePackage(await saveNativePackage(session.active));
    expect(nativeLoaded.sheets[0]!.pageSetup).toEqual({
      showRowColHeaders: false,
      showFormulas: true,
      showGridlines: false,
      gridlineColor: '3366CC',
    });
  });
});
