import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { proposeMerge } from '../../src/application/alignment-commands';
import { insertShape } from '../../src/application/drawing-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { runNativeGeneration } from '../../src/calculation/native-generation';
import { findCell, newWorkbook, resolvedCellStyle, type SheetDocument } from '../../src/core/workbook';
import { parseDefinedNameFormula, parseRefersToAreas, resolveWorkbookNameAreas } from '../../src/core/workbook-names';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native';
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

async function fixture(path: string): Promise<Blob> {
  return new Blob([await readFile(new URL(path, import.meta.url))]);
}

const contentTypes = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
  '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
  '</Types>';
const relationships = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
  '</Relationships>';

function workbookXml(sheets: string, extra = '', properties = ''): string {
  return '<?xml version="1.0" encoding="UTF-8"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<workbookPr${properties}/><sheets>${sheets}</sheets>${extra}</workbook>`;
}

function worksheetXml(body: string, attributes = ''): string {
  return '<?xml version="1.0" encoding="UTF-8"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    (attributes ? `<sheetViews><sheetView workbookViewId="0">${attributes}</sheetView></sheetViews>` : '') +
    `<sheetData>${body}</sheetData></worksheet>`;
}

async function packageOf(files: Record<string, string>): Promise<Blob> {
  return writeProbeParts(new Map(Object.entries(files).map(([name, text]) =>
    [name, new TextEncoder().encode(text)])));
}

function simplePackage(sheet: string, workbookExtra = '', properties = ''): Promise<Blob> {
  return packageOf({
    '[Content_Types].xml': contentTypes,
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>', workbookExtra, properties),
    'xl/_rels/workbook.xml.rels': relationships,
    'xl/worksheets/sheet1.xml': sheet,
  });
}

function cell(sheet: SheetDocument, row: number, column: number) {
  return findCell(sheet, { row, column });
}

it('imports the desktop extended style fixture with gradients, borders, rotation and freeze', async () => {
  const { document, report } = await importXlsx(await fixture('../fixtures/interchange/DesktopStyles.xlsx'));
  expect(document.sheets.map(sheet => sheet.name)).toEqual(['Styles']);
  const sheet = document.sheets[0]!;
  expect(sheet.frozenPanes).toEqual({ rows: 1, columns: 0 });
  expect(sheet.columns).toEqual([{ index: 1, size: 68.984375, hidden: false }]);

  expect(cell(sheet, 1, 1)?.content).toEqual({ kind: 'number', value: 60 });
  expect(cell(sheet, 1, 1)?.style).toEqual({
    numberFormat: 'yyyy-mm-dd',
    fillRgb: 'FFFFFF',
    alignment: 'distributed',
    fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'diagonalDown', variant: 3 },
    borderDetails: {
      top: { style: 'slantDashDot', rgb: '112233' },
      right: { style: 'double' },
      bottom: { style: 'mediumDashDotDot', rgb: '445566' },
      diagonalUp: { style: 'dotted', rgb: '778899' },
      diagonalDown: { style: 'dotted', rgb: '778899' },
    },
    textRotation: -45,
    indent: 3,
    readingOrder: 'rtl',
    justifyLastLine: true,
  });
  const stacked = cell(sheet, 2, 1);
  expect(stacked?.content).toEqual({ kind: 'text', value: 'stacked' });
  expect(stacked?.style?.textRotation).toBe(255);
  expect(stacked?.style?.fillDetails).toEqual({ pattern: 'none', gradientRgb: '2288AA', shading: 'center', variant: 2 });

  expect(report.issues.map(issue => issue.code)).toEqual([]);
  expect(report.has('merged-cells')).toBe(false);
});

it('preserves native 1904 date system without shifting serials or emitting a warning', async () => {
  const { document, report } = await importXlsx(await fixture('../fixtures/formats/Desktop1904.xlsx'));
  const sheet = document.sheets[0]!;
  expect(document.dateSystem).toBe('1904');
  expect([1, 2, 3, 4, 5].map(row => cell(sheet, row, 1)?.content)).toEqual([
    { kind: 'number', value: 1.5 },
    { kind: 'number', value: 1.5 },
    { kind: 'number', value: 1.5 },
    { kind: 'number', value: 1.5 },
    { kind: 'number', value: 1.5 },
  ]);
  expect(report.has('date-system')).toBe(false);

  const styles = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>' +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0"/></cellXfs></styleSheet>';
  const sheetXml = worksheetXml('<row r="1"><c r="A1" s="1"><f>DATE(2020,1,1)</f><v>1.5</v></c></row>');
  const { document: synthetic } = await importXlsx(await packageOf({
    '[Content_Types].xml': contentTypes,
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>', '', ' date1904="1"'),
    'xl/_rels/workbook.xml.rels': relationships,
    'xl/styles.xml': styles,
    'xl/worksheets/sheet1.xml': sheetXml,
  }));
  expect(synthetic.dateSystem).toBe('1904');
  expect(cell(synthetic.sheets[0]!, 1, 1)?.content).toEqual({ kind: 'formula', source: '=DATE(2020,1,1)' });
  expect(cell(synthetic.sheets[0]!, 1, 1)?.cache).toEqual({ kind: 'number', value: 1.5 });
});

it('imports scalar types, explicit empty text, constant errors and typed formula caches', async () => {
  const shared = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>Hello</t></si></sst>';
  const sheet = worksheetXml('<row r="1">' +
    '<c r="A1"><v>42</v></c>' +
    '<c r="B1" t="s"><v>0</v></c>' +
    '<c r="C1" t="b"><v>1</v></c>' +
    '<c r="D1" t="e"><v>#DIV/0!</v></c>' +
    '<c r="E1" t="inlineStr"><is><t></t></is></c>' +
    '<c r="F1"><f>SUM(A1:A1)</f><v>42</v></c>' +
    '<c r="G1"><f>UNKNOWN(1)</f></c>' +
    '<c r="H1" t="str"><f>"x"</f><v>x</v></c>' +
    '<c r="I1" t="b"><f>IF(A1=42,TRUE,FALSE)</f><v>1</v></c>' +
    '<c r="J1" t="e"><f>1/0</f><v>#DIV/0!</v></c>' +
    '</row>');
  const { document, report } = await importXlsx(await packageOf({
    '[Content_Types].xml': contentTypes,
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': relationships,
    'xl/sharedStrings.xml': shared,
    'xl/worksheets/sheet1.xml': sheet,
  }));
  const target = document.sheets[0]!;
  expect(cell(target, 1, 1)?.content).toEqual({ kind: 'number', value: 42 });
  expect(cell(target, 1, 2)?.content).toEqual({ kind: 'text', value: 'Hello' });
  expect(cell(target, 1, 3)?.content).toEqual({ kind: 'boolean', value: true });
  expect(cell(target, 1, 4)?.content).toEqual({ kind: 'text', value: '#DIV/0!' });
  expect(cell(target, 1, 5)?.content).toEqual({ kind: 'text', value: '' });
  expect(cell(target, 1, 6)?.content).toEqual({ kind: 'formula', source: '=SUM(A1:A1)' });
  expect(cell(target, 1, 6)?.cache).toEqual({ kind: 'number', value: 42 });
  expect(cell(target, 1, 6)?.requiresExternalCalculation).toBeUndefined();
  expect(cell(target, 1, 7)?.content).toEqual({ kind: 'formula', source: '=UNKNOWN(1)' });
  expect(cell(target, 1, 7)?.cache).toBeUndefined();
  expect(cell(target, 1, 7)?.requiresExternalCalculation).toBe(true);
  expect(cell(target, 1, 8)?.cache).toEqual({ kind: 'text', value: 'x' });
  expect(cell(target, 1, 9)?.cache).toEqual({ kind: 'boolean', value: true });
  expect(cell(target, 1, 10)?.cache).toEqual({ kind: 'error', value: '#DIV/0!' });

  expect(report.has('constant-error')).toBe(true);
  expect(report.has('unsupported-formulas')).toBe(true);
  expect(report.has('missing-cache')).toBe(false);
  expect(report.has('unevaluated-formulas')).toBe(false);
  expect(report.has('new-ids')).toBe(false);
});

it('imports empty typed cells without values as blank cells while preserving styles', async () => {
  const shared = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>X</t></si></sst>';
  const styles = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF0000FF"/><bgColor rgb="FF0000FF"/></patternFill></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
    '<xf numFmtId="0" fontId="0" fillId="2" borderId="0"/></cellXfs></styleSheet>';
  const rels = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';
  const types = contentTypes.replace('</Types>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  const sheet = worksheetXml('<row r="1">' +
    '<c r="A1" s="1" t="s"><v>0</v></c>' +
    '<c r="B1" t="s" />' +
    '<c r="C1" s="1" t="s" />' +
    '<c r="D1" s="1" t="s"><v></v></c>' +
    '<c r="E1" t="inlineStr"><is><t></t></is></c>' +
    '<c r="F1" s="1" t="inlineStr" />' +
    '<c r="G1" s="1" t="str" />' +
    '<c r="H1" s="1" t="b" />' +
    '<c r="I1" s="1" t="e" />' +
    '<c r="J1" s="1" t="d" />' +
    '<c r="K1" t="b" />' +
    '<c r="L1" t="e" />' +
    '<c r="M1" t="d" />' +
    '<c r="N1" t="str" />' +
    '<c r="O1" t="inlineStr" />' +
    '</row>');
  const { document, report } = await importXlsx(await packageOf({
    '[Content_Types].xml': types,
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': rels,
    'xl/styles.xml': styles,
    'xl/sharedStrings.xml': shared,
    'xl/worksheets/sheet1.xml': sheet,
  }));
  const target = document.sheets[0]!;
  expect(cell(target, 1, 1)?.content).toEqual({ kind: 'text', value: 'X' });
  expect(cell(target, 1, 1)?.style?.fillRgb).toBe('0000FF');
  expect(cell(target, 1, 2)).toBeUndefined();
  expect(cell(target, 1, 3)?.content).toEqual({ kind: 'blank' });
  expect(cell(target, 1, 3)?.style?.fillRgb).toBe('0000FF');
  expect(cell(target, 1, 4)?.content).toEqual({ kind: 'blank' });
  expect(cell(target, 1, 4)?.style?.fillRgb).toBe('0000FF');
  expect(cell(target, 1, 5)?.content).toEqual({ kind: 'text', value: '' });
  for (const col of [6, 7, 8, 9, 10]) {
    expect(cell(target, 1, col)?.content).toEqual({ kind: 'blank' });
    expect(cell(target, 1, col)?.style?.fillRgb).toBe('0000FF');
  }
  for (const col of [11, 12, 13, 14, 15]) {
    expect(cell(target, 1, col)).toBeUndefined();
  }
  expect(report.has('constant-error')).toBe(false);
  expect(report.has('date-system')).toBe(false);
});

it('resolves shared formulas by shifting relative references for each dependent cell', async () => {
  const sheet = worksheetXml('<row r="1">' +
    '<c r="A1"><f t="shared" ref="A1:A3" si="0">B1+1</f><v>2</v></c>' +
    '<c r="A2"><f t="shared" si="0"/><v>3</v></c>' +
    '<c r="A3"><f t="shared" si="0"/><v>4</v></c>' +
    '</row>');
  const { document } = await importXlsx(await simplePackage(sheet));
  const target = document.sheets[0]!;
  expect(cell(target, 1, 1)?.content).toEqual({ kind: 'formula', source: '=B1+1' });
  expect(cell(target, 2, 1)?.content).toEqual({ kind: 'formula', source: '=B2+1' });
  expect(cell(target, 3, 1)?.content).toEqual({ kind: 'formula', source: '=B3+1' });
});

it('preserves values in covered merge cells without warning, matching Excel', async () => {
  const merged = worksheetXml('<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>' +
    '<row r="2"><c r="B2"/></row>').replace('</worksheet>',
    '<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells></worksheet>');
  const { document, report } = await importXlsx(await simplePackage(merged));
  const target = document.sheets[0]!;
  expect(target.merges).toEqual([{ row: 1, column: 1, rows: 2, columns: 2 }]);
  expect(target.cells.filter(entry => entry.row === 1).map(entry => entry.column)).toEqual([1, 2]);
  expect(cell(target, 1, 1)?.content).toEqual({ kind: 'number', value: 1 });
  expect(cell(target, 1, 2)?.content).toEqual({ kind: 'number', value: 2 });
  expect(report.has('merged-cells')).toBe(false);
});

it('reveals covered merge cell value and format on unmerge and round-trips through XLSX export', async () => {
  const stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>' +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
    '</cellXfs></styleSheet>';
  const sheet = worksheetXml(
    '<row r="8"><c r="A8" t="str"><v>Reported</v></c><c r="B8" s="1"><v>46220</v></c></row>',
  ).replace('</worksheet>', '<mergeCells count="1"><mergeCell ref="A8:E8"/></mergeCells></worksheet>');
  const rels = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';
  const types = contentTypes.replace('</Types>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  const pkg = await packageOf({
    '[Content_Types].xml': types,
    'xl/workbook.xml': workbookXml('<sheet name="Sales" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': rels,
    'xl/styles.xml': stylesXml,
    'xl/worksheets/sheet1.xml': sheet,
  });

  const { document, report } = await importXlsx(pkg);
  expect(report.has('merged-cells')).toBe(false);
  const importedSheet = document.sheets[0]!;
  expect(importedSheet.merges).toEqual([{ row: 8, column: 1, rows: 1, columns: 5 }]);
  expect(cell(importedSheet, 8, 1)?.content).toEqual({ kind: 'text', value: 'Reported' });
  expect(cell(importedSheet, 8, 2)?.content).toEqual({ kind: 'number', value: 46220 });
  expect(cell(importedSheet, 8, 2)?.style?.numberFormat).toBe('yyyy-mm-dd');

  let nextId = 1;
  const makeId = () => `unmerge-${nextId++}`;
  const session = new WorkbookSession(document, { makeId });
  const unmerge = proposeMerge(
    session.capture(),
    { sheetId: importedSheet.id, row: 8, column: 1, rows: 1, columns: 5 },
    'unmerge',
    makeId,
  );
  expect(unmerge.discards).toBe(false);
  session.execute(unmerge.command);
  const afterUnmerge = session.active.sheets[0]!;
  expect(afterUnmerge.merges).toEqual([]);
  expect(cell(afterUnmerge, 8, 1)?.content).toEqual({ kind: 'text', value: 'Reported' });
  expect(cell(afterUnmerge, 8, 2)?.content).toEqual({ kind: 'number', value: 46220 });
  expect(cell(afterUnmerge, 8, 2)?.style?.numberFormat).toBe('yyyy-mm-dd');

  const exported = await writeXlsx(document);
  const reimported = await importXlsx(exported.blob);
  expect(reimported.report.has('merged-cells')).toBe(false);
  const roundTripped = reimported.document.sheets[0]!;
  expect(roundTripped.merges).toEqual([{ row: 8, column: 1, rows: 1, columns: 5 }]);
  expect(cell(roundTripped, 8, 1)?.content).toEqual({ kind: 'text', value: 'Reported' });
  expect(cell(roundTripped, 8, 2)?.content).toEqual({ kind: 'number', value: 46220 });
  expect(cell(roundTripped, 8, 2)?.style?.numberFormat).toBe('yyyy-mm-dd');
});

it('reports every omitted workbook object family it can detect', async () => {
  const sheet = worksheetXml('<row r="1"><c r="A1"><v>1</v></c></row>',
    '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="split"/>').replace('</worksheet>',
    '<autoFilter ref="A1:B2"><filterColumn colId="0"><dynamicFilter type="thisQuarter"/></filterColumn></autoFilter>' +
    '<protectedRanges><protectedRange name="Editable" sqref="A1" securityDescriptor="O:BAG:BAD:"/></protectedRanges>' +
    '<sheetProtection sheet="1"/>' +
    '<dataValidations count="1"><dataValidation sqref="A1"><whole/></dataValidation></dataValidations>' +
    '<conditionalFormatting sqref="A1"><cfRule type="cellIs" priority="1"/></conditionalFormatting>' +
    '<hyperlinks><hyperlink ref="A1"/></hyperlinks></worksheet>');
  const workbookExtra = '<definedNames><definedName name="Total">[1]Sheet1!$A$1</definedName></definedNames>';
  const { document, report } = await importXlsx(await packageOf({
    '[Content_Types].xml': contentTypes,
    'xl/workbook.xml': workbookXml(
      '<sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Hidden" sheetId="2" state="hidden" r:id="rId2"/>',
      workbookExtra),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': sheet,
    'xl/worksheets/sheet2.xml': worksheetXml('<row r="1"><c r="A1"><v>5</v></c></row>'),
    'xl/tables/table1.xml': '<table/>',
    'xl/charts/chart1.xml': '<chartSpace/>',
    'xl/threadedComments/threadedComment1.xml': '<ThreadedComments/>',
    'xl/drawings/drawing1.xml': '<wsDr/>',
    'xl/pivotTables/pivotTable1.xml': '<pivotTableDefinition/>',
    'xl/externalLinks/externalLink1.xml': '<externalLink/>',
  }));
  expect(document.sheets.map(entry => entry.name)).toEqual(['Sheet1', 'Hidden']);
  expect(document.names).toEqual([]);
  expect(cell(document.sheets[1]!, 1, 1)?.content).toEqual({ kind: 'number', value: 5 });
  expect(document.sheets[1]!.hidden).toBe(true);
  expect(report.has('hidden-sheet')).toBe(false);
  for (const code of ['defined-names', 'filter-freeze', 'validations',
    'conditional-formats', 'hyperlinks', 'protection', 'tables', 'charts', 'comments',
    'drawings', 'pivots', 'external-links', 'freeze-panes']) {
    expect(report.has(code), code).toBe(true);
  }
});

it('imports workbook-scoped and sheet-scoped rectangular defined names cleanly and evaluates formulas using them', async () => {
  const sheet1 = worksheetXml(
    '<row r="1"><c r="A1"><f>SUM(East)</f><v>15</v></c></row>' +
    '<row r="11"><c r="H11"><v>10</v></c><c r="I11"><v>5</v></c></row>',
  );
  const sheet2 = worksheetXml('<row r="1"><c r="A1"><v>7</v></c></row>');
  const workbookExtra =
    '<definedNames>' +
    '<definedName name="East" comment="Eastern region">Dashboard!$H$11:$S$11</definedName>' +
    '<definedName name="LocalCell" localSheetId="1">\'Order Summary\'!$A$1</definedName>' +
    '<definedName name="_xlnm.Print_Area" localSheetId="0">Dashboard!$A$1:$S$11</definedName>' +
    '<definedName name="_xlnm._FilterDatabase" localSheetId="0">Dashboard!$A$1:$S$11</definedName>' +
    '</definedNames>';
  const { document, report } = await importXlsx(await packageOf({
    '[Content_Types].xml': contentTypes,
    'xl/workbook.xml': workbookXml(
      '<sheet name="Dashboard" sheetId="1" r:id="rId1"/><sheet name="Order Summary" sheetId="2" r:id="rId2"/>',
      workbookExtra,
    ),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': sheet1,
    'xl/worksheets/sheet2.xml': sheet2,
  }));

  expect(document.names).toHaveLength(2);
  expect(document.names[0]).toMatchObject({
    name: 'East',
    comment: 'Eastern region',
    area: { sheetId: document.sheets[0]!.id, row: 11, column: 8, rows: 1, columns: 12 },
  });
  expect(document.names[0]!.scopeSheetId).toBeUndefined();
  expect(document.names[1]).toMatchObject({
    name: 'LocalCell',
    scopeSheetId: document.sheets[1]!.id,
    area: { sheetId: document.sheets[1]!.id, row: 1, column: 1, rows: 1, columns: 1 },
  });
  // Built-in _xlnm.Print_Area is imported as pageSetup.printArea, and _xlnm._FilterDatabase is ignored cleanly.
  expect(document.sheets[0]!.pageSetup?.printArea).toEqual({ row: 1, column: 1, rows: 11, columns: 19 });
  expect(report.has('defined-names')).toBe(false);

  // Formula referencing imported defined name is natively evaluated rather than flagged external
  const a1 = cell(document.sheets[0]!, 1, 1);
  expect(a1?.requiresExternalCalculation).toBeUndefined();

  // Persisting to native package succeeds without document.names[*].isTable mismatch
  const saved = await saveNativePackage(document);
  expect(await loadNativePackage(saved)).toEqual(document);
});

it('saves every imported fixture as an equal native package for browser storage', async () => {
  for (const path of ['../fixtures/interchange/DesktopStyles.xlsx', '../fixtures/formats/Desktop1904.xlsx',
    '../fixtures/sales/showcase_data.xlsx']) {
    const { document } = await importXlsx(await fixture(path));
    const saved = await saveNativePackage(document);
    expect(await loadNativePackage(saved), path).toEqual(document);
  }
});

it('imports a cell at XFD1048576 and keeps a whole-sheet default column width empty', async () => {
  const sheet = worksheetXml('<row r="1048576"><c r="XFD1048576"><v>42</v></c></row>').replace(
    '<sheetData>',
    '<cols><col min="1" max="16384" width="8.43"/></cols><sheetData>');
  const { document, report } = await importXlsx(await simplePackage(sheet));
  expect(cell(document.sheets[0]!, 1_048_576, 16_384)?.content).toEqual({ kind: 'number', value: 42 });
  expect(document.sheets[0]!.columns).toEqual([]);
  expect(report.has('column-width')).toBe(false);
});

it('rejects encrypted, macro-enabled, out-of-bounds and malformed packages before adoption', async () => {
  const encrypted = new Blob([new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0])]);
  await expect(importXlsx(encrypted)).rejects.toThrow(/Encrypted\/password-protected or legacy Excel files/);

  await expect(importXlsx(await packageOf({
    '[Content_Types].xml': contentTypes,
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': relationships,
    'xl/worksheets/sheet1.xml': worksheetXml(''),
    'xl/vbaProject.bin': 'macro',
  }))).rejects.toThrow(/Macro-enabled Excel files are unsupported/);

  await expect(importXlsx(await simplePackage(worksheetXml('<row r="1048577"><c r="A1048577"><v>1</v></c></row>'))))
    .rejects.toThrow(/No document was adopted/);

  await expect(importXlsx(await simplePackage(worksheetXml('<row r="1"><c r="XFE1"><v>1</v></c></row>'))))
    .rejects.toThrow(/No document was adopted/);

  await expect(importXlsx(new Blob([new TextEncoder().encode('not a zip')])))
    .rejects.toThrow(/could not be read as a ZIP package/);

  await expect(importXlsx(await simplePackage(worksheetXml('<row r="1"><c r="A1"><f/></c></row>'))))
    .rejects.toThrow(/Formula text at Sheet1!A1 was empty/);

  await expect(importXlsx(await simplePackage(worksheetXml('').replace('<worksheet',
    '<!DOCTYPE worksheet [<!ENTITY inflated "repeated">]><worksheet'))))
    .rejects.toThrow(/document type declaration/);

  await expect(importXlsx(await simplePackage('<worksheet><sheetData>')))
    .rejects.toThrow(/not valid XML/);

  const mergedOutside = worksheetXml('<row r="1"><c r="A1"><v>1</v></c></row>').replace('</worksheet>',
    '<mergeCells count="1"><mergeCell ref="A1:B1048577"/></mergeCells></worksheet>');
  await expect(importXlsx(await simplePackage(mergedOutside)))
    .rejects.toThrow(/merged range outside supported workbook bounds/);
});

it('imports Excel Tables and worksheet/table-backed PivotTables cleanly and calculates structured references natively', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
    'xl/styles.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<numFmts count="1"><numFmt numFmtId="164" formatCode="$#,##0"/></numFmts>' +
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>' +
      '</styleSheet>',
    'xl/workbook.xml': workbookXml(
      '<sheet name="Dashboard" sheetId="1" r:id="rId1"/>' +
      '<sheet name="Orders" sheetId="2" r:id="rId2"/>' +
      '<sheet name="Pivot" sheetId="3" r:id="rId3"/>',
    ),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>' +
      '</Relationships>',
    'xl/worksheets/sheet1.xml': worksheetXml(
      '<row r="9"><c r="A9" t="inlineStr"><is><t>North</t></is></c><c r="B9"><f>SUMIFS(Orders[Revenue],Orders[Region],A9)</f><v>100</v></c></row>' +
      '<row r="10"><c r="A10" t="inlineStr"><is><t>South</t></is></c><c r="B10"><f>SUMIFS(Orders[Revenue],Orders[Region],A10)</f><v>200</v></c></row>' +
      '<row r="13"><c r="A13" t="inlineStr"><is><t>Total</t></is></c><c r="B13"><f>SUM(B9:B10)</f><v>300</v></c></row>',
    ),
    'xl/worksheets/sheet2.xml': worksheetXml(
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Region</t></is></c><c r="B1" t="inlineStr"><is><t>Category</t></is></c><c r="C1" t="inlineStr"><is><t>Units</t></is></c><c r="D1" t="inlineStr"><is><t>Unit Price</t></is></c><c r="E1" t="inlineStr"><is><t>Revenue</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>North</t></is></c><c r="B2" t="inlineStr"><is><t>Furniture</t></is></c><c r="C2"><v>2</v></c><c r="D2"><v>50</v></c><c r="E2"><f>Orders[[#This Row],[Units]]*Orders[[#This Row],[Unit Price]]</f><v>100</v></c><c r="F2"><f>Orders[[#This Row],[Units]]</f><v>2</v></c></row>' +
      '<row r="3"><c r="A3" t="inlineStr"><is><t>South</t></is></c><c r="B3" t="inlineStr"><is><t>Accessories</t></is></c><c r="C3"><v>4</v></c><c r="D3"><v>50</v></c><c r="E3"><f>Orders[[#This Row],[Units]]*Orders[[#This Row],[Unit Price]]</f><v>200</v></c></row>',
    ).replace('</worksheet>', '<tableParts count="1"><tablePart xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></tableParts></worksheet>'),
    'xl/worksheets/_rels/sheet2.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>' +
      '</Relationships>',
    'xl/tables/table1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Orders" displayName="Orders" ref="A1:E3" headerRowCount="1" totalsRowShown="0">' +
      '<autoFilter ref="A1:E3"/>' +
      '<tableColumns count="5"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Category"/><tableColumn id="3" name="Units"/><tableColumn id="4" name="Unit Price"/><tableColumn id="5" name="Revenue"/></tableColumns>' +
      '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>' +
      '</table>',
    'xl/worksheets/sheet3.xml': worksheetXml(
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Pivot Report</t></is></c></row>' +
      '<row r="4"><c r="A4" t="inlineStr"><is><t>Old Static Header</t></is></c></row>',
    ),
    'xl/worksheets/_rels/sheet3.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>' +
      '</Relationships>',
    'xl/pivotTables/pivotTable1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable1" cacheId="1" outline="1" outlineData="1">' +
      '<location ref="A4:D8" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>' +
      '<pivotFields count="5"><pivotField axis="axisCol" showAll="0"/><pivotField axis="axisRow" showAll="0"/><pivotField showAll="0"/><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>' +
      '<rowFields count="1"><field x="1"/></rowFields>' +
      '<colFields count="1"><field x="0"/></colFields>' +
      '<dataFields count="1"><dataField name="Sum of Revenue" fld="4" numFmtId="164"/></dataFields>' +
      '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0"/>' +
      '</pivotTableDefinition>',
    'xl/pivotTables/_rels/pivotTable1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>' +
      '</Relationships>',
    'xl/pivotCache/pivotCacheDefinition1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" recordCount="2">' +
      '<cacheSource type="worksheet"><worksheetSource name="Orders"/></cacheSource>' +
      '<cacheFields count="5">' +
      '<cacheField name="Region" numFmtId="0"><sharedItems count="2"><s v="North"/><s v="South"/></sharedItems></cacheField>' +
      '<cacheField name="Category" numFmtId="0"><sharedItems count="2"><s v="Accessories"/><s v="Furniture"/></sharedItems></cacheField>' +
      '<cacheField name="Units" numFmtId="0"><sharedItems/></cacheField>' +
      '<cacheField name="Unit Price" numFmtId="0"><sharedItems/></cacheField>' +
      '<cacheField name="Revenue" numFmtId="0"><sharedItems/></cacheField>' +
      '</cacheFields></pivotCacheDefinition>',
  });

  const { document, report } = await importXlsx(pkg);
  expect(report.has('tables')).toBe(false);
  expect(report.has('pivots')).toBe(false);

  // Orders table was imported with design and no external-calculation block on structured references.
  const ordersTable = document.names.find(n => n.name === 'Orders');
  expect(ordersTable?.isTable).toBe(true);
  expect(ordersTable?.area).toEqual({ sheetId: document.sheets[1]!.id, row: 1, column: 1, rows: 3, columns: 5 });
  expect(cell(document.sheets[0]!, 9, 2)?.requiresExternalCalculation).toBeUndefined();
  expect(cell(document.sheets[1]!, 2, 5)?.requiresExternalCalculation).toBeUndefined();
  expect(cell(document.sheets[1]!, 2, 5)?.content).toEqual({ kind: 'formula', source: '=[@Units]*[@[Unit Price]]' });
  expect(cell(document.sheets[1]!, 3, 5)?.content).toEqual({ kind: 'formula', source: '=[@Units]*[@[Unit Price]]' });
  expect(cell(document.sheets[1]!, 2, 6)?.content).toEqual({ kind: 'formula', source: '=Orders[@Units]' });

  // Native workbook recalculation computes structured refs & row 13 total without #NAME?.
  const recalc = runNativeGeneration(document, 'workbook');
  const dashId = document.sheets[0]!.id;
  expect(recalc.updates.find(u => u.target.sheetId === dashId && u.target.row === 9 && u.target.column === 2)?.cache)
    .toEqual({ kind: 'number', value: 100 });
  expect(recalc.updates.find(u => u.target.sheetId === dashId && u.target.row === 10 && u.target.column === 2)?.cache)
    .toEqual({ kind: 'number', value: 200 });
  expect(recalc.updates.find(u => u.target.sheetId === dashId && u.target.row === 13 && u.target.column === 2)?.cache)
    .toEqual({ kind: 'number', value: 300 });

  // Live PivotTable was materialized on Pivot sheet while preserving title cell A1.
  expect(document.pivots).toHaveLength(1);
  const pivot = document.pivots![0]!;
  expect(pivot.name).toBe('PivotTable1');
  expect(pivot.source).toEqual({ kind: 'table', tableId: ordersTable!.id });
  expect(pivot.reportLayout).toBe('compact');
  expect(pivot.values[0]?.numberFormat).toBe('$#,##0');
  const pivotSheet = document.sheets[2]!;
  expect(cell(pivotSheet, 1, 1)?.content).toEqual({ kind: 'text', value: 'Pivot Report' });
  expect(pivotSheet.cells.some(c => c.spillKind === 'pivot' && c.spillOwner === pivot.id)).toBe(true);

  const saved = await saveNativePackage(document);
  expect(await loadNativePackage(saved)).toEqual(document);
});

it('treats empty <v></v> or <v/> elements on formula and numeric cells as missing cache or blank while still rejecting non-numeric text', async () => {
  const pkg = await simplePackage(worksheetXml(
    '<row r="1"><c r="A1"><v>10</v></c><c r="A2"><v></v></c></row>' +
    '<row r="5"><c r="E5"><f>SUM(A1:A1)</f><v></v></c><c r="E6"><f>SUM(A1:A1)</f><v/></c></row>',
  ));
  const { document, report } = await importXlsx(pkg);
  const sheet = document.sheets[0]!;
  expect(cell(sheet, 1, 1)?.content).toEqual({ kind: 'number', value: 10 });
  expect(cell(sheet, 1, 2)).toBeUndefined();
  expect(cell(sheet, 5, 5)?.content).toEqual({ kind: 'formula', source: '=SUM(A1:A1)' });
  expect(cell(sheet, 5, 5)?.cache).toBeUndefined();
  expect(cell(sheet, 6, 5)?.content).toEqual({ kind: 'formula', source: '=SUM(A1:A1)' });
  expect(cell(sheet, 6, 5)?.cache).toBeUndefined();
  expect(report.has('missing-cache')).toBe(false);

  const badPkg = await simplePackage(worksheetXml('<row r="1"><c r="A1"><v>not-a-number</v></c></row>'));
  await expect(importXlsx(badPkg)).rejects.toThrow(/invalid numeric value\/cache/i);
});

const dynamicMetadataXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
  'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
  '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
  '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>' +
  '</metadata>';

const dynamicContentTypes = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
  '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
  '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
  '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>' +
  '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
  '</Types>';

const dynamicRelationships = '<?xml version="1.0" encoding="UTF-8"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
  '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' +
  '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>' +
  '</Relationships>';

it('imports supported Excel 365 dynamic array formulas (1x1 and multi-cell spills) without array-formula warnings and evaluates natively', async () => {
  const styles = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="$#,##0"/></numFmts>' +
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0"/></cellXfs>' +
    '</styleSheet>';
  const shared = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<si><t>North</t></si><si><t>South</t></si><si><t>East</t></si>' +
    '</sst>';
  const sheet = worksheetXml(
    '<row r="1">' +
      '<c r="A1" t="s"><v>0</v></c><c r="B1"><v>10</v></c>' +
      '<c r="D1" cm="1" t="str"><f t="array" ref="D1:E3">_xlfn.TAKE(_xlfn.SORTBY(_xlfn.HSTACK(A1:A3,B1:B3),B1:B3,-1),3)</f><v>South</v></c>' +
      '<c r="E1" s="1"><v>30</v></c>' +
      '<c r="G1" cm="1" t="str"><f t="array" ref="G1">INDEX(_xlfn.SORTBY(A1:A3,B1:B3,-1),1)</f><v>South</v></c>' +
    '</row>' +
    '<row r="2">' +
      '<c r="A2" t="s"><v>1</v></c><c r="B2"><v>30</v></c>' +
      '<c r="D2" t="s"><v>2</v></c><c r="E2" s="1"><v>20</v></c>' +
    '</row>' +
    '<row r="3">' +
      '<c r="A3" t="s"><v>2</v></c><c r="B3"><v>20</v></c>' +
      '<c r="D3" t="e"><v>#N/A</v></c>' + // intentionally test error cache + omitted E3 cell
    '</row>',
  );
  const pkg = await packageOf({
    '[Content_Types].xml': dynamicContentTypes,
    'xl/workbook.xml': workbookXml('<sheet name="Dashboard" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': dynamicRelationships,
    'xl/styles.xml': styles,
    'xl/sharedStrings.xml': shared,
    'xl/metadata.xml': dynamicMetadataXml,
    'xl/worksheets/sheet1.xml': sheet,
  });

  const { document, report } = await importXlsx(pkg);
  expect(report.has('array-formula')).toBe(false);
  expect(report.has('unsupported-formulas')).toBe(false);
  expect(report.has('constant-error')).toBe(false);

  const dash = document.sheets[0]!;
  const g1 = cell(dash, 1, 7)!;
  expect(g1.content).toEqual({ kind: 'formula', source: '=INDEX(SORTBY(A1:A3,B1:B3,-1),1)' });
  expect(g1.requiresExternalCalculation).toBeUndefined();
  expect(g1.spillExtent).toBeUndefined();

  const d1 = cell(dash, 1, 4)!;
  expect(d1.requiresExternalCalculation).toBeUndefined();
  expect(d1.spillExtent).toEqual({ rows: 3, columns: 2 });

  const e1 = cell(dash, 1, 5)!;
  expect(e1.content).toEqual({ kind: 'blank' });
  expect(e1.spillOwner).toBe(d1.id);
  expect(e1.spillKind).toBe('formula');
  expect(e1.cache).toEqual({ kind: 'number', value: 30 });
  expect(e1.style?.numberFormat).toBe('$#,##0');

  const d3 = cell(dash, 3, 4)!;
  expect(d3.content).toEqual({ kind: 'blank' });
  expect(d3.spillOwner).toBe(d1.id);
  expect(d3.spillKind).toBe('formula');
  expect(d3.cache).toEqual({ kind: 'error', value: '#N/A' });

  // Omitted E3 inside ref="D1:E3" is materialized so spillExtent invariant holds.
  const e3 = cell(dash, 3, 5)!;
  expect(e3.content).toEqual({ kind: 'blank' });
  expect(e3.spillOwner).toBe(d1.id);
  expect(e3.spillKind).toBe('formula');

  // Native recalculation succeeds without #SPILL! and reflects live cell changes.
  const recalc1 = runNativeGeneration(document, 'workbook');
  expect(recalc1.updates.find(u => u.target.row === 1 && u.target.column === 7)?.cache)
    .toEqual({ kind: 'text', value: 'South' });
  const d1Update = recalc1.updates.find(u => u.target.row === 1 && u.target.column === 4);
  expect(d1Update?.cache).toEqual({ kind: 'text', value: 'South' });
  expect(d1Update?.spill?.rows).toBe(3);
  expect(d1Update?.spill?.columns).toBe(2);

  // Mutating B1 to 99 updates G1 to North on recalculation.
  const updatedDoc = {
    ...document,
    sheets: [{
      ...dash,
      cells: dash.cells.map(c => (c.row === 1 && c.column === 2 ? { ...c, content: { kind: 'number' as const, value: 99 } } : c)),
    }],
  };
  const recalc2 = runNativeGeneration(updatedDoc, 'workbook');
  expect(recalc2.updates.find(u => u.target.row === 1 && u.target.column === 7)?.cache)
    .toEqual({ kind: 'text', value: 'North' });
});

it('keeps unsupported dynamic arrays external and imports supported legacy CSE array formulas', async () => {
  const pkgUnsupportedDynamic = await packageOf({
    '[Content_Types].xml': dynamicContentTypes,
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': dynamicRelationships,
    'xl/metadata.xml': dynamicMetadataXml,
    'xl/worksheets/sheet1.xml': worksheetXml(
      '<row r="1"><c r="A1" cm="1" t="str"><f t="array" ref="A1:A2">_xlfn.WEBSERVICE("https://example.com")</f><v>x</v></c></row>' +
      '<row r="2"><c r="A2" t="str"><v>y</v></c></row>',
    ),
  });
  const unsupportedRes = await importXlsx(pkgUnsupportedDynamic);
  expect(unsupportedRes.report.has('array-formula')).toBe(false);
  expect(unsupportedRes.report.has('unsupported-formulas')).toBe(true);
  const a1Unsupported = cell(unsupportedRes.document.sheets[0]!, 1, 1)!;
  expect(a1Unsupported.requiresExternalCalculation).toBe(true);
  expect(a1Unsupported.spillExtent).toBeUndefined();
  const a2Static = cell(unsupportedRes.document.sheets[0]!, 2, 1)!;
  expect(a2Static.content).toEqual({ kind: 'text', value: 'y' });
  expect(a2Static.spillOwner).toBeUndefined();

  // Valid legacy CSE array formula (no cm / XLDAPR metadata) imports natively without array-formula warnings.
  const pkgLegacyCse = await simplePackage(worksheetXml(
    '<row r="1"><c r="A1"><f t="array" ref="A1:A2">SUM(B1:B2*C1:C2)</f><v>5</v></c></row>',
  ));
  const cseRes = await importXlsx(pkgLegacyCse);
  expect(cseRes.report.has('array-formula')).toBe(false);
  expect(cseRes.report.has('unsupported-formulas')).toBe(false);
  const cseAnchor = cell(cseRes.document.sheets[0]!, 1, 1)!;
  expect(cseAnchor.requiresExternalCalculation).toBeUndefined();
  expect(cseAnchor.content).toEqual({
    kind: 'formula',
    source: '=SUM(B1:B2*C1:C2)',
    arrayExtent: { rows: 2, columns: 1 },
  });
  expect(cseAnchor.spillExtent).toEqual({ rows: 2, columns: 1 });
  expect(cell(cseRes.document.sheets[0]!, 2, 1)?.spillOwner).toBe(cseAnchor.id);
});

it('imports workbook theme/indexed colors and Excel 14.5pt defaultRowHeight without theme-font or default-dimensions warnings', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>' +
      '</Relationships>',
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/theme/theme1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Brand">' +
      '<a:themeElements><a:clrScheme name="Brand">' +
      '<a:dk1><a:srgbClr val="000000"/></a:dk1>' +
      '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
      '<a:dk2><a:srgbClr val="1F2937"/></a:dk2>' +
      '<a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>' +
      '<a:accent1><a:srgbClr val="2563EB"/></a:accent1>' +
      '<a:accent2><a:srgbClr val="EA580C"/></a:accent2>' +
      '<a:accent3><a:srgbClr val="64748B"/></a:accent3>' +
      '<a:accent4><a:srgbClr val="EAB308"/></a:accent4>' +
      '<a:accent5><a:srgbClr val="06B6D4"/></a:accent5>' +
      '<a:accent6><a:srgbClr val="16A34A"/></a:accent6>' +
      '<a:hlink><a:srgbClr val="1D4ED8"/></a:hlink>' +
      '<a:folHlink><a:srgbClr val="7E22CE"/></a:folHlink>' +
      '</a:clrScheme></a:themeElements></a:theme>',
    'xl/styles.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="3">' +
      '<font><color theme="1"/></font>' +
      '<font><color indexed="81"/></font>' +
      '<font><color theme="4" tint="0.25"/></font>' +
      '</fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border/></borders>' +
      '<cellXfs count="3">' +
      '<xf fontId="0" fillId="0" borderId="0"/>' +
      '<xf fontId="1" fillId="0" borderId="0"/>' +
      '<xf fontId="2" fillId="0" borderId="0"/>' +
      '</cellXfs>' +
      '</styleSheet>',
    'xl/worksheets/sheet1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetFormatPr defaultRowHeight="14.5"/>' +
      '<sheetData><row r="1">' +
      '<c r="A1" s="0"><v>1</v></c>' +
      '<c r="B1" s="1"><v>2</v></c>' +
      '<c r="C1" s="2"><v>3</v></c>' +
      '</row></sheetData></worksheet>',
  });

  const { document, report } = await importXlsx(pkg);
  expect(report.has('theme-font')).toBe(false);
  expect(report.has('default-dimensions')).toBe(false);
  expect(report.issues).toEqual([]);

  const sheet = document.sheets[0]!;
  expect(sheet.defaultRowHeight).toBeCloseTo(14.5 / 0.75, 10);
  expect(sheet.defaultColumnWidth).toBe(64);
  expect(cell(sheet, 1, 1)?.style?.textRgb).toBeUndefined();
  expect(cell(sheet, 1, 2)?.style?.textRgb).toBeUndefined();
  expect(cell(sheet, 1, 3)?.style?.textRgb).toBe('5C8AF0');
});

it('retains custom sheet defaultRowHeight and defaultColWidth across .xlsx and .exlt v1 round-trips', async () => {
  const pkg = await simplePackage(
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<sheetFormatPr defaultRowHeight="30" customHeight="1" defaultColWidth="18"/>' +
    '<sheetData>' +
    '<row r="1"><c r="A1"><v>10</v></c></row>' +
    '<row r="2" ht="15" customHeight="1"><c r="A2"><v>20</v></c></row>' +
    '</sheetData></worksheet>',
  );

  const imported = await importXlsx(pkg);
  expect(imported.report.has('default-dimensions')).toBe(false);
  const sheet = imported.document.sheets[0]!;
  expect(sheet.defaultRowHeight).toBe(40);
  expect(sheet.defaultColumnWidth).toBe(131);
  // Row 2 explicitly overrides the sheet's 30pt default height back to 15pt (20px).
  expect(sheet.rows).toEqual([{ index: 2, size: 20, hidden: false }]);

  const nativeSaved = await saveNativePackage(imported.document);
  expect(await loadNativePackage(nativeSaved)).toEqual(imported.document);

  const exported = await writeXlsx(imported.document);
  const reimported = await importXlsx(exported.blob);
  expect(reimported.report.has('default-dimensions')).toBe(false);
  expect(reimported.document.sheets[0]!.defaultRowHeight).toBe(40);
  expect(reimported.document.sheets[0]!.defaultColumnWidth).toBe(131);
  expect(reimported.document.sheets[0]!.rows).toEqual([{ index: 2, size: 20, hidden: false }]);
});

it('ignores Excel internal _xlnm._FilterDatabase defined name without warning when importing AutoFilter', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': contentTypes,
    'xl/workbook.xml': workbookXml(
      '<sheet name="Data" sheetId="1" r:id="rId1"/>',
      '<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$F$11</definedName></definedNames>',
    ),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
    'xl/worksheets/sheet1.xml': worksheetXml('<row r="1"><c r="A1"><v>1</v></c></row>')
      .replace('</worksheet>', '<autoFilter ref="A1:F11"/></worksheet>'),
  });
  const imported = await importXlsx(pkg);
  expect(imported.report.has('defined-names')).toBe(false);
  expect(imported.document.sheets[0]!.filter).toEqual({ row: 1, column: 1, rows: 11, columns: 6, criteria: [] });
});

it('accepts fractional defaultRowHeight and defaultColWidth values across import, validation, and .exlt v1 round-trips', async () => {
  const pkg = await simplePackage(
    '<?xml version="1.0" encoding="UTF-8"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<sheetFormatPr defaultColWidth="11.53515625" defaultRowHeight="12.8" zeroHeight="false" outlineLevelRow="0" outlineLevelCol="0"/>' +
    '<sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>' +
    '</worksheet>',
  );

  const imported = await importXlsx(pkg);
  expect(imported.report.has('default-dimensions')).toBe(false);
  expect(imported.report.has('dimension-limits')).toBe(false);
  const sheet = imported.document.sheets[0]!;
  expect(sheet.defaultRowHeight).toBeCloseTo(12.8 / 0.75, 10);
  expect(sheet.defaultColumnWidth).toBeCloseTo(11.53515625 * 7 + 5, 10);

  const nativeSaved = await saveNativePackage(imported.document);
  expect(await loadNativePackage(nativeSaved)).toEqual(imported.document);
});

it('round-trips AutoFilter checklists, custom predicates, top10, averages, color filters, and sort state cleanly', async () => {
  const doc = {
    id: 'af-book',
    formatVersion: 1 as const,
    dateSystem: '1900' as const,
    sheets: [{
      id: 'af-sheet',
      name: 'FilterData',
      cells: [
        { id: 'c1', row: 1, column: 1, content: { kind: 'text' as const, value: 'Dept' } },
        { id: 'c2', row: 1, column: 2, content: { kind: 'text' as const, value: 'Amount' } },
        { id: 'c3', row: 1, column: 3, content: { kind: 'text' as const, value: 'Rank' } },
        { id: 'c4', row: 1, column: 4, content: { kind: 'text' as const, value: 'AvgFlag' } },
        { id: 'c5', row: 1, column: 5, content: { kind: 'text' as const, value: 'Tag' } },
        { id: 'c6', row: 2, column: 1, content: { kind: 'text' as const, value: 'Ops' } },
        { id: 'c7', row: 2, column: 2, content: { kind: 'number' as const, value: 50 }, style: { fillRgb: 'FFCC00' } },
        { id: 'c8', row: 2, column: 3, content: { kind: 'number' as const, value: 100 } },
        { id: 'c9', row: 2, column: 4, content: { kind: 'number' as const, value: 40 } },
        { id: 'c10', row: 2, column: 5, content: { kind: 'text' as const, value: 'keep' }, style: { fillRgb: '2266AA' } },
      ],
      rows: [],
      columns: [],
      merges: [],
      frozenPanes: { rows: 0, columns: 0 },
      filter: {
        row: 1,
        column: 1,
        rows: 5,
        columns: 5,
        sort: { column: 2, ascending: false },
        criteria: [
          { column: 1, allowed: ['Ops', ''] },
          { column: 2, condition: { kind: 'custom' as const, logic: 'and' as const, first: { op: 'gte' as const, value: 10 }, second: { op: 'lte' as const, value: 90 } } },
          { column: 3, condition: { kind: 'top10' as const, top: true, percent: true, count: 25 } },
          { column: 4, condition: { kind: 'average' as const, above: true } },
          { column: 5, condition: { kind: 'color' as const, target: 'fill' as const, rgb: '2266AA' } },
        ],
      },
    }],
    names: [],
  };

  const exported = await writeXlsx(doc);
  expect(exported.report.has('filter-freeze')).toBe(false);

  const imported = await importXlsx(exported.blob);
  expect(imported.report.has('filter-freeze')).toBe(false);
  expect(imported.document.sheets[0]!.filter).toEqual({
    row: 1,
    column: 1,
    rows: 5,
    columns: 5,
    sort: { column: 2, ascending: false },
    sortLevels: [{ column: 2, on: 'values', ascending: false }],
    criteria: [
      { column: 1, allowed: ['', 'Ops'] },
      { column: 2, condition: { kind: 'custom', logic: 'and', first: { op: 'gte', value: '10' }, second: { op: 'lte', value: '90' } } },
      { column: 3, condition: { kind: 'top10', top: true, percent: true, count: 25 } },
      { column: 4, condition: { kind: 'average', above: true } },
      { column: 5, condition: { kind: 'color', target: 'fill', rgb: '2266AA' } },
    ],
  });
});

it('imports OOXML Excel Table sibling <sortState> and standalone worksheet <sortState> without warnings', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' +
      '</Types>',
    'xl/workbook.xml': workbookXml(
      '<sheet name="TableSort" sheetId="1" r:id="rId1"/>' +
      '<sheet name="RangeSort" sheetId="2" r:id="rId2"/>',
    ),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
      '</Relationships>',
    'xl/worksheets/sheet1.xml': worksheetXml(
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Region</t></is></c><c r="B1" t="inlineStr"><is><t>Units</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>East</t></is></c><c r="B2"><v>50</v></c></row>' +
      '<row r="3"><c r="A3" t="inlineStr"><is><t>East</t></is></c><c r="B3"><v>20</v></c></row>' +
      '<row r="4"><c r="A4" t="inlineStr"><is><t>West</t></is></c><c r="B4"><v>10</v></c></row>',
    )
      .replace('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
      .replace('</worksheet>', '<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>'),
    'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>' +
      '</Relationships>',
    'xl/tables/table1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A1:B4">' +
      '<autoFilter ref="A1:B4"/>' +
      '<sortState ref="A2:B4"><sortCondition ref="A2:A4"/><sortCondition ref="B2:B4" descending="1"/></sortState>' +
      '<tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Units"/></tableColumns>' +
      '</table>',
    'xl/worksheets/sheet2.xml': worksheetXml(
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Code</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>B</t></is></c></row>' +
      '<row r="3"><c r="A3" t="inlineStr"><is><t>A</t></is></c></row>',
    ).replace('</worksheet>', '<sortState ref="A2:A3"><sortCondition ref="A2:A3" descending="1"/></sortState></worksheet>'),
  });

  const { document, report } = await importXlsx(pkg);
  expect(report.has('filter-freeze')).toBe(false);
  expect(document.sheets[0]!.filter?.sort).toEqual({ column: 1, ascending: true });
  expect(document.sheets[0]!.filter?.sortLevels).toEqual([
    { column: 1, on: 'values', ascending: true },
    { column: 2, on: 'values', ascending: false },
  ]);
  expect(document.sheets[1]!.sortState).toEqual({
    range: { row: 2, column: 1, rows: 2, columns: 1 },
    header: false,
    caseSensitive: false,
    levels: [{ column: 1, on: 'values', ascending: false }],
  });
});

it('imports default Excel table names like Table2 without emitting a tables omission warning', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '</Types>',
    'xl/workbook.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>',
    'xl/worksheets/sheet1.xml': worksheetXml(
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Region</t></is></c><c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>East</t></is></c><c r="B2"><v>10</v></c></row>',
    )
      .replace('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
      .replace('</worksheet>', '<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>'),
    'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>' +
      '</Relationships>',
    'xl/tables/table1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="2" name="Table2" displayName="Table2" ref="A1:B2">' +
      '<autoFilter ref="A1:B2"/>' +
      '<tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Amount"/></tableColumns>' +
      '</table>',
  });

  const { document, report } = await importXlsx(pkg);
  expect(report.has('tables')).toBe(false);
  expect(document.names).toEqual([
    expect.objectContaining({ name: 'Table2', isTable: true }),
  ]);
});

it('preserves standard Excel default grid size (20px × 64px) when <sheetFormatPr> omits defaults and round-trips it', async () => {
  const pkg = await simplePackage(
    worksheetXml('<row r="1"><c r="A1"><v>1</v></c></row>'),
  );

  const imported = await importXlsx(pkg);
  expect(imported.report.has('default-dimensions')).toBe(false);
  expect(imported.document.sheets[0]!.defaultRowHeight).toBe(20);
  expect(imported.document.sheets[0]!.defaultColumnWidth).toBe(64);

  const exported = await writeXlsx(imported.document);
  const parts = await readProbeParts(exported.blob);
  const sheetXml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml')!);
  expect(sheetXml).toContain('defaultRowHeight="15"');
  expect(sheetXml).not.toContain('customHeight="1"');
  expect(sheetXml).not.toContain('defaultColWidth=');

  const reimported = await importXlsx(exported.blob);
  expect(reimported.document.sheets[0]!.defaultRowHeight).toBe(20);
  expect(reimported.document.sheets[0]!.defaultColumnWidth).toBeCloseTo(64, 5);
});

it('exports native ExcelLightWeb default grid size (96px × 26px) and restores it on re-import', async () => {
  let n = 0;
  const makeId = () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
  const nativeDoc = newWorkbook(makeId);

  const exported = await writeXlsx(nativeDoc);
  const parts = await readProbeParts(exported.blob);
  const sheetXml = new TextDecoder().decode(parts.get('xl/worksheets/sheet1.xml')!);
  expect(sheetXml).toContain('defaultRowHeight="19.5"');
  expect(sheetXml).toContain('customHeight="1"');
  expect(sheetXml).toContain('defaultColWidth="13"');

  const reimported = await importXlsx(exported.blob);
  expect(reimported.document.sheets[0]!.defaultRowHeight).toBe(26);
  expect(reimported.document.sheets[0]!.defaultColumnWidth).toBe(96);
});

it('round-trips a shape on a native ExcelLightWeb sheet (96px × 26px) with matching anchor and pixel size', async () => {
  let n = 0;
  const makeId = () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
  const base = newWorkbook(makeId);
  const sheetId = base.sheets[0]!.id;
  const session = new WorkbookSession(base, { makeId });
  session.execute(insertShape(session.capture(), {
    preset: 'star5',
    placement: {
      sheetId,
      row: 4,
      column: 5,
      offsetX: 12,
      offsetY: 8,
      width: 240,
      height: 156,
      mode: 'moveAndSize',
    },
  }, makeId));

  const exported = await writeXlsx(session.active);
  const reimported = await importXlsx(exported.blob);
  const reSheet = reimported.document.sheets[0]!;
  expect(reSheet.defaultRowHeight).toBe(26);
  expect(reSheet.defaultColumnWidth).toBe(96);
  expect(reimported.document.drawings).toHaveLength(1);
  const rePlacement = reimported.document.drawings![0]!.placement;
  expect(rePlacement.row).toBe(4);
  expect(rePlacement.column).toBe(5);
  expect(rePlacement.offsetX).toBeCloseTo(12, 0);
  expect(rePlacement.offsetY).toBeCloseTo(8, 0);
  expect(rePlacement.width).toBeCloseTo(240, 0);
  expect(rePlacement.height).toBeCloseTo(156, 0);
});

it('resolves valid ../customXml relationships from workbook.xml.rels while rejecting ZIP-root traversal', async () => {
  const validParts = {
    '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>',
    '_rels/.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>',
    'xl/workbook.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>' +
      '</Relationships>',
    'xl/worksheets/sheet1.xml': worksheetXml('<row r="1"><c r="A1"><v>42</v></c></row>'),
    'customXml/item1.xml': '<?xml version="1.0" encoding="UTF-8"?><item/>',
  };
  const imported = await importXlsx(await packageOf(validParts));
  expect(imported.document.sheets[0]!.cells[0]?.content).toEqual({ kind: 'number', value: 42 });

  const traversalParts = {
    ...validParts,
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../../escape.xml"/>' +
      '</Relationships>',
  };
  await expect(importXlsx(await packageOf(traversalParts))).rejects.toThrow('XLSX sheet target is not allowed.');
});

it('differentiates malformed formulas from valid-but-unsupported Excel formulas on import and recalculation', async () => {
  const malformedSource = 'XLOOKUP(C2, Products!$A$2:$A$61, Products!$D$2:$D$61) — no column counting, exact match by default';
  const malformedSheet = worksheetXml(
    '<row r="1">' +
    '<c r="A1"><f>1+2</f><v>3</v></c>' +
    `<c r="B1"><f>${malformedSource}</f><v /></c>` +
    '</row>',
  );
  const malformedImport = await importXlsx(await simplePackage(malformedSheet));
  expect(malformedImport.report.has('unsupported-formulas')).toBe(false);
  expect(malformedImport.report.has('malformed-formulas')).toBe(false);
  expect(malformedImport.report.issues).toEqual([]);
  const malformedCell = cell(malformedImport.document.sheets[0]!, 1, 2)!;
  expect(malformedCell.requiresExternalCalculation).toBeUndefined();
  expect(malformedCell.content).toEqual({ kind: 'formula', source: '=' + malformedSource });
  expect(malformedCell.cache).toEqual({ kind: 'error', value: '#NAME?' });

  const recalculated = runNativeGeneration(malformedImport.document, 'workbook');
  expect(recalculated.updates.find(u => u.target.row === 1 && u.target.column === 2)?.cache)
    .toEqual({ kind: 'error', value: '#NAME?' });

  const unsupportedSheet = worksheetXml(
    '<row r="1">' +
    '<c r="A1"><f>[1]Sheet1!A1</f><v>99</v></c>' +
    '<c r="B1"><f>SUM(A1.:.A10)</f><v>10</v></c>' +
    '<c r="C1"><f>UNKNOWN_FN(1)</f><v>7</v></c>' +
    '<c r="D1"><f>Sheet1:Sheet2!A1</f><v>5</v></c>' +
    '</row>',
  );
  const unsupportedImport = await importXlsx(await simplePackage(unsupportedSheet));
  expect(unsupportedImport.report.has('unsupported-formulas')).toBe(true);
  expect(unsupportedImport.report.has('malformed-formulas')).toBe(false);
  const unsupportedTarget = unsupportedImport.document.sheets[0]!;
  expect(cell(unsupportedTarget, 1, 1)?.requiresExternalCalculation).toBe(true);
  expect(cell(unsupportedTarget, 1, 1)?.cache).toEqual({ kind: 'number', value: 99 });
  expect(cell(unsupportedTarget, 1, 2)?.requiresExternalCalculation).toBe(true);
  expect(cell(unsupportedTarget, 1, 2)?.cache).toEqual({ kind: 'number', value: 10 });
  expect(cell(unsupportedTarget, 1, 3)?.requiresExternalCalculation).toBe(true);
  expect(cell(unsupportedTarget, 1, 3)?.cache).toEqual({ kind: 'number', value: 7 });
  expect(cell(unsupportedTarget, 1, 4)?.requiresExternalCalculation).toBe(true);
  expect(cell(unsupportedTarget, 1, 4)?.cache).toEqual({ kind: 'number', value: 5 });
});

it('preserves explicit Normal row and cell overrides over styled columns when fontId=0 has literal FF000000', async () => {
  const stylesXml = '<?xml version="1.0" encoding="utf-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2">' +
    '<font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font>' +
    '<font><b/><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/></font>' +
    '</fonts>' +
    '<fills count="3">' +
    '<fill><patternFill patternType="none"/></fill>' +
    '<fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor rgb="FF00FFFF"/></patternFill></fill>' +
    '</fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
    '</cellXfs>' +
    '</styleSheet>';
  const sheetXml = '<?xml version="1.0" encoding="utf-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<cols>' +
    '<col min="1" max="3" width="9.140625" style="1" customWidth="1"/>' +
    '<col min="4" max="6" width="5.710625" style="0" customWidth="1"/>' +
    '<col min="7" max="10" width="9.140625" style="1" customWidth="1"/>' +
    '</cols>' +
    '<sheetData>' +
    '<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>Test</t></is></c><c r="B1" s="1" t="inlineStr"><is><t>Case</t></is></c></row>' +
    '<row r="2"><c r="A2" s="0" t="inlineStr"><is><t>Default</t></is></c></row>' +
    '<row r="4" ht="20" customHeight="1" s="0" customFormat="1"/>' +
    '<row r="5" ht="20" customHeight="1" s="0" customFormat="1"/>' +
    '<row r="6" ht="20" customHeight="1" s="0" customFormat="1"/>' +
    '</sheetData>' +
    '</worksheet>';
  const rels = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';
  const types = contentTypes.replace('</Types>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  const { document } = await importXlsx(await packageOf({
    '[Content_Types].xml': types,
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': rels,
    'xl/styles.xml': stylesXml,
    'xl/worksheets/sheet1.xml': sheetXml,
  }));
  const imported = document.sheets[0]!;
  expect(cell(imported, 2, 1)?.style).toEqual({});
  expect(resolvedCellStyle(imported, { row: 2, column: 1 }, cell(imported, 2, 1))).toEqual({});
  for (const r of [4, 5, 6]) {
    expect(imported.rows.find(entry => entry.index === r)?.style).toEqual({});
    expect(resolvedCellStyle(imported, { row: r, column: 1 })).toEqual({});
    expect(resolvedCellStyle(imported, { row: r, column: 7 })).toEqual({});
  }
  for (const c of [1, 2, 3, 7, 8, 9, 10]) {
    expect(imported.columns.find(entry => entry.index === c)?.style).toMatchObject({
      fillRgb: '00FFFF',
      textRgb: 'FF0000',
    });
  }
  const saved = await saveNativePackage(document);
  expect(await loadNativePackage(saved)).toEqual(document);
});

it('auto-sizes rows without explicit ht for larger rich-text/cell fonts and multi-line text while preserving explicit ht', async () => {
  const stylesXml = '<?xml version="1.0" encoding="utf-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="3">' +
    '<font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font>' +
    '<font><sz val="25"/><color rgb="FF000000"/><name val="Calibri"/></font>' +
    '<font><sz val="15"/><color rgb="FF000000"/><name val="Calibri"/></font>' +
    '</fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="3">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '</cellXfs>' +
    '</styleSheet>';
  const sharedStringsXml = '<?xml version="1.0" encoding="utf-8"?>' +
    '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<si><r><rPr><sz val="11"/><color rgb="FF0000FF"/><rFont val="Calibri"/></rPr><t>Small</t></r></si>' +
    '<si><r><rPr><sz val="25"/><color rgb="FF000000"/><rFont val="Arial"/></rPr><t>Major scheme</t></r></si>' +
    '<si><t>Line 1\nLine 2</t></si>' +
    '</sst>';
  const sheetXml = '<?xml version="1.0" encoding="utf-8" standalone="yes"?>' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<sheetFormatPr defaultRowHeight="15"/>' +
    '<sheetData>' +
    '<row r="1"><c r="A1" s="0" t="s"><v>0</v></c></row>' +
    '<row r="6"><c r="A6" s="1" t="s"><v>1</v></c></row>' +
    '<row r="7" ht="20" customHeight="1"><c r="A7" s="1" t="s"><v>1</v></c></row>' +
    '<row r="8"><c r="A8" s="0" t="s"><v>2</v></c></row>' +
    '<row r="9"><c r="A9" s="2" t="s"><v>0</v></c></row>' +
    '</sheetData>' +
    '</worksheet>';
  const rels = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>' +
    '</Relationships>';
  const types = contentTypes.replace('</Types>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>');
  const { document } = await importXlsx(await packageOf({
    '[Content_Types].xml': types,
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': rels,
    'xl/styles.xml': stylesXml,
    'xl/sharedStrings.xml': sharedStringsXml,
    'xl/worksheets/sheet1.xml': sheetXml,
  }));
  const imported = document.sheets[0]!;
  expect(imported.rows.find(r => r.index === 1)).toBeUndefined();
  expect(imported.rows.find(r => r.index === 6)?.size).toBe(44);
  expect(imported.rows.find(r => r.index === 7)?.size).toBeCloseTo(20 / 0.75, 5);
  expect(imported.rows.find(r => r.index === 8)?.size).toBeGreaterThan(26);
  expect(imported.rows.find(r => r.index === 9)?.size).toBe(26);

  const saved = await saveNativePackage(document);
  expect(await loadNativePackage(saved)).toEqual(document);
  const exported = await writeXlsx(document);
  const reimported = await importXlsx(exported.blob);
  expect(reimported.document.sheets[0]!.rows.find(r => r.index === 6)?.size).toBe(44);
  expect(reimported.document.sheets[0]!.rows.find(r => r.index === 9)?.size).toBe(26);
});

it('imports workbook default font from fontId=0 (defaulting to Calibri) and round-trips through native and XLSX', async () => {
  const stylesXml = '<?xml version="1.0" encoding="utf-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2">' +
    '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>' +
    '<font><sz val="11"/><color theme="1"/><name val="Stencil"/></font>' +
    '</fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '</cellXfs>' +
    '</styleSheet>';
  const sheetXml = worksheetXml('<row r="1"><c r="A1" s="0" t="inlineStr"><is><t>Default</t></is></c>' +
    '<c r="B1" s="1" t="inlineStr"><is><t>Stencil</t></is></c></row>');
  const rels = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>';
  const types = contentTypes.replace('</Types>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  const { document } = await importXlsx(await packageOf({
    '[Content_Types].xml': types,
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': rels,
    'xl/styles.xml': stylesXml,
    'xl/worksheets/sheet1.xml': sheetXml,
  }));
  expect(document.defaultFontFamily).toBe('Calibri');
  expect(document.defaultFontSize).toBe(11);
  expect(cell(document.sheets[0]!, 1, 2)?.style?.fontFamily).toBe('Stencil');

  const saved = await saveNativePackage(document);
  expect(await loadNativePackage(saved)).toEqual(document);
  const exported = await writeXlsx(document);
  const reimported = await importXlsx(exported.blob);
  expect(reimported.document.defaultFontFamily).toBe('Calibri');
  expect(reimported.document.defaultFontSize).toBe(11);
  expect(cell(reimported.document.sheets[0]!, 1, 2)?.style?.fontFamily).toBe('Stencil');

  const noStyles = await importXlsx(await simplePackage(worksheetXml('<row r="1"><c r="A1"><v>1</v></c></row>')));
  expect(noStyles.document.defaultFontFamily).toBe('Calibri');
  expect(noStyles.document.defaultFontSize).toBe(11);
});

it('imports unparenthesized multi-area union defined names without warning, evaluates them, resolves areas, and round-trips', async () => {
  const sheetXml = worksheetXml(
    '<row r="1"><c r="A1" t="inlineStr"><is><t>H1</t></is></c>' +
    '<c r="C1" t="inlineStr"><is><t>H2</t></is></c>' +
    '<c r="D1" t="inlineStr"><is><t>H3</t></is></c></row>' +
    '<row r="7"><c r="A7" t="inlineStr"><is><t>H4</t></is></c>' +
    '<c r="B7" t="inlineStr"><is><t>H5</t></is></c></row>' +
    '<row r="10"><c r="A10"><f>AREAS(Titles)</f></c><c r="B10"><f>COUNTA(Titles)</f></c></row>',
  );
  const definedNamesXml = '<definedNames>' +
    '<definedName name="Titles">\'Sheet1\'!$A$1:$A$1,\'Sheet1\'!$C$1:$H$1,\'Sheet1\'!$A$7:$D$7</definedName>' +
    '<definedName name="CrossSheet">\'Sheet1\'!$A$1,\'Sheet2\'!$A$1</definedName>' +
    '<definedName name="CalcConst">1+2</definedName>' +
    '</definedNames>';
  const wbXml = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<workbookPr/><sheets>' +
    '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>' +
    '<sheet name="Sheet2" sheetId="2" r:id="rId2"/>' +
    '</sheets>' + definedNamesXml + '</workbook>';
  const rels = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
    '</Relationships>';
  const types = contentTypes.replace('</Types>',
    '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');

  const { document, report } = await importXlsx(await packageOf({
    '[Content_Types].xml': types,
    'xl/workbook.xml': wbXml,
    'xl/_rels/workbook.xml.rels': rels,
    'xl/worksheets/sheet1.xml': sheetXml,
    'xl/worksheets/sheet2.xml': worksheetXml('<row r="1"><c r="A1"><v>9</v></c></row>'),
  }));

  expect(report.has('defined-names')).toBe(false);
  const sheet1 = document.sheets[0]!;
  const titles = document.names.find(n => n.name === 'Titles');
  expect(titles?.formula).toBe("=('Sheet1'!$A$1:$A$1,'Sheet1'!$C$1:$H$1,'Sheet1'!$A$7:$D$7)");
  expect(resolveWorkbookNameAreas(document, 'Titles', sheet1.id)).toEqual({
    sheetId: sheet1.id,
    areas: [
      { row: 1, column: 1, rows: 1, columns: 1 },
      { row: 1, column: 3, rows: 1, columns: 6 },
      { row: 7, column: 1, rows: 1, columns: 4 },
    ],
  });
  expect(resolveWorkbookNameAreas(document, 'CrossSheet', sheet1.id)).toBeUndefined();
  expect(resolveWorkbookNameAreas(document, 'CalcConst', sheet1.id)).toBeUndefined();
  expect(parseRefersToAreas(document, "='Sheet1'!$A$1:$A$1,'Sheet1'!$C$1:$H$1,'Sheet1'!$A$7:$D$7", sheet1.id)).toEqual([
    { sheetId: sheet1.id, extent: { row: 1, column: 1, rows: 1, columns: 1 } },
    { sheetId: sheet1.id, extent: { row: 1, column: 3, rows: 1, columns: 6 } },
    { sheetId: sheet1.id, extent: { row: 7, column: 1, rows: 1, columns: 4 } },
  ]);
  expect(parseRefersToAreas(document, "=('Sheet1'!$A$1:$A$1,'Sheet1'!$C$1:$H$1)", sheet1.id)).toEqual([
    { sheetId: sheet1.id, extent: { row: 1, column: 1, rows: 1, columns: 1 } },
    { sheetId: sheet1.id, extent: { row: 1, column: 3, rows: 1, columns: 6 } },
  ]);
  expect(parseDefinedNameFormula("'Sheet1'!$A$1,'Sheet1'!$C$1:$H$1")).toBe("=('Sheet1'!$A$1,'Sheet1'!$C$1:$H$1)");

  const evaluated = runNativeGeneration(document, 'workbook');
  const areasCell = evaluated.updates.find(u => u.target.sheetId === sheet1.id && u.target.row === 10 && u.target.column === 1);
  const countaCell = evaluated.updates.find(u => u.target.sheetId === sheet1.id && u.target.row === 10 && u.target.column === 2);
  expect(areasCell?.cache).toEqual({ kind: 'number', value: 3 });
  expect(countaCell?.cache).toEqual({ kind: 'number', value: 5 });

  const exported = await writeXlsx(document);
  const reimported = await importXlsx(exported.blob);
  expect(reimported.report.has('defined-names')).toBe(false);
  const reSheet1 = reimported.document.sheets[0]!;
  expect(resolveWorkbookNameAreas(reimported.document, 'Titles', reSheet1.id)).toEqual({
    sheetId: reSheet1.id,
    areas: [
      { row: 1, column: 1, rows: 1, columns: 1 },
      { row: 1, column: 3, rows: 1, columns: 6 },
      { row: 7, column: 1, rows: 1, columns: 4 },
    ],
  });
});

it('imports PivotTables referencing a root-level /pivotCache/pivotCacheDefinition1.xml without pivots warnings', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': contentTypes.replace('</Types>',
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>' +
      '<Override PartName="/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>' +
      '</Types>'),
    'xl/workbook.xml': workbookXml(
      '<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Pivot" sheetId="2" r:id="rId2"/>',
    ),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
      '</Relationships>',
    'xl/worksheets/sheet1.xml': worksheetXml(
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Category</t></is></c><c r="B1" t="inlineStr"><is><t>Amount</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>A</t></is></c><c r="B2"><v>10</v></c></row>' +
      '<row r="3"><c r="A3" t="inlineStr"><is><t>B</t></is></c><c r="B3"><v>20</v></c></row>',
    ),
    'xl/worksheets/sheet2.xml': worksheetXml('<row r="1"><c r="A1" t="inlineStr"><is><t>Summary</t></is></c></row>'),
    'xl/worksheets/_rels/sheet2.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>' +
      '</Relationships>',
    'xl/pivotTables/pivotTable1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="RootCachePivot" cacheId="0">' +
      '<location ref="A1" firstHeaderRow="0" firstDataRow="0" firstDataCol="0"/>' +
      '<pivotFields count="2"><pivotField axis="axisRow"/><pivotField dataField="1"/></pivotFields>' +
      '<rowFields count="1"><field x="0"/></rowFields>' +
      '<dataFields count="1"><dataField name="Sum of Amount" fld="1"/></dataFields>' +
      '</pivotTableDefinition>',
    'xl/pivotTables/_rels/pivotTable1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="/pivotCache/pivotCacheDefinition1.xml"/>' +
      '</Relationships>',
    'pivotCache/pivotCacheDefinition1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" recordCount="2">' +
      '<cacheSource type="worksheet"><worksheetSource sheet="Data" ref="A1:B3"/></cacheSource>' +
      '<cacheFields count="2">' +
      '<cacheField name="Category" numFmtId="0"><sharedItems count="2"><s v="A"/><s v="B"/></sharedItems></cacheField>' +
      '<cacheField name="Amount" numFmtId="0"><sharedItems/></cacheField>' +
      '</cacheFields></pivotCacheDefinition>',
  });

  const { document, report } = await importXlsx(pkg);
  expect(report.has('pivots')).toBe(false);
  expect(document.pivots?.length).toBe(1);
  expect(document.pivots![0]!.name).toBe('RootCachePivot');
  expect(document.pivots![0]!.rows.map(r => r.fieldName)).toEqual(['Category']);
  expect(document.pivots![0]!.values.map(v => v.fieldName)).toEqual(['Amount']);
});

it('imports PivotTable collapsed items (sd="0") and ISO date sharedItems (<d>) as Excel serials', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': contentTypes.replace('</Types>',
      '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>' +
      '<Override PartName="/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>' +
      '</Types>'),
    'xl/workbook.xml': workbookXml(
      '<sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Pivot" sheetId="2" r:id="rId2"/>',
    ),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>' +
      '</Relationships>',
    'xl/worksheets/sheet1.xml': worksheetXml(
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>BakeDate</t></is></c><c r="C1" t="inlineStr"><is><t>Orders</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>Croissant</t></is></c><c r="B2"><v>42863</v></c><c r="C2"><v>10</v></c></row>' +
      '<row r="3"><c r="A3" t="inlineStr"><is><t>Scone</t></is></c><c r="B3"><v>42864</v></c><c r="C3"><v>20</v></c></row>',
    ),
    'xl/worksheets/sheet2.xml': worksheetXml('<row r="1"/>'),
    'xl/worksheets/_rels/sheet2.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>' +
      '</Relationships>',
    'xl/pivotTables/pivotTable1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="CollapsedDatePivot" cacheId="0">' +
      '<location ref="A1" firstHeaderRow="0" firstDataRow="0" firstDataCol="0"/>' +
      '<pivotFields count="3">' +
      '<pivotField axis="axisRow"><items count="2"><item sd="0" x="0"/><item x="1"/></items></pivotField>' +
      '<pivotField axis="axisPage"><items count="2"><item x="0"/><item x="1"/></items></pivotField>' +
      '<pivotField axis="axisRow"><items count="1"><item x="0"/></items></pivotField>' +
      '</pivotFields>' +
      '<rowFields count="2"><field x="0"/><field x="2"/></rowFields>' +
      '<colFields count="0"/>' +
      '<pageFields count="1"><pageField fld="1" item="0"/></pageFields>' +
      '<dataFields count="1"><dataField name="Orders" fld="2"/></dataFields>' +
      '</pivotTableDefinition>',
    'xl/pivotTables/_rels/pivotTable1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="/pivotCache/pivotCacheDefinition1.xml"/>' +
      '</Relationships>',
    'pivotCache/pivotCacheDefinition1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" recordCount="2">' +
      '<cacheSource type="worksheet"><worksheetSource sheet="Data" ref="A1:C3"/></cacheSource>' +
      '<cacheFields count="3">' +
      '<cacheField name="Name" numFmtId="0"><sharedItems count="2"><s v="Croissant"/><s v="Scone"/></sharedItems></cacheField>' +
      '<cacheField name="BakeDate" numFmtId="0"><sharedItems count="2"><d v="2017-05-08T00:00:00"/><d v="2017-05-09T00:00:00"/></sharedItems></cacheField>' +
      '<cacheField name="Orders" numFmtId="0"><sharedItems/></cacheField>' +
      '</cacheFields></pivotCacheDefinition>',
  });
  const { document } = await importXlsx(pkg);
  const pvt = document.pivots![0]!;
  expect(pvt.filters[0]!.hiddenItems).toEqual(['42864']);
  expect(pvt.collapsedKeys).toEqual(['Croissant']);
});

it('preserves drawing anchor z-order for imported slicers relative to shapes', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': contentTypes.replace('</Types>',
      '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>' +
      '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>' +
      '<Override PartName="/xl/slicers/slicer1.xml" ContentType="application/vnd.ms-excel.slicer+xml"/>' +
      '<Override PartName="/xl/slicerCaches/slicerCache1.xml" ContentType="application/vnd.ms-excel.slicerCache+xml"/>' +
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
      '</Types>'),
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>',
    'xl/worksheets/sheet1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetData>' +
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Product</t></is></c><c r="B1" t="inlineStr"><is><t>Sales</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>Pen</t></is></c><c r="B2"><v>10</v></c></row>' +
      '</sheetData>' +
      '<drawing r:id="rId2"/>' +
      '</worksheet>',
    'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' +
      '</Relationships>',
    'xl/pivotTables/pivotTable1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable1" cacheId="1">' +
      '<location ref="D1:E3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>' +
      '<pivotFields count="2"><pivotField axis="axisRow"/><pivotField dataField="1"/></pivotFields>' +
      '<rowFields count="1"><field x="0"/></rowFields>' +
      '<dataFields count="1"><dataField name="Sum of Sales" fld="1"/></dataFields>' +
      '</pivotTableDefinition>',
    'xl/pivotTables/_rels/pivotTable1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>' +
      '</Relationships>',
    'xl/pivotCache/pivotCacheDefinition1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" recordCount="1">' +
      '<cacheSource type="worksheet"><worksheetSource sheet="Sheet1" ref="A1:B2"/></cacheSource>' +
      '<cacheFields count="2">' +
      '<cacheField name="Product" numFmtId="0"><sharedItems count="1"><s v="Pen"/></sharedItems></cacheField>' +
      '<cacheField name="Sales" numFmtId="0"><sharedItems/></cacheField>' +
      '</cacheFields></pivotCacheDefinition>',
    'xl/slicers/slicer1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<slicers xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
      '<slicer name="Product" cache="Slicer_Product" caption="Product" columnCount="1" style="SlicerStyleLight1"/>' +
      '</slicers>',
    'xl/slicerCaches/slicerCache1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="Slicer_Product" sourceName="Product">' +
      '<pivotTables><pivotTable tabId="1" name="PivotTable1"/></pivotTables>' +
      '</slicerCacheDefinition>',
    'xl/drawings/drawing1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Oval 1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp>' +
      '<xdr:clientData/>' +
      '</xdr:twoCellAnchor>' +
      '<xdr:twoCellAnchor>' +
      '<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<mc:AlternateContent><mc:Choice Requires="sle"><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Product"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"/></a:graphic></xdr:graphicFrame></mc:Choice></mc:AlternateContent>' +
      '<xdr:clientData/>' +
      '</xdr:twoCellAnchor>' +
      '</xdr:wsDr>',
  });
  const { document } = await importXlsx(pkg);
  expect(document.drawings).toHaveLength(1);
  expect(document.slicers).toHaveLength(1);
  expect(document.drawings![0]!.placement.zIndex).toBe(1);
  expect(document.slicers![0]!.zIndex).toBe(2);
});

it('preserves manual cell-level font overrides on imported PivotTable cells', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': contentTypes.replace('</Types>',
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>' +
      '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>' +
      '</Types>'),
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>',
    'xl/styles.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="2">' +
      '<font><sz val="11"/><name val="Calibri"/></font>' +
      '<font><sz val="12"/><name val="Times New Roman"/></font>' +
      '</fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="2">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
      '</cellXfs>' +
      '</styleSheet>',
    'xl/worksheets/sheet1.xml': worksheetXml(
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Product</t></is></c><c r="B1" t="inlineStr"><is><t>Sales</t></is></c><c r="D1" s="1" t="inlineStr"><is><t>Row Labels</t></is></c><c r="E1" s="1" t="inlineStr"><is><t>Sum of Sales</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>Pen</t></is></c><c r="B2"><v>10</v></c><c r="D2" s="1" t="inlineStr"><is><t>Pen</t></is></c><c r="E2" s="1"><v>10</v></c></row>' +
      '<row r="3"><c r="D3" s="1" t="inlineStr"><is><t>Grand Total</t></is></c><c r="E3" s="1"><v>10</v></c></row>',
    ),
    'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/>' +
      '</Relationships>',
    'xl/pivotTables/pivotTable1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="PivotTable1" cacheId="1">' +
      '<location ref="D1:E3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>' +
      '<pivotFields count="2"><pivotField axis="axisRow"/><pivotField dataField="1"/></pivotFields>' +
      '<rowFields count="1"><field x="0"/></rowFields>' +
      '<dataFields count="1"><dataField name="Sum of Sales" fld="1"/></dataFields>' +
      '<pivotTableStyleInfo name="PivotStyleLight14" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0"/>' +
      '</pivotTableDefinition>',
    'xl/pivotTables/_rels/pivotTable1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/>' +
      '</Relationships>',
    'xl/pivotCache/pivotCacheDefinition1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" recordCount="1">' +
      '<cacheSource type="worksheet"><worksheetSource sheet="Sheet1" ref="A1:B2"/></cacheSource>' +
      '<cacheFields count="2">' +
      '<cacheField name="Product" numFmtId="0"><sharedItems count="1"><s v="Pen"/></sharedItems></cacheField>' +
      '<cacheField name="Sales" numFmtId="0"><sharedItems/></cacheField>' +
      '</cacheFields></pivotCacheDefinition>',
  });
  const { document } = await importXlsx(pkg);
  const sheet = document.sheets[0]!;
  const pivot = document.pivots![0]!;
  expect(pivot.formatOverrides).toBeDefined();
  const labelCell = cell(sheet, 2, 4);
  const valueCell = cell(sheet, 2, 5);
  expect(labelCell?.style?.fontFamily).toBe('Times New Roman');
  expect(labelCell?.style?.fontSize).toBe(12);
  expect(valueCell?.style?.fontFamily).toBe('Times New Roman');
  expect(valueCell?.style?.fontSize).toBe(12);
});

it('imports Excel Table headerRowDxfId solid bgColor fill overrides', async () => {
  const pkg = await packageOf({
    '[Content_Types].xml': contentTypes.replace('</Types>',
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' +
      '</Types>'),
    'xl/workbook.xml': workbookXml('<sheet name="Sheet1" sheetId="1" r:id="rId1"/>'),
    'xl/_rels/workbook.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '</Relationships>',
    'xl/styles.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
      '<dxfs count="1">' +
      '<dxf><font><b/><color rgb="FFFFFFFF"/></font><fill><patternFill patternType="solid"><fgColor indexed="64"/><bgColor rgb="FF0CA0A0"/></patternFill></fill></dxf>' +
      '</dxfs>' +
      '</styleSheet>',
    'xl/worksheets/sheet1.xml': worksheetXml(
      '<row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>Price</t></is></c></row>' +
      '<row r="2"><c r="A2" t="inlineStr"><is><t>Pen</t></is></c><c r="B2"><v>5</v></c></row>',
    ),
    'xl/worksheets/_rels/sheet1.xml.rels': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>' +
      '</Relationships>',
    'xl/tables/table1.xml': '<?xml version="1.0" encoding="UTF-8"?>' +
      '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A1:B2" headerRowCount="1" totalsRowShown="0" headerRowDxfId="0">' +
      '<autoFilter ref="A1:B2"/>' +
      '<tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Price"/></tableColumns>' +
      '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>' +
      '</table>',
  });
  const { document } = await importXlsx(pkg);
  const sheet = document.sheets[0]!;
  expect(cell(sheet, 1, 1)?.style?.fillRgb).toBe('0CA0A0');
  expect(cell(sheet, 1, 1)?.style?.textRgb).toBe('FFFFFF');
  expect(cell(sheet, 1, 1)?.style?.bold).toBe(true);
});
