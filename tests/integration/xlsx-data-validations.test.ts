import { BlobReader, BlobWriter, TextReader, TextWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { describe, expect, it } from 'vitest';
import { resolveValidationListItems } from '../../src/calculation/data-validation';
import { defaultIconSetThresholds, type ConditionalFormatRule } from '../../src/core/conditional-format';
import { withDataValidations, type DataValidationRule } from '../../src/core/data-validation';
import type { SparklineGroup } from '../../src/core/sparkline';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';
import { cfX14ExtensionUri } from '../../src/persistence/xlsx/xlsx-conditional-formats';
import { dataValidationX14ExtensionUri } from '../../src/persistence/xlsx/xlsx-data-validations';
import { sparklineX14ExtensionUri } from '../../src/persistence/xlsx/xlsx-sparklines';
import { attr, childElements, firstChild, parseXmlPart, textOf } from '../../src/persistence/xlsx/xlsx-xml';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

async function readZipTextEntries(blob: Blob): Promise<Map<string, string>> {
  const reader = new ZipReader(new BlobReader(blob), { useWebWorkers: false });
  const entries = await reader.getEntries();
  const map = new Map<string, string>();
  for (const entry of entries) {
    if (entry.directory) continue;
    map.set(entry.filename, await entry.getData(new TextWriter()));
  }
  await reader.close();
  return map;
}

describe('OOXML XLSX data validation interchange', () => {
  it('round-trips all 8 types, operators, error styles, OOXML showDropDown inversion, _xlfn. prefixes, and <x14:dataValidations> coexistence', async () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const secondSheetId = makeId();

    const rules: DataValidationRule[] = [
      {
        id: makeId(),
        sqref: [{ row: 1, column: 1, rows: 1, columns: 1 }],
        type: 'any',
        allowBlank: true,
        showInputMessage: true,
        inputTitle: 'Welcome',
        inputMessage: 'Enter any note',
        showErrorMessage: false,
      },
      {
        id: makeId(),
        sqref: [{ row: 2, column: 1, rows: 2, columns: 1 }, { row: 5, column: 1, rows: 1, columns: 1 }],
        type: 'whole',
        operator: 'between',
        formula1: '1',
        formula2: '100',
        allowBlank: false,
        showInputMessage: false,
        showErrorMessage: true,
        errorStyle: 'stop',
        errorTitle: 'Bad Whole',
        errorMessage: 'Must be 1..100',
      },
      {
        id: makeId(),
        sqref: [{ row: 2, column: 2, rows: 1, columns: 1 }],
        type: 'decimal',
        operator: 'notBetween',
        formula1: '0.5',
        formula2: '9.5',
        allowBlank: true,
        showInputMessage: false,
        showErrorMessage: true,
        errorStyle: 'warning',
      },
      {
        id: makeId(),
        sqref: [{ row: 3, column: 2, rows: 1, columns: 1 }],
        type: 'list',
        formula1: '"North,South,East,West"',
        allowBlank: true,
        showDropDown: true,
        showInputMessage: true,
        inputTitle: 'Region',
        inputMessage: 'Choose region',
        showErrorMessage: true,
        errorStyle: 'information',
      },
      {
        id: makeId(),
        sqref: [{ row: 4, column: 2, rows: 1, columns: 1 }],
        type: 'list',
        formula1: '=$D$1:$D$4',
        allowBlank: false,
        showDropDown: false,
        showInputMessage: false,
        showErrorMessage: true,
      },
      {
        // Cross-sheet list -> exported to <extLst><x14:dataValidations>
        id: makeId(),
        sqref: [{ row: 5, column: 2, rows: 1, columns: 1 }],
        type: 'list',
        formula1: "='Lookup Sheet'!$A$1:$A$5",
        allowBlank: true,
        showDropDown: true,
        showInputMessage: false,
        showErrorMessage: true,
      },
      {
        id: makeId(),
        sqref: [{ row: 6, column: 2, rows: 1, columns: 1 }],
        type: 'date',
        operator: 'greaterThanOrEqual',
        formula1: '=DATE(2026,1,1)',
        allowBlank: true,
        showInputMessage: false,
        showErrorMessage: true,
      },
      {
        id: makeId(),
        sqref: [{ row: 7, column: 2, rows: 1, columns: 1 }],
        type: 'time',
        operator: 'lessThanOrEqual',
        formula1: '=TIME(17,30,0)',
        allowBlank: true,
        showInputMessage: false,
        showErrorMessage: true,
      },
      {
        id: makeId(),
        sqref: [{ row: 8, column: 2, rows: 1, columns: 1 }],
        type: 'textLength',
        operator: 'equal',
        formula1: '5',
        allowBlank: false,
        showInputMessage: false,
        showErrorMessage: true,
      },
      {
        id: makeId(),
        sqref: [{ row: 9, column: 2, rows: 1, columns: 1 }],
        type: 'custom',
        formula1: '=XLOOKUP(B9, C1:C5, D1:D5) > 0',
        allowBlank: true,
        showInputMessage: false,
        showErrorMessage: true,
      },
    ];

    const cfRules: ConditionalFormatRule[] = [
      {
        id: makeId(),
        priority: 1,
        appliesTo: [{ row: 1, column: 5, rows: 4, columns: 1 }],
        kind: 'iconSet',
        iconSet: '3Triangles',
        thresholds: defaultIconSetThresholds('3Triangles'),
      },
    ];

    const sparklines: SparklineGroup[] = [
      {
        id: makeId(),
        type: 'line',
        sparklines: [{ location: { row: 1, column: 6 }, formula: 'A1:A5' }],
      },
    ];

    const sheet0 = withDataValidations(
      {
        ...base.sheets[0]!,
        conditionalFormats: cfRules,
        sparklineGroups: sparklines,
      },
      rules,
    );

    const doc: WorkbookDocument = {
      ...base,
      sheets: [
        sheet0,
        {
          id: secondSheetId,
          name: 'Lookup Sheet',
          cells: [],
          rows: [],
          columns: [],
          merges: [],
          frozenPanes: { rows: 0, columns: 0 },
        },
      ],
    };

    const { blob, report: exportReport } = await writeXlsx(doc);
    expect(exportReport.has('validations')).toBe(false);
    expect(exportReport.has('omitted-objects')).toBe(true);
    expect(exportReport.issues.find(e => e.code === 'omitted-objects')?.detail).not.toContain('validations');

    const files = await readZipTextEntries(blob);
    const sheet1Xml = files.get('xl/worksheets/sheet1.xml')!;
    expect(sheet1Xml).toContain('_xlfn.XLOOKUP(');

    const parsedSheet = parseXmlPart(new TextEncoder().encode(sheet1Xml), 'sheet1.xml').root;
    const stdContainer = firstChild(parsedSheet, 'dataValidations');
    expect(stdContainer).toBeDefined();
    expect(childElements(stdContainer, 'dataValidation')).toHaveLength(9);

    // Check OOXML inverted showDropDown on list rules
    const listVisibleEl = childElements(stdContainer, 'dataValidation').find(el => attr(el, 'sqref') === 'B3')!;
    expect(attr(listVisibleEl, 'showDropDown')).toBeUndefined();
    const listHiddenEl = childElements(stdContainer, 'dataValidation').find(el => attr(el, 'sqref') === 'B4')!;
    expect(attr(listHiddenEl, 'showDropDown')).toBe('1');

    // Verify single <extLst> contains CF, Sparklines, and x14:dataValidations side-by-side
    const extLst = firstChild(parsedSheet, 'extLst');
    const uris = childElements(extLst, 'ext').map(el => attr(el, 'uri'));
    expect(uris).toContain(cfX14ExtensionUri);
    expect(uris).toContain(sparklineX14ExtensionUri);
    expect(uris).toContain(dataValidationX14ExtensionUri);

    const dvExt = childElements(extLst, 'ext').find(el => attr(el, 'uri') === dataValidationX14ExtensionUri)!;
    const x14Container = firstChild(dvExt, 'dataValidations');
    expect(childElements(x14Container, 'dataValidation')).toHaveLength(1);
    const x14Rule = childElements(x14Container, 'dataValidation')[0]!;
    expect(textOf(firstChild(firstChild(x14Rule, 'formula1'), 'f'))).toBe("'Lookup Sheet'!$A$1:$A$5");
    expect(textOf(firstChild(x14Rule, 'sqref'))).toBe('B5');

    // Re-import and assert lossless round-trip with 0 validation notices
    const { document: reimported, report: importReport } = await importXlsx(blob);
    expect(importReport.has('validations')).toBe(false);
    const s0 = reimported.sheets[0]!;
    expect(s0.conditionalFormats).toHaveLength(1);
    expect(s0.sparklineGroups).toHaveLength(1);
    expect(s0.dataValidations).toHaveLength(10);

    const byCell = new Map(s0.dataValidations!.map(r => [`${r.sqref[0]!.row}:${r.sqref[0]!.column}`, r]));
    expect(byCell.get('1:1')).toMatchObject({ type: 'any', showInputMessage: true, inputTitle: 'Welcome', inputMessage: 'Enter any note', showErrorMessage: false });
    expect(byCell.get('2:1')).toMatchObject({
      type: 'whole', operator: 'between', formula1: '1', formula2: '100',
      allowBlank: false, errorStyle: 'stop', errorTitle: 'Bad Whole', errorMessage: 'Must be 1..100',
      sqref: [{ row: 2, column: 1, rows: 2, columns: 1 }, { row: 5, column: 1, rows: 1, columns: 1 }],
    });
    expect(byCell.get('2:2')).toMatchObject({ type: 'decimal', operator: 'notBetween', formula1: '0.5', formula2: '9.5', errorStyle: 'warning' });
    expect(byCell.get('3:2')).toMatchObject({ type: 'list', formula1: '"North,South,East,West"', showDropDown: true, errorStyle: 'information' });
    expect(byCell.get('4:2')).toMatchObject({ type: 'list', formula1: '=$D$1:$D$4', allowBlank: false, showDropDown: false });
    expect(byCell.get('5:2')).toMatchObject({ type: 'list', formula1: "='Lookup Sheet'!$A$1:$A$5", showDropDown: true });
    expect(byCell.get('6:2')).toMatchObject({ type: 'date', operator: 'greaterThanOrEqual', formula1: '=DATE(2026,1,1)' });
    expect(byCell.get('7:2')).toMatchObject({ type: 'time', operator: 'lessThanOrEqual', formula1: '=TIME(17,30,0)' });
    expect(byCell.get('8:2')).toMatchObject({ type: 'textLength', operator: 'equal', formula1: '5', allowBlank: false });
    expect(byCell.get('9:2')).toMatchObject({ type: 'custom', formula1: '=XLOOKUP(B9, C1:C5, D1:D5) > 0' });
  });

  it('imports Excel Example workbook Dashboard!B26 dropdown list cleanly and flags malformed rules', async () => {
    const writer = new ZipWriter(new BlobWriter('application/zip'), { useWebWorkers: false });
    await writer.add('[Content_Types].xml', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>'));
    await writer.add('_rels/.rels', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>'));
    await writer.add('xl/workbook.xml', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Dashboard" sheetId="1" r:id="rId1"/></sheets></workbook>'));
    await writer.add('xl/_rels/workbook.xml.rels', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>'));
    await writer.add('xl/worksheets/sheet1.xml', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' +
      '<dataValidations count="1">' +
      '<dataValidation type="list" showInputMessage="1" showErrorMessage="1" sqref="B26">' +
      '<formula1>"Avery K.,Jordan M.,Sam R.,Riley T.,Casey L.,Morgan D."</formula1>' +
      '</dataValidation></dataValidations></worksheet>'));
    const validPkg = await writer.close();

    const { document, report } = await importXlsx(validPkg);
    expect(report.has('validations')).toBe(false);
    const rules = document.sheets[0]!.dataValidations!;
    expect(rules).toHaveLength(1);
    expect(rules[0]).toMatchObject({
      type: 'list',
      allowBlank: false,
      showDropDown: true,
      showInputMessage: true,
      showErrorMessage: true,
      sqref: [{ row: 26, column: 2, rows: 1, columns: 1 }],
    });
    expect(resolveValidationListItems(document, document.sheets[0]!.id, { row: 26, column: 2 }, rules[0]!)).toEqual([
      'Avery K.', 'Jordan M.', 'Sam R.', 'Riley T.', 'Casey L.', 'Morgan D.',
    ]);

    // Malformed validation rules report validations loss notices without failing adoption
    const badWriter = new ZipWriter(new BlobWriter('application/zip'), { useWebWorkers: false });
    await badWriter.add('[Content_Types].xml', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '</Types>'));
    await badWriter.add('_rels/.rels', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>'));
    await badWriter.add('xl/workbook.xml', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'));
    await badWriter.add('xl/_rels/workbook.xml.rels', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '</Relationships>'));
    await badWriter.add('xl/worksheets/sheet1.xml', new TextReader(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetData/>' +
      '<dataValidations count="3">' +
      '<dataValidation type="futureType" sqref="A1"><formula1>1</formula1></dataValidation>' +
      '<dataValidation type="whole" sqref="A2"/>' +
      '<dataValidation type="list" sqref="A3"><formula1>"OK,Cancel"</formula1></dataValidation>' +
      '</dataValidations></worksheet>'));
    const badPkg = await badWriter.close();

    const { document: badDoc, report: badReport } = await importXlsx(badPkg);
    expect(badReport.has('validations')).toBe(true);
    expect(badDoc.sheets[0]!.dataValidations).toHaveLength(1);
    expect(badDoc.sheets[0]!.dataValidations![0]!.type).toBe('list');
  });
});
