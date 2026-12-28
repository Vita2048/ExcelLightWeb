import { describe, expect, it } from 'vitest';
import { calculateNative, evaluateFormulaNameDisplay } from '../../src/calculation/native-calculator';
import { resolveValidationListEntries } from '../../src/calculation/data-validation';
import { changeSheet, editAxis } from '../../src/application/structure-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { applyFormulaSpillUpdates } from '../../src/core/python-spills';
import { findCell, newWorkbook, type WorkbookDocument, type WorkbookName } from '../../src/core/workbook';
import { nameRefersTo, normalizeAnchorArrayFormula } from '../../src/core/workbook-names';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { writeProbeParts } from '../../src/persistence/bounded-zip';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';

let seq = 1;
const makeId = () => `40000000-0000-4000-8000-${String(seq++).padStart(12, '0')}`;
const encode = (xml: string): Uint8Array<ArrayBuffer> => Uint8Array.from(new TextEncoder().encode(xml));

function recalc(doc: WorkbookDocument): WorkbookDocument {
  const result = calculateNative(doc, { locale: 'en-US' });
  return applyFormulaSpillUpdates(doc, result.updates, makeId);
}

describe('formula and spill-range defined names', () => {
  it('normalizes OOXML _xlfn.ANCHORARRAY expressions to # spill syntax', () => {
    expect(normalizeAnchorArrayFormula('_xlfn.ANCHORARRAY(Lists!$B$5)')).toBe('Lists!$B$5#');
    expect(normalizeAnchorArrayFormula("_xlfn.ANCHORARRAY('My Lists'!$B$5)")).toBe("'My Lists'!$B$5#");
    expect(normalizeAnchorArrayFormula('ANCHORARRAY(A1)')).toBe('A1#');
  });

  it('evaluates named constants, spill-range names, OFFSET, named LAMBDAs, cycle guards, and DV lists', () => {
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const taxName: WorkbookName = {
      id: makeId(),
      name: 'TaxRate',
      area: { sheetId, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
      formula: '=0.2',
      isTable: false,
    };
    const prodList: WorkbookName = {
      id: makeId(),
      name: 'ProdList',
      area: { sheetId, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
      formula: '=Sheet1!$B$1#',
      isTable: false,
    };
    const doubleFn: WorkbookName = {
      id: makeId(),
      name: 'DoubleVal',
      area: { sheetId, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
      formula: '=LAMBDA(x,x*2)',
      isTable: false,
    };
    const offsetName: WorkbookName = {
      id: makeId(),
      name: 'DynCol',
      area: { sheetId, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
      formula: '=OFFSET(Sheet1!$A$1,0,0,3,1)',
      isTable: false,
    };
    const cycleA: WorkbookName = {
      id: makeId(),
      name: 'CycleA',
      area: { sheetId, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
      formula: '=CycleB+1',
      isTable: false,
    };
    const cycleB: WorkbookName = {
      id: makeId(),
      name: 'CycleB',
      area: { sheetId, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
      formula: '=CycleA+1',
      isTable: false,
    };

    const doc: WorkbookDocument = {
      ...base,
      names: [taxName, prodList, doubleFn, offsetName, cycleA, cycleB],
      sheets: [{
        ...base.sheets[0]!,
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Alpha' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Beta' } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'Gamma' } },
          // Dynamic array spill in B1
          { id: makeId(), row: 1, column: 2, content: { kind: 'formula', source: '=A1:A3' } },
          // Formulas consuming defined names
          { id: makeId(), row: 1, column: 4, content: { kind: 'formula', source: '=100*TaxRate' } },
          { id: makeId(), row: 2, column: 4, content: { kind: 'formula', source: '=DoubleVal(21)' } },
          { id: makeId(), row: 3, column: 4, content: { kind: 'formula', source: '=COUNTA(ProdList)' } },
          { id: makeId(), row: 4, column: 4, content: { kind: 'formula', source: '=COUNTA(DynCol)' } },
          { id: makeId(), row: 5, column: 4, content: { kind: 'formula', source: '=CycleA' } },
        ],
      }],
    };
    validateWorkbook(doc);
    const calculated = recalc(doc);
    const sheet = calculated.sheets[0]!;

    expect(findCell(sheet, { row: 1, column: 4 })?.cache).toEqual({ kind: 'number', value: 20 });
    expect(findCell(sheet, { row: 2, column: 4 })?.cache).toEqual({ kind: 'number', value: 42 });
    expect(findCell(sheet, { row: 3, column: 4 })?.cache).toEqual({ kind: 'number', value: 3 });
    expect(findCell(sheet, { row: 4, column: 4 })?.cache).toEqual({ kind: 'number', value: 3 });
    expect(findCell(sheet, { row: 5, column: 4 })?.cache).toEqual({ kind: 'error', value: '#REF!' });

    // Data Validation list backed by spill-range defined name =ProdList
    const entries = resolveValidationListEntries(calculated, sheetId, { row: 1, column: 5 }, {
      id: makeId(),
      sqref: [{ row: 1, column: 5, rows: 1, columns: 1 }],
      type: 'list',
      formula1: '=ProdList',
    });
    expect(entries.map(e => e.display)).toEqual(['Alpha', 'Beta', 'Gamma']);

    // Data Validation list backed by OFFSET defined name =DynCol
    const offsetEntries = resolveValidationListEntries(calculated, sheetId, { row: 2, column: 5 }, {
      id: makeId(),
      sqref: [{ row: 2, column: 5, rows: 1, columns: 1 }],
      type: 'list',
      formula1: '=DynCol',
    });
    expect(offsetEntries.map(e => e.display)).toEqual(['Alpha', 'Beta', 'Gamma']);
  });

  it('rewrites formula defined names on sheet rename/axis shift and round-trips .exlt v1', async () => {
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const prodList: WorkbookName = {
      id: makeId(),
      name: 'ProdList',
      area: { sheetId, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
      formula: '=Sheet1!$B$5#',
      isTable: false,
    };
    const session = new WorkbookSession({ ...base, names: [prodList] }, { makeId });

    // Insert 2 rows above row 5 -> $B$5# becomes $B$7#
    session.execute(editAxis(session.capture(), sheetId, { axis: 'row', start: 2, count: 2, delete: false }));
    expect(nameRefersTo(session.active, session.active.names[0]!)).toBe('=Sheet1!$B$7#');

    // Rename Sheet1 -> Lists -> 'Lists'!$B$7# (canonical quoted sheet ref from rewriteSheetReferences)
    session.execute(changeSheet(session.capture(), sheetId, { kind: 'rename', name: 'Lists' }, makeId).command);
    expect(nameRefersTo(session.active, session.active.names[0]!)).toBe("='Lists'!$B$7#");

    // .exlt v1 round-trip
    const saved = await saveNativePackage(session.active);
    const loaded = await loadNativePackage(saved);
    expect(loaded.names[0]?.formula).toBe("='Lists'!$B$7#");
  });

  it('imports _xlfn.ANCHORARRAY, OFFSET, constants, and LAMBDA defined names from XLSX without warnings', async () => {
    const pkg = await writeProbeParts(new Map([
      ['[Content_Types].xml', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '</Types>',
      )],
      ['xl/_rels/workbook.xml.rels', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '</Relationships>',
      )],
      ['xl/workbook.xml', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        '<definedNames>' +
        '<definedName name="ProdList">_xlfn.ANCHORARRAY(Lists!$B$5)</definedName>' +
        '<definedName name="TaxRate">0.15</definedName>' +
        '<definedName name="DoubleIt">_xlfn.LAMBDA(x,x*2)</definedName>' +
        '<definedName name="ExtName">[1]Sheet1!$A$1</definedName>' +
        '</definedNames>' +
        '<sheets><sheet name="Lists" sheetId="1" r:id="rId1"/></sheets></workbook>',
      )],
      ['xl/worksheets/sheet1.xml', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<sheetData>' +
        '<row r="1"><c r="A1"><f>DoubleIt(5)</f><v>10</v></c></row>' +
        '</sheetData></worksheet>',
      )],
    ]));

    const imported = await importXlsx(pkg);
    expect(imported.document.names.map(n => n.name)).toEqual(['ProdList', 'TaxRate', 'DoubleIt']);
    expect(imported.document.names[0]?.formula).toBe('=Lists!$B$5#');
    expect(imported.document.names[1]?.formula).toBe('=0.15');
    expect(imported.document.names[2]?.formula).toBe('=LAMBDA(x,x*2)');
    // External workbook name still emits defined-names notice
    expect(imported.report.has('defined-names')).toBe(true);
    expect(imported.report.issues.find(i => i.code === 'defined-names')?.detail).toContain('ExtName');
    expect(imported.report.issues.find(i => i.code === 'defined-names')?.detail).not.toContain('ProdList');
    // Formula calling imported named LAMBDA is NOT flagged external
    expect(findCell(imported.document.sheets[0]!, { row: 1, column: 1 })?.requiresExternalCalculation).toBeUndefined();
  });

  it('formats formula defined names for Name Manager like Excel', () => {
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc = recalc({
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Lists',
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Alpha' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Beta' } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'Gamma' } },
          // Multi-cell spill at B5
          { id: makeId(), row: 5, column: 2, content: { kind: 'formula', source: '=A1:A3' } },
          // Single-cell spill anchor at C5
          { id: makeId(), row: 5, column: 3, content: { kind: 'formula', source: '=A1' } },
        ],
      }],
    });

    expect(evaluateFormulaNameDisplay(doc, { formula: '=Lists!$B$5#' })).toEqual({ text: '{...}', isError: false });
    expect(evaluateFormulaNameDisplay(doc, { formula: '=Lists!$C$5#' })).toEqual({ text: '{...}', isError: false });
    expect(evaluateFormulaNameDisplay(doc, { formula: '=SEQUENCE(3)' })).toEqual({ text: '{...}', isError: false });
    expect(evaluateFormulaNameDisplay(doc, { formula: '=0.2' })).toEqual({ text: '0.2', isError: false });
    expect(evaluateFormulaNameDisplay(doc, { formula: '="abc"' })).toEqual({ text: '"abc"', isError: false });
    expect(evaluateFormulaNameDisplay(doc, { formula: '=TRUE' })).toEqual({ text: 'TRUE', isError: false });
    expect(evaluateFormulaNameDisplay(doc, { formula: '=Missing!$B$5#' })).toEqual({ text: '#REF!', isError: true });
    expect(evaluateFormulaNameDisplay(doc, { formula: '=LAMBDA(x,x*2)', scopeSheetId: sheetId })).toEqual({ text: '#CALC!', isError: true });
    expect(evaluateFormulaNameDisplay(doc, { formula: "=('Lists'!$A$1,'Lists'!$B$1)" })).toEqual({ text: '{...}', isError: false });
    expect(evaluateFormulaNameDisplay(doc, { formula: "=('Missing'!$A$1,'Lists'!$B$1)" })).toEqual({ text: '#REF!', isError: true });
  });
});
