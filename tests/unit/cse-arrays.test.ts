import { describe, expect, it } from 'vitest';
import { proposeMerge } from '../../src/application/alignment-commands';
import { sortDataMulti } from '../../src/application/data-commands';
import { clear, commitCseArrayFormula, fill } from '../../src/application/editing-commands';
import { editAxis } from '../../src/application/structure-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { calculateNative } from '../../src/calculation/native-calculator';
import { CSE_PARTIAL_EDIT_MESSAGE } from '../../src/core/cse-arrays';
import { applyFormulaSpillUpdates } from '../../src/core/python-spills';
import { findCell, newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { loadNativePackage, saveNativePackage } from '../../src/persistence/native/native-package';
import { readProbeParts, writeProbeParts } from '../../src/persistence/bounded-zip';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';

let seq = 1;
const makeId = () => `20000000-0000-4000-8000-${String(seq++).padStart(12, '0')}`;
const encode = (xml: string): Uint8Array<ArrayBuffer> => Uint8Array.from(new TextEncoder().encode(xml));
const decode = (bytes: Uint8Array | undefined): string => bytes ? new TextDecoder().decode(bytes) : '';

function recalc(doc: WorkbookDocument): WorkbookDocument {
  const result = calculateNative(doc, { locale: 'en-US' });
  return applyFormulaSpillUpdates(doc, result.updates, makeId);
}

describe('legacy CSE array formulas', () => {
  it('evaluates 1x1 CSE formulas by cropping multi-cell array results without spilling', () => {
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const session = new WorkbookSession(base, { makeId });
    session.execute(commitCseArrayFormula(
      session.capture(),
      { sheetId, row: 1, column: 1, rows: 1, columns: 1 },
      '={10,20;30,40}',
    ));
    const doc = recalc(session.active);
    const sheet = doc.sheets[0]!;
    expect(findCell(sheet, { row: 1, column: 1 })?.cache).toEqual({ kind: 'number', value: 10 });
    expect(findCell(sheet, { row: 1, column: 1 })?.spillExtent).toBeUndefined();
    expect(findCell(sheet, { row: 1, column: 2 })).toBeUndefined();
    expect(findCell(sheet, { row: 2, column: 1 })).toBeUndefined();
  });

  it('evaluates multi-cell CSE formulas with exact fit, crop, #N/A pad, and 1D/scalar broadcasting', () => {
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const session = new WorkbookSession(base, { makeId });

    // Source values in A1:A3
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 2 } },
        { target: { sheetId, row: 2, column: 1 }, content: { kind: 'number', value: 3 } },
        { target: { sheetId, row: 3, column: 1 }, content: { kind: 'number', value: 4 } },
      ],
    });
    // Exact fit: B1:B3 = {=A1:A3*10}
    session.execute(commitCseArrayFormula(session.capture(), { sheetId, row: 1, column: 2, rows: 3, columns: 1 }, '=A1:A3*10'));
    // Oversized source cropped to C1:C2
    session.execute(commitCseArrayFormula(session.capture(), { sheetId, row: 1, column: 3, rows: 2, columns: 1 }, '=A1:A3*100'));
    // Undersized source padded with #N/A in D1:D4
    session.execute(commitCseArrayFormula(session.capture(), { sheetId, row: 1, column: 4, rows: 4, columns: 1 }, '=A1:A3'));
    // 1D broadcast (3x1) across 3x2 in E1:F3
    session.execute(commitCseArrayFormula(session.capture(), { sheetId, row: 1, column: 5, rows: 3, columns: 2 }, '=A1:A3'));
    // Scalar broadcast across 2x2 in G1:H2
    session.execute(commitCseArrayFormula(session.capture(), { sheetId, row: 1, column: 7, rows: 2, columns: 2 }, '=7'));
    // Downstream formula reading CSE child cell B3
    session.execute({
      kind: 'set-cells',
      edits: [{ target: { sheetId, row: 5, column: 2 }, content: { kind: 'formula', source: '=B3+1' } }],
    });

    const doc = recalc(session.active);
    const s = doc.sheets[0]!;
    expect(findCell(s, { row: 1, column: 2 })?.cache).toEqual({ kind: 'number', value: 20 });
    expect(findCell(s, { row: 2, column: 2 })?.content).toEqual({ kind: 'number', value: 30 });
    expect(findCell(s, { row: 3, column: 2 })?.content).toEqual({ kind: 'number', value: 40 });
    expect(findCell(s, { row: 5, column: 2 })?.cache).toEqual({ kind: 'number', value: 41 });

    // Cropped C1:C2
    expect(findCell(s, { row: 1, column: 3 })?.cache).toEqual({ kind: 'number', value: 200 });
    expect(findCell(s, { row: 2, column: 3 })?.content).toEqual({ kind: 'number', value: 300 });
    expect(findCell(s, { row: 3, column: 3 })).toBeUndefined();

    // Padded D4 -> #N/A
    expect(findCell(s, { row: 1, column: 4 })?.cache).toEqual({ kind: 'number', value: 2 });
    expect(findCell(s, { row: 4, column: 4 })?.cache).toEqual({ kind: 'error', value: '#N/A' });

    // 1D broadcast E1:F3
    expect(findCell(s, { row: 3, column: 6 })?.content).toEqual({ kind: 'number', value: 4 });

    // Scalar broadcast G1:H2
    expect(findCell(s, { row: 1, column: 7 })?.cache).toEqual({ kind: 'number', value: 7 });
    expect(findCell(s, { row: 2, column: 8 })?.content).toEqual({ kind: 'number', value: 7 });
  });

  it('rejects partial edits, merges, sorts, fills, and axis splits inside a multi-cell CSE block', () => {
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const session = new WorkbookSession(base, { makeId });
    session.execute(commitCseArrayFormula(session.capture(), { sheetId, row: 1, column: 2, rows: 3, columns: 1 }, '=A1:A3*2'));
    const calculated = recalc(session.active);
    session.adopt(calculated);

    // Partial edit of a child cell
    expect(() => session.execute({
      kind: 'set-cells',
      edits: [{ target: { sheetId, row: 2, column: 2 }, content: { kind: 'number', value: 99 } }],
    })).toThrow(CSE_PARTIAL_EDIT_MESSAGE);

    // Partial clear
    expect(() => clear(session.capture(), [{ sheetId, row: 2, column: 2, rows: 1, columns: 1 }], 'contents'))
      .toThrow(CSE_PARTIAL_EDIT_MESSAGE);

    // Partial fill
    expect(() => fill(session.capture(), { sheetId, row: 1, column: 2, rows: 2, columns: 1 }, 'down', makeId))
      .toThrow(CSE_PARTIAL_EDIT_MESSAGE);

    // Merge overlapping CSE block
    expect(() => proposeMerge(session.capture(), { sheetId, row: 2, column: 2, rows: 1, columns: 2 }, 'center', makeId))
      .toThrow(CSE_PARTIAL_EDIT_MESSAGE);

    // Sort overlapping CSE block
    expect(() => sortDataMulti(session.capture(), { sheetId, row: 1, column: 1, rows: 3, columns: 2 }, [{ column: 1, ascending: true, on: 'values' }], false, false))
      .toThrow(CSE_PARTIAL_EDIT_MESSAGE);

    // Partial lane insert
    expect(() => editAxis(session.capture(), sheetId, { axis: 'column', start: 2, count: 1, lane: [1, 2], delete: false }))
      .toThrow(CSE_PARTIAL_EDIT_MESSAGE);

    // Full-range clear succeeds and undo restores the CSE block
    session.execute(clear(session.capture(), [{ sheetId, row: 1, column: 2, rows: 3, columns: 1 }], 'contents'));
    expect(findCell(session.active.sheets[0]!, { row: 1, column: 2 })).toBeUndefined();
    session.undo();
    const restored = findCell(session.active.sheets[0]!, { row: 1, column: 2 });
    expect(restored?.content).toEqual({ kind: 'formula', source: '=A1:A3*2', arrayExtent: { rows: 3, columns: 1 } });
  });

  it('round-trips legacy CSE array formulas in .exlt v1 and OOXML XLSX without cm="1" or metadata.xml', async () => {
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const session = new WorkbookSession(base, { makeId });
    session.execute({
      kind: 'set-cells',
      edits: [
        { target: { sheetId, row: 1, column: 1 }, content: { kind: 'number', value: 1 } },
        { target: { sheetId, row: 2, column: 1 }, content: { kind: 'number', value: 2 } },
      ],
    });
    session.execute(commitCseArrayFormula(session.capture(), { sheetId, row: 1, column: 2, rows: 2, columns: 1 }, '=A1:A2*5'));
    session.execute(commitCseArrayFormula(session.capture(), { sheetId, row: 1, column: 3, rows: 1, columns: 1 }, '=SUM(A1:A2*5)'));
    const calculated = recalc(session.active);
    validateWorkbook(calculated);

    // .exlt v1 round-trip
    const saved = await saveNativePackage(calculated);
    const loaded = await loadNativePackage(saved);
    expect(findCell(loaded.sheets[0]!, { row: 1, column: 2 })?.content).toEqual({
      kind: 'formula',
      source: '=A1:A2*5',
      arrayExtent: { rows: 2, columns: 1 },
    });
    expect(findCell(loaded.sheets[0]!, { row: 1, column: 3 })?.content).toEqual({
      kind: 'formula',
      source: '=SUM(A1:A2*5)',
      arrayExtent: { rows: 1, columns: 1 },
    });

    // OOXML XLSX export -> NO cm="1", NO xl/metadata.xml
    const exported = await writeXlsx(calculated);
    const parts = await readProbeParts(exported.blob);
    expect(parts.has('xl/metadata.xml')).toBe(false);
    const sheetXml = decode(parts.get('xl/worksheets/sheet1.xml'));
    expect(sheetXml).toContain('<f t="array" ref="B1:B2">A1:A2*5</f>');
    expect(sheetXml).toContain('<f t="array" ref="C1">SUM(A1:A2*5)</f>');
    expect(sheetXml).not.toContain('cm="1"');

    // Re-import -> NO array-formula or unsupported-formulas warnings
    const reimported = await importXlsx(exported.blob);
    expect(reimported.report.has('array-formula')).toBe(false);
    expect(reimported.report.has('unsupported-formulas')).toBe(false);
    expect(findCell(reimported.document.sheets[0]!, { row: 1, column: 2 })?.content).toEqual({
      kind: 'formula',
      source: '=A1:A2*5',
      arrayExtent: { rows: 2, columns: 1 },
    });
    expect(findCell(reimported.document.sheets[0]!, { row: 1, column: 3 })?.content).toEqual({
      kind: 'formula',
      source: '=SUM(A1:A2*5)',
      arrayExtent: { rows: 1, columns: 1 },
    });

    // Malformed legacy array ref still emits array-formula warning
    const malformedPkg = await writeProbeParts(new Map([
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
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
      )],
      ['xl/worksheets/sheet1.xml', encode(
        '<?xml version="1.0" encoding="UTF-8"?>' +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<sheetData><row r="1"><c r="A1"><f t="array" ref="B1:B2">1+1</f><v>2</v></c></row></sheetData></worksheet>',
      )],
    ]));
    const malformed = await importXlsx(malformedPkg);
    expect(malformed.report.has('array-formula')).toBe(true);
  });
});
