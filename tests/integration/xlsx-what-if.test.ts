import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { BlobReader, TextWriter, ZipReader } from '@zip.js/zip.js';
import { calculateNative } from '../../src/calculation/native-calculator';
import { applyFormulaSpillUpdates } from '../../src/core/python-spills';
import { emptySheet, type WorkbookDocument } from '../../src/core/workbook';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

const fixturePath = resolve(import.meta.dirname, '../fixtures/interchange/lo_sc_qa_unit_data_xlsx_data-table_multi-table.xlsx');

function makeIdFactory() {
  let n = 0;
  return () => `id-${++n}`;
}

async function readWorkbookXml(blob: Blob): Promise<string> {
  const reader = new ZipReader(new BlobReader(blob));
  const entries = await reader.getEntries();
  const entry = entries.find(e => e.filename === 'xl/workbook.xml');
  const xml = entry && !entry.directory ? await entry.getData!(new TextWriter()) : '';
  await reader.close();
  return xml;
}

async function readSheet1Xml(blob: Blob): Promise<string> {
  const reader = new ZipReader(new BlobReader(blob));
  const entries = await reader.getEntries();
  const entry = entries.find(e => e.filename === 'xl/worksheets/sheet1.xml');
  const xml = entry && !entry.directory ? await entry.getData!(new TextWriter()) : '';
  await reader.close();
  return xml;
}

describe('XLSX What-If Data Table import/export', () => {
  it('opens lo_sc_qa_unit_data_xlsx_data-table_multi-table.xlsx with 0 warnings and live B4:M15 recalculation', async () => {
    const bytes = readFileSync(fixturePath);
    const { document, report } = await importXlsx(new Blob([bytes]));
    expect(report.issues).toEqual([]);

    const sheet = document.sheets[0]!;
    const anchor = sheet.cells.find(c => c.row === 4 && c.column === 2);
    expect(anchor?.content).toEqual({
      kind: 'formula',
      source: '=TABLE(D1,E1)',
      arrayExtent: { rows: 12, columns: 12 },
    });
    expect(anchor?.cache).toEqual({ kind: 'number', value: 1 });
    const m15 = sheet.cells.find(c => c.row === 15 && c.column === 13);
    expect(m15?.cache).toEqual({ kind: 'number', value: 144 });

    // Live calculation matches 1..144
    const makeId = makeIdFactory();
    const calc = calculateNative(document);
    const updated = applyFormulaSpillUpdates(document, calc.updates, makeId);
    const valAt = (doc: WorkbookDocument, row: number, col: number) => {
      const cell = doc.sheets[0]!.cells.find(c => c.row === row && c.column === col);
      return cell?.cache ?? cell?.content;
    };
    expect(valAt(updated, 4, 2)).toEqual({ kind: 'number', value: 1 });
    expect(valAt(updated, 15, 13)).toEqual({ kind: 'number', value: 144 });

    // Edit corner formula A3 to =D1*E1*2 and verify recalculation
    const edited: WorkbookDocument = {
      ...updated,
      sheets: [{
        ...updated.sheets[0]!,
        cells: updated.sheets[0]!.cells.map(c =>
          c.row === 3 && c.column === 1 ? { ...c, content: { kind: 'formula', source: '=D1*E1*2' } } : c),
      }],
    };
    const recalced = applyFormulaSpillUpdates(edited, calculateNative(edited).updates, makeId);
    expect(valAt(recalced, 15, 13)).toEqual({ kind: 'number', value: 288 });

    // Export -> re-import round-trip emits <f t="dataTable" .../> (never t="array")
    const exported = await writeXlsx(updated);
    const sheetXml = await readSheet1Xml(exported.blob);
    expect(sheetXml).toContain('<f t="dataTable" ref="B4:M15" dt2D="1" dtr="1" r1="D1" r2="E1"/>');
    expect(sheetXml).not.toContain('TABLE(');

    const reimported = await importXlsx(exported.blob);
    expect(reimported.report.issues).toEqual([]);
    const reAnchor = reimported.document.sheets[0]!.cells.find(c => c.row === 4 && c.column === 2);
    expect(reAnchor?.content).toEqual({
      kind: 'formula',
      source: '=TABLE(D1,E1)',
      arrayExtent: { rows: 12, columns: 12 },
    });
  });

  it('round-trips 1-D row, 1-D column data tables and calcMode', async () => {
    const doc: WorkbookDocument = {
      id: 'wb-1d',
      formatVersion: 1,
      dateSystem: '1900',
      calculationMode: 'automaticNoTable',
      names: [],
      sheets: [{
        ...emptySheet('s1', 'Sheet1'),
        cells: [
          { id: 'x', row: 1, column: 1, content: { kind: 'number', value: 5 } },
          // 1-D row table: B4:D4 over A4 (=A1*2) and A5 (=A1^2)
          { id: 'r1', row: 3, column: 2, content: { kind: 'number', value: 2 } },
          { id: 'r2', row: 3, column: 3, content: { kind: 'number', value: 3 } },
          { id: 'rf1', row: 4, column: 1, content: { kind: 'formula', source: '=A1*2' } },
          { id: 'rf2', row: 5, column: 1, content: { kind: 'formula', source: '=A1^2' } },
          {
            id: 'rtbl', row: 4, column: 2,
            content: { kind: 'formula', source: '=TABLE(A1,)', arrayExtent: { rows: 2, columns: 2 } },
            spillExtent: { rows: 2, columns: 2 },
          },
          // 1-D col table: B9:C10 over B8 (=A1+10) and C8 (=A1*3)
          { id: 'cf1', row: 8, column: 2, content: { kind: 'formula', source: '=A1+10' } },
          { id: 'cf2', row: 8, column: 3, content: { kind: 'formula', source: '=A1*3' } },
          { id: 'cv1', row: 9, column: 1, content: { kind: 'number', value: 1 } },
          { id: 'cv2', row: 10, column: 1, content: { kind: 'number', value: 4 } },
          {
            id: 'ctbl', row: 9, column: 2,
            content: { kind: 'formula', source: '=TABLE(,A1)', arrayExtent: { rows: 2, columns: 2 } },
            spillExtent: { rows: 2, columns: 2 },
          },
        ],
      }],
    };

    const calc = applyFormulaSpillUpdates(doc, calculateNative(doc).updates, makeIdFactory());
    const exported = await writeXlsx(calc);
    const wbXml = await readWorkbookXml(exported.blob);
    const sheetXml = await readSheet1Xml(exported.blob);
    expect(wbXml).toContain('calcMode="autoNoTable"');
    expect(sheetXml).toContain('<f t="dataTable" ref="B4:C5" dtr="1" r1="A1"/>');
    expect(sheetXml).toContain('<f t="dataTable" ref="B9:C10" r1="A1"/>');

    const reimported = await importXlsx(exported.blob);
    expect(reimported.report.issues).toEqual([]);
    expect(reimported.document.calculationMode).toBe('automaticNoTable');
    expect(reimported.document.sheets[0]!.cells.find(c => c.row === 4 && c.column === 2)?.content).toEqual({
      kind: 'formula',
      source: '=TABLE(A1,)',
      arrayExtent: { rows: 2, columns: 2 },
    });
    expect(reimported.document.sheets[0]!.cells.find(c => c.row === 9 && c.column === 2)?.content).toEqual({
      kind: 'formula',
      source: '=TABLE(,A1)',
      arrayExtent: { rows: 2, columns: 2 },
    });
  });

  it('reports deleted-ref data tables gracefully without throwing', async () => {
    const base = await writeXlsx({
      id: 'wb-del',
      formatVersion: 1,
      dateSystem: '1900',
      calculationMode: 'manual',
      names: [],
      sheets: [{
        ...emptySheet('s1', 'Sheet1'),
        cells: [
          { id: 'x', row: 1, column: 1, content: { kind: 'number', value: 1 } },
          { id: 'tbl', row: 2, column: 2, content: { kind: 'formula', source: '=TABLE(A1,)', arrayExtent: { rows: 1, columns: 1 } }, cache: { kind: 'number', value: 99 } },
        ],
      }],
    });
    const wbXml = await readWorkbookXml(base.blob);
    expect(wbXml).toContain('calcMode="manual"');

    // Re-zip with del1="1" on the dataTable formula
    const { ZipWriter, BlobWriter, TextReader } = await import('@zip.js/zip.js');
    const reader = new ZipReader(new BlobReader(base.blob));
    const entries = await reader.getEntries();
    const writer = new ZipWriter(new BlobWriter('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'));
    for (const entry of entries) {
      if (entry.directory) continue;
      if (entry.filename === 'xl/worksheets/sheet1.xml') {
        const xml = await entry.getData!(new TextWriter());
        const mutated = xml.replace('<f t="dataTable" ref="B2" dtr="1" r1="A1"/>', '<f t="dataTable" ref="B2" dtr="1" del1="1"/>');
        await writer.add(entry.filename, new TextReader(mutated));
      } else {
        await writer.add(entry.filename, new BlobReader(await entry.getData!(new BlobWriter())));
      }
    }
    await reader.close();
    const mutatedBlob = await writer.close();

    const imported = await importXlsx(mutatedBlob);
    expect(imported.document.calculationMode).toBe('manual');
    expect(imported.report.issues.length).toBeGreaterThan(0);
    expect(imported.document.sheets[0]!.cells.find(c => c.row === 2 && c.column === 2)?.content).toEqual({ kind: 'number', value: 99 });
  });
});
