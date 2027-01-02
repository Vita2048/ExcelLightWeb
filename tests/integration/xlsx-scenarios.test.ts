import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { BlobReader, BlobWriter, TextReader, TextWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { emptySheet, type WorkbookDocument } from '../../src/core/workbook';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

async function readSheet1Xml(blob: Blob): Promise<string> {
  const reader = new ZipReader(new BlobReader(blob));
  const entries = await reader.getEntries();
  const entry = entries.find(e => e.filename === 'xl/worksheets/sheet1.xml');
  const xml = entry && !entry.directory ? await entry.getData!(new TextWriter()) : '';
  await reader.close();
  return xml;
}

describe('OOXML <scenarios> round-trip', () => {
  it('exports and re-imports scenarios with 0 warnings', async () => {
    const doc: WorkbookDocument = {
      id: 'wb-sc',
      formatVersion: 1,
      dateSystem: '1900',
      names: [],
      sheets: [{
        ...emptySheet('s1', 'Sheet1'),
        cells: [
          { id: 'c1', row: 2, column: 2, content: { kind: 'number', value: 100 } },
          { id: 'c2', row: 4, column: 4, content: { kind: 'number', value: 0.05 } },
        ],
        scenarioCurrent: 1,
        scenarioShow: 1,
        scenarios: [
          {
            id: 'sc-1',
            name: 'Base',
            changingCells: [
              { row: 2, column: 2, rows: 1, columns: 1 },
              { row: 4, column: 4, rows: 1, columns: 1 },
            ],
            values: [
              { row: 2, column: 2, value: '100' },
              { row: 4, column: 4, value: '0.05' },
            ],
            comment: 'Baseline forecast',
            user: 'Analyst',
            locked: true,
            hidden: false,
          },
          {
            id: 'sc-2',
            name: 'Best',
            changingCells: [
              { row: 2, column: 2, rows: 1, columns: 1 },
              { row: 4, column: 4, rows: 1, columns: 1 },
            ],
            values: [
              { row: 2, column: 2, value: '250' },
              { row: 4, column: 4, value: '0.12' },
            ],
            locked: false,
            hidden: true,
          },
        ],
      }],
    };

    const exported = await writeXlsx(doc);
    const xml = await readSheet1Xml(exported.blob);
    expect(xml).toContain('<scenarios current="1" show="1">');
    expect(xml).toContain('<scenario name="Base" locked="1" hidden="0" count="2" user="Analyst" comment="Baseline forecast">');
    expect(xml).toContain('<inputCells r="B2" val="100"/>');
    expect(xml).toContain('<inputCells r="D4" val="0.05"/>');

    const reimported = await importXlsx(exported.blob);
    expect(reimported.report.issues).toEqual([]);
    const sheet = reimported.document.sheets[0]!;
    expect(sheet.scenarioCurrent).toBe(1);
    expect(sheet.scenarioShow).toBe(1);
    expect(sheet.scenarios).toHaveLength(2);
    expect(sheet.scenarios![0]!.name).toBe('Base');
    expect(sheet.scenarios![0]!.comment).toBe('Baseline forecast');
    expect(sheet.scenarios![0]!.user).toBe('Analyst');
    expect(sheet.scenarios![0]!.locked).toBe(true);
    expect(sheet.scenarios![1]!.hidden).toBe(true);
    expect(sheet.scenarios![1]!.values).toEqual([
      { row: 2, column: 2, value: '250' },
      { row: 4, column: 4, value: '0.12' },
    ]);
  });

  it('reports deleted/undone scenario inputCells without aborting import', async () => {
    const base = await writeXlsx({
      id: 'wb-sc-del',
      formatVersion: 1,
      dateSystem: '1900',
      names: [],
      sheets: [{
        ...emptySheet('s1', 'Sheet1'),
        cells: [{ id: 'c1', row: 1, column: 1, content: { kind: 'number', value: 1 } }],
        scenarios: [{
          id: 'sc-1',
          name: 'Partial',
          changingCells: [{ row: 1, column: 1, rows: 1, columns: 1 }],
          values: [{ row: 1, column: 1, value: '10' }],
        }],
      }],
    });

    const reader = new ZipReader(new BlobReader(base.blob));
    const entries = await reader.getEntries();
    const writer = new ZipWriter(new BlobWriter('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'));
    for (const entry of entries) {
      if (entry.directory) continue;
      if (entry.filename === 'xl/worksheets/sheet1.xml') {
        const xml = await entry.getData!(new TextWriter());
        const mutated = xml.replace(
          '<inputCells r="A1" val="10"/>',
          '<inputCells r="A1" val="10"/><inputCells r="B2" val="20" deleted="1"/>',
        );
        await writer.add(entry.filename, new TextReader(mutated));
      } else {
        await writer.add(entry.filename, new BlobReader(await entry.getData!(new BlobWriter())));
      }
    }
    await reader.close();
    const mutatedBlob = await writer.close();

    const imported = await importXlsx(mutatedBlob);
    expect(imported.report.issues.length).toBeGreaterThan(0);
    expect(imported.document.sheets[0]!.scenarios![0]!.values).toEqual([{ row: 1, column: 1, value: '10' }]);
  });

  it('imports Excel 16.0 COM-authored excel_scenarios.xlsx with 0 warnings', async () => {
    const fixturePath = resolve(import.meta.dirname, '../fixtures/interchange/excel_scenarios.xlsx');
    const bytes = readFileSync(fixturePath);
    const { document, report } = await importXlsx(new Blob([bytes]));
    expect(report.issues).toEqual([]);
    const sheet = document.sheets[0]!;
    expect(sheet.scenarios).toHaveLength(2);
    expect(sheet.scenarioCurrent).toBe(0);

    const [base, best] = sheet.scenarios!;
    expect(base!.name).toBe('Base');
    expect(base!.comment).toBe('Baseline');
    expect(base!.locked).toBe(true);
    expect(base!.hidden).toBeUndefined();
    expect(base!.changingCells).toEqual([{ row: 1, column: 1, rows: 1, columns: 2 }]);
    expect(base!.values).toEqual([
      { row: 1, column: 1, value: '100' },
      { row: 1, column: 2, value: '0.05' },
    ]);

    expect(best!.name).toBe('Best');
    expect(best!.comment).toBe('Upside');
    expect(best!.locked).toBeUndefined();
    expect(best!.hidden).toBe(true);
    expect(best!.changingCells).toEqual([{ row: 1, column: 1, rows: 1, columns: 2 }]);
    expect(best!.values).toEqual([
      { row: 1, column: 1, value: '250' },
      { row: 1, column: 2, value: '0.12' },
    ]);
  });
});
