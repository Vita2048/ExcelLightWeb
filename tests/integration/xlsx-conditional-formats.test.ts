import { BlobWriter, TextReader, ZipReader, ZipWriter, BlobReader, TextWriter } from '@zip.js/zip.js';
import { describe, expect, it } from 'vitest';
import {
  defaultIconSetThresholds,
  type ConditionalFormatRule,
} from '../../src/core/conditional-format';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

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

describe('OOXML XLSX conditional formatting interchange', () => {
  it('round-trips all 10 rule kinds, multi-area sqref, dxfs styles, and x14 dataBar/iconSet extensions without loss warnings', async () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const rules: ConditionalFormatRule[] = [
      {
        id: makeId(),
        priority: 1,
        stopIfTrue: true,
        appliesTo: [
          { row: 1, column: 1, rows: 5, columns: 1 },
          { row: 1, column: 3, rows: 5, columns: 1 },
        ],
        kind: 'cellIs',
        operator: 'between',
        formula1: '10',
        formula2: '=SUM(B1:B5)',
        dxf: {
          fillRgb: 'FFC7CE',
          textRgb: '9C0006',
          bold: true,
          italic: true,
          underline: true,
          strikethrough: true,
          numberFormat: '$#,##0.00',
          borderDetails: { top: { style: 'medium', rgb: '9C0006' } },
        },
      },
      {
        id: makeId(),
        priority: 2,
        appliesTo: [{ row: 1, column: 2, rows: 10, columns: 1 }],
        kind: 'text',
        operator: 'containsText',
        text: 'Urgent',
        dxf: { fillRgb: 'FFEB9C', textRgb: '9C6500' },
      },
      {
        id: makeId(),
        priority: 3,
        appliesTo: [{ row: 1, column: 2, rows: 10, columns: 1 }],
        kind: 'text',
        operator: 'containsBlanks',
        dxf: { fillRgb: 'EDEDED' },
      },
      {
        id: makeId(),
        priority: 4,
        appliesTo: [{ row: 1, column: 4, rows: 10, columns: 1 }],
        kind: 'dateOccurring',
        timePeriod: 'last7Days',
        dxf: { fillRgb: 'C6EFCE', textRgb: '006100' },
      },
      {
        id: makeId(),
        priority: 5,
        appliesTo: [{ row: 1, column: 4, rows: 10, columns: 1 }],
        kind: 'duplicateUnique',
        mode: 'unique',
        dxf: { bold: true },
      },
      {
        id: makeId(),
        priority: 6,
        appliesTo: [{ row: 1, column: 5, rows: 10, columns: 1 }],
        kind: 'topBottom',
        rank: 15,
        bottom: true,
        percent: true,
        dxf: { textRgb: 'C00000' },
      },
      {
        id: makeId(),
        priority: 7,
        appliesTo: [{ row: 1, column: 5, rows: 10, columns: 1 }],
        kind: 'aboveAverage',
        above: false,
        equalAverage: true,
        stdDev: 2,
        dxf: { italic: true },
      },
      {
        id: makeId(),
        priority: 8,
        appliesTo: [{ row: 1, column: 6, rows: 10, columns: 1 }],
        kind: 'formula',
        formula: '=XLOOKUP(F1,$A$1:$A$5,$B$1:$B$5,0)>50',
        dxf: { fillRgb: 'D9E1F2', textRgb: '1F4E79' },
      },
      {
        id: makeId(),
        priority: 9,
        appliesTo: [{ row: 1, column: 7, rows: 10, columns: 1 }],
        kind: 'colorScale',
        stops: [
          { type: 'min', color: 'F8696B' },
          { type: 'percentile', value: '50', color: 'FFEB84' },
          { type: 'max', color: '63BE7B' },
        ],
      },
      {
        id: makeId(),
        priority: 10,
        appliesTo: [{ row: 1, column: 8, rows: 10, columns: 1 }],
        kind: 'dataBar',
        min: { type: 'autoMin' },
        max: { type: 'autoMax' },
        color: '638EC6',
        fillType: 'solid',
        borderColor: '1F4E79',
        negativeColor: 'E05252',
        negativeBorderColor: '7F0000',
        axisPosition: 'midpoint',
        axisColor: 'FFFFFF',
        direction: 'leftToRight',
        showValue: false,
      },
      {
        id: makeId(),
        priority: 11,
        appliesTo: [{ row: 1, column: 9, rows: 10, columns: 1 }],
        kind: 'iconSet',
        iconSet: '4TrafficLights',
        thresholds: [
          { type: 'percent', value: '25', gte: false },
          { type: 'percent', value: '50', gte: true },
          { type: 'formula', value: '=A1*2', gte: true },
        ],
        reverse: true,
        showIconOnly: true,
      },
      {
        id: makeId(),
        priority: 12,
        appliesTo: [{ row: 1, column: 10, rows: 10, columns: 1 }],
        kind: 'iconSet',
        iconSet: '3Stars',
        thresholds: defaultIconSetThresholds('3Stars'),
        reverse: true,
      },
    ];

    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'number', value: 100 } },
        ],
        conditionalFormats: rules,
      }],
    };

    const { blob, report: exportReport } = await writeXlsx(doc);
    expect(exportReport.has('conditional-formats')).toBe(false);
    expect(exportReport.summary).not.toContain('conditional formats');

    const entries = await readZipTextEntries(blob);
    const stylesXml = entries.get('xl/styles.xml')!;
    const sheetXml = entries.get('xl/worksheets/sheet1.xml')!;
    expect(stylesXml).toContain('<dxfs');
    expect(sheetXml).toContain('<conditionalFormatting sqref="A1:A5 C1:C5">');
    expect(sheetXml).toContain('_xlfn.XLOOKUP');
    expect(sheetXml).toContain('<x14:conditionalFormattings>');
    expect(sheetXml).toContain('iconSet="3Stars"');
    expect(sheetXml).toContain('axisPosition="midpoint"');

    const { document: imported, report: importReport } = await importXlsx(blob);
    expect(importReport.has('conditional-formats')).toBe(false);
    const importedRules = imported.sheets[0]!.conditionalFormats ?? [];
    expect(importedRules).toHaveLength(rules.length);

    // Compare semantic equality excluding fresh imported UUIDs
    const stripIds = (list: readonly ConditionalFormatRule[]) => list.map(({ id: _id, ...rest }) => rest);
    expect(stripIds(importedRules)).toEqual(stripIds(rules));
  });

  it('reports conditional-formats loss notices cleanly on unsupported rule types and custom icon overrides', async () => {
    const base = newWorkbook(makeIds());
    const { blob } = await writeXlsx(base);
    const entries = await readZipTextEntries(blob);
    const sheetXml = entries.get('xl/worksheets/sheet1.xml')!.replace(
      '</worksheet>',
      '<conditionalFormatting sqref="A1:A5">' +
      '<cfRule type="unknownFutureType" priority="1"/>' +
      '<cfRule type="iconSet" priority="2"><iconSet iconSet="3TrafficLights1" custom="1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>' +
      '</conditionalFormatting></worksheet>',
    );
    const writer = new ZipWriter(new BlobWriter('application/zip'), { useWebWorkers: false });
    for (const [name, content] of entries) {
      await writer.add(name, new TextReader(name === 'xl/worksheets/sheet1.xml' ? sheetXml : content));
    }
    const modified = await writer.close();

    const { document, report } = await importXlsx(modified);
    expect(report.has('conditional-formats')).toBe(true);
    expect(document.sheets[0]!.conditionalFormats).toHaveLength(1);
    expect(document.sheets[0]!.conditionalFormats![0]!.kind).toBe('iconSet');
  });
});
