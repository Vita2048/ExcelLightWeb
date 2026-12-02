import { BlobReader, BlobWriter, TextReader, TextWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { describe, expect, it } from 'vitest';
import { defaultIconSetThresholds, type ConditionalFormatRule } from '../../src/core/conditional-format';
import type { SparklineGroup } from '../../src/core/sparkline';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';
import { cfX14ExtensionUri, x14Namespace, xmNamespace } from '../../src/persistence/xlsx/xlsx-conditional-formats';
import { sparklineX14ExtensionUri } from '../../src/persistence/xlsx/xlsx-sparklines';
import { attr, childElements, parseXmlPart } from '../../src/persistence/xlsx/xlsx-xml';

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

describe('OOXML XLSX sparklines interchange', () => {
  it('round-trips line, column, and stacked sparklines with flags, colors, weights, date/custom axes, and cross-sheet refs without warnings', async () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const dataSheetId = makeId();

    const groups: SparklineGroup[] = [
      {
        id: makeId(),
        type: 'line',
        sparklines: [
          { location: { row: 1, column: 6 }, formula: 'A1:D1' },
          { location: { row: 2, column: 6 }, formula: 'A2:D2' },
        ],
        lineWeight: 2.25,
        displayEmptyCellsAs: 'span',
        displayHidden: true,
        rightToLeft: true,
        displayXAxis: true,
        markers: true,
        high: true,
        low: true,
        first: true,
        last: true,
        negative: true,
        dateAxis: true,
        dateAxisRange: 'A3:D3',
        minAxisType: 'custom',
        maxAxisType: 'group',
        manualMin: -25.5,
        colors: {
          series: '5B9BD5',
          negative: 'E05A5A',
          axis: '8E96A4',
          markers: '38BDF8',
          first: '70AD47',
          last: '4ADE80',
          high: 'FFC000',
          low: 'EF4444',
        },
      },
      {
        id: makeId(),
        type: 'column',
        sparklines: [
          { location: { row: 3, column: 6 }, formula: "'Metrics'!B1:E1" },
        ],
        displayEmptyCellsAs: 'zero',
        minAxisType: 'group',
        maxAxisType: 'custom',
        manualMax: 150,
        high: true,
        colors: { series: 'ED7D31', high: 'FFD966' },
      },
      {
        id: makeId(),
        type: 'stacked',
        sparklines: [
          { location: { row: 4, column: 6 }, formula: 'A1:D1' },
        ],
        displayXAxis: true,
        negative: true,
        colors: { series: '70AD47', negative: 'C00000' },
      },
    ];

    const doc: WorkbookDocument = {
      ...base,
      sheets: [
        {
          ...base.sheets[0]!,
          name: 'Summary',
          cells: [
            { id: makeId(), row: 1, column: 1, content: { kind: 'number', value: 10 } },
            { id: makeId(), row: 1, column: 2, content: { kind: 'number', value: 25 } },
            { id: makeId(), row: 1, column: 3, content: { kind: 'number', value: -5 } },
            { id: makeId(), row: 1, column: 4, content: { kind: 'number', value: 40 } },
          ],
          sparklineGroups: groups,
        },
        {
          id: dataSheetId,
          name: 'Metrics',
          cells: [
            { id: makeId(), row: 1, column: 2, content: { kind: 'number', value: 100 } },
            { id: makeId(), row: 1, column: 5, content: { kind: 'number', value: 120 } },
          ],
          rows: [],
          columns: [],
          merges: [],
          frozenPanes: { rows: 0, columns: 0 },
        },
      ],
    };

    const { blob, report: exportReport } = await writeXlsx(doc);
    expect(exportReport.has('sparklines')).toBe(false);

    const entries = await readZipTextEntries(blob);
    const sheetXml = entries.get('xl/worksheets/sheet1.xml')!;
    expect(sheetXml).toContain(`<ext uri="${sparklineX14ExtensionUri}"`);
    expect(sheetXml).toContain('<x14:sparklineGroups');
    expect(sheetXml).toContain('lineWeight="2.25"');
    expect(sheetXml).toContain('manualMin="-25.5"');
    expect(sheetXml).toContain('<dimension ref="A1:F4"/>');

    const { document: imported, report: importReport } = await importXlsx(blob);
    expect(importReport.has('sparklines')).toBe(false);
    const importedGroups = imported.sheets[0]!.sparklineGroups ?? [];
    expect(importedGroups).toHaveLength(groups.length);

    const stripIds = (list: readonly SparklineGroup[]) => list.map(({ id: _id, ...rest }) => rest);
    expect(stripIds(importedGroups)).toEqual(stripIds(groups));
  });

  it('coexists cleanly with x14 conditionalFormattings in a single worksheet <extLst>', async () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const cfRules: ConditionalFormatRule[] = [
      {
        id: makeId(),
        priority: 1,
        appliesTo: [{ row: 1, column: 1, rows: 5, columns: 1 }],
        kind: 'dataBar',
        min: { type: 'autoMin' },
        max: { type: 'autoMax' },
        color: '638EC6',
      },
      {
        id: makeId(),
        priority: 2,
        appliesTo: [{ row: 1, column: 2, rows: 5, columns: 1 }],
        kind: 'iconSet',
        iconSet: '3Stars',
        thresholds: defaultIconSetThresholds('3Stars'),
      },
    ];
    const sparklines: SparklineGroup[] = [
      {
        id: makeId(),
        type: 'column',
        sparklines: [{ location: { row: 1, column: 4 }, formula: 'A1:B1' }],
        high: true,
        colors: { series: '5B9BD5', high: 'FFC000' },
      },
    ];

    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'number', value: 12 } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'number', value: 24 } },
        ],
        conditionalFormats: cfRules,
        sparklineGroups: sparklines,
      }],
    };

    const { blob } = await writeXlsx(doc);
    const entries = await readZipTextEntries(blob);
    const sheetXml = entries.get('xl/worksheets/sheet1.xml')!;
    const { root } = parseXmlPart(new TextEncoder().encode(sheetXml), 'sheet1.xml');
    const wsExtLsts = childElements(root, 'extLst');
    expect(wsExtLsts).toHaveLength(1);
    const wsExts = childElements(wsExtLsts[0], 'ext');
    expect(wsExts.map(ext => attr(ext, 'uri'))).toEqual([cfX14ExtensionUri, sparklineX14ExtensionUri]);
    expect(sheetXml).toContain('<x14:conditionalFormattings>');
    expect(sheetXml).toContain('<x14:sparklineGroups');

    const { document: imported, report } = await importXlsx(blob);
    expect(report.has('conditional-formats')).toBe(false);
    expect(report.has('sparklines')).toBe(false);
    expect(imported.sheets[0]!.conditionalFormats).toHaveLength(2);
    expect(imported.sheets[0]!.sparklineGroups).toHaveLength(1);
    expect(imported.sheets[0]!.sparklineGroups![0]!.type).toBe('column');
    expect(imported.sheets[0]!.sparklineGroups![0]!.sparklines[0]!.location).toEqual({ row: 1, column: 4 });
  });

  it('resolves Office theme and tint colors and reports malformed or duplicate sparklines cleanly', async () => {
    const base = newWorkbook(makeIds());
    const { blob } = await writeXlsx(base);
    const entries = await readZipTextEntries(blob);

    const extBlock =
      `<extLst><ext uri="${sparklineX14ExtensionUri}" xmlns:x14="${x14Namespace}">` +
      `<x14:sparklineGroups xmlns:xm="${xmNamespace}">` +
      // Group 1: theme colors + tint, plus 1 duplicate location and 1 multi-cell bad sqref
      '<x14:sparklineGroup type="line" displayEmptyCellsAs="zero" high="1">' +
      '<x14:colorSeries theme="4"/>' +
      '<x14:colorHigh theme="7" tint="-0.25"/>' +
      '<x14:colorLow theme="99"/>' +
      '<x14:sparklines>' +
      '<x14:sparkline><xm:f>Sheet1!A1:D1</xm:f><xm:sqref>E1</xm:sqref></x14:sparkline>' +
      '<x14:sparkline><xm:f>Sheet1!A2:D2</xm:f><xm:sqref>E1</xm:sqref></x14:sparkline>' +
      '<x14:sparkline><xm:f>Sheet1!A3:D3</xm:f><xm:sqref>E3:E4</xm:sqref></x14:sparkline>' +
      '</x14:sparklines>' +
      '</x14:sparklineGroup>' +
      // Group 2: empty group with no valid items
      '<x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f/><xm:sqref>F1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>' +
      '</x14:sparklineGroups></ext></extLst>';

    const sheetXml = entries.get('xl/worksheets/sheet1.xml')!.replace('</worksheet>', `${extBlock}</worksheet>`);
    const writer = new ZipWriter(new BlobWriter('application/zip'), { useWebWorkers: false });
    for (const [name, content] of entries) {
      await writer.add(name, new TextReader(name === 'xl/worksheets/sheet1.xml' ? sheetXml : content));
    }
    const modified = await writer.close();

    const { document, report } = await importXlsx(modified);
    expect(report.has('sparklines')).toBe(true);
    const groups = document.sheets[0]!.sparklineGroups ?? [];
    expect(groups).toHaveLength(1);
    expect(groups[0]!.colors?.series).toBe('4472C4');
    // Theme 7 (FFC000) shaded by tint -0.25 -> 75% luminance -> BF9000
    expect(groups[0]!.colors?.high).toBe('BF9000');
    expect(groups[0]!.colors?.low).toBeUndefined();
    expect(groups[0]!.sparklines).toEqual([{ location: { row: 1, column: 5 }, formula: 'Sheet1!A1:D1' }]);
  });
});
