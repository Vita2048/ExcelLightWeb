import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { expect, it } from 'vitest';
import { pasteText } from '../../src/application/editing-commands';
import { createPivotTable } from '../../src/application/pivot-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { runNativeGeneration } from '../../src/calculation/native-generation';
import { documentLimits, newWorkbook, type CellDocument, type SheetDocument, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts } from '../../src/persistence/bounded-zip';
import { loadNativePackage } from '../../src/persistence/native';
import { importXlsx, inspectXlsxExport, writeXlsx } from '../../src/persistence/xlsx';

let sequence = 0;
const makeId = () => 'export-id-' + (++sequence);

function workbookOf(cells: readonly CellDocument[], sheet?: Partial<SheetDocument>,
  names: WorkbookDocument['names'] = []): WorkbookDocument {
  return {
    id: makeId(), formatVersion: 1, dateSystem: '1900',
    sheets: [{
      id: makeId(), name: 'Sheet1', cells, rows: [], columns: [], merges: [],
      frozenPanes: { rows: 0, columns: 0 }, ...sheet,
    }],
    names,
  };
}

async function partsOf(blob: Blob): Promise<Map<string, string>> {
  const parts = await readProbeParts(blob);
  return new Map([...parts].map(([name, bytes]) => [name, new TextDecoder().decode(bytes)]));
}

it('reports stable ids, omitted metadata, dimensions, stale caches and missing caches before writing', async () => {
  const base = workbookOf([
    { id: makeId(), row: 1, column: 1, content: { kind: 'number', value: 5 } },
    {
      id: makeId(), row: 2, column: 1, content: { kind: 'formula', source: '=WEBSERVICE(B1)' },
      cache: { kind: 'text', value: 'external' }, requiresExternalCalculation: true,
    },
    { id: makeId(), row: 3, column: 1, content: { kind: 'formula', source: '=SUM(B1:B2)' } },
  ], {
    rows: [{ index: 1, size: 600 }],
    columns: [{ index: 1, size: 2000 }],
    filter: { row: 1, column: 1, rows: 3, columns: 2, criteria: [] },
  });
  const sheetId = base.sheets[0]!.id;
  const document: WorkbookDocument = {
    ...base,
    names: [
      { id: makeId(), name: 'Total', area: { sheetId, row: 1, column: 1, rows: 1, columns: 1 } },
      {
        id: makeId(), name: 'SalesTable',
        area: { sheetId, row: 1, column: 1, rows: 2, columns: 2 },
        isTable: true, design: { style: 'TableStyleMedium2', headerRow: true, totalRow: false }, headerLabels: ['A', 'B'],
      },
    ],
  };
  const report = inspectXlsxExport(document);
  for (const code of ['stable-ids', 'unevaluated-formulas', 'omitted-objects',
    'unsupported-formulas', 'python-snapshots', 'dimension-limits',
    'column-width', 'cache-freshness', 'missing-cache']) {
    expect(report.has(code), code).toBe(true);
  }
  expect(report.has('defined-names')).toBe(false);
  expect(report.has('tables')).toBe(false);
  expect(report.has('filter-freeze')).toBe(false);
  expect(report.issues.find(issue => issue.code === 'missing-cache')?.detail).toContain('Sheet1!A3');
  expect(report.has('macros')).toBe(false);
});

it('writes a dimension that includes a cell at the Excel corner', async () => {
  const document = workbookOf([
    { id: makeId(), row: documentLimits.rows, column: documentLimits.columns, content: { kind: 'number', value: 42 } },
  ]);
  const parts = await partsOf((await writeXlsx(document)).blob);
  const sheet = parts.get('xl/worksheets/sheet1.xml')!;
  expect(sheet).toContain('<dimension ref="A1:XFD1048576"/>');
  expect(sheet).toContain('r="XFD1048576"');
  const imported = await importXlsx((await writeXlsx(document)).blob);
  expect(imported.document.sheets[0]!.cells).toEqual([
    expect.objectContaining({ row: documentLimits.rows, column: documentLimits.columns, content: { kind: 'number', value: 42 } }),
  ]);
});

it('writes formula text and caches without evaluating or inventing zero, and asks Excel to recalculate', async () => {
  const document = workbookOf([
    { id: makeId(), row: 1, column: 1, content: { kind: 'formula', source: '=SUM(B1:B2)' }, cache: { kind: 'number', value: 12 } },
    { id: makeId(), row: 2, column: 1, content: { kind: 'formula', source: '=NOW()' } },
    { id: makeId(), row: 1, column: 2, content: { kind: 'number', value: 5 } },
    { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 7 } },
  ]);
  const parts = await partsOf((await writeXlsx(document)).blob);
  const sheet = parts.get('xl/worksheets/sheet1.xml')!;
  expect(sheet).toContain('<f>SUM(B1:B2)</f><v>12</v>');
  const uncached = /<c r="A2"[^>]*>(.*?)<\/c>/u.exec(sheet)?.[1];
  expect(uncached).toBe('<f>NOW()</f>');
  expect(uncached).not.toContain('<v>');
  expect(parts.get('xl/workbook.xml')).not.toContain('calcMode="manual"');
  expect(parts.get('xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
});

it('exports dynamic-array formula spill child text caches with t="str" rather than t="s"', async () => {
  const ownerId = makeId();
  const document = workbookOf([
    {
      id: ownerId,
      row: 1,
      column: 1,
      content: { kind: 'formula', source: '=TAKE(C1:D2,2)' },
      spillExtent: { rows: 2, columns: 1 },
      cache: { kind: 'text', value: 'Row1' },
    },
    {
      id: makeId(),
      row: 2,
      column: 1,
      content: { kind: 'blank' },
      spillOwner: ownerId,
      spillKind: 'formula',
      cache: { kind: 'text', value: 'Row2' },
    },
  ]);
  const { blob } = await writeXlsx(document);
  const parts = await partsOf(blob);
  const sheetXml = parts.get('xl/worksheets/sheet1.xml')!;
  expect(sheetXml).toContain('<c r="A2" t="str"><v>Row2</v></c>');
  expect(sheetXml).not.toContain('<c r="A2" t="s">');
});

it('exports only materialized Python values and never its source, bindings or execution', async () => {
  const source = 'import pandas as pd\nresult = 7';
  const blockId = makeId();
  const uncachedBlockId = makeId();
  const document = workbookOf([
    {
      id: makeId(), row: 1, column: 1,
      content: {
        kind: 'python', blockId, source,
        block: {
          id: blockId, source, bindings: [], status: 'succeeded', hasResult: true,
          lastValue: { kind: 'number', value: 7 }, spillActive: false, placements: [],
        },
      },
      cache: { kind: 'number', value: 7 },
    },
    {
      id: makeId(), row: 2, column: 1,
      content: {
        kind: 'python', blockId: uncachedBlockId, source,
        block: {
          id: uncachedBlockId, source, bindings: [], status: 'never', hasResult: false,
          lastValue: null, spillActive: false, placements: [],
        },
      },
    },
  ]);
  const { blob, report } = await writeXlsx(document);
  const parts = await partsOf(blob);
  for (const text of parts.values()) {
    expect(text).not.toContain('pandas');
    expect(text).not.toContain('result = 7');
  }
  expect(parts.get('xl/worksheets/sheet1.xml')).toContain('<v>7</v>');
  expect(report.has('python-snapshots')).toBe(true);
});

it('exports defined names and sheet autoFilter metadata without omission warnings', async () => {
  const document = workbookOf([
    { id: makeId(), row: 1, column: 1, content: { kind: 'number', value: 1 } },
  ]);
  const sheetId = document.sheets[0]!.id;
  const withMetadata: WorkbookDocument = {
    ...document,
    names: [{ id: makeId(), name: 'Total', area: { sheetId, row: 1, column: 1, rows: 1, columns: 1 } }],
    sheets: [{ ...document.sheets[0]!, filter: { row: 1, column: 1, rows: 1, columns: 1, criteria: [] } }],
  };
  const { blob, report } = await writeXlsx(withMetadata);
  const parts = await partsOf(blob);
  expect(parts.get('xl/workbook.xml')).toContain('<definedNames>');
  expect(parts.get('xl/workbook.xml')).toContain('name="Total"');
  expect(parts.get('xl/worksheets/sheet1.xml')).toContain('<autoFilter ref="A1:A1"');
  expect(report.has('defined-names')).toBe(false);
  expect(report.has('filter-freeze')).toBe(false);
});

it('round trips the showcase workbook content, caches, styles, dimensions and freeze', async () => {
  const source = new Blob([await readFile(new URL('../fixtures/sales/showcase_data.xlsx', import.meta.url))]);
  const first = await importXlsx(source);
  const second = await importXlsx((await writeXlsx(first.document)).blob);
  expect(second.document.sheets.map(sheet => sheet.name)).toEqual(first.document.sheets.map(sheet => sheet.name));
  for (const [index, sheet] of first.document.sheets.entries()) {
    const other = second.document.sheets[index]!;
    expect(other.cells.map(cell => [cell.row, cell.column, cell.content, cell.cache, cell.style]))
      .toEqual(sheet.cells.map(cell => [cell.row, cell.column, cell.content, cell.cache, cell.style]));
    expect(other.rows).toEqual(sheet.rows);
    expect(other.columns).toEqual(sheet.columns);
    expect(other.frozenPanes).toEqual(sheet.frozenPanes);
    expect(other.merges).toEqual(sheet.merges);
  }
});

it('exporting does not mark the workbook saved or clear its dirty state', async () => {
  const session = new WorkbookSession(newWorkbook(makeId), { makeId });
  const basis = session.capture();
  session.execute(pasteText(basis, { sheetId: session.active.sheets[0]!.id, row: 1, column: 1, rows: 1, columns: 1 }, 'Draft', 'all', 'en-US', makeId));
  expect(session.isDirty).toBe(true);
  const savedBefore = session.savedIdentity;
  const undoBefore = session.undoCount;
  const revisionBefore = session.revision;

  await writeXlsx(session.active);

  expect(session.isDirty).toBe(true);
  expect(session.savedIdentity).toBe(savedBefore);
  expect(session.undoCount).toBe(undoBefore);
  expect(session.revision).toBe(revisionBefore);
  expect(session.active.sheets[0]!.cells[0]!.content).toEqual({ kind: 'text', value: 'Draft' });
});

it('round trips whole-column, whole-row, coalesced sheet styles, and explicit normal cell overrides through XLSX', async () => {
  const sheetId = makeId();
  const document: WorkbookDocument = {
    id: makeId(),
    formatVersion: 1,
    dateSystem: '1900',
    names: [],
    sheets: [{
      id: sheetId,
      name: 'Styled',
      cells: [
        { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 5 }, style: {} },
        { id: makeId(), row: 3, column: 2, content: { kind: 'number', value: 10 } },
      ],
      rows: [{ index: 4, size: 32, hidden: false, style: { italic: true, textRgb: 'FF0000' } }],
      columns: [
        { index: 2, hidden: false, style: { bold: true, fillRgb: 'FFFF00' } },
        { index: 3, hidden: false, style: { bold: true, fillRgb: 'FFFF00' } },
      ],
      merges: [],
      frozenPanes: { rows: 0, columns: 0 },
    }],
  };
  const { blob, report } = await writeXlsx(document);
  const parts = await partsOf(blob);
  const sheetXml = parts.get('xl/worksheets/sheet1.xml')!;
  expect(sheetXml).toContain('<col min="2" max="3"');
  expect(sheetXml).toContain('customFormat="1"');
  expect(report.has('axis-styles')).toBe(false);

  const reimported = await importXlsx(blob);
  expect(reimported.report.has('axis-styles')).toBe(false);
  const reSheet = reimported.document.sheets[0]!;
  expect(reSheet.columns).toEqual(document.sheets[0]!.columns);
  expect(reSheet.rows).toEqual(document.sheets[0]!.rows);
  expect(reSheet.cells.find(c => c.row === 2 && c.column === 2)?.style).toEqual({});
  expect(reSheet.cells.find(c => c.row === 3 && c.column === 2)?.style).toBeUndefined();
});

it('exports live PivotTable definitions, caches, and materialized cells without pivot loss warnings', async () => {
  const base = workbookOf([
    { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Region' } },
    { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Sales' } },
    { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'East' } },
    { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 1250 }, style: { numberFormat: '$#,##0.00' } },
    { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'West' } },
    { id: makeId(), row: 3, column: 2, content: { kind: 'formula', source: '=1/0' }, cache: { kind: 'error', value: '#DIV/0!' } },
  ]);
  const sheetId = base.sheets[0]!.id;
  const session = new WorkbookSession(base, { makeId });
  session.execute(createPivotTable(session.capture(), {
    source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 } },
    target: { sheetId, row: 1, column: 5 },
    rows: [{ fieldName: 'Region' }],
    values: [{ id: makeId(), fieldName: 'Sales', aggregation: 'sum', numberFormat: '$#,##0.00' }],
  }, makeId));

  const inspected = inspectXlsxExport(session.active);
  expect(inspected.has('pivots')).toBe(false);

  const { blob, report } = await writeXlsx(session.active);
  expect(report.has('pivots')).toBe(false);

  const parts = await partsOf(blob);
  expect(parts.get('xl/worksheets/sheet1.xml')).toContain('t="e"><v>#DIV/0!</v>');
  expect(parts.has('xl/pivotTables/pivotTable1.xml')).toBe(true);
  expect(parts.has('xl/pivotCache/pivotCacheDefinition1.xml')).toBe(true);
  expect(parts.has('xl/pivotCache/pivotCacheRecords1.xml')).toBe(true);

  const reimported = await importXlsx(blob);
  expect(reimported.report.has('pivots')).toBe(false);
  expect(reimported.document.pivots).toHaveLength(1);
  const sheet = reimported.document.sheets[0]!;
  expect(sheet.cells.find(c => c.row === 1 && c.column === 5)?.content).toEqual({ kind: 'text', value: 'Row Labels' });
  const eastCell = sheet.cells.find(c => c.row === 2 && c.column === 6);
  expect(eastCell?.content).toEqual({ kind: 'number', value: 1250 });
  expect(eastCell?.style?.numberFormat).toBe('$#,##0.00');
  const westCell = sheet.cells.find(c => c.row === 3 && c.column === 6);
  expect(westCell?.cache?.kind === 'error' ? westCell.cache.value : westCell?.content).toBe('#DIV/0!');
});

it('writes exports for the desktop XLSX oracle when S19_XLSX_OUT is set', async () => {
  const output = process.env.S19_XLSX_OUT;
  if (!output) return;
  await mkdir(output, { recursive: true });
  for (const [name, fixture] of [
    ['showcase-web.xlsx', '../fixtures/sales/showcase_data.xlsx'],
    ['styles-web.xlsx', '../fixtures/interchange/DesktopStyles.xlsx'],
  ] as const) {
    const { document } = await importXlsx(new Blob([await readFile(new URL(fixture, import.meta.url))]));
    const { blob } = await writeXlsx(document);
    await writeFile(join(output, name), new Uint8Array(await blob.arrayBuffer()));
  }
});

it('exports dynamic array formulas with xl/metadata.xml and round-trips spills, caches, and styles cleanly', async () => {
  const anchorId = makeId();
  const doc = workbookOf([
    {
      id: anchorId, row: 1, column: 1,
      content: { kind: 'formula', source: '=SEQUENCE(2,3)' },
      cache: { kind: 'number', value: 1 },
      spillExtent: { rows: 2, columns: 3 },
      style: { bold: true },
    },
    { id: makeId(), row: 1, column: 2, content: { kind: 'blank' }, spillOwner: anchorId, spillKind: 'formula', cache: { kind: 'number', value: 2 }, style: { numberFormat: '0.0' } },
    { id: makeId(), row: 1, column: 3, content: { kind: 'blank' }, spillOwner: anchorId, spillKind: 'formula', cache: { kind: 'number', value: 3 } },
    { id: makeId(), row: 2, column: 1, content: { kind: 'blank' }, spillOwner: anchorId, spillKind: 'formula', cache: { kind: 'number', value: 4 } },
    { id: makeId(), row: 2, column: 2, content: { kind: 'blank' }, spillOwner: anchorId, spillKind: 'formula', cache: { kind: 'number', value: 5 } },
    { id: makeId(), row: 2, column: 3, content: { kind: 'blank' }, spillOwner: anchorId, spillKind: 'formula', cache: { kind: 'number', value: 6 } },
    { id: makeId(), row: 4, column: 1, content: { kind: 'text', value: 'North' } },
    { id: makeId(), row: 4, column: 2, content: { kind: 'number', value: 100 } },
    { id: makeId(), row: 5, column: 1, content: { kind: 'text', value: 'South' } },
    { id: makeId(), row: 5, column: 2, content: { kind: 'number', value: 250 } },
    {
      id: makeId(), row: 4, column: 4,
      content: { kind: 'formula', source: '=INDEX(SORTBY(A4:A5,B4:B5,-1),1)' },
      cache: { kind: 'text', value: 'South' },
    },
  ]);

  const { blob } = await writeXlsx(doc);
  const parts = await partsOf(blob);
  expect(parts.has('xl/metadata.xml')).toBe(true);
  expect(parts.get('xl/metadata.xml')).toContain('XLDAPR');
  expect(parts.get('xl/metadata.xml')).toContain('fDynamic="1"');
  expect(parts.get('[Content_Types].xml')).toContain('sheetMetadata+xml');
  expect(parts.get('xl/_rels/workbook.xml.rels')).toContain('relationships/sheetMetadata');

  const sheetXml = parts.get('xl/worksheets/sheet1.xml')!;
  expect(sheetXml).toContain('<c r="A1" s="1" cm="1"><f t="array" ref="A1:C2">_xlfn.SEQUENCE(2,3)</f><v>1</v></c>');
  expect(sheetXml).toContain('<c r="D4" cm="1" t="str"><f t="array" ref="D4">INDEX(_xlfn.SORTBY(A4:A5,B4:B5,-1),1)</f><v>South</v></c>');

  const reimported = await importXlsx(blob);
  expect(reimported.report.has('array-formula')).toBe(false);
  expect(reimported.report.has('unsupported-formulas')).toBe(false);
  const sheet = reimported.document.sheets[0]!;
  const a1 = sheet.cells.find(c => c.row === 1 && c.column === 1)!;
  expect(a1.spillExtent).toEqual({ rows: 2, columns: 3 });
  expect(a1.requiresExternalCalculation).toBeUndefined();
  const b1 = sheet.cells.find(c => c.row === 1 && c.column === 2)!;
  expect(b1.spillOwner).toBe(a1.id);
  expect(b1.spillKind).toBe('formula');
  expect(b1.cache).toEqual({ kind: 'number', value: 2 });
  expect(b1.style?.numberFormat).toBe('0.0');
  const d4 = sheet.cells.find(c => c.row === 4 && c.column === 4)!;
  expect(d4.requiresExternalCalculation).toBeUndefined();

  const recalc = runNativeGeneration(reimported.document, 'workbook');
  expect(recalc.updates.find(u => u.target.row === 4 && u.target.column === 4)?.cache)
    .toEqual({ kind: 'text', value: 'South' });
  expect(recalc.updates.find(u => u.target.row === 1 && u.target.column === 1)?.spill?.rows).toBe(2);
});

it('omits xl/metadata.xml when exporting a workbook with no dynamic array formulas', async () => {
  const doc = workbookOf([
    { id: makeId(), row: 1, column: 1, content: { kind: 'number', value: 10 } },
    { id: makeId(), row: 2, column: 1, content: { kind: 'formula', source: '=SUM(A1:A1)' }, cache: { kind: 'number', value: 10 } },
  ]);
  const parts = await partsOf((await writeXlsx(doc)).blob);
  expect(parts.has('xl/metadata.xml')).toBe(false);
  expect(parts.get('[Content_Types].xml')).not.toContain('sheetMetadata');
  expect(parts.get('xl/_rels/workbook.xml.rels')).not.toContain('sheetMetadata');
});

it('exports HeliosGrid PlantsTable totalsRowLabel and totalsRowFormula cleanly and re-imports', async () => {
  const bytes = await readFile(new URL('../../docs/showcase/HeliosGrid.exlt', import.meta.url));
  const document = await loadNativePackage(new Blob([bytes]));
  const { blob } = await writeXlsx(document);
  const parts = await partsOf(blob);

  const table2Xml = parts.get('xl/tables/table2.xml')!;
  expect(table2Xml).toBeDefined();
  expect(table2Xml).toContain('totalsRowCount="1"');
  expect(table2Xml).toContain('<tableColumn id="1" name="Site Name" totalsRowLabel="Total"/>');
  expect(table2Xml).toContain(
    '<tableColumn id="4" name="Capacity (MW)" totalsRowFunction="custom"><totalsRowFormula>SUBTOTAL(109,D2:D17)</totalsRowFormula></tableColumn>',
  );
  expect(table2Xml).toContain(
    '<tableColumn id="5" name="Annual Output (GWh)" totalsRowFunction="custom"><totalsRowFormula>SUBTOTAL(109,E2:E17)</totalsRowFormula></tableColumn>',
  );

  const drawing1Xml = parts.get('xl/drawings/drawing1.xml')!;
  expect(drawing1Xml).toBeDefined();
  const solarSp = drawing1Xml.match(/<xdr:sp>(?:(?!<\/xdr:sp>)[\s\S])*?<a:t>SOLAR<\/a:t>[\s\S]*?<\/xdr:sp>/)?.[0];
  expect(solarSp).toContain('lIns="19050" tIns="9525" rIns="19050" bIns="9525"');
  const hydroSp = drawing1Xml.match(/<xdr:sp>(?:(?!<\/xdr:sp>)[\s\S])*?<a:t>HYDRO<\/a:t>[\s\S]*?<\/xdr:sp>/)?.[0];
  expect(hydroSp).toContain('lIns="19050" tIns="9525" rIns="19050" bIns="9525"');
  expect(drawing1Xml).toMatch(/<xdr:pic>[\s\S]*?<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val \d+"\/><\/a:avLst><\/a:prstGeom>[\s\S]*?<\/xdr:pic>/);

  const reimported = await importXlsx(blob);
  expect(reimported.report.has('tables')).toBe(false);
  const plantsTable = reimported.document.names.find(n => n.name === 'PlantsTable');
  expect(plantsTable?.isTable).toBe(true);
  expect(plantsTable?.design?.totalRow).toBe(true);
  const reimportedPic = reimported.document.drawings?.find(d => d.kind === 'picture');
  expect(reimportedPic?.kind).toBe('picture');
  expect(reimportedPic?.effects?.borderRadius).toBe('8px');
});
