import { describe, expect, it } from 'vitest';
import { createPivotTable, updatePivotLayout } from '../../src/application/pivot-commands';
import { WorkbookSession } from '../../src/application/workbook-session';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { readProbeParts } from '../../src/persistence/bounded-zip';
import { importXlsx, inspectXlsxExport, writeXlsx } from '../../src/persistence/xlsx';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

async function partsOf(blob: Blob): Promise<ReadonlyMap<string, string>> {
  const raw = await readProbeParts(blob);
  return new Map([...raw].map(([name, bytes]) => [name, new TextDecoder().decode(bytes)]));
}

describe('XLSX export parity: Live PivotTables & PivotCaches', () => {
  it('round-trips a table-backed PivotTable with rows, columns, page filter, multiple aggregations, showValuesAs, layout, and styles', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Sales',
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Region' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Category' } },
          { id: makeId(), row: 1, column: 3, content: { kind: 'text', value: 'Year' } },
          { id: makeId(), row: 1, column: 4, content: { kind: 'text', value: 'Revenue' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'East' } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'text', value: 'Furniture' } },
          { id: makeId(), row: 2, column: 3, content: { kind: 'number', value: 2024 } },
          { id: makeId(), row: 2, column: 4, content: { kind: 'number', value: 100 } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'East' } },
          { id: makeId(), row: 3, column: 2, content: { kind: 'text', value: 'Tech' } },
          { id: makeId(), row: 3, column: 3, content: { kind: 'number', value: 2025 } },
          { id: makeId(), row: 3, column: 4, content: { kind: 'number', value: 300 } },
          { id: makeId(), row: 4, column: 1, content: { kind: 'text', value: 'West' } },
          { id: makeId(), row: 4, column: 2, content: { kind: 'text', value: 'Furniture' } },
          { id: makeId(), row: 4, column: 3, content: { kind: 'number', value: 2025 } },
          { id: makeId(), row: 4, column: 4, content: { kind: 'number', value: 200 } },
        ],
      }],
      names: [{
        id: makeId(),
        name: 'SalesTable',
        area: { sheetId, row: 1, column: 1, rows: 4, columns: 4 },
        isTable: true,
        design: { style: 'TableStyleMedium2', headerRow: true, totalRow: false, filterButton: true },
      }],
    };
    const tableId = doc.names[0]!.id;
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'table', tableId },
      target: { sheetId, row: 1, column: 6 },
      filters: [{ fieldName: 'Year', hiddenItems: ['2024'] }],
      rows: [{ fieldName: 'Category', sort: { direction: 'desc' }, subtotal: 'none' }],
      columns: [{ fieldName: 'Region', sort: { direction: 'asc' } }],
      values: [
        { id: makeId(), fieldName: 'Revenue', aggregation: 'sum', numberFormat: '$#,##0' },
        { id: makeId(), fieldName: 'Revenue', customName: '% Share', aggregation: 'sum', showValuesAs: 'percentOfGrandTotal', numberFormat: '0.0%' },
      ],
      reportLayout: 'tabular',
      subtotals: 'bottom',
      grandTotals: { rows: true, columns: false },
      style: 'PivotStyleMedium7',
      styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: true, bandedColumns: false },
    }, makeId));

    const inspected = inspectXlsxExport(session.active);
    expect(inspected.has('pivots')).toBe(false);
    expect(inspected.issues.find(i => i.code === 'omitted-objects')?.detail).not.toContain('Pivots');

    const { blob, report } = await writeXlsx(session.active);
    expect(report.has('pivots')).toBe(false);
    const parts = await partsOf(blob);

    expect(parts.get('[Content_Types].xml')).toContain('PartName="/xl/pivotTables/pivotTable1.xml"');
    expect(parts.get('[Content_Types].xml')).toContain('PartName="/xl/pivotCache/pivotCacheDefinition1.xml"');
    expect(parts.get('[Content_Types].xml')).toContain('PartName="/xl/pivotCache/pivotCacheRecords1.xml"');
    expect(parts.get('xl/workbook.xml')).toContain('<pivotCaches><pivotCache cacheId="1"');
    expect(parts.get('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('<worksheetSource name="SalesTable"/>');
    expect(parts.get('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('refreshOnLoad="1"');

    const ptXml = parts.get('xl/pivotTables/pivotTable1.xml')!;
    expect(ptXml).toContain('applyWidthHeightFormats="0"');
    expect(ptXml).toContain('compact="0"');
    expect(ptXml).toContain('outline="0"');
    expect(ptXml).toContain('showDataAs="percentOfTotal"');
    expect(ptXml).toContain('name="PivotStyleMedium7"');
    expect(ptXml).toContain('showRowStripes="1"');

    const reimported = await importXlsx(blob, { makeId });
    expect(reimported.report.has('pivots')).toBe(false);
    expect(reimported.document.pivots).toHaveLength(1);
    const got = reimported.document.pivots![0]!;
    expect(got.source.kind).toBe('table');
    expect(got.reportLayout).toBe('tabular');
    expect(got.subtotals).toBe('bottom');
    expect(got.grandTotals).toEqual({ rows: true, columns: false });
    expect(got.style).toBe('PivotStyleMedium7');
    expect(got.styleOptions).toMatchObject({ bandedRows: true, bandedColumns: false });
    expect(got.rows[0]).toMatchObject({ fieldName: 'Category', sort: { direction: 'desc' }, subtotal: 'none' });
    expect(got.columns[0]).toMatchObject({ fieldName: 'Region', sort: { direction: 'asc' } });
    expect(got.filters[0]).toMatchObject({ fieldName: 'Year', hiddenItems: ['2024'] });
    expect(got.values).toHaveLength(2);
    expect(got.values[0]).toMatchObject({ fieldName: 'Revenue', aggregation: 'sum', numberFormat: '$#,##0' });
    expect(got.values[1]).toMatchObject({ customName: '% Share', showValuesAs: 'percentOfGrandTotal', numberFormat: '0.0%' });
  });

  it('round-trips a range-backed PivotTable with outline layout and multiple aggregations', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Data',
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Team' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Score' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Alpha' } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 10 } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'Beta' } },
          { id: makeId(), row: 3, column: 2, content: { kind: 'number', value: 20 } },
        ],
      }],
    };
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 3, columns: 2 } },
      target: { sheetId, row: 1, column: 4 },
      rows: [{ fieldName: 'Team' }],
      values: [
        { id: makeId(), fieldName: 'Score', aggregation: 'average' },
        { id: makeId(), fieldName: 'Score', aggregation: 'count' },
      ],
      reportLayout: 'outline',
      valuesInRows: true,
    }, makeId));

    const { blob, report } = await writeXlsx(session.active);
    expect(report.has('pivots')).toBe(false);
    const parts = await partsOf(blob);
    expect(parts.get('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('<worksheetSource ref="A1:B3" sheet="Data"/>');

    const reimported = await importXlsx(blob, { makeId });
    expect(reimported.report.has('pivots')).toBe(false);
    const got = reimported.document.pivots![0]!;
    expect(got.source.kind).toBe('range');
    expect(got.reportLayout).toBe('outline');
    expect(got.valuesInRows).toBe(true);
    expect(got.values.map(v => v.aggregation)).toEqual(['average', 'count']);
  });

  it('emits accurate ECMA-376 <sharedItems> type metadata for mixed, numeric, integer, and blank fields', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Orders',
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Product' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Units' } },
          { id: makeId(), row: 1, column: 3, content: { kind: 'text', value: 'Price' } },
          { id: makeId(), row: 1, column: 4, content: { kind: 'text', value: 'Note' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Chair' } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 2 } },
          { id: makeId(), row: 2, column: 3, content: { kind: 'number', value: 19.5 } },
          { id: makeId(), row: 2, column: 4, content: { kind: 'text', value: 'OK' } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'number', value: 10 } },
          { id: makeId(), row: 3, column: 2, content: { kind: 'number', value: 5 } },
          { id: makeId(), row: 3, column: 3, content: { kind: 'number', value: 20.25 } },
        ],
      }],
    };
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 3, columns: 4 } },
      target: { sheetId, row: 1, column: 6 },
      rows: [{ fieldName: 'Product' }],
      values: [{ id: makeId(), fieldName: 'Units', aggregation: 'sum' }],
    }, makeId));

    const { blob } = await writeXlsx(session.active);
    const parts = await partsOf(blob);
    const cacheXml = parts.get('xl/pivotCache/pivotCacheDefinition1.xml')!;
    expect(cacheXml).toContain('<cacheField name="Product" numFmtId="0"><sharedItems containsMixedTypes="1" containsNumber="1" containsInteger="1" minValue="10" maxValue="10" count="2">');
    expect(cacheXml).toContain('<cacheField name="Units" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="2" maxValue="5"/></cacheField>');
    expect(cacheXml).toContain('<cacheField name="Price" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="19.5" maxValue="20.25"/></cacheField>');
    expect(cacheXml).toContain('<cacheField name="Note" numFmtId="0"><sharedItems containsBlank="1"/></cacheField>');
  });

  it('sets useAutoFormatting="0" and applyWidthHeightFormats="0" when custom row heights overlap the pivot range', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Orders',
        rows: [{ index: 2, size: 120, hidden: false }],
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Product' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Units' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Chair' } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 5 } },
        ],
      }],
    };
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 2, columns: 2 } },
      target: { sheetId, row: 1, column: 5 },
      rows: [{ fieldName: 'Product' }],
      values: [{ id: makeId(), fieldName: 'Units', aggregation: 'sum' }],
    }, makeId));

    const { blob } = await writeXlsx(session.active);
    const parts = await partsOf(blob);
    const cacheXml = parts.get('xl/pivotCache/pivotCacheDefinition1.xml')!;
    expect(cacheXml).not.toContain('refreshOnLoad="1"');
    const ptXml = parts.get('xl/pivotTables/pivotTable1.xml')!;
    expect(ptXml).toContain('applyWidthHeightFormats="0"');
    expect(ptXml).toContain('useAutoFormatting="0"');
  });

  it('emits sorted <pivotField> items plus valid <rowItems> and <colItems> matching Excel layout', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Orders',
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Category' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Region' } },
          { id: makeId(), row: 1, column: 3, content: { kind: 'text', value: 'Revenue' } },
          // Deliberately unsorted source order: Stationery -> Furniture -> Accessories
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Stationery' } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'text', value: 'West' } },
          { id: makeId(), row: 2, column: 3, content: { kind: 'number', value: 100 } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'Furniture' } },
          { id: makeId(), row: 3, column: 2, content: { kind: 'text', value: 'East' } },
          { id: makeId(), row: 3, column: 3, content: { kind: 'number', value: 200 } },
          { id: makeId(), row: 4, column: 1, content: { kind: 'text', value: 'Accessories' } },
          { id: makeId(), row: 4, column: 2, content: { kind: 'text', value: 'North' } },
          { id: makeId(), row: 4, column: 3, content: { kind: 'number', value: 300 } },
        ],
      }],
    };
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 4, columns: 3 } },
      target: { sheetId, row: 1, column: 6 },
      rows: [{ fieldName: 'Category' }],
      columns: [{ fieldName: 'Region' }],
      values: [{ id: makeId(), fieldName: 'Revenue', aggregation: 'sum' }],
    }, makeId));

    const { blob } = await writeXlsx(session.active);
    const parts = await partsOf(blob);
    const ptXml = parts.get('xl/pivotTables/pivotTable1.xml')!;
    // sharedItems indices are 0=Stationery, 1=Furniture, 2=Accessories; sorted ascending => 2, 1, 0
    expect(ptXml).toContain('<item x="2"/><item x="1"/><item x="0"/><item t="default"/>');
    expect(ptXml).toContain('<rowItems count="4"><i><x v="2"/></i><i><x v="1"/></i><i><x/></i><i t="grand"><x/></i></rowItems>');
    expect(ptXml).toContain('<colItems count="4">');
    expect(ptXml).toContain('sortType="ascending"');

    // Live PivotTable export strips dark-mode UI fills so Excel renders PivotStyleMedium9 natively
    const stylesXml = parts.get('xl/styles.xml')!;
    expect(stylesXml).not.toContain('1F3A52');
    expect(stylesXml).not.toContain('15293A');
  });

  it('round-trips rowHeaderCaption, colHeaderCaption, and outer valuesPosition (x="-2" first)', async () => {
    let nextId = 1;
    const makeId = () => `id-${nextId++}`;
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Orders',
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Category' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Region' } },
          { id: makeId(), row: 1, column: 3, content: { kind: 'text', value: 'Amount' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Stationery' } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'text', value: 'West' } },
          { id: makeId(), row: 2, column: 3, content: { kind: 'number', value: 100 } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'Furniture' } },
          { id: makeId(), row: 3, column: 2, content: { kind: 'text', value: 'East' } },
          { id: makeId(), row: 3, column: 3, content: { kind: 'number', value: 200 } },
        ],
      }],
    };
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 3, columns: 3 } },
      target: { sheetId, row: 1, column: 6 },
      rows: [{ fieldName: 'Category' }],
      columns: [{ fieldName: 'Region' }],
      values: [
        { id: makeId(), fieldName: 'Amount', aggregation: 'sum' },
        { id: makeId(), fieldName: 'Amount', customName: 'Count Amount', aggregation: 'count' },
      ],
      valuesInRows: true,
      valuesPosition: 0,
      rowHeaderCaption: 'Cat Caption',
      colHeaderCaption: 'Reg Caption',
    }, makeId));

    const { blob } = await writeXlsx(session.active);
    const parts = await partsOf(blob);
    const ptXml = parts.get('xl/pivotTables/pivotTable1.xml')!;
    expect(ptXml).toContain('rowHeaderCaption="Cat Caption"');
    expect(ptXml).toContain('colHeaderCaption="Reg Caption"');
    expect(ptXml).toMatch(/<rowFields count="2"><field x="-2"\/>/);

    const reimported = await importXlsx(blob);
    expect(reimported.report.has('pivots')).toBe(false);
    const rePivot = reimported.document.pivots![0]!;
    expect(rePivot.rowHeaderCaption).toBe('Cat Caption');
    expect(rePivot.colHeaderCaption).toBe('Reg Caption');
    expect(rePivot.valuesInRows).toBe(true);
    expect(rePivot.valuesPosition).toBe(0);
  });

  it('round-trips Sprint 6.3 PivotTable Options attributes in OOXML', async () => {
    let nextId = 1;
    const makeId = () => `opt-${nextId++}`;
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Orders',
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Category' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Amount' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'Books' } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 42 } },
        ],
      }],
    };
    const session = new WorkbookSession(doc, { makeId });
    session.execute(createPivotTable(session.capture(), {
      source: { kind: 'range', area: { sheetId, row: 1, column: 1, rows: 2, columns: 2 } },
      target: { sheetId, row: 1, column: 4 },
      rows: [{ fieldName: 'Category' }],
      values: [{ id: makeId(), fieldName: 'Amount', aggregation: 'sum' }],
    }, makeId));
    const pivotId = session.active.pivots![0]!.id;
    session.execute(updatePivotLayout(session.capture(), pivotId, {
      mergeLabels: true,
      compactIndent: 3,
      filterLayout: 'overThenDown',
      filterFieldsPerColumn: 2,
      showErrorCells: true,
      errorCellText: 'ERR',
      showEmptyCells: false,
      emptyCellText: '--',
      useCustomLists: false,
      showTooltips: false,
      hideValuesRow: true,
      showEmptyLabels: false,
      fieldListSort: 'alpha',
      printExpandCollapseButtons: true,
      repeatRowLabelsOnPrint: true,
      setPrintTitles: true,
      enableShowDetails: false,
      refreshOnOpen: false,
      altTextTitle: 'Pivot Alt',
      altTextDescription: 'Pivot Alt Desc',
    }, makeId));

    const { blob } = await writeXlsx(session.active);
    const parts = await partsOf(blob);
    const ptXml = parts.get('xl/pivotTables/pivotTable1.xml')!;
    expect(ptXml).toContain('mergeItem="1"');
    expect(ptXml).toContain('indent="3"');
    expect(ptXml).toContain('pageOverThenDown="1"');
    expect(ptXml).toContain('pageWrap="2"');
    expect(ptXml).toContain('showError="1"');
    expect(ptXml).toContain('errorCaption="ERR"');
    expect(ptXml).toContain('showMissing="0"');
    expect(ptXml).toContain('useCustomLists="0"');
    expect(ptXml).toContain('fieldListSortAscending="1"');
    expect(ptXml).toContain('enableDrill="0"');
    expect(ptXml).toContain('printDrill="1"');
    expect(ptXml).toContain('fieldPrintTitles="1"');
    expect(ptXml).toContain('itemPrintTitles="1"');
    expect(ptXml).toContain('altTextTitle="Pivot Alt"');
    expect(ptXml).toContain('altTextDescription="Pivot Alt Desc"');

    const reimported = await importXlsx(blob);
    const rePivot = reimported.document.pivots![0]!;
    expect(rePivot.mergeLabels).toBe(true);
    expect(rePivot.compactIndent).toBe(3);
    expect(rePivot.filterLayout).toBe('overThenDown');
    expect(rePivot.filterFieldsPerColumn).toBe(2);
    expect(rePivot.showErrorCells).toBe(true);
    expect(rePivot.errorCellText).toBe('ERR');
    expect(rePivot.showEmptyCells).toBe(false);
    expect(rePivot.emptyCellText).toBe('--');
    expect(rePivot.useCustomLists).toBe(false);
    expect(rePivot.showTooltips).toBe(false);
    expect(rePivot.hideValuesRow).toBe(true);
    expect(rePivot.showEmptyLabels).toBe(false);
    expect(rePivot.fieldListSort).toBe('alpha');
    expect(rePivot.printExpandCollapseButtons).toBe(true);
    expect(rePivot.repeatRowLabelsOnPrint).toBe(true);
    expect(rePivot.setPrintTitles).toBe(true);
    expect(rePivot.enableShowDetails).toBe(false);
    expect(rePivot.altTextTitle).toBe('Pivot Alt');
    expect(rePivot.altTextDescription).toBe('Pivot Alt Desc');
    expect(ptXml).toContain('preserveFormatting="1"');

    // Verify preserveFormatting="0" round-trips cleanly
    session.execute(updatePivotLayout(session.capture(), pivotId, { preserveFormatting: false }, makeId));
    const { blob: blobOff } = await writeXlsx(session.active);
    const partsOff = await partsOf(blobOff);
    expect(partsOff.get('xl/pivotTables/pivotTable1.xml')!).toContain('preserveFormatting="0"');
    const reimportedOff = await importXlsx(blobOff);
    expect(reimportedOff.document.pivots![0]!.preserveFormatting).toBe(false);
  });
});
