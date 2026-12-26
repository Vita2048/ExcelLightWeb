import { describe, expect, it } from 'vitest';
import { emptySheet, newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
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

describe('XLSX export parity: Excel Tables & User Defined Names', () => {
  it('round-trips Excel Tables with headers, totals, styles, AutoFilter, and sortState', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const document: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Sales',
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Region' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Amount' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'text', value: 'East' } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 120 } },
          { id: makeId(), row: 3, column: 1, content: { kind: 'text', value: 'West' } },
          { id: makeId(), row: 3, column: 2, content: { kind: 'number', value: 80 } },
          { id: makeId(), row: 4, column: 1, content: { kind: 'text', value: 'Total' } },
          { id: makeId(), row: 4, column: 2, content: { kind: 'formula', source: '=SUBTOTAL(109,SalesTbl[Amount])' }, cache: { kind: 'number', value: 200 } },
          { id: makeId(), row: 6, column: 1, content: { kind: 'number', value: 1 } },
          { id: makeId(), row: 6, column: 2, content: { kind: 'number', value: 2 } },
        ],
        filter: {
          row: 1,
          column: 1,
          rows: 3,
          columns: 2,
          criteria: [{ column: 1, allowed: ['East'] }],
          sort: { column: 2, ascending: false },
        },
        sparklineGroups: [{
          id: makeId(),
          type: 'line',
          sparklines: [{ formula: '=B2:B3', location: { row: 2, column: 3 } }],
        }],
      }],
      names: [
        {
          id: makeId(),
          name: 'SalesTbl',
          area: { sheetId, row: 1, column: 1, rows: 4, columns: 2 },
          isTable: true,
          design: {
            style: 'TableStyleMedium7',
            headerRow: true,
            totalRow: true,
            bandedRows: true,
            bandedColumns: true,
            firstColumn: true,
            lastColumn: false,
            filterButton: true,
          },
        },
        {
          id: makeId(),
          name: 'HeaderlessTbl',
          area: { sheetId, row: 6, column: 1, rows: 1, columns: 2 },
          isTable: true,
          design: {
            style: 'TableStyleMedium3',
            headerRow: false,
            totalRow: false,
            filterButton: false,
          },
          headerLabels: ['ColA', 'ColB'],
        },
      ],
    };

    const report = inspectXlsxExport(document);
    expect(report.has('tables')).toBe(false);
    expect(report.issues.find(i => i.code === 'omitted-objects')?.detail).not.toContain('tables');

    const { blob, report: writeReport } = await writeXlsx(document);
    expect(writeReport.has('tables')).toBe(false);
    const parts = await partsOf(blob);

    expect(parts.get('[Content_Types].xml')).toContain('PartName="/xl/tables/table1.xml"');
    expect(parts.get('[Content_Types].xml')).toContain('PartName="/xl/tables/table2.xml"');
    const sheetXml = parts.get('xl/worksheets/sheet1.xml')!;
    expect(sheetXml).not.toContain('<autoFilter');
    const tablePartsPos = sheetXml.indexOf('<tableParts count="2">');
    const extLstPos = sheetXml.indexOf('<extLst>');
    expect(tablePartsPos).toBeGreaterThan(-1);
    expect(extLstPos).toBeGreaterThan(tablePartsPos);

    const table1Xml = parts.get('xl/tables/table1.xml')!;
    expect(table1Xml).toContain('name="SalesTbl"');
    expect(table1Xml).toContain('ref="A1:B4"');
    expect(table1Xml).toContain('totalsRowCount="1"');
    expect(table1Xml).toContain('<tableStyleInfo name="TableStyleMedium7" showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="1"/>');
    expect(table1Xml).toContain('<autoFilter ref="A1:B3">');
    expect(table1Xml).toContain('<filter val="East"/>');
    expect(table1Xml).toContain('<sortState ref="A2:B3">');

    const table2Xml = parts.get('xl/tables/table2.xml')!;
    expect(table2Xml).toContain('headerRowCount="0"');
    expect(table2Xml).toContain('<tableColumn id="1" name="ColA"/>');
    expect(table2Xml).toContain('<tableColumn id="2" name="ColB"/>');

    const reimported = await importXlsx(blob, { makeId });
    expect(reimported.report.has('tables')).toBe(false);
    const salesTbl = reimported.document.names.find(n => n.isTable && n.name === 'SalesTbl')!;
    expect(salesTbl).toBeDefined();
    expect(salesTbl.area).toMatchObject({ row: 1, column: 1, rows: 4, columns: 2 });
    expect(salesTbl.design).toMatchObject({
      style: 'TableStyleMedium7',
      headerRow: true,
      totalRow: true,
      firstColumn: true,
      lastColumn: false,
      bandedRows: true,
      bandedColumns: true,
      filterButton: true,
    });
    const headerless = reimported.document.names.find(n => n.isTable && n.name === 'HeaderlessTbl')!;
    expect(headerless).toBeDefined();
    expect(headerless.design?.headerRow).toBe(false);
    expect(headerless.design?.style).toBe('TableStyleMedium3');
    expect(headerless.headerLabels).toEqual(['ColA', 'ColB']);
    expect(reimported.document.sheets[0]!.filter?.criteria).toEqual([{ column: 1, allowed: ['East'] }]);
    expect(reimported.document.sheets[0]!.filter?.sort).toEqual({ column: 2, ascending: false });
  });

  it('round-trips workbook/sheet defined names, comments, formulas, spill refs, and print names together', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const lists = emptySheet(makeId(), 'Lists');
    const sheet1 = {
      ...base.sheets[0]!,
      name: 'Main',
      pageSetup: {
        printArea: { row: 1, column: 1, rows: 10, columns: 4 },
        printTitles: { repeatRows: { start: 1, end: 1 } },
      },
    };
    const document: WorkbookDocument = {
      ...base,
      sheets: [sheet1, lists],
      names: [
        {
          id: makeId(),
          name: 'TaxRate',
          area: { sheetId: sheet1.id, row: 1, column: 1, rows: 1, columns: 1 },
          comment: 'Global tax',
        },
        {
          id: makeId(),
          name: 'LocalRange',
          scopeSheetId: sheet1.id,
          area: { sheetId: sheet1.id, row: 2, column: 1, rows: 3, columns: 2 },
        },
        {
          id: makeId(),
          name: 'Discount',
          area: { sheetId: sheet1.id, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
          formula: '=0.15',
        },
        {
          id: makeId(),
          name: 'DoubleIt',
          area: { sheetId: sheet1.id, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
          formula: '=LAMBDA(x,x*2)',
        },
        {
          id: makeId(),
          name: 'SpillList',
          area: { sheetId: sheet1.id, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
          formula: "='Lists'!$B$5#",
        },
      ],
    };

    const { blob, report } = await writeXlsx(document);
    expect(report.has('defined-names')).toBe(false);
    const parts = await partsOf(blob);
    const wbXml = parts.get('xl/workbook.xml')!;
    expect(wbXml.match(/<definedNames>/gu)).toHaveLength(1);
    expect(wbXml).toContain('name="_xlnm.Print_Area"');
    expect(wbXml).toContain('name="_xlnm.Print_Titles"');
    expect(wbXml).toContain(`name="TaxRate" comment="Global tax">'Main'!$A$1</definedName>`);
    expect(wbXml).toContain(`name="LocalRange" localSheetId="0">'Main'!$A$2:$B$4</definedName>`);
    expect(wbXml).toContain('name="Discount">0.15</definedName>');
    expect(wbXml).toContain('name="DoubleIt">_xlfn.LAMBDA(x,x*2)</definedName>');
    expect(wbXml).toContain(`name="SpillList">_xlfn.ANCHORARRAY('Lists'!$B$5)</definedName>`);

    const reimported = await importXlsx(blob, { makeId });
    expect(reimported.report.has('defined-names')).toBe(false);
    expect(reimported.document.sheets[0]!.pageSetup?.printArea).toEqual({ row: 1, column: 1, rows: 10, columns: 4 });
    expect(reimported.document.sheets[0]!.pageSetup?.printTitles).toEqual({ repeatRows: { start: 1, end: 1 } });

    const byName = new Map(reimported.document.names.map(n => [n.name, n]));
    expect(byName.get('TaxRate')).toMatchObject({ comment: 'Global tax', area: { row: 1, column: 1, rows: 1, columns: 1 } });
    expect(byName.get('LocalRange')?.scopeSheetId).toBe(reimported.document.sheets[0]!.id);
    expect(byName.get('Discount')?.formula).toBe('=0.15');
    expect(byName.get('DoubleIt')?.formula).toBe('=LAMBDA(x,x*2)');
    expect(byName.get('SpillList')?.formula).toBe("='Lists'!$B$5#");
  });

  it('serializes shorthand [@Col] structured references as OOXML Table[[#This Row],[Col]] on export', async () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheetId = base.sheets[0]!.id;
    const document: WorkbookDocument = {
      ...base,
      sheets: [{
        ...base.sheets[0]!,
        name: 'Orders',
        cells: [
          { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Units' } },
          { id: makeId(), row: 1, column: 2, content: { kind: 'text', value: 'Unit Price' } },
          { id: makeId(), row: 1, column: 3, content: { kind: 'text', value: 'Discount' } },
          { id: makeId(), row: 1, column: 4, content: { kind: 'text', value: 'Revenue' } },
          { id: makeId(), row: 2, column: 1, content: { kind: 'number', value: 10 } },
          { id: makeId(), row: 2, column: 2, content: { kind: 'number', value: 8 } },
          { id: makeId(), row: 2, column: 3, content: { kind: 'number', value: 0.2 } },
          {
            id: makeId(),
            row: 2,
            column: 4,
            content: { kind: 'formula', source: '=[@Units]*[@[Unit Price]]*(1-[@Discount])' },
            cache: { kind: 'number', value: 64 },
          },
        ],
      }],
      names: [{
        id: makeId(),
        name: 'Orders',
        area: { sheetId, row: 1, column: 1, rows: 2, columns: 4 },
        isTable: true,
        design: { style: 'TableStyleMedium2', headerRow: true, totalRow: false, filterButton: true },
      }],
    };

    const { blob } = await writeXlsx(document);
    const parts = await partsOf(blob);
    const sheetXml = parts.get('xl/worksheets/sheet1.xml')!;
    expect(sheetXml).toContain('<f>Orders[[#This Row],[Units]]*Orders[[#This Row],[Unit Price]]*(1-Orders[[#This Row],[Discount]])</f>');
    expect(sheetXml).not.toContain('[@');

    const reimported = await importXlsx(blob, { makeId });
    const d2 = reimported.document.sheets[0]!.cells.find(c => c.row === 2 && c.column === 4);
    expect(d2?.content).toEqual({
      kind: 'formula',
      source: '=[@Units]*[@[Unit Price]]*(1-[@Discount])',
    });
  });
});
