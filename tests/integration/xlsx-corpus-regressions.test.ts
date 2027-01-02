import { describe, expect, it } from 'vitest';
import { calculateNative } from '../../src/calculation/native-calculator';
import { parseFormula } from '../../src/core/formula-references';
import { isValidWorkbookIdentifier } from '../../src/core/workbook-names';
import { emptySheet, ownDto, type CellDocument, type WorkbookDocument } from '../../src/core/workbook';
import { importXlsx } from '../../src/persistence/xlsx/xlsx-import';
import { writeXlsx } from '../../src/persistence/xlsx/xlsx-export';
import { applyLegacyImplicitIntersection } from '../../src/persistence/xlsx/xlsx-formulas';
import { readProbeParts } from '../../src/persistence/bounded-zip';

async function partsOf(blob: Blob): Promise<ReadonlyMap<string, string>> {
  const raw = await readProbeParts(blob);
  return new Map([...raw].map(([name, bytes]) => [name, new TextDecoder().decode(bytes)]));
}

function workbook(cells: readonly CellDocument[], extra: Partial<WorkbookDocument['sheets'][0]> = {}): WorkbookDocument {
  return ownDto({
    id: 'corpus-regressions',
    formatVersion: 1,
    dateSystem: '1900',
    sheets: [{ ...emptySheet('s1', 'Sheet1'), cells, ...extra }],
    names: [],
  });
}

function evalCell(doc: WorkbookDocument, row: number, column: number) {
  const res = calculateNative(doc, { locale: 'en-US' });
  return res.updates.find(u => u.target.row === row && u.target.column === column)?.cache;
}

describe('Tier A Excel COM corpus regressions', () => {
  it('ignores nested AGGREGATE results and hidden rows per Excel options 0..7', () => {
    const doc = workbook([
      { id: 'c1', row: 1, column: 1, content: { kind: 'number', value: 10 } },
      { id: 'c2', row: 2, column: 1, content: { kind: 'number', value: 20 } },
      { id: 'c3', row: 3, column: 1, content: { kind: 'formula', source: '=AGGREGATE(9,4,A1:A2)' } }, // nested 30
      { id: 'c4', row: 4, column: 1, content: { kind: 'number', value: 40 } },
      // opt 0: ignore nested AGGREGATE (includes hidden row 2 -> 10+20+40 = 70)
      { id: 'f0', row: 1, column: 2, content: { kind: 'formula', source: '=AGGREGATE(9,0,A1:A4)' } },
      // opt 1: ignore nested AGGREGATE & hidden rows (10+40 = 50)
      { id: 'f1', row: 2, column: 2, content: { kind: 'formula', source: '=AGGREGATE(9,1,A1:A4)' } },
      // opt 4: ignore nothing (10+20+30+40 = 100)
      { id: 'f4', row: 3, column: 2, content: { kind: 'formula', source: '=AGGREGATE(9,4,A1:A4)' } },
      // opt 5: ignore hidden rows only, include nested AGGREGATE (10+30+40 = 80)
      { id: 'f5', row: 4, column: 2, content: { kind: 'formula', source: '=AGGREGATE(9,5,A1:A4)' } },
    ], { rows: [{ index: 2, hidden: true }] });

    expect(evalCell(doc, 1, 2)).toEqual({ kind: 'number', value: 70 });
    expect(evalCell(doc, 2, 2)).toEqual({ kind: 'number', value: 50 });
    expect(evalCell(doc, 3, 2)).toEqual({ kind: 'number', value: 100 });
    expect(evalCell(doc, 4, 2)).toEqual({ kind: 'number', value: 80 });
  });

  it('breaks MODE.SNGL / AGGREGATE(13) ties by first occurrence in the range', () => {
    const doc = workbook([
      { id: 'm1', row: 1, column: 1, content: { kind: 'number', value: 77 } },
      { id: 'm2', row: 2, column: 1, content: { kind: 'number', value: 28 } },
      { id: 'm3', row: 3, column: 1, content: { kind: 'number', value: 28 } },
      { id: 'm4', row: 4, column: 1, content: { kind: 'number', value: 77 } },
      { id: 'mf', row: 1, column: 2, content: { kind: 'formula', source: '=AGGREGATE(13,4,A1:A4)' } },
    ]);
    expect(evalCell(doc, 1, 2)).toEqual({ kind: 'number', value: 77 });
  });

  it('returns #VALUE! for MDETERM and MINVERSE when a matrix contains blanks', () => {
    const doc = workbook([
      { id: 'a1', row: 1, column: 1, content: { kind: 'number', value: 1 } },
      { id: 'a2', row: 2, column: 2, content: { kind: 'number', value: 1 } },
      { id: 'det', row: 1, column: 4, content: { kind: 'formula', source: '=MDETERM(A1:B2)' } },
      { id: 'inv', row: 2, column: 4, content: { kind: 'formula', source: '=MINVERSE(A1:B2)' } },
    ]);
    expect(evalCell(doc, 1, 4)).toEqual({ kind: 'error', value: '#VALUE!' });
    expect(evalCell(doc, 2, 4)).toEqual({ kind: 'error', value: '#VALUE!' });
  });

  it('handles mixed text/number lookup_array in XLOOKUP binary ascending search', () => {
    const doc = workbook([
      { id: 'r1', row: 1, column: 2, content: { kind: 'number', value: 0.1 } },
      { id: 'r2', row: 2, column: 2, content: { kind: 'number', value: 0.22 } },
      { id: 'r3', row: 3, column: 2, content: { kind: 'number', value: 0.24 } },
      { id: 'r4', row: 4, column: 2, content: { kind: 'number', value: 0.32 } },
      { id: 'k1', row: 1, column: 3, content: { kind: 'number', value: 9700 } },
      { id: 'k2', row: 2, column: 3, content: { kind: 'text', value: 'xyz' } },
      { id: 'k3', row: 3, column: 3, content: { kind: 'text', value: 'xyz' } },
      { id: 'k4', row: 4, column: 3, content: { kind: 'number', value: 160726 } },
      { id: 'q', row: 1, column: 5, content: { kind: 'number', value: 46523 } },
      { id: 'ans', row: 1, column: 6, content: { kind: 'formula', source: '=XLOOKUP(E1,C1:C4,B1:B4,0,1,2)' } },
    ]);
    expect(evalCell(doc, 1, 6)).toEqual({ kind: 'number', value: 0.22 });
  });

  it('accepts backslash-prefixed Excel table identifiers in structured references', () => {
    expect(isValidWorkbookIdentifier('\\_Prime.1')).toBe(true);
    const parsed = parseFormula("=SUM(\\_Prime.1[calc='#*'#])");
    expect(parsed.structuredReferences).toHaveLength(1);
    expect(parsed.structuredReferences[0]!.table).toBe('\\_Prime.1');
    expect(parsed.structuredReferences[0]!.startColumn).toBe('calc=#*#');
  });

  it('round-trips hidden worksheet visibility through XLSX export and import', async () => {
    const doc = ownDto({
      id: 'hidden-sheet-rt',
      formatVersion: 1 as const,
      dateSystem: '1900' as const,
      sheets: [
        { ...emptySheet('s1', 'HiddenSheet'), hidden: true },
        emptySheet('s2', 'VisibleSheet'),
      ],
      names: [],
    });
    const exported = await writeXlsx(doc);
    const imported = await importXlsx(exported.blob);
    expect(imported.document.sheets.find(s => s.name === 'HiddenSheet')?.hidden).toBe(true);
    expect(imported.document.sheets.find(s => s.name === 'VisibleSheet')?.hidden).toBeUndefined();
    expect(imported.report.issues.some(i => i.code === 'hidden-sheet')).toBe(false);
  });

  it('applies legacy @ implicit intersection on import for non-array scalar formulas', async () => {
    expect(applyLegacyImplicitIntersection('=\\_Prime.1[Name]')).toBe('=\\_Prime.1[@Name]');
    expect(applyLegacyImplicitIntersection('=A1:A10+1')).toBe('=@A1:A10+1');
    expect(applyLegacyImplicitIntersection('=SUM(\\_Prime.1[Name])')).toBe('=SUM(\\_Prime.1[Name])');
    expect(applyLegacyImplicitIntersection('=\\_Prime.1[@Name]')).toBe('=\\_Prime.1[@Name]');
    expect(applyLegacyImplicitIntersection('=\\_Prime.1[#Headers]')).toBe('=\\_Prime.1[#Headers]');
    expect(applyLegacyImplicitIntersection('=@A1:A10')).toBe('=@A1:A10');

    const doc: WorkbookDocument = ownDto({
      id: 'legacy-implicit-intersection',
      formatVersion: 1,
      dateSystem: '1900',
      sheets: [
        {
          ...emptySheet('s1', 'Table'),
          cells: [
            { id: 'h1', row: 1, column: 1, content: { kind: 'text', value: 'Number' } },
            { id: 'h2', row: 1, column: 2, content: { kind: 'text', value: 'Name' } },
            { id: 'r1c1', row: 2, column: 1, content: { kind: 'number', value: 1 } },
            { id: 'r1c2', row: 2, column: 2, content: { kind: 'text', value: 'one' } },
            { id: 'r2c1', row: 3, column: 1, content: { kind: 'number', value: 2 } },
            { id: 'r2c2', row: 3, column: 2, content: { kind: 'text', value: 'two' } },
            { id: 'r3c1', row: 4, column: 1, content: { kind: 'number', value: 3 } },
            { id: 'r3c2', row: 4, column: 2, content: { kind: 'text', value: 'three' } },
          ],
        },
        {
          ...emptySheet('s2', 'Formulas'),
          cells: [
            { id: 'f1', row: 1, column: 1, content: { kind: 'formula', source: '=SUM(\\_Prime.1[Number])' } },
            { id: 'f2', row: 2, column: 1, content: { kind: 'formula', source: '=\\_Prime.1[Name]' } },
            { id: 'f3', row: 3, column: 1, content: { kind: 'formula', source: '=\\_Prime.1[Name]' } },
          ],
        },
      ],
      names: [
        {
          id: 't1',
          name: '\\_Prime.1',
          area: { sheetId: 's1', row: 1, column: 1, rows: 4, columns: 2 },
          isTable: true,
        },
      ],
    });

    const exported = await writeXlsx(doc);
    const imported = await importXlsx(exported.blob);
    const formulaSheet = imported.document.sheets.find(s => s.name === 'Formulas')!;
    const cellFormula = (row: number) => {
      const cell = formulaSheet.cells.find(c => c.row === row && c.column === 1);
      return cell?.content.kind === 'formula' ? cell.content.source : undefined;
    };
    expect(cellFormula(1)).toBe('=SUM(\\_Prime.1[Number])');
    expect(cellFormula(2)).toBe('=\\_Prime.1[@Name]');
    expect(cellFormula(3)).toBe('=\\_Prime.1[@Name]');

    const res = calculateNative(imported.document, { locale: 'en-US' });
    const cacheAt = (row: number) =>
      res.updates.find(u => u.target.sheetId === formulaSheet.id && u.target.row === row && u.target.column === 1)?.cache;
    expect(cacheAt(1)).toEqual({ kind: 'number', value: 6 });
    expect(cacheAt(2)).toEqual({ kind: 'text', value: 'one' });
    expect(cacheAt(3)).toEqual({ kind: 'text', value: 'two' });
  });

  it('omits empty tableStyleInfo name and preserves/encodes multiline table header names on export', async () => {
    const doc: WorkbookDocument = ownDto({
      id: 'table-export-ooxml',
      formatVersion: 1,
      dateSystem: '1900',
      sheets: [
        {
          ...emptySheet('s1', 'Sheet1'),
          cells: [
            { id: 'h1', row: 1, column: 1, content: { kind: 'text', value: 'A\nAgriculture' } },
            { id: 'h2', row: 1, column: 2, content: { kind: 'text', value: 'Total GVA ' } },
            { id: 'd1', row: 2, column: 1, content: { kind: 'number', value: 10 } },
            { id: 'd2', row: 2, column: 2, content: { kind: 'number', value: 20 } },
          ],
        },
      ],
      names: [
        {
          id: 't1',
          name: 'OnsTable',
          area: { sheetId: 's1', row: 1, column: 1, rows: 2, columns: 2 },
          isTable: true,
          design: {
            style: 'None',
            headerRow: true,
            totalRow: false,
            bandedRows: true,
            bandedColumns: false,
            firstColumn: false,
            lastColumn: false,
            filterButton: false,
          },
        },
      ],
    });

    const exported = await writeXlsx(doc);
    const entries = await partsOf(exported.blob);
    const tableXml = entries.get('xl/tables/table1.xml')!;

    expect(tableXml).not.toContain('name=""');
    expect(tableXml).toContain('<tableStyleInfo showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>');
    expect(tableXml).toContain('name="A_x000a_Agriculture"');
    expect(tableXml).toContain('name="Total GVA "');
  });

  it('emits dataOnRows and expands axis items for multi-value PivotTable fields on export', async () => {
    const baseSheet: WorkbookDocument['sheets'][0] = {
      ...emptySheet('s1', 'Sheet1'),
      cells: [
        { id: 'h1', row: 1, column: 1, content: { kind: 'text', value: 'Year' } },
        { id: 'h2', row: 1, column: 2, content: { kind: 'text', value: 'Cost' } },
        { id: 'h3', row: 1, column: 3, content: { kind: 'text', value: 'Revenue' } },
        { id: 'r1c1', row: 2, column: 1, content: { kind: 'number', value: 2005 } },
        { id: 'r1c2', row: 2, column: 2, content: { kind: 'number', value: 10 } },
        { id: 'r1c3', row: 2, column: 3, content: { kind: 'number', value: 20 } },
        { id: 'r2c1', row: 3, column: 1, content: { kind: 'number', value: 2006 } },
        { id: 'r2c2', row: 3, column: 2, content: { kind: 'number', value: 30 } },
        { id: 'r2c3', row: 3, column: 3, content: { kind: 'number', value: 40 } },
      ],
    };

    const doc: WorkbookDocument = ownDto({
      id: 'pivot-multivalue-export',
      formatVersion: 1,
      dateSystem: '1900',
      sheets: [baseSheet, emptySheet('s2', 'ColPivot'), emptySheet('s3', 'RowPivot')],
      names: [],
      pivots: [
        {
          id: 'p1',
          name: 'PivotCol',
          source: { kind: 'range', area: { sheetId: 's1', row: 1, column: 1, rows: 3, columns: 3 } },
          target: { sheetId: 's2', row: 3, column: 1 },
          rows: [],
          columns: [{ fieldName: 'Year' }],
          filters: [],
          values: [
            { id: 'v1', fieldName: 'Cost', aggregation: 'sum' },
            { id: 'v2', fieldName: 'Revenue', aggregation: 'sum' },
          ],
          valuesInRows: false,
          subtotals: 'top',
          grandTotals: { rows: false, columns: false },
          reportLayout: 'tabular',
          repeatLabels: false,
          blankRows: false,
          style: 'PivotStyleLight16',
          styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
        },
        {
          id: 'p2',
          name: 'PivotRow',
          source: { kind: 'range', area: { sheetId: 's1', row: 1, column: 1, rows: 3, columns: 3 } },
          target: { sheetId: 's3', row: 3, column: 1 },
          rows: [{ fieldName: 'Year' }],
          columns: [],
          filters: [],
          values: [
            { id: 'v3', fieldName: 'Cost', aggregation: 'sum' },
            { id: 'v4', fieldName: 'Revenue', aggregation: 'sum' },
          ],
          valuesInRows: true,
          subtotals: 'bottom',
          grandTotals: { rows: true, columns: true },
          reportLayout: 'tabular',
          repeatLabels: false,
          blankRows: false,
          style: 'PivotStyleMedium16',
          styleOptions: { rowHeaders: true, columnHeaders: true, bandedRows: false, bandedColumns: false },
        },
      ],
    });

    const exported = await writeXlsx(doc);
    const entries = await partsOf(exported.blob);
    const pt1 = entries.get('xl/pivotTables/pivotTable1.xml')!;
    const pt2 = entries.get('xl/pivotTables/pivotTable2.xml')!;

    expect(pt1).not.toContain('dataOnRows="1"');
    expect(pt1).toContain('<colFields count="2"><field x="0"/><field x="-2"/></colFields>');
    expect(pt1).toContain('<colItems count="4"><i><x/><x/></i><i r="1" i="1"><x v="1"/></i><i><x v="1"/><x/></i><i r="1" i="1"><x v="1"/></i></colItems>');

    expect(pt2).toContain('dataOnRows="1"');
    expect(pt2).toContain('<rowFields count="2"><field x="0"/><field x="-2"/></rowFields>');
    expect(pt2).toContain('<rowItems count="6"><i><x/><x/></i><i r="1" i="1"><x v="1"/></i><i><x v="1"/><x/></i><i r="1" i="1"><x v="1"/></i><i t="grand"><x/></i><i t="grand" i="1"><x/></i></rowItems>');
  });
});
