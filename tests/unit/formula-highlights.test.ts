import { describe, expect, it } from 'vitest';
import { scanFormulaReferences } from '../../src/core/formula-references';
import { newWorkbook } from '../../src/core/workbook';
import { formulaHighlightPalette, formulaReferenceHighlights } from '../../src/features/formulas/formula-highlights';

describe('formula range highlights', () => {
  it('scans cell and range references across complete, incomplete, and localized formulas while ignoring literals', () => {
    const source = '=SUM(G4:G11; H7:H15; "A1:B2"; $C$3';
    const refs = scanFormulaReferences(source);
    expect(refs.map(ref => source.slice(ref.start, ref.end))).toEqual(['G4:G11', 'H7:H15', '$C$3']);
    expect(scanFormulaReferences('plain text')).toEqual([]);
  });

  it('assigns distinct palette colors per range and reuses color for repeated references', () => {
    let id = 0;
    const base = newWorkbook(() => `s-${++id}`);
    const sheet1 = base.sheets[0]!;
    const doc = {
      ...base,
      sheets: [sheet1, { ...sheet1, id: 'sheet-2', name: 'Rates', cells: [] }],
    };

    const source = '=SUM(A1:A3; B2:B4; $A$1:$A$3; Rates!C1:D2; Missing!E1)';
    const highlights = formulaReferenceHighlights(source, doc, sheet1.id);
    expect(highlights).toHaveLength(4);
    expect(highlights[0]).toEqual({
      start: 5, end: 10, sheetId: sheet1.id,
      area: { top: 1, left: 1, bottom: 3, right: 1 },
      color: formulaHighlightPalette[0],
    });
    expect(highlights[1]).toEqual({
      start: 12, end: 17, sheetId: sheet1.id,
      area: { top: 2, left: 2, bottom: 4, right: 2 },
      color: formulaHighlightPalette[1],
    });
    expect(highlights[2]).toEqual({
      start: 19, end: 28, sheetId: sheet1.id,
      area: { top: 1, left: 1, bottom: 3, right: 1 },
      color: formulaHighlightPalette[0],
    });
    expect(highlights[3]).toEqual({
      start: 30, end: 41, sheetId: 'sheet-2',
      area: { top: 1, left: 3, bottom: 2, right: 4 },
      color: formulaHighlightPalette[2],
    });
  });

  it('highlights named ranges, tables, structured table columns, and implicit row references on F2', () => {
    let id = 0;
    const base = newWorkbook(() => `n-${++id}`);
    const sheet1 = {
      ...base.sheets[0]!,
      cells: [
        { id: 'c1', row: 1, column: 1, content: { kind: 'text' as const, value: 'Units' } },
        { id: 'c2', row: 1, column: 2, content: { kind: 'text' as const, value: 'Unit Price' } },
        { id: 'c3', row: 1, column: 3, content: { kind: 'text' as const, value: 'Total' } },
        { id: 'c4', row: 2, column: 1, content: { kind: 'number' as const, value: 3 } },
        { id: 'c5', row: 2, column: 2, content: { kind: 'number' as const, value: 10 } },
        { id: 'c6', row: 3, column: 1, content: { kind: 'number' as const, value: 4 } },
        { id: 'c7', row: 3, column: 2, content: { kind: 'number' as const, value: 20 } },
      ],
    };
    const doc = {
      ...base,
      sheets: [sheet1],
      names: [
        {
          id: 'nm1',
          name: 'CustomRange',
          area: { sheetId: sheet1.id, row: 2, column: 5, rows: 4, columns: 1 },
        },
        {
          id: 'tb1',
          name: 'Orders',
          isTable: true,
          area: { sheetId: sheet1.id, row: 1, column: 1, rows: 3, columns: 3 },
          design: { headerRow: true, totalRow: false, style: 'TableStyleMedium1' as const },
        },
      ],
    };

    // Named range + whole table + structured column
    const sumFormula = '=SUM(CustomRange)+SUM(Orders[Unit Price])+COUNTA(Orders)';
    const sumHighlights = formulaReferenceHighlights(sumFormula, doc, sheet1.id);
    expect(sumHighlights).toHaveLength(3);
    expect(sumHighlights[0]).toMatchObject({
      start: 5, end: 16,
      area: { top: 2, left: 5, bottom: 5, right: 5 },
      color: formulaHighlightPalette[0],
    });
    expect(sumHighlights[1]).toMatchObject({
      start: 22, end: 40,
      area: { top: 2, left: 2, bottom: 3, right: 2 },
      color: formulaHighlightPalette[1],
    });
    expect(sumHighlights[2]).toMatchObject({
      start: 49, end: 55,
      area: { top: 1, left: 1, bottom: 3, right: 3 },
      color: formulaHighlightPalette[2],
    });

    // Implicit [@Column] row references resolve relative to the formula location inside the table
    const rowFormula = '=[@Units]*[@[Unit Price]]';
    const rowHighlights = formulaReferenceHighlights(rowFormula, doc, sheet1.id, { sheetId: sheet1.id, row: 3, column: 3 });
    expect(rowHighlights).toHaveLength(2);
    expect(rowHighlights[0]).toMatchObject({
      start: 1, end: 9,
      area: { top: 3, left: 1, bottom: 3, right: 1 },
      color: formulaHighlightPalette[0],
    });
    expect(rowHighlights[1]).toMatchObject({
      start: 10, end: 25,
      area: { top: 3, left: 2, bottom: 3, right: 2 },
      color: formulaHighlightPalette[1],
    });
  });
});
