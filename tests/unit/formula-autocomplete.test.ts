import { describe, expect, it } from 'vitest';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { applyAutoComplete, formulaAutoComplete } from '../../src/features/editing/formula-autocomplete';

function fixtureWorkbook(): WorkbookDocument {
  let seq = 0;
  const base = newWorkbook(() => `ac-${++seq}`);
  const sheet = {
    ...base.sheets[0]!,
    cells: [
      { id: 'h1', row: 1, column: 1, content: { kind: 'text' as const, value: 'Order ID' } },
      { id: 'h2', row: 1, column: 2, content: { kind: 'text' as const, value: 'Units' } },
      { id: 'h3', row: 1, column: 3, content: { kind: 'text' as const, value: 'Unit Price' } },
      { id: 'h4', row: 1, column: 4, content: { kind: 'text' as const, value: 'Revenue' } },
      { id: 'v1', row: 2, column: 2, content: { kind: 'number' as const, value: 5 } },
      { id: 'v2', row: 2, column: 3, content: { kind: 'number' as const, value: 20 } },
    ],
  };
  return {
    ...base,
    sheets: [sheet],
    names: [
      {
        id: 'nm1',
        name: 'CustomRange',
        area: { sheetId: sheet.id, row: 2, column: 6, rows: 10, columns: 1 },
      },
      {
        id: 'tb1',
        name: 'Orders',
        isTable: true,
        area: { sheetId: sheet.id, row: 1, column: 1, rows: 5, columns: 4 },
        design: { headerRow: true, totalRow: false, style: 'TableStyleMedium1' },
      },
    ],
  };
}

describe('formula autocomplete', () => {
  it('offers matching functions and named ranges sorted alphabetically and completes cleanly', () => {
    const doc = fixtureWorkbook();
    const res = formulaAutoComplete('=SUM(Cu)', 7, doc);
    expect(res).toBeDefined();
    expect(res!.replaceStart).toBe(5);
    expect(res!.replaceEnd).toBe(7);
    const labels = res!.items.map(i => `${i.kind}:${i.label}`);
    expect(labels).toContain('function:CUMIPMT');
    expect(labels).toContain('function:CUMPRINC');
    expect(labels.at(-1)).toBe('name:CustomRange');

    const nameItem = res!.items.find(i => i.label === 'CustomRange')!;
    expect(applyAutoComplete('=SUM(Cu)', res!, nameItem)).toEqual({
      text: '=SUM(CustomRange)',
      caret: 16,
    });

    const fnItem = res!.items.find(i => i.label === 'CUMIPMT')!;
    expect(applyAutoComplete('=SUM(Cu)', res!, fnItem)).toEqual({
      text: '=SUM(CUMIPMT()',
      caret: 13,
    });
  });

  it('offers tables alongside functions when typing a table prefix', () => {
    const doc = fixtureWorkbook();
    const res = formulaAutoComplete('=SUM(Ord', 8, doc);
    expect(res?.items.some(i => i.kind === 'table' && i.label === 'Orders')).toBe(true);
  });

  it('offers table columns and structured specifiers after Table[ and inside [@...]', () => {
    const doc = fixtureWorkbook();
    const sheetId = doc.sheets[0]!.id;

    const allCols = formulaAutoComplete('=SUM(Orders[', 12, doc);
    expect(allCols).toBeDefined();
    expect(allCols!.items.map(i => i.label)).toEqual([
      'Order ID', 'Units', 'Unit Price', 'Revenue', '#All', '#Data', '#Headers', '#Totals', '#This Row',
    ]);
    const rev = allCols!.items.find(i => i.label === 'Revenue')!;
    expect(applyAutoComplete('=SUM(Orders[', allCols!, rev)).toEqual({
      text: '=SUM(Orders[Revenue]',
      caret: 20,
    });

    const filteredCol = formulaAutoComplete('=SUM(Orders[Un)', 14, doc);
    expect(filteredCol!.items.map(i => i.label)).toEqual(['Units', 'Unit Price']);

    // Inside Orders[@ only columns are offered, and spaced column names wrap cleanly
    const rowCtx = formulaAutoComplete('=Orders[@Un', 11, doc);
    expect(rowCtx!.items.map(i => i.label)).toEqual(['Units', 'Unit Price']);
    const unitPrice = rowCtx!.items.find(i => i.label === 'Unit Price')!;
    expect(applyAutoComplete('=Orders[@Un', rowCtx!, unitPrice)).toEqual({
      text: '=Orders[@[Unit Price]]',
      caret: 22,
    });

    // Implicit bracket inside table uses formula location
    const implicit = formulaAutoComplete('=[@U', 4, doc, { sheetId, row: 2, column: 4 });
    expect(implicit!.items.map(i => i.label)).toEqual(['Units', 'Unit Price']);
  });

  it('ignores text inside string literals or sheet prefixes', () => {
    const doc = fixtureWorkbook();
    expect(formulaAutoComplete('="SUM(Cu', 8, doc)).toBeUndefined();
    expect(formulaAutoComplete('=Sheet1!Cu', 10, doc)).toBeUndefined();
    expect(formulaAutoComplete('plain text', 5, doc)).toBeUndefined();
  });
});
