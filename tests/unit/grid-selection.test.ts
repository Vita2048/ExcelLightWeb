import { describe, expect, it } from 'vitest';
import { newWorkbook, type CellDocument } from '../../src/core/workbook';
import { parseDefinedNameFormula, parseRefersToAreas } from '../../src/core/workbook-names';
import { cellDisplay, select, selectionAreas, type Area, type GridSelection } from '../../src/grid/grid-selection';

const pythonAnchor: CellDocument = {
  id: 'anchor', row: 1, column: 1,
  content: { kind: 'python', blockId: 'block', source: '42\n' },
};

describe('worksheet cell presentation', () => {
  it('shows a Python result in the grid and source only when Show Formulas is on', () => {
    expect(cellDisplay(pythonAnchor)).toBe('');
    expect(cellDisplay(pythonAnchor, true)).toBe('=PY()');
    expect(cellDisplay({ ...pythonAnchor, cache: { kind: 'number', value: 42 } })).toBe('42');
    expect(cellDisplay({ ...pythonAnchor, cache: { kind: 'number', value: 42 } }, true)).toBe('=PY()');
  });

  it('shows the cached Python block scalar and a plot marker when the block owns the result', () => {
    const scalar: CellDocument = {
      ...pythonAnchor, content: { kind: 'python', blockId: 'block', source: '42', block: {
        id: 'block', source: '42', bindings: [], hasResult: true, lastValue: { kind: 'number', value: 42 },
      } },
    };
    const figure: CellDocument = {
      ...pythonAnchor, content: { kind: 'python', blockId: 'block', source: 'plot()', block: {
        id: 'block', source: 'plot()', bindings: [], hasResult: true, lastValue: null,
        lastFigure: { pngBase64: 'AA==', width: 1, height: 1 },
      } },
    };
    expect(cellDisplay(scalar)).toBe('42');
    expect(cellDisplay(scalar, true)).toBe('=PY()');
    expect(cellDisplay(figure)).toBe('[plot]');
    expect(cellDisplay(figure, true)).toBe('=PY()');
  });

  it('preserves multi-area selections on Ctrl+click and round-trips through Refers to helpers', () => {
    let nextId = 1;
    const doc = newWorkbook(() => `id-${nextId++}`);
    const sheet = doc.sheets[0]!;
    const initialAreas: Area[] = [
      { top: 1, left: 1, bottom: 1, right: 1 },
      { top: 1, left: 3, bottom: 1, right: 8 },
    ];
    const last = initialAreas[initialAreas.length - 1]!;
    const current: GridSelection = {
      anchor: { row: last.top, column: last.left },
      end: { row: last.bottom, column: last.right },
      kind: 'cells',
      additional: initialAreas.slice(0, -1),
    };
    const next = select(current, { row: 7, column: 1 }, 'cells', false, true);
    expect(selectionAreas(next)).toEqual([
      { top: 1, left: 1, bottom: 1, right: 1 },
      { top: 1, left: 3, bottom: 1, right: 8 },
      { top: 7, left: 1, bottom: 7, right: 1 },
    ]);
    const refText = "='Sheet1'!$A$1,'Sheet1'!$C$1:$H$1,'Sheet1'!$A$7";
    expect(parseRefersToAreas(doc, refText, sheet.id)).toEqual([
      { sheetId: sheet.id, extent: { row: 1, column: 1, rows: 1, columns: 1 } },
      { sheetId: sheet.id, extent: { row: 1, column: 3, rows: 1, columns: 6 } },
      { sheetId: sheet.id, extent: { row: 7, column: 1, rows: 1, columns: 1 } },
    ]);
    expect(parseDefinedNameFormula(refText)).toBe("=('Sheet1'!$A$1,'Sheet1'!$C$1:$H$1,'Sheet1'!$A$7)");
  });
});
