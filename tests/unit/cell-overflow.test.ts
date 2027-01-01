import { describe, expect, it } from 'vitest';
import {
  emptySheet,
  type CellDocument,
  type CellExtent,
  type SheetDocument,
} from '../../src/core/workbook';
import { GridAxis } from '../../src/grid/grid-geometry';
import {
  canCellOverflow,
  findOffscreenOverflowCandidates,
  findOverflowClipBounds,
  getSheetRowBlockers,
  getSheetRowMerges,
  isOverflowBlocker,
} from '../../src/grid/cell-overflow';
import { fitCellOverflowText } from '../../src/grid/cell-appearance';

function textCell(row: number, column: number, value: string): CellDocument {
  return { id: `c_${row}_${column}`, row, column, content: { kind: 'text', value } };
}

function styledBlankCell(row: number, column: number, fillRgb = 'FFCC00'): CellDocument {
  return {
    id: `c_${row}_${column}`,
    row,
    column,
    content: { kind: 'blank' },
    style: { fillRgb },
  };
}

function spillChildCell(row: number, column: number, ownerId: string): CellDocument {
  return {
    id: `c_${row}_${column}`,
    row,
    column,
    content: { kind: 'blank' },
    spillOwner: ownerId,
    spillKind: 'formula',
    cache: { kind: 'text', value: 'spilled' },
  };
}

function makeSheet(cells: CellDocument[], merges: CellExtent[] = []): SheetDocument {
  const base = emptySheet('sheet1', 'Sheet1');
  return { ...base, cells, merges };
}

describe('cell horizontal overflow helpers', () => {
  it('treats populated and spill-owned cells as blockers, but not formatting-only blanks', () => {
    expect(isOverflowBlocker(undefined)).toBe(false);
    expect(isOverflowBlocker(styledBlankCell(1, 2))).toBe(false);
    expect(isOverflowBlocker(textCell(1, 2, 'hi'))).toBe(true);
    expect(isOverflowBlocker(spillChildCell(1, 2, 'owner1'))).toBe(true);
  });

  it('determines overflow eligibility and direction per Excel rules', () => {
    expect(canCellOverflow(undefined, 'text', false, false)).toBe('left');
    expect(canCellOverflow(undefined, 'boolean', false, false)).toBe('center');
    expect(canCellOverflow(undefined, 'error', false, false)).toBe('center');
    expect(canCellOverflow({ alignment: 'right' }, 'text', false, false)).toBe('right');
    expect(canCellOverflow({ alignment: 'center' }, 'text', false, false)).toBe('center');
    expect(canCellOverflow({ readingOrder: 'rtl' }, 'text', false, false)).toBe('right');

    // Numbers clip unless Show Formulas is active.
    expect(canCellOverflow(undefined, 'number', false, false)).toBeNull();
    expect(canCellOverflow({ alignment: 'left' }, 'number', false, false)).toBeNull();
    expect(canCellOverflow(undefined, 'number', false, true)).toBe('right');
    expect(canCellOverflow({ alignment: 'left' }, 'number', false, true)).toBe('left');

    // Merged, wrapped, shrunk, rotated, stacked, fill/justify/distributed/centerContinuous clip.
    expect(canCellOverflow(undefined, 'text', true, false)).toBeNull();
    expect(canCellOverflow(undefined, 'blank', false, false)).toBeNull();
    expect(canCellOverflow({ wrap: true }, 'text', false, false)).toBeNull();
    expect(canCellOverflow({ shrinkToFit: true }, 'text', false, false)).toBeNull();
    expect(canCellOverflow({ textRotation: 45 }, 'text', false, false)).toBeNull();
    expect(canCellOverflow({ textRotation: 255 }, 'text', false, false)).toBeNull();
    expect(canCellOverflow({ alignment: 'fill' }, 'text', false, false)).toBeNull();
    expect(canCellOverflow({ alignment: 'justify' }, 'text', false, false)).toBeNull();
    expect(canCellOverflow({ alignment: 'distributed' }, 'text', false, false)).toBeNull();
    expect(canCellOverflow({ alignment: 'centerContinuous' }, 'text', false, false)).toBeNull();
    expect(canCellOverflow({ verticalAlignment: 'justify' }, 'text', false, false)).toBeNull();
    expect(canCellOverflow({ verticalAlignment: 'distributed' }, 'text', false, false)).toBeNull();
  });

  it('computes left, right, and center overflow bounds stopping at populated cells and ignoring formatting-only blanks', () => {
    const sheet = makeSheet([
      textCell(1, 1, 'Very long text in A1'),
      styledBlankCell(1, 2, '334455'),
      textCell(1, 4, 'Blocker in D1'),
      textCell(2, 5, 'Right aligned text in E2'),
      textCell(2, 2, 'Blocker in B2'),
      textCell(3, 3, 'Centered text in C3'),
      textCell(3, 1, 'Left blocker'),
      textCell(3, 5, 'Right blocker'),
    ]);
    const axis = new GridAxis(100, 96, []);
    const rowBlockers = getSheetRowBlockers(sheet);
    const rowMerges = getSheetRowMerges(sheet);
    const trackOffset = 44; // row header width
    const paneStart = 44;
    const paneEnd = 44 + 8 * 96;

    // A1 (col 1) overflows right across formatted-blank B1 and empty C1, stopping before D1 (col 4).
    const a1Bounds = findOverflowClipBounds({
      row: 1,
      column: 1,
      direction: 'left',
      minPaneCol: 1,
      maxPaneCol: 100,
      paneStart,
      paneEnd,
      columnAxis: axis,
      trackOffset,
      cellX: trackOffset + 0,
      cellWidth: 96,
      rowBlockers: rowBlockers.get(1),
      rowMerges: rowMerges.get(1),
    });
    expect(a1Bounds).toEqual({ clipX: 44, clipWidth: 3 * 96 });

    // E2 (col 5) overflows left across D2 and C2, stopping after B2 (col 2).
    const e2Bounds = findOverflowClipBounds({
      row: 2,
      column: 5,
      direction: 'right',
      minPaneCol: 1,
      maxPaneCol: 100,
      paneStart,
      paneEnd,
      columnAxis: axis,
      trackOffset,
      cellX: trackOffset + 4 * 96,
      cellWidth: 96,
      rowBlockers: rowBlockers.get(2),
      rowMerges: rowMerges.get(2),
    });
    expect(e2Bounds).toEqual({ clipX: 44 + 2 * 96, clipWidth: 3 * 96 });

    // C3 (col 3) overflows symmetrically into B3 and D3, stopping at A3 and E3.
    const c3Bounds = findOverflowClipBounds({
      row: 3,
      column: 3,
      direction: 'center',
      minPaneCol: 1,
      maxPaneCol: 100,
      paneStart,
      paneEnd,
      columnAxis: axis,
      trackOffset,
      cellX: trackOffset + 2 * 96,
      cellWidth: 96,
      rowBlockers: rowBlockers.get(3),
      rowMerges: rowMerges.get(3),
    });
    expect(c3Bounds).toEqual({ clipX: 44 + 1 * 96, clipWidth: 3 * 96 });
  });

  it('stops overflow at merged cells, hidden populated columns, and frozen pane boundaries', () => {
    const sheet = makeSheet(
      [
        textCell(1, 1, 'Overflowing into merge'),
        textCell(2, 1, 'Hidden col blocker ahead'),
        textCell(2, 3, 'Value in hidden C2'),
        textCell(3, 1, 'Frozen pane text'),
      ],
      [{ row: 1, column: 3, rows: 2, columns: 2 }], // C1:D2 merged
    );
    const axis = new GridAxis(100, 96, [{ index: 3, hidden: true }]);
    const rowBlockers = getSheetRowBlockers(sheet);
    const rowMerges = getSheetRowMerges(sheet);
    const trackOffset = 44;
    const paneStart = 44;
    const paneEnd = 44 + 8 * 96;

    // Row 1: stops before merge C1:D2 (col 3 -> hidden, trackAtOrAfter(3) is col 4 at 2*96).
    const r1 = findOverflowClipBounds({
      row: 1,
      column: 1,
      direction: 'left',
      minPaneCol: 1,
      maxPaneCol: 100,
      paneStart,
      paneEnd,
      columnAxis: axis,
      trackOffset,
      cellX: trackOffset,
      cellWidth: 96,
      rowBlockers: rowBlockers.get(1),
      rowMerges: rowMerges.get(1),
    });
    expect(r1).toEqual({ clipX: 44, clipWidth: 2 * 96 });

    // Row 2: stops before hidden C2 (value) + merge C1:D2.
    const r2 = findOverflowClipBounds({
      row: 2,
      column: 1,
      direction: 'left',
      minPaneCol: 1,
      maxPaneCol: 100,
      paneStart,
      paneEnd,
      columnAxis: axis,
      trackOffset,
      cellX: trackOffset,
      cellWidth: 96,
      rowBlockers: rowBlockers.get(2),
      rowMerges: rowMerges.get(2),
    });
    expect(r2).toEqual({ clipX: 44, clipWidth: 2 * 96 });

    // Row 3: frozen columns = 2 -> paneEnd = 44 + 2*96, maxPaneCol = 2.
    const r3 = findOverflowClipBounds({
      row: 3,
      column: 1,
      direction: 'left',
      minPaneCol: 1,
      maxPaneCol: 2,
      paneStart,
      paneEnd: 44 + 2 * 96,
      columnAxis: axis,
      trackOffset,
      cellX: trackOffset,
      cellWidth: 96,
      rowBlockers: rowBlockers.get(3),
      rowMerges: rowMerges.get(3),
    });
    expect(r3).toEqual({ clipX: 44, clipWidth: 2 * 96 });
  });

  it('finds nearest off-screen overflow candidates within the active pane', () => {
    const sheet = makeSheet([
      textCell(1, 1, 'A1'),
      textCell(1, 3, 'C1'),
      textCell(1, 6, 'F1'),
      textCell(1, 10, 'J1'),
      textCell(1, 12, 'L1'),
    ]);
    const row1 = getSheetRowBlockers(sheet).get(1);
    // Visible cols 5..8, pane cols 2..15 (col 1 is in frozen pane, excluded by minPaneCol=2).
    const candidates = findOffscreenOverflowCandidates(row1, 5, 8, 2, 15);
    expect(candidates.map(c => c.column)).toEqual([3, 10]);

    // Visible cols 5..8, pane cols 4..9 -> neither C1 nor J1 is inside pane.
    expect(findOffscreenOverflowCandidates(row1, 5, 8, 4, 9)).toEqual([]);
  });
});

describe('fitCellOverflowText (Excel ### rules)', () => {
  const measure = (value: string) => value.length * 8;

  it('fills formatted numbers, dates, booleans, and errors with # when too narrow', () => {
    // 50px fits 6 '#' glyphs (6 * 8 = 48 <= 50)
    expect(fitCellOverflowText('05-03-17', 'number', { numberFormat: 'mm-dd-yy' }, 50, measure)).toBe('######');
    expect(fitCellOverflowText('$1,234.56', 'number', { numberFormat: '$#,##0.00' }, 50, measure)).toBe('######');
    expect(fitCellOverflowText('TRUE', 'boolean', undefined, 25, measure)).toBe('###');
    expect(fitCellOverflowText('#DIV/0!', 'error', undefined, 40, measure)).toBe('#####');
  });

  it('keeps formatted values intact when they fit inside maxWidth', () => {
    expect(fitCellOverflowText('5.19', 'number', { numberFormat: '0.00' }, 50, measure)).toBe('5.19');
    expect(fitCellOverflowText('05-03-17', 'number', { numberFormat: 'mm-dd-yy' }, 80, measure)).toBe('05-03-17');
  });

  it('rounds General numbers before falling back to scientific notation or ###', () => {
    expect(fitCellOverflowText('123.4567', 'number', undefined, 50, measure)).toBe('123.46');
    expect(fitCellOverflowText('123456789', 'number', undefined, 20, measure)).toBe('##');
  });

  it('never turns plain text into ###', () => {
    expect(fitCellOverflowText('(Multiple Items)', 'text', undefined, 30, measure)).toBe('(Multiple Items)');
    expect(fitCellOverflowText('Long text value', 'text', { numberFormat: '0.00' }, 20, measure)).toBe('Long text value');
  });
});
