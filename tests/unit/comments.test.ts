import { describe, expect, it } from 'vitest';
import {
  commentDefaults,
  commentsInExtents,
  compactCommentsForDeletedRows,
  findCommentAt,
  hasCommentInExtents,
  isValidCommentGeometry,
  nextCommentInSheet,
  normalizeComment,
  remapCommentsForSort,
  rewriteCommentsForAxisEdit,
  sortComments,
  type CellComment,
} from '../../src/core/comment';
import { newWorkbook, type WorkbookName } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { sameAuthoredWorkbook } from '../../src/core/workbook-delta';
import { filterButtonWidthAtCell } from '../../src/grid/draw-worksheet';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('cell comment core model', () => {
  it('normalizes defaults and orders comments row-major', () => {
    const a = normalizeComment({
      row: 3,
      column: 2,
      author: 'Alice',
      text: 'Second',
      visible: false,
      offsetX: commentDefaults.offsetX,
      offsetY: commentDefaults.offsetY,
      width: commentDefaults.width,
      height: commentDefaults.height,
    });
    expect(a).toEqual({ row: 3, column: 2, author: 'Alice', text: 'Second' });

    const b = normalizeComment({ row: 1, column: 5, author: 'Bob', text: 'First', visible: true, width: 220 });
    expect(b).toEqual({ row: 1, column: 5, author: 'Bob', text: 'First', visible: true, width: 220 });

    const sorted = sortComments([a, b]);
    expect(sorted.map(c => `${c.row}:${c.column}`)).toEqual(['1:5', '3:2']);
  });

  it('finds comments, checks extents, and wraps navigation in row-major order', () => {
    const sheet = {
      comments: sortComments([
        { row: 1, column: 2, author: 'A', text: 'B1' },
        { row: 2, column: 4, author: 'A', text: 'D2' },
        { row: 5, column: 1, author: 'A', text: 'A5' },
      ]),
    };

    expect(findCommentAt(sheet, { row: 2, column: 4 })?.text).toBe('D2');
    expect(findCommentAt(sheet, { row: 2, column: 3 })).toBeUndefined();
    expect(hasCommentInExtents(sheet, [{ row: 2, column: 3, rows: 2, columns: 2 }])).toBe(true);
    expect(commentsInExtents(sheet, [{ row: 1, column: 1, rows: 2, columns: 4 }]).map(c => c.text)).toEqual(['B1', 'D2']);

    expect(nextCommentInSheet(sheet, { row: 1, column: 1 }, 'next')?.text).toBe('B1');
    expect(nextCommentInSheet(sheet, { row: 1, column: 2 }, 'next')?.text).toBe('D2');
    expect(nextCommentInSheet(sheet, { row: 5, column: 1 }, 'next')?.text).toBe('B1');
    expect(nextCommentInSheet(sheet, { row: 1, column: 2 }, 'previous')?.text).toBe('A5');
    expect(nextCommentInSheet(sheet, { row: 3, column: 1 }, 'previous')?.text).toBe('D2');
  });

  it('validates comment uniqueness, coordinates, strings, and geometry', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const valid = {
      ...base,
      sheets: [{ ...sheet, comments: [{ row: 2, column: 3, author: 'Vítězslav', text: 'Note' }] }],
    };
    expect(() => validateWorkbook(valid)).not.toThrow();

    const duplicate = {
      ...base,
      sheets: [{
        ...sheet,
        comments: [
          { row: 2, column: 3, author: 'A', text: '1' },
          { row: 2, column: 3, author: 'B', text: '2' },
        ],
      }],
    };
    expect(() => validateWorkbook(duplicate)).toThrow(/Duplicate comment/i);

    expect(isValidCommentGeometry({ row: 1, column: 1, author: '', text: '', width: 10 })).toBe(false);
    expect(isValidCommentGeometry({ row: 1, column: 1, author: '', text: '', height: 2000 })).toBe(false);
    expect(isValidCommentGeometry({ row: 1, column: 1, author: '', text: '', offsetX: Number.NaN })).toBe(false);
  });

  it('ignores enumeration order in sameAuthoredWorkbook and distinguishes comments', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const c1: CellComment = { row: 1, column: 1, author: 'A', text: 'One' };
    const c2: CellComment = { row: 2, column: 2, author: 'A', text: 'Two' };
    const left = { ...base, sheets: [{ ...sheet, comments: [c1, c2] }] };
    const right = { ...base, sheets: [{ ...sheet, comments: [c2, c1] }] };
    expect(sameAuthoredWorkbook(left, right)).toBe(true);
    expect(sameAuthoredWorkbook(base, left)).toBe(false);
  });

  it('rewrites comments across axis insert/delete, lane edits, sort, and row compaction', () => {
    const comments: readonly CellComment[] = [
      { row: 1, column: 1, author: 'A', text: 'A1' },
      { row: 2, column: 2, author: 'A', text: 'B2' },
      { row: 4, column: 3, author: 'A', text: 'C4' },
    ];
    expect(rewriteCommentsForAxisEdit(comments, { axis: 'row', start: 2, count: 2, delete: false })?.map(c => `${c.row}:${c.column}`))
      .toEqual(['1:1', '4:2', '6:3']);
    expect(rewriteCommentsForAxisEdit(comments, { axis: 'row', start: 2, count: 1, delete: true })?.map(c => `${c.row}:${c.column}`))
      .toEqual(['1:1', '3:3']);
    expect(rewriteCommentsForAxisEdit(comments, { axis: 'row', start: 2, count: 1, delete: true, lane: [3, 4] })?.map(c => `${c.row}:${c.column}`))
      .toEqual(['1:1', '2:2', '3:3']);

    const sortMap = new Map<number, number>([[2, 4], [4, 2]]);
    expect(remapCommentsForSort(comments, { row: 2, column: 1, rows: 3, columns: 4 }, sortMap)?.map(c => `${c.row}:${c.text}`))
      .toEqual(['1:A1', '2:C4', '4:B2']);

    const compactMap = new Map<number, number | undefined>([[2, undefined], [4, 2]]);
    expect(compactCommentsForDeletedRows(comments, { row: 2, column: 1, rows: 3, columns: 4 }, compactMap)?.map(c => `${c.row}:${c.text}`))
      .toEqual(['1:A1', '2:C4']);
  });

  it('computes filter button width for comment indicator placement', () => {
    const sheetId = '00000000-0000-4000-8000-000000000001';
    const plainSheet = { id: sheetId };
    expect(filterButtonWidthAtCell(plainSheet, undefined, 1, 1, 96, 1)).toBe(0);

    const filteredSheet = {
      id: sheetId,
      filter: {
        row: 1,
        column: 1,
        rows: 5,
        columns: 3,
        criteria: [],
        sort: { column: 2, ascending: true },
      },
    };
    expect(filterButtonWidthAtCell(filteredSheet, undefined, 1, 1, 96, 1)).toBe(18);
    expect(filterButtonWidthAtCell(filteredSheet, undefined, 1, 2, 96, 1)).toBe(27.5);
    expect(filterButtonWidthAtCell(filteredSheet, undefined, 2, 1, 96, 1)).toBe(0);
    expect(filterButtonWidthAtCell(filteredSheet, undefined, 1, 4, 96, 1)).toBe(0);
    expect(filterButtonWidthAtCell(filteredSheet, undefined, 1, 1, 96, 1.5)).toBe(27);
    expect(filterButtonWidthAtCell(filteredSheet, undefined, 1, 1, 7, 1)).toBe(0);

    const makeTable = (filterButton: boolean): WorkbookName => ({
      id: '00000000-0000-4000-8000-000000000002',
      name: 'Orders',
      isTable: true,
      area: { sheetId, row: 3, column: 1, rows: 4, columns: 2 },
      design: {
        style: 'TableStyleMedium1',
        headerRow: true,
        totalRow: false,
        filterButton,
      },
    });
    expect(filterButtonWidthAtCell(plainSheet, [makeTable(true)], 3, 1, 96, 1)).toBe(18);
    expect(filterButtonWidthAtCell(plainSheet, [makeTable(false)], 3, 1, 96, 1)).toBe(0);
  });
});
