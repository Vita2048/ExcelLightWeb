import { describe, expect, it } from 'vitest';
import {
  applyStyleToCellTextRange,
  fontAppearanceToRunPatch,
  normalizeCellTextRuns,
  propagateCellFontStyleToRuns,
  queryCellRunStyle,
  resolvedCellTextRuns,
  resolveRunCellStyle,
  richTextLimits,
  stepFontSizeInCellTextRange,
  updateCellTextPreservingRuns,
  type CellTextRun,
} from '../../src/core/rich-text';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';

function makeIds() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('Cell rich text core helpers & validation', () => {
  it('normalizes runs by dropping empty runs, stripping redundant base styles, and merging adjacent matches', () => {
    expect(
      normalizeCellTextRuns([
        { text: '' },
        { text: 'Hello ', style: { bold: true, italic: false } },
        { text: 'World', style: { bold: true } },
      ]),
    ).toEqual([{ text: 'Hello World', style: { bold: true } }]);

    // Collapses to undefined when all run styles match cell baseStyle.
    expect(
      normalizeCellTextRuns(
        [
          { text: 'A', style: { bold: true } },
          { text: 'B', style: { bold: true, textRgb: 'FF0000' } },
        ],
        { bold: true, textRgb: 'FF0000' },
      ),
    ).toBeUndefined();

    // Preserves explicit false override when baseStyle has bold: true.
    expect(
      normalizeCellTextRuns(
        [
          { text: 'Bold ', style: { bold: true } },
          { text: 'Plain', style: { bold: false } },
        ],
        { bold: true },
      ),
    ).toEqual([{ text: 'Bold ' }, { text: 'Plain', style: { bold: false } }]);
  });

  it('resolves runs and overlays run styles cleanly onto baseStyle', () => {
    expect(resolvedCellTextRuns('abc', [{ text: 'a' }, { text: 'bc', style: { italic: true } }])).toEqual([
      { text: 'a' },
      { text: 'bc', style: { italic: true } },
    ]);
    // Mismatched runs fall back to plain text run.
    expect(resolvedCellTextRuns('abc', [{ text: 'xyz', style: { bold: true } }])).toEqual([{ text: 'abc' }]);

    expect(
      resolveRunCellStyle({ bold: true, underline: true, doubleUnderline: true, underlineKind: 'doubleAccounting', fillRgb: '112233' }, {
        bold: false,
        underline: false,
        textRgb: 'FF0000',
      }),
    ).toEqual({
      bold: false,
      underline: false,
      fillRgb: '112233',
      textRgb: 'FF0000',
    });
  });

  it('applies style patches to sub-ranges and preserves runs across text diffs', () => {
    const first = applyStyleToCellTextRange('Hello World', undefined, 0, 5, { bold: true, textRgb: 'FF3333' });
    expect(first).toEqual([
      { text: 'Hello', style: { bold: true, textRgb: 'FF3333' } },
      { text: ' World' },
    ]);

    const second = applyStyleToCellTextRange('Hello World', first, 3, 8, { italic: true });
    expect(second).toEqual([
      { text: 'Hel', style: { bold: true, textRgb: 'FF3333' } },
      { text: 'lo', style: { bold: true, textRgb: 'FF3333', italic: true } },
      { text: ' Wo', style: { italic: true } },
      { text: 'rld' },
    ]);

    // Clamping out-of-bounds range
    const clamped = applyStyleToCellTextRange('Hi', undefined, -10, 99, { bold: true });
    expect(clamped).toEqual([{ text: 'Hi', style: { bold: true } }]);

    // Diff-preserving text update: typing inside bold prefix keeps bold style on inserted chars.
    const edited = updateCellTextPreservingRuns('Hello World', first, 'Hello Big World');
    expect(edited).toEqual([
      { text: 'Hello', style: { bold: true, textRgb: 'FF3333' } },
      { text: ' Big World' },
    ]);
  });

  it('propagates whole-cell font edits to runs while keeping non-font edits intact', () => {
    const runs: CellTextRun[] = [
      { text: 'Red', style: { bold: true, textRgb: 'FF0000' } },
      { text: ' Normal' },
    ];
    // Changing cell fill does not strip any run font overrides.
    expect(propagateCellFontStyleToRuns(runs, undefined, { fillRgb: '223344' })).toEqual(runs);

    // Turning whole-cell bold ON strips run.bold so bold applies uniformly, keeping textRgb.
    const afterBold = propagateCellFontStyleToRuns(runs, undefined, { bold: true });
    expect(afterBold).toEqual([
      { text: 'Red', style: { textRgb: 'FF0000' } },
      { text: ' Normal' },
    ]);

    // Changing whole-cell textRgb to FF0000 collapses remaining textRgb override -> undefined.
    expect(propagateCellFontStyleToRuns(afterBold, { bold: true }, { bold: true, textRgb: 'FF0000' })).toBeUndefined();
  });

  it('applies a typing style to inserted characters, steps a range, and reports mixed selection state', () => {
    expect(fontAppearanceToRunPatch({ bold: undefined, fontFamily: 'Arial' })).toEqual({ bold: false, fontFamily: 'Arial' });
    const typed = updateCellTextPreservingRuns('Hello', undefined, 'Hello!', undefined, { bold: true });
    expect(typed).toEqual([
      { text: 'Hello' },
      { text: '!', style: { bold: true } },
    ]);
    expect(stepFontSizeInCellTextRange('Hello', undefined, { fontSize: 11 }, 0, 2, 1)).toEqual([
      { text: 'He', style: { fontSize: 12 } },
      { text: 'llo' },
    ]);
    const mixed = queryCellRunStyle('Hello', [
      { text: 'He', style: { bold: true, textRgb: 'FF0000' } },
      { text: 'llo', style: { italic: true } },
    ], undefined, 1, 4);
    expect(mixed.mixed.bold).toBe(true);
    expect(mixed.mixed.italic).toBe(true);
    expect(mixed.mixed.textRgb).toBe(true);
    expect(mixed.style.bold).toBeUndefined();
    const caret = queryCellRunStyle('Hello!', typed, undefined, 6, 6, { italic: true });
    expect(caret.style.bold).toBe(true);
    expect(caret.style.italic).toBe(true);
    expect(caret.mixed.bold).toBe(false);
  });

  it('rejects invalid richText metadata in validateWorkbook', () => {
    const makeId = makeIds();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const withCell = (cellPatch: Record<string, unknown>): WorkbookDocument => ({
      ...base,
      sheets: [
        {
          ...sheet,
          cells: [
            {
              id: makeId(),
              row: 1,
              column: 1,
              content: { kind: 'text', value: 'Hello' },
              ...cellPatch,
            } as WorkbookDocument['sheets'][number]['cells'][number],
          ],
        },
      ],
    });

    // Valid richText passes
    expect(() =>
      validateWorkbook(withCell({ richText: [{ text: 'He', style: { bold: true } }, { text: 'llo' }] })),
    ).not.toThrow();

    // Non-text cell rejected
    expect(() =>
      validateWorkbook(withCell({ content: { kind: 'number', value: 5 }, richText: [{ text: '5' }] })),
    ).toThrow(/only valid on text cells/i);

    // Concatenation mismatch rejected
    expect(() =>
      validateWorkbook(withCell({ richText: [{ text: 'Bye', style: { bold: true } }] })),
    ).toThrow(/must match cell text/i);

    // Empty run text rejected
    expect(() =>
      validateWorkbook(withCell({ richText: [{ text: '' }, { text: 'Hello' }] })),
    ).toThrow(/non-empty strings/i);

    // Exceeding maxRunsPerCell rejected
    const tooManyRuns = Array.from({ length: richTextLimits.maxRunsPerCell + 1 }, () => ({ text: 'a' }));
    expect(() =>
      validateWorkbook(withCell({ content: { kind: 'text', value: 'a'.repeat(richTextLimits.maxRunsPerCell + 1) }, richText: tooManyRuns })),
    ).toThrow(/1 to 256 runs/i);

    // Invalid run style rejected
    expect(() =>
      validateWorkbook(withCell({ richText: [{ text: 'Hello', style: { textRgb: 'invalid' } }] })),
    ).toThrow(/six uppercase hex/i);
  });
});
