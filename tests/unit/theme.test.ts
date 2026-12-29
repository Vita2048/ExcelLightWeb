import { describe, expect, it } from 'vitest';
import {
  applyThemeTint,
  builtInColorPalettes,
  builtInEffectPresets,
  builtInFontPairs,
  builtInThemes,
  defaultWorkbookTheme,
  resolveThemeColor,
  resolveThemeFont,
  rethemeWorkbookDocument,
  themeColorIndexToSlot,
  themeColorSlotToIndex,
} from '../../src/core/theme';
import { getPaletteColors, getSeriesColor } from '../../src/charts/palettes';
import { effectiveCellStyle } from '../../src/core/table-style';
import { newWorkbook, type WorkbookDocument } from '../../src/core/workbook';
import { validateWorkbook } from '../../src/core/workbook-validation';
import { WorkbookSession } from '../../src/application/workbook-session';
import {
  setWorkbookTheme,
  setWorkbookThemeColors,
  setWorkbookThemeEffects,
  setWorkbookThemeFonts,
} from '../../src/application/theme-commands';
import { readDefaultShapeStyle } from '../../src/persistence/xlsx/xlsx-theme';

function makeGuidFactory() {
  let n = 0;
  return () => `00000000-0000-4000-8000-${String(++n).padStart(12, '0')}`;
}

describe('Workbook themes and live re-theming', () => {
  it('exposes complete built-in galleries and slot index mappings', () => {
    expect(builtInThemes).toHaveLength(29);
    expect(builtInEffectPresets).toHaveLength(15);
    expect(builtInColorPalettes).toHaveLength(12);
    expect(builtInFontPairs).toHaveLength(12);
    const berlin = builtInThemes.find(t => t.name === 'Berlin');
    expect(berlin?.colors.accent1).toBe('F09415');
    expect(berlin?.fonts.major).toBe('Trebuchet MS');
    expect(builtInEffectPresets.map(p => p.id)).toEqual(
      expect.arrayContaining(['bandedEdges', 'frostedGlass', 'reflection', 'glossy']),
    );
    expect(themeColorSlotToIndex('lt1')).toBe(0);
    expect(themeColorSlotToIndex('accent1')).toBe(4);
    expect(themeColorSlotToIndex('folHlink')).toBe(11);
    expect(themeColorIndexToSlot(4)).toBe('accent1');
    expect(themeColorIndexToSlot(99)).toBeUndefined();
  });

  it('derives chart palette colors and table styles from active workbook theme', () => {
    const berlin = builtInThemes.find(t => t.name === 'Berlin')!;
    expect(getPaletteColors('colorful-1', berlin)[0]).toBe('#F09415');
    expect(getSeriesColor('colorful-1', 0, undefined, berlin)).toBe('#F09415');
    expect(getSeriesColor('colorful-1', 1, undefined, berlin)).toBe('#C1B56B');
    expect(getPaletteColors('monochrome-1', berlin)[2]).toBe('#F09415');

    const blueTable = {
      id: 'tbl-1',
      name: 'Orders',
      isTable: true,
      area: { sheetId: 'sheet-1', row: 1, column: 1, rows: 4, columns: 2 },
      design: { style: 'TableStyleMedium2' as const, headerRow: true, totalRow: false, bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false, filterButton: true },
    };
    const header = effectiveCellStyle(undefined, { row: 1, column: 1 }, [blueTable], berlin);
    expect(header?.fillRgb).toBe('F09415');
    const banded = effectiveCellStyle(undefined, { row: 2, column: 1 }, [blueTable], berlin);
    expect(banded?.fillRgb).toBe(applyThemeTint('F09415', 0.8));
  });

  it('applies positive and negative OOXML HLS tints accurately', () => {
    expect(applyThemeTint('4472C4', 0)).toBe('4472C4');
    expect(applyThemeTint('4472C4', 1)).toBe('FFFFFF');
    expect(applyThemeTint('4472C4', -1)).toBe('000000');
    expect(resolveThemeColor({ slot: 'accent1', tint: 0.4 }, defaultWorkbookTheme)).not.toBe('4472C4');
    expect(resolveThemeFont('major', builtInThemes[0]!)).toBe('Aptos Display');
    expect(resolveThemeFont('minor', builtInThemes[0]!)).toBe('Aptos Narrow');
  });

  it('re-resolves semantic theme refs while preserving explicit RGB/font overrides', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const sheet = base.sheets[0]!;
    const doc: WorkbookDocument = {
      ...base,
      sheets: [{
        ...sheet,
        cells: [
          {
            id: makeId(),
            row: 1,
            column: 1,
            content: { kind: 'text', value: 'Themed' },
            style: {
              fillRgb: '4472C4',
              fillTheme: { slot: 'accent1' },
              textRgb: '000000',
              textTheme: { slot: 'dk1' },
              fontFamily: 'Calibri',
              fontScheme: 'minor',
            },
          },
          {
            id: makeId(),
            row: 1,
            column: 2,
            content: { kind: 'text', value: 'Explicit' },
            style: {
              fillRgb: 'FF0000',
              fontFamily: 'Georgia',
            },
          },
        ],
      }],
    };
    const nextTheme = builtInThemes.find(t => t.name === 'Facet')!;
    const rethemed = rethemeWorkbookDocument(doc, nextTheme);
    validateWorkbook(rethemed);
    expect(rethemed.theme?.name).toBe('Facet');
    expect(rethemed.sheets[0]!.cells[0]!.style?.fillRgb).toBe(nextTheme.colors.accent1);
    expect(rethemed.sheets[0]!.cells[0]!.style?.fontFamily).toBe(nextTheme.fonts.minor);
    // Explicit overrides stay untouched
    expect(rethemed.sheets[0]!.cells[1]!.style?.fillRgb).toBe('FF0000');
    expect(rethemed.sheets[0]!.cells[1]!.style?.fontFamily).toBe('Georgia');
  });

  it('supports atomic theme/color/font/effect commands with Undo/Redo', () => {
    const makeId = makeGuidFactory();
    const base = newWorkbook(makeId);
    const session = new WorkbookSession(base, { makeId });

    const facet = builtInThemes.find(t => t.name === 'Facet')!;
    session.execute(setWorkbookTheme(session.capture(), facet));
    expect(session.active.theme?.name).toBe('Facet');

    session.execute(setWorkbookThemeColors(session.capture(), builtInColorPalettes[2]!));
    expect(session.active.theme?.colors.name).toBe('Grayscale');

    session.execute(setWorkbookThemeFonts(session.capture(), builtInFontPairs[0]!));
    expect(session.active.theme?.fonts.minor).toBe('Aptos Narrow');

    session.execute(setWorkbookThemeEffects(session.capture(), 'bandedEdges', 'Banded Edges'));
    expect(session.active.theme?.effects).toBe('bandedEdges');

    session.undo();
    expect(session.active.theme?.effects).toBe('subtle');
    session.undo();
    expect(session.active.theme?.fonts.name).toBe(facet.fonts.name);
    session.redo();
    expect(session.active.theme?.fonts.minor).toBe('Aptos Narrow');
  });

  it('readDefaultShapeStyle keeps opacity undefined when solidFill omits <a:alpha>, and honors explicit alpha', () => {
    const encoder = new TextEncoder();
    const wrapTheme = (solidFillXml: string) => encoder.encode(
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test">' +
      '<a:objectDefaults><a:spDef><a:spPr>' +
      solidFillXml +
      '</a:spPr></a:spDef></a:objectDefaults></a:theme>',
    );

    const opaque = readDefaultShapeStyle(wrapTheme('<a:solidFill><a:srgbClr val="0070C0"/></a:solidFill>'));
    expect(opaque?.fill).toEqual({ kind: 'solid', colorRgb: '0070C0' });
    expect(opaque?.opacity).toBeUndefined();

    const translucent = readDefaultShapeStyle(wrapTheme('<a:solidFill><a:srgbClr val="0070C0"><a:alpha val="40000"/></a:srgbClr></a:solidFill>'));
    expect(translucent?.opacity).toBe(0.4);

    const transparent = readDefaultShapeStyle(wrapTheme('<a:solidFill><a:srgbClr val="0070C0"><a:alpha val="0"/></a:srgbClr></a:solidFill>'));
    expect(transparent?.opacity).toBe(0);
  });
});
