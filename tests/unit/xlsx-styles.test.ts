import { expect, it } from 'vitest';
import { fillPatterns } from '../../src/core/formats/appearance';
import { borderStyles } from '../../src/core/formats/borders';
import type { CellDocument, CellStyle, SheetDocument, WorkbookDocument } from '../../src/core/workbook';
import { importXlsx, writeXlsx } from '../../src/persistence/xlsx';

import { readStyles } from '../../src/persistence/xlsx/xlsx-styles';
import { applyOoxmlTint, defaultOfficeThemeColors, ooxmlIndexedColors, readThemeColors } from '../../src/persistence/xlsx/xlsx-colors';
import { XlsxReport } from '../../src/persistence/xlsx/xlsx-report';

let sequence = 0;
const makeId = () => 'style-id-' + (++sequence);

function workbookOf(styles: readonly CellStyle[], sheet?: Partial<SheetDocument>): WorkbookDocument {
  const cells: CellDocument[] = styles.map((style, index) => ({
    id: makeId(), row: index + 1, column: 1, content: { kind: 'number', value: index }, style,
  }));
  return {
    id: makeId(), formatVersion: 1, dateSystem: '1900',
    sheets: [{
      id: makeId(), name: 'Styles', cells, rows: [], columns: [], merges: [],
      frozenPanes: { rows: 0, columns: 0 }, ...sheet,
    }],
    names: [],
  };
}

async function roundTripStyles(styles: readonly CellStyle[]): Promise<(CellStyle | undefined)[]> {
  const { blob } = await writeXlsx(workbookOf(styles));
  const { document } = await importXlsx(blob);
  const cells = document.sheets[0]!.cells;
  return styles.map((_, index) => cells.find(cell => cell.row === index + 1)?.style);
}

it('round trips the supported font, number, fill, border and alignment properties', async () => {
  const styles: CellStyle[] = [
    { bold: true, italic: true, strikethrough: true, underline: true },
    { underline: true, doubleUnderline: true },
    { underline: true, underlineKind: 'singleAccounting' },
    { underline: true, underlineKind: 'doubleAccounting', doubleUnderline: true },
    { script: 'superscript', fontFamily: 'Segoe UI', fontSize: 14, textRgb: '1F4E78' },
    { script: 'subscript', fontFamily: 'Arial', fontSize: 72 },
    { numberFormat: '#,##0.00;[Red](#,##0.00)' },
    { numberFormat: '[$-405]dd.mm.yyyy' },
    { fillRgb: '123456' },
    ...Object.keys(fillPatterns).filter(pattern => pattern !== 'none').map(pattern => ({
      fillRgb: 'FFFFFF', fillDetails: { pattern, patternRgb: '000000' },
    })),
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'horizontal', variant: 0 } },
    { fillRgb: '112233', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'vertical', variant: 1 } },
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'vertical', variant: 2 } },
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'diagonalUp', variant: 1 } },
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'diagonalDown', variant: 2 } },
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'corner', variant: 0 } },
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'corner', variant: 1 } },
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'corner', variant: 2 } },
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'corner', variant: 3 } },
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'center', variant: 0 } },
    { fillRgb: 'FFFFFF', fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'center', variant: 2 } },
    { borders: 'trbl' },
    {
      borderDetails: {
        top: { style: 'slantDashDot', rgb: '112233' },
        right: { style: 'double', rgb: '223344' },
        bottom: { style: 'mediumDashDotDot', rgb: '334455' },
        left: { style: 'dashed', rgb: '445566' },
        diagonalUp: { style: 'dotted', rgb: '556677' },
        diagonalDown: { style: 'dotted', rgb: '556677' },
      },
    },
  ];
  expect(Object.keys(borderStyles).filter(style => style !== 'none')).toHaveLength(13);
  await expect(roundTripStyles(styles)).resolves.toEqual(styles);
});

it('maps every border line style, every alignment mode and every text rotation', async () => {
  const edgeStyles = Object.keys(borderStyles).filter(style => style !== 'none');
  const borderCells: CellStyle[] = edgeStyles.map((style, index) => ({
    borderDetails: { top: { style, rgb: String(index).padStart(2, '0').repeat(3) } },
  }));
  const horizontal = ['left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'] as const;
  const vertical = ['top', 'center', 'justify', 'distributed'] as const;
  const alignmentCells: CellStyle[] = [
    ...horizontal.map(alignment => ({ alignment })),
    ...vertical.map(verticalAlignment => ({ verticalAlignment })),
    { wrap: true, alignment: 'justify' },
    { shrinkToFit: true, verticalAlignment: 'center' },
    { indent: 3, readingOrder: 'ltr' },
    { readingOrder: 'rtl', justifyLastLine: true },
    ...[-90, -45, 45, 90, 255].map(textRotation => ({ textRotation })),
  ];
  const styles = [...borderCells, ...alignmentCells];
  await expect(roundTripStyles(styles)).resolves.toEqual(styles);
});

it('canonicalizes the reversed center gradient order the way the desktop reader does', async () => {
  const original: CellStyle = {
    fillRgb: 'FFFFFF',
    fillDetails: { pattern: 'none', gradientRgb: '2288AA', shading: 'center', variant: 1 },
  };
  const result = await roundTripStyles([original]);
  expect(result[0]).toEqual({
    fillRgb: '2288AA',
    fillDetails: { pattern: 'none', gradientRgb: 'FFFFFF', shading: 'center', variant: 0 },
  });
});

it('preserves merges, explicit dimensions and both freeze axes', async () => {
  const document: WorkbookDocument = {
    id: makeId(), formatVersion: 1, dateSystem: '1900',
    sheets: [{
      id: makeId(), name: 'Geometry',
      cells: [
        { id: makeId(), row: 1, column: 1, content: { kind: 'text', value: 'Merged' } },
        { id: makeId(), row: 4, column: 1, content: { kind: 'number', value: 1 }, style: { bold: true } },
        { id: makeId(), row: 4, column: 3, content: { kind: 'blank' }, style: { italic: true } },
      ],
      rows: [{ index: 2, size: 40 }, { index: 3, size: 26, hidden: true }],
      columns: [{ index: 1, size: 124 }, { index: 3, size: 61, hidden: true }],
      merges: [{ row: 1, column: 1, rows: 2, columns: 2 }],
      frozenPanes: { rows: 1, columns: 2 },
    }],
    names: [],
  };
  const { blob } = await writeXlsx(document);
  const { document: loaded } = await importXlsx(blob);
  const sheet = loaded.sheets[0]!;
  expect(sheet.merges).toEqual([{ row: 1, column: 1, rows: 2, columns: 2 }]);
  expect(sheet.frozenPanes).toEqual({ rows: 1, columns: 2 });
  expect(sheet.defaultRowHeight).toBe(26);
  expect(sheet.defaultColumnWidth).toBe(96);
  expect(sheet.rows).toEqual([{ index: 2, size: 40, hidden: false }, { index: 3, hidden: true }]);
  expect(sheet.columns).toEqual([{ index: 1, size: 124, hidden: false }, { index: 3, size: 61, hidden: true }]);
});

it('resolves xl/theme/theme1.xml clrScheme slots with OOXML tint and custom/standard indexed colors', () => {
  const themeXml = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="CustomTheme">' +
    '<a:themeElements><a:clrScheme name="Custom">' +
    '<a:dk1><a:sysClr val="windowText" lastClr="111111"/></a:dk1>' +
    '<a:lt1><a:sysClr val="window" lastClr="FAFAFA"/></a:lt1>' +
    '<a:dk2><a:srgbClr val="223344"/></a:dk2>' +
    '<a:lt2><a:srgbClr val="EAEAEA"/></a:lt2>' +
    '<a:accent1><a:srgbClr val="1188CC"/></a:accent1>' +
    '<a:accent2><a:srgbClr val="EE5522"/></a:accent2>' +
    '<a:accent3><a:srgbClr val="77AA33"/></a:accent3>' +
    '<a:accent4><a:srgbClr val="AA44BB"/></a:accent4>' +
    '<a:accent5><a:srgbClr val="339988"/></a:accent5>' +
    '<a:accent6><a:srgbClr val="DD8811"/></a:accent6>' +
    '<a:hlink><a:srgbClr val="0055CC"/></a:hlink>' +
    '<a:folHlink><a:srgbClr val="663399"/></a:folHlink>' +
    '</a:clrScheme></a:themeElements></a:theme>';
  const palette = readThemeColors(new TextEncoder().encode(themeXml));
  // lt1 is slot 0 and dk1 is slot 1 even when <a:dk1> precedes <a:lt1> in theme1.xml.
  expect(palette[0]).toBe('FAFAFA');
  expect(palette[1]).toBe('111111');
  expect(palette[4]).toBe('1188CC');

  const stylesXml = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="5">' +
    '<font><color theme="1"/></font>' +
    '<font><color indexed="81"/></font>' +
    '<font><color theme="4" tint="0.4"/></font>' +
    '<font><color indexed="2"/></font>' +
    '<font><color indexed="10"/></font>' +
    '</fonts>' +
    '<fills count="4">' +
    '<fill><patternFill patternType="none"/></fill>' +
    '<fill><patternFill patternType="gray125"/></fill>' +
    '<fill><patternFill patternType="solid"><fgColor theme="1"/></patternFill></fill>' +
    '<fill><patternFill patternType="solid"><fgColor theme="5" tint="-0.25"/></patternFill></fill>' +
    '</fills>' +
    '<borders count="2">' +
    '<border/>' +
    '<border><left style="thin"><color indexed="12"/></left></border>' +
    '</borders>' +
    '<cellXfs count="5">' +
    '<xf fontId="0" fillId="0" borderId="0"/>' +
    '<xf fontId="1" fillId="0" borderId="0"/>' +
    '<xf fontId="2" fillId="2" borderId="1"/>' +
    '<xf fontId="3" fillId="3" borderId="0"/>' +
    '<xf fontId="4" fillId="0" borderId="0"/>' +
    '</cellXfs>' +
    '<dxfs count="1"><dxf><font><color theme="4"/></font><fill><patternFill patternType="solid"><bgColor indexed="64"/></patternFill></fill></dxf></dxfs>' +
    '<colors><indexedColors>' +
    Array.from({ length: 11 }, (_, idx) => `<rgbColor rgb="${idx === 10 ? 'FF12AB34' : ooxmlIndexedColors[idx]}"/>`).join('') +
    '</indexedColors></colors>' +
    '</styleSheet>';

  const report = new XlsxReport();
  const styles = readStyles(new TextEncoder().encode(stylesXml), report, palette);
  expect(report.has('theme-font')).toBe(false);
  expect(report.has('theme-fill')).toBe(false);
  expect(report.has('theme-border')).toBe(false);
  expect(report.has('theme-dxf')).toBe(false);

  // Untinted theme="1" (dk1) and indexed="81" remain dark-mode defaults.
  expect(styles.cellStyle(0)?.textRgb).toBeUndefined();
  expect(styles.cellStyle(1)?.textRgb).toBeUndefined();

  // Tinted theme="4" accent1, untinted dk1 fill (explicit dark fill), custom/standard indexed colors.
  expect(styles.cellStyle(2)?.textRgb).toBe(applyOoxmlTint('1188CC', 0.4));
  expect(styles.cellStyle(2)?.fillRgb).toBe('111111');
  expect(styles.cellStyle(2)?.borderDetails?.left).toEqual({ style: 'thin', rgb: '0000FF' });
  expect(styles.cellStyle(3)?.textRgb).toBe('FF0000');
  expect(styles.cellStyle(3)?.fillRgb).toBe(applyOoxmlTint('EE5522', -0.25));
  expect(styles.cellStyle(4)?.textRgb).toBe('12AB34');

  const dxf0 = styles.dxfStyle(0);
  expect(dxf0?.textRgb).toBe('1188CC');
  expect(dxf0?.fillRgb).toBeUndefined();
  expect(defaultOfficeThemeColors).toHaveLength(12);
});

it('treats literal FF000000 on the default Normal font (fontId=0) as automatic text while keeping explicit black fonts', () => {
  const xml = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2">' +
    '<font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font>' +
    '<font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font>' +
    '</fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '</cellXfs>' +
    '</styleSheet>';
  const report = new XlsxReport();
  const styles = readStyles(new TextEncoder().encode(xml), report);
  expect(styles.cellStyle(0)?.textRgb).toBeUndefined();
  expect(styles.cellStyle(1)?.textRgb).toBe('000000');
});

it('reads workbook default font family and size from fontId=0 and omits redundant defaults on cells', () => {
  const xml = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="3">' +
    '<font><sz val="12"/><color theme="1"/><name val="Aptos Narrow"/></font>' +
    '<font><sz val="12"/><color theme="1"/><name val="Stencil"/></font>' +
    '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>' +
    '</fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="3">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '</cellXfs>' +
    '</styleSheet>';
  const report = new XlsxReport();
  const styles = readStyles(new TextEncoder().encode(xml), report);
  expect(styles.defaultFontFamily).toBe('Aptos Narrow');
  expect(styles.defaultFontSize).toBe(12);
  expect(styles.cellStyle(0)).toBeUndefined();
  expect(styles.cellStyle(1)).toEqual({ fontFamily: 'Stencil' });
  expect(styles.cellStyle(2)).toEqual({ fontFamily: 'Calibri', fontSize: 11 });
});

it('resolves scheme=major/minor fonts against themeFonts and always populates defaultFontSize', () => {
  const xml = '<?xml version="1.0" encoding="UTF-8"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2">' +
    '<font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>' +
    '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><scheme val="major"/></font>' +
    '</fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="2">' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
    '</cellXfs>' +
    '</styleSheet>';
  const report = new XlsxReport();
  const styles = readStyles(
    new TextEncoder().encode(xml),
    report,
    undefined,
    { name: 'Office', major: 'Cambria', minor: 'Calibri' },
  );
  expect(styles.defaultFontFamily).toBe('Calibri');
  expect(styles.defaultFontSize).toBe(11);
  expect(styles.cellStyle(1)).toEqual({ fontFamily: 'Cambria', fontScheme: 'major' });
});
