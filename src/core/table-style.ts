import { applyThemeTint, type WorkbookTheme } from './theme';
import type { CellStyle, Coordinate, WorkbookName } from './workbook';
import { extentContains, tableDesign } from './workbook-names';

export const tablePalettes = {
  Blue: {
    strong: Object.freeze<CellStyle>({ fillRgb: '4F81BD', textRgb: 'F5F5F5', bold: true }),
    band: Object.freeze<CellStyle>({ fillRgb: 'B8CCE4', textRgb: '172B4D', bold: false }),
    plain: Object.freeze<CellStyle>({ fillRgb: 'DCE6F1', textRgb: '172B4D', bold: false }),
  },
  Green: {
    strong: Object.freeze<CellStyle>({ fillRgb: '548235', textRgb: 'F5F5F5', bold: true }),
    band: Object.freeze<CellStyle>({ fillRgb: 'C6DFB2', textRgb: '172B4D', bold: false }),
    plain: Object.freeze<CellStyle>({ fillRgb: 'E2EFDA', textRgb: '172B4D', bold: false }),
  },
  Orange: {
    strong: Object.freeze<CellStyle>({ fillRgb: 'C65911', textRgb: 'F5F5F5', bold: true }),
    band: Object.freeze<CellStyle>({ fillRgb: 'F8CBAD', textRgb: '172B4D', bold: false }),
    plain: Object.freeze<CellStyle>({ fillRgb: 'FCE4D6', textRgb: '172B4D', bold: false }),
  },
  Purple: {
    strong: Object.freeze<CellStyle>({ fillRgb: '8064A2', textRgb: 'F5F5F5', bold: true }),
    band: Object.freeze<CellStyle>({ fillRgb: 'CCC0DA', textRgb: '172B4D', bold: false }),
    plain: Object.freeze<CellStyle>({ fillRgb: 'E4DFEC', textRgb: '172B4D', bold: false }),
  },
  Neutral: {
    strong: Object.freeze<CellStyle>({ fillRgb: '303844', textRgb: 'F5F5F5', bold: true }),
    strongBody: Object.freeze<CellStyle>({ fillRgb: '23262B', textRgb: 'F5F5F5', bold: true }),
    strongBand: Object.freeze<CellStyle>({ fillRgb: '2A3037', textRgb: 'F5F5F5', bold: true }),
    band: Object.freeze<CellStyle>({ fillRgb: '2A3037', textRgb: 'F5F5F5', bold: false }),
    plain: Object.freeze<CellStyle>({ fillRgb: '23262B', textRgb: 'F5F5F5', bold: false }),
  },
} as const;

function themeAccentForTableStyle(
  styleName: ReturnType<typeof tableDesign>['style'],
  theme: WorkbookTheme | undefined,
): { accent: string; band: string; plain: string; headerText: string } {
  if (theme && styleName !== 'Neutral') {
    const c = theme.colors;
    const accent =
      styleName === 'Orange' ? c.accent2
      : styleName === 'Green' ? c.accent6
      : styleName === 'Purple' ? c.accent5
      : c.accent1;
    const band = applyThemeTint(accent, 0.6);
    const plain = applyThemeTint(accent, 0.8);
    return { accent, band, plain, headerText: 'F5F5F5' };
  }
  switch (styleName) {
    case 'Blue': return { accent: '4F81BD', plain: 'DCE6F1', band: 'B8CCE4', headerText: 'F5F5F5' };
    case 'Green': return { accent: '548235', plain: 'E2EFDA', band: 'C6DFB2', headerText: 'F5F5F5' };
    case 'Orange': return { accent: 'C65911', plain: 'FCE4D6', band: 'F8CBAD', headerText: 'F5F5F5' };
    case 'Purple': return { accent: '8064A2', plain: 'E4DFEC', band: 'CCC0DA', headerText: 'F5F5F5' };
    default: return { accent: '303844', plain: '23262B', band: '2A3037', headerText: 'F5F5F5' };
  }
}

export function effectiveCellStyle(
  style: CellStyle | undefined,
  point: Coordinate,
  tables: readonly WorkbookName[],
  theme?: WorkbookTheme,
): CellStyle | undefined {
  if (!tables.length) return style;
  let table: WorkbookName | undefined;
  for (let i = 0; i < tables.length; i++) {
    const candidate = tables[i]!;
    if (!candidate.area.invalid && extentContains(candidate.area, point)) {
      table = candidate;
      break;
    }
  }
  if (!table) return style;
  const design = tableDesign(table);
  const area = table.area;
  const header = point.row === area.row && design.headerRow;
  const total = point.row === area.row + area.rows - 1 && design.totalRow;
  const strong = header || total || (design.firstColumn && point.column === area.column) ||
    (design.lastColumn && point.column === area.column + area.columns - 1);
  const stripedRow = design.bandedRows && ((point.row - area.row - (design.headerRow ? 1 : 0)) % 2 !== 0);
  const striped = stripedRow || (design.bandedColumns && ((point.column - area.column) % 2 === 1));

  if (!style) {
    if (design.style === 'Neutral') {
      const palette = tablePalettes.Neutral;
      if (header || total) return palette.strong;
      if (strong) return stripedRow ? palette.strongBand : palette.strongBody;
      return stripedRow ? palette.band : palette.plain;
    }
    if (theme) {
      const { accent, band, plain, headerText } = themeAccentForTableStyle(design.style, theme);
      if (strong) return { fillRgb: accent, textRgb: headerText, bold: true };
      return striped
        ? { fillRgb: band, textRgb: '172B4D', bold: false }
        : { fillRgb: plain, textRgb: '172B4D', bold: false };
    }
    const palette = tablePalettes[design.style];
    return strong ? palette.strong : striped ? palette.band : palette.plain;
  }

  const { accent, plain, band, headerText } = themeAccentForTableStyle(design.style, theme);
  const fill = design.style === 'Neutral'
    ? (header || total ? accent : stripedRow ? band : plain)
    : (strong ? accent : striped ? band : plain);

  const fillRgb = style.fillRgb ?? (style.fillDetails ? undefined : fill);
  const textRgb = style.textRgb ?? (strong || design.style === 'Neutral' ? headerText : '172B4D');
  const bold = Boolean(style.bold || strong);

  return {
    ...style,
    ...(fillRgb && { fillRgb }),
    textRgb,
    bold,
  };
}
