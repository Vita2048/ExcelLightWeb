import { applyThemeTint, defaultWorkbookTheme, type WorkbookTheme } from './theme';
import type { CellFill, CellStyle, Coordinate, WorkbookName } from './workbook';
import { extentContains, tableDesign } from './workbook-names';

export type LegacyTableStyleId = 'Neutral' | 'Blue' | 'Green' | 'Orange' | 'Purple';

export const tableStyleElementKeys = [
  'wholeTable',
  'firstColumnStripe',
  'secondColumnStripe',
  'firstRowStripe',
  'secondRowStripe',
  'lastColumn',
  'firstColumn',
  'headerRow',
  'totalRow',
  'firstHeaderCell',
  'lastHeaderCell',
  'firstTotalCell',
  'lastTotalCell',
] as const;

export type TableStyleElementKey = (typeof tableStyleElementKeys)[number];

export const tableStyleElementLabels: Readonly<Record<TableStyleElementKey, string>> = Object.freeze({
  wholeTable: 'Whole Table',
  firstColumnStripe: 'First Column Stripe',
  secondColumnStripe: 'Second Column Stripe',
  firstRowStripe: 'First Row Stripe',
  secondRowStripe: 'Second Row Stripe',
  lastColumn: 'Last Column',
  firstColumn: 'First Column',
  headerRow: 'Header Row',
  totalRow: 'Total Row',
  firstHeaderCell: 'First Header Cell',
  lastHeaderCell: 'Last Header Cell',
  firstTotalCell: 'First Total Cell',
  lastTotalCell: 'Last Total Cell',
});

export interface TableElementFormat {
  readonly fillRgb?: string;
  readonly fillDetails?: CellFill;
  readonly textRgb?: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strikethrough?: boolean;
  readonly borderRgb?: string;
  readonly borderOuter?: boolean;
  readonly borderInner?: boolean;
  readonly stripeSize?: number;
}

export type CustomTableStyleId = `CustomTableStyle_${string}`;

export interface CustomTableStyle {
  readonly id: CustomTableStyleId;
  readonly name: string;
  readonly elements: Readonly<Partial<Record<TableStyleElementKey, TableElementFormat>>>;
}

export type ExcelTableStyleId =
  | `TableStyleLight${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21}`
  | `TableStyleMedium${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 | 22 | 23 | 24 | 25 | 26 | 27 | 28}`
  | `TableStyleDark${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11}`;

export type TableStyleId = ExcelTableStyleId | CustomTableStyleId | 'None' | LegacyTableStyleId;

export type TableStyleCategory = 'Light' | 'Medium' | 'Dark';

export interface TableStyleSpec {
  readonly id: ExcelTableStyleId;
  readonly label: string;
  readonly category: TableStyleCategory;
  readonly index: number;
}

export interface ResolvedTableStylePalette {
  readonly headerFill?: string;
  readonly headerText: string;
  readonly totalFill?: string;
  readonly totalText: string;
  readonly bandFill?: string;
  readonly plainFill?: string;
  readonly bodyText: string;
  readonly strongFill?: string;
  readonly strongText: string;
  readonly borderRgb?: string;
  readonly hasInnerGrid?: boolean;
  readonly hasHeaderTopBottom?: boolean;
  readonly hasHorizontalLines?: boolean;
  readonly frameSideColumns?: boolean;
  readonly dividerColor?: string;
}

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

const styleColorNames = ['Black', 'Accent 1', 'Accent 2', 'Accent 3', 'Accent 4', 'Accent 5', 'Accent 6'] as const;

function buildSpecs(category: TableStyleCategory, count: number): TableStyleSpec[] {
  const out: TableStyleSpec[] = [];
  for (let i = 1; i <= count; i++) {
    const id = `TableStyle${category}${i}` as ExcelTableStyleId;
    const slotLabel = category === 'Dark' && i >= 8
      ? `Custom ${i}`
      : styleColorNames[(i - 1) % 7]!;
    out.push({
      id,
      label: `${category} ${i} — ${slotLabel}`,
      category,
      index: i,
    });
  }
  return out;
}

export const excelTableStyles: readonly TableStyleSpec[] = Object.freeze([
  ...buildSpecs('Light', 21),
  ...buildSpecs('Medium', 28),
  ...buildSpecs('Dark', 11),
]);

const excelTableStyleByLower = new Map<string, ExcelTableStyleId>(
  excelTableStyles.map(s => [s.id.toLowerCase(), s.id]),
);

const legacyStyleIds = new Set<string>(['Neutral', 'Blue', 'Green', 'Orange', 'Purple']);

const customStyleIdPattern = /^CustomTableStyle_[A-Za-z0-9_-]{1,64}$/u;

export function isValidTableStyle(
  value: unknown,
  customStyles?: readonly CustomTableStyle[],
): value is TableStyleId {
  if (typeof value !== 'string') return false;
  if (value === 'None' || legacyStyleIds.has(value)) return true;
  if (excelTableStyleByLower.get(value.toLowerCase()) === value) return true;
  if (customStyleIdPattern.test(value)) {
    return customStyles ? customStyles.some(s => s.id === value) : true;
  }
  return false;
}

export function normalizeOoxmlTableStyle(name: string | undefined): TableStyleId | undefined {
  if (!name) return undefined;
  const trimmed = name.trim();
  if (!trimmed) return undefined;
  if (trimmed.toLowerCase() === 'none') return 'None';
  return excelTableStyleByLower.get(trimmed.toLowerCase());
}

/** Returns readable foreground text hex (`FFFFFF` or `172B4D`) for a given 6-digit fill hex. */
function contrastTextRgb(hex: string): string {
  const clean = hex.replace(/^#/u, '');
  if (!/^[0-9a-fA-F]{6}$/u.test(clean)) return '172B4D';
  const r = Number.parseInt(clean.slice(0, 2), 16);
  const g = Number.parseInt(clean.slice(2, 4), 16);
  const b = Number.parseInt(clean.slice(4, 6), 16);
  const luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return luminance < 145 ? 'FFFFFF' : '172B4D';
}

function slotColorForIndex(colIdx: number, theme: WorkbookTheme): string {
  const c = theme.colors;
  switch (colIdx % 7) {
    case 0: return c.dk1;
    case 1: return c.accent1;
    case 2: return c.accent2;
    case 3: return c.accent3;
    case 4: return c.accent4;
    case 5: return c.accent5;
    default: return c.accent6;
  }
}

export function resolveTableStylePalette(
  style: TableStyleId,
  theme?: WorkbookTheme,
  customStyles?: readonly CustomTableStyle[],
): ResolvedTableStylePalette {
  const activeTheme = theme ?? defaultWorkbookTheme;
  const c = activeTheme.colors;

  if (style === 'None') {
    return {
      headerText: '172B4D',
      totalText: '172B4D',
      bodyText: '172B4D',
      strongText: '172B4D',
    };
  }

  if (style.startsWith('CustomTableStyle_')) {
    const custom = customStyles?.find(s => s.id === style);
    const whole = custom?.elements.wholeTable;
    const hdr = custom?.elements.headerRow;
    const tot = custom?.elements.totalRow;
    const band = custom?.elements.firstRowStripe;
    const plain = custom?.elements.secondRowStripe;
    const firstCol = custom?.elements.firstColumn;
    const headerFill = hdr?.fillRgb ?? whole?.fillRgb ?? 'FFFFFF';
    const totalFill = tot?.fillRgb ?? whole?.fillRgb ?? 'FFFFFF';
    const bandFill = band?.fillRgb ?? whole?.fillRgb ?? 'FFFFFF';
    const plainFill = plain?.fillRgb ?? whole?.fillRgb ?? 'FFFFFF';
    const strongFill = firstCol?.fillRgb ?? hdr?.fillRgb ?? whole?.fillRgb ?? 'FFFFFF';
    const borderRgb = hdr?.borderRgb ?? whole?.borderRgb ?? band?.borderRgb;
    return {
      headerFill,
      headerText: hdr?.textRgb ?? whole?.textRgb ?? contrastTextRgb(headerFill),
      totalFill,
      totalText: tot?.textRgb ?? whole?.textRgb ?? contrastTextRgb(totalFill),
      bandFill,
      plainFill,
      bodyText: plain?.textRgb ?? band?.textRgb ?? whole?.textRgb ?? '172B4D',
      strongFill,
      strongText: firstCol?.textRgb ?? whole?.textRgb ?? contrastTextRgb(strongFill),
      ...(borderRgb ? { borderRgb } : {}),
      hasInnerGrid: Boolean(whole?.borderInner || band?.borderInner),
      hasHeaderTopBottom: Boolean(hdr?.borderOuter),
    };
  }

  // Legacy aliases
  if (style === 'Neutral') {
    return {
      headerFill: '303844',
      headerText: 'F5F5F5',
      totalFill: '303844',
      totalText: 'F5F5F5',
      bandFill: '2A3037',
      plainFill: '23262B',
      bodyText: 'F5F5F5',
      strongFill: '2A3037',
      strongText: 'F5F5F5',
    };
  }
  if (style === 'Blue' || style === 'Green' || style === 'Orange' || style === 'Purple') {
    if (!theme) {
      const legacy = tablePalettes[style];
      return {
        headerFill: legacy.strong.fillRgb!,
        headerText: legacy.strong.textRgb ?? 'F5F5F5',
        totalFill: legacy.strong.fillRgb!,
        totalText: legacy.strong.textRgb ?? 'F5F5F5',
        bandFill: legacy.band.fillRgb!,
        plainFill: legacy.plain.fillRgb!,
        bodyText: legacy.plain.textRgb ?? '172B4D',
        strongFill: legacy.strong.fillRgb!,
        strongText: legacy.strong.textRgb ?? 'F5F5F5',
      };
    }
    const accent =
      style === 'Orange' ? c.accent2
      : style === 'Green' ? c.accent6
      : style === 'Purple' ? c.accent5
      : c.accent1;
    const band = applyThemeTint(accent, 0.6);
    const plain = applyThemeTint(accent, 0.8);
    const hdrText = contrastTextRgb(accent);
    return {
      headerFill: accent,
      headerText: hdrText,
      totalFill: accent,
      totalText: hdrText,
      bandFill: band,
      plainFill: plain,
      bodyText: '172B4D',
      strongFill: accent,
      strongText: hdrText,
    };
  }

  const match = /^TableStyle(Light|Medium|Dark)(\d+)$/u.exec(style);
  if (!match) {
    return resolveTableStylePalette('TableStyleMedium2', activeTheme);
  }
  const category = match[1] as TableStyleCategory;
  const idx = Number.parseInt(match[2]!, 10);
  const colIdx = (idx - 1) % 7;
  const slot = slotColorForIndex(colIdx, activeTheme);

  if (category === 'Light') {
    if (idx <= 7) {
      // Light 1..7: white header with accent text & top/bottom border, subtle tinted stripes
      const band = colIdx === 0 ? (idx === 1 ? 'FFFFFF' : 'E7E6E6') : applyThemeTint(slot, 0.8);
      return {
        headerFill: 'FFFFFF',
        headerText: slot,
        totalFill: 'FFFFFF',
        totalText: slot,
        bandFill: band,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        strongFill: band,
        strongText: '172B4D',
        borderRgb: slot,
        hasHeaderTopBottom: true,
        ...(idx === 1 ? {} : { hasHorizontalLines: true }),
      };
    }
    if (idx <= 14) {
      // Light 8..14: solid accent header, clean white body with accent horizontal row borders
      const hdrText = contrastTextRgb(slot);
      return {
        headerFill: slot,
        headerText: hdrText,
        totalFill: 'FFFFFF',
        totalText: slot,
        bandFill: 'FFFFFF',
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        strongFill: slot,
        strongText: hdrText,
        borderRgb: slot,
        hasHeaderTopBottom: true,
        hasHorizontalLines: true,
      };
    }
    // Light 15..21: white header with crisp full colored inner grid
    const hdrText = colIdx === 0 ? slot : slot;
    return {
      headerFill: 'FFFFFF',
      headerText: hdrText,
      totalFill: 'FFFFFF',
      totalText: slot,
      bandFill: colIdx === 0 ? 'F2F2F2' : applyThemeTint(slot, 0.9),
      plainFill: 'FFFFFF',
      bodyText: '172B4D',
      strongFill: colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8),
      strongText: '172B4D',
      borderRgb: slot,
      hasInnerGrid: true,
      hasHeaderTopBottom: true,
    };
  }

  if (category === 'Medium') {
    const hdrText = contrastTextRgb(slot);
    if (idx <= 7) {
      // Medium 1..7: solid header, 80% tint band, white plain, horizontal lines (Excel default = Medium 2)
      const band = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
      return {
        headerFill: slot,
        headerText: hdrText,
        totalFill: 'FFFFFF',
        totalText: '172B4D',
        bandFill: band,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        strongFill: slot,
        strongText: hdrText,
        borderRgb: slot,
        hasHorizontalLines: true,
      };
    }
    if (idx <= 14) {
      // Medium 8..14: solid header + solid framed side columns, tinted stripes, white gridlines
      const band = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.6);
      const plain = colIdx === 0 ? 'E6E6E6' : applyThemeTint(slot, 0.8);
      return {
        headerFill: slot,
        headerText: hdrText,
        totalFill: slot,
        totalText: hdrText,
        bandFill: band,
        plainFill: plain,
        bodyText: '172B4D',
        strongFill: slot,
        strongText: hdrText,
        borderRgb: slot,
        frameSideColumns: true,
        hasInnerGrid: true,
        dividerColor: 'FFFFFF',
      };
    }
    if (idx <= 21) {
      // Medium 15..21: solid header + solid framed side columns, neutral gray band, white plain
      return {
        headerFill: slot,
        headerText: hdrText,
        totalFill: 'FFFFFF',
        totalText: '172B4D',
        bandFill: c.lt2,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        strongFill: slot,
        strongText: hdrText,
        borderRgb: slot,
        frameSideColumns: true,
        hasHeaderTopBottom: true,
        dividerColor: 'FFFFFF',
      };
    }
    // Medium 22..28: soft pastel header (60% tint, dark text), 80%/90% tinted body, full crisp grid
    const hdrFill = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.6);
    const band = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
    const plain = colIdx === 0 ? 'EFEFEF' : applyThemeTint(slot, 0.9);
    return {
      headerFill: hdrFill,
      headerText: '172B4D',
      totalFill: hdrFill,
      totalText: '172B4D',
      bandFill: band,
      plainFill: plain,
      bodyText: '172B4D',
      strongFill: hdrFill,
      strongText: '172B4D',
      borderRgb: colIdx === 0 ? '000000' : applyThemeTint(slot, -0.2),
      hasInnerGrid: true,
      hasHeaderTopBottom: true,
    };
  }

  // Dark 1..11
  if (idx === 1) {
    return {
      headerFill: c.dk1,
      headerText: 'FFFFFF',
      totalFill: c.dk1,
      totalText: 'FFFFFF',
      bandFill: '595959',
      plainFill: '3F3F3F',
      bodyText: 'FFFFFF',
      strongFill: c.dk1,
      strongText: 'FFFFFF',
      borderRgb: '7F7F7F',
      hasInnerGrid: true,
      dividerColor: 'FFFFFF',
    };
  }
  if (idx <= 7) {
    const band = applyThemeTint(slot, -0.35);
    const plain = applyThemeTint(slot, -0.5);
    return {
      headerFill: c.dk1,
      headerText: 'FFFFFF',
      totalFill: c.dk1,
      totalText: 'FFFFFF',
      bandFill: band,
      plainFill: plain,
      bodyText: 'FFFFFF',
      strongFill: c.dk1,
      strongText: 'FFFFFF',
      borderRgb: slot,
      hasInnerGrid: true,
      dividerColor: 'FFFFFF',
    };
  }
  if (idx === 8) {
    return {
      headerFill: c.dk1,
      headerText: 'FFFFFF',
      totalFill: c.dk1,
      totalText: 'FFFFFF',
      bandFill: 'BFBFBF',
      plainFill: 'D9D9D9',
      bodyText: '172B4D',
      strongFill: c.dk1,
      strongText: 'FFFFFF',
      borderRgb: '7F7F7F',
    };
  }
  // Dark 9..11: dual-accent combinations
  const pair: readonly [string, string] =
    idx === 9 ? [c.accent2, c.accent1]
    : idx === 10 ? [c.accent4, c.accent3]
    : [c.accent6, c.accent5];
  const hdrFill = applyThemeTint(pair[0], -0.2);
  const hdrText = contrastTextRgb(hdrFill);
  return {
    headerFill: hdrFill,
    headerText: hdrText,
    totalFill: hdrFill,
    totalText: hdrText,
    bandFill: applyThemeTint(pair[1], 0.6),
    plainFill: applyThemeTint(pair[1], 0.8),
    bodyText: '172B4D',
    strongFill: hdrFill,
    strongText: hdrText,
    borderRgb: pair[0],
  };
}

export function effectiveCellStyle(
  style: CellStyle | undefined,
  point: Coordinate,
  tables: readonly WorkbookName[],
  theme?: WorkbookTheme,
  customStyles?: readonly CustomTableStyle[],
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
  if (design.style === 'None') return style;

  const area = table.area;
  const header = point.row === area.row && design.headerRow;
  const total = point.row === area.row + area.rows - 1 && design.totalRow;
  const firstCol = design.firstColumn && point.column === area.column;
  const lastCol = design.lastColumn && point.column === area.column + area.columns - 1;
  const strong = header || total || firstCol || lastCol;
  const bodyRowOffset = point.row - area.row - (design.headerRow ? 1 : 0);
  const bodyColOffset = point.column - area.column;
  const stripedRow = design.bandedRows && (bodyRowOffset % 2 !== 0);
  const striped = stripedRow || (design.bandedColumns && (bodyColOffset % 2 === 1));

  if (design.style.startsWith('CustomTableStyle_')) {
    const custom = customStyles?.find(s => s.id === design.style);
    if (!custom) return style;
    const layers: (TableElementFormat | undefined)[] = [custom.elements.wholeTable];
    if (!header && !total && design.bandedColumns) {
      const s1 = custom.elements.firstColumnStripe?.stripeSize ?? 1;
      const s2 = custom.elements.secondColumnStripe?.stripeSize ?? 1;
      const cycle = s1 + s2;
      const pos = ((bodyColOffset % cycle) + cycle) % cycle;
      layers.push(pos < s1 ? custom.elements.firstColumnStripe : custom.elements.secondColumnStripe);
    }
    if (!header && !total && design.bandedRows) {
      const r1 = custom.elements.firstRowStripe?.stripeSize ?? 1;
      const r2 = custom.elements.secondRowStripe?.stripeSize ?? 1;
      const cycle = r1 + r2;
      const pos = ((bodyRowOffset % cycle) + cycle) % cycle;
      layers.push(pos < r1 ? custom.elements.firstRowStripe : custom.elements.secondRowStripe);
    }
    if (firstCol) layers.push(custom.elements.firstColumn);
    if (lastCol) layers.push(custom.elements.lastColumn);
    if (header) layers.push(custom.elements.headerRow);
    if (total) layers.push(custom.elements.totalRow);
    if (header && firstCol) layers.push(custom.elements.firstHeaderCell);
    if (header && lastCol) layers.push(custom.elements.lastHeaderCell);
    if (total && firstCol) layers.push(custom.elements.firstTotalCell);
    if (total && lastCol) layers.push(custom.elements.lastTotalCell);

    let fillRgb: string | undefined;
    let fillDetails: CellFill | undefined;
    let textRgb: string | undefined;
    let bold: boolean | undefined;
    let italic: boolean | undefined;
    let underline: boolean | undefined;
    let strikethrough: boolean | undefined;
    for (const layer of layers) {
      if (!layer) continue;
      if (layer.fillDetails !== undefined) {
        fillDetails = layer.fillDetails;
        fillRgb = layer.fillRgb;
      } else if (layer.fillRgb !== undefined) {
        fillRgb = layer.fillRgb;
        fillDetails = undefined;
      }
      if (layer.textRgb !== undefined) textRgb = layer.textRgb;
      if (layer.bold !== undefined) bold = layer.bold;
      if (layer.italic !== undefined) italic = layer.italic;
      if (layer.underline !== undefined) underline = layer.underline;
      if (layer.strikethrough !== undefined) strikethrough = layer.strikethrough;
    }
    const base = style ?? {};
    const hasAuthoredFill = base.fillRgb !== undefined || base.fillDetails !== undefined;
    const outFill = hasAuthoredFill ? base.fillRgb : fillRgb;
    const outFillDetails = hasAuthoredFill ? base.fillDetails : fillDetails;
    const outText = base.textRgb ?? textRgb;
    const outBold = base.bold ?? bold;
    const outItalic = base.italic ?? italic;
    const outUnderline = base.underline ?? underline;
    const outStrike = base.strikethrough ?? strikethrough;
    if (
      outFill === undefined &&
      outFillDetails === undefined &&
      outText === undefined &&
      outBold === undefined &&
      outItalic === undefined &&
      outUnderline === undefined &&
      outStrike === undefined
    ) {
      return style;
    }
    return {
      ...base,
      ...(outFill !== undefined ? { fillRgb: outFill } : {}),
      ...(outFillDetails !== undefined ? { fillDetails: outFillDetails } : {}),
      ...(outText !== undefined ? { textRgb: outText } : {}),
      ...(outBold !== undefined ? { bold: outBold } : {}),
      ...(outItalic !== undefined ? { italic: outItalic } : {}),
      ...(outUnderline !== undefined ? { underline: outUnderline } : {}),
      ...(outStrike !== undefined ? { strikethrough: outStrike } : {}),
    };
  }

  if (!style) {
    if (design.style === 'Neutral') {
      const palette = tablePalettes.Neutral;
      if (header || total) return palette.strong;
      if (strong) return stripedRow ? palette.strongBand : palette.strongBody;
      return stripedRow ? palette.band : palette.plain;
    }
    if (design.style === 'Blue' || design.style === 'Green' || design.style === 'Orange' || design.style === 'Purple') {
      if (!theme) {
        const palette = tablePalettes[design.style];
        return strong ? palette.strong : striped ? palette.band : palette.plain;
      }
    }
    const p = resolveTableStylePalette(design.style, theme, customStyles);
    if (header) return { ...(p.headerFill ? { fillRgb: p.headerFill } : {}), textRgb: p.headerText, bold: true };
    if (total) return { ...(p.totalFill ? { fillRgb: p.totalFill } : {}), textRgb: p.totalText, bold: true };
    if (strong) return { ...(p.strongFill ? { fillRgb: p.strongFill } : {}), textRgb: p.strongText, bold: true };
    const fillRgb = striped ? p.bandFill : p.plainFill;
    return { ...(fillRgb ? { fillRgb } : {}), textRgb: p.bodyText, bold: false };
  }

  const p = resolveTableStylePalette(design.style, theme, customStyles);
  const isNeutral = design.style === 'Neutral';
  const fill = isNeutral
    ? (header || total ? p.headerFill : stripedRow ? p.bandFill : p.plainFill)
    : (header ? p.headerFill : total ? p.totalFill : strong ? p.strongFill : striped ? p.bandFill : p.plainFill);
  const defaultText = isNeutral
    ? p.bodyText
    : (header ? p.headerText : total ? p.totalText : strong ? p.strongText : p.bodyText);

  const fillRgb = style.fillRgb ?? (style.fillDetails ? undefined : fill);
  const textRgb = style.textRgb ?? defaultText;
  const bold = Boolean(style.bold || strong);

  return {
    ...style,
    ...(fillRgb && { fillRgb }),
    textRgb,
    bold,
  };
}

/** Converts any built-in or custom table style into a fresh mutable CustomTableStyle elements map (for Duplicate...). */
export function builtInStyleToCustomElements(
  styleId: TableStyleId,
  theme?: WorkbookTheme,
  customStyles?: readonly CustomTableStyle[],
): Readonly<Partial<Record<TableStyleElementKey, TableElementFormat>>> {
  if (styleId.startsWith('CustomTableStyle_')) {
    const existing = customStyles?.find(s => s.id === styleId);
    if (existing) {
      const copy: Partial<Record<TableStyleElementKey, TableElementFormat>> = {};
      for (const key of tableStyleElementKeys) {
        if (existing.elements[key]) copy[key] = { ...existing.elements[key] };
      }
      return copy;
    }
  }
  if (styleId === 'None') return {};
  const p = resolveTableStylePalette(styleId, theme, customStyles);
  return {
    wholeTable: {
      ...(p.borderRgb ? { borderRgb: p.borderRgb, borderOuter: true, ...(p.hasInnerGrid ? { borderInner: true } : {}) } : {}),
      ...(p.plainFill ? { fillRgb: p.plainFill } : {}),
      textRgb: p.bodyText,
    },
    ...(p.bandFill ? { firstRowStripe: { fillRgb: p.bandFill, stripeSize: 1 } } : {}),
    ...(p.plainFill ? { secondRowStripe: { fillRgb: p.plainFill, stripeSize: 1 } } : {}),
    headerRow: {
      ...(p.headerFill ? { fillRgb: p.headerFill } : {}),
      textRgb: p.headerText,
      bold: true,
      ...(p.borderRgb && p.hasHeaderTopBottom ? { borderRgb: p.borderRgb, borderOuter: true } : {}),
    },
    totalRow: {
      ...(p.totalFill ? { fillRgb: p.totalFill } : {}),
      textRgb: p.totalText,
      bold: true,
    },
    ...(p.strongFill ? { firstColumn: { fillRgb: p.strongFill, textRgb: p.strongText, bold: true } } : {}),
  };
}
