import {
  isValidTableStyle,
  normalizeOoxmlTableStyle,
  resolveTableStylePalette,
  type CustomTableStyle,
  type TableStyleId,
} from './table-style';
import { applyThemeTint, defaultWorkbookTheme, type WorkbookTheme } from './theme';

export type PivotStyleCategory = 'Light' | 'Medium' | 'Dark';

export type ExcelPivotStyleId =
  | `PivotStyleLight${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 | 22 | 23 | 24 | 25 | 26 | 27 | 28}`
  | `PivotStyleMedium${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 | 22 | 23 | 24 | 25 | 26 | 27 | 28}`
  | `PivotStyleDark${1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21 | 22 | 23 | 24 | 25 | 26 | 27 | 28}`;

export type PivotStyleId = ExcelPivotStyleId | TableStyleId;

export interface PivotStyleSpec {
  readonly id: ExcelPivotStyleId;
  readonly category: PivotStyleCategory;
  readonly index: number;
  readonly label: string;
}

function buildPivotStyleSpecs(): readonly PivotStyleSpec[] {
  const out: PivotStyleSpec[] = [];
  for (const category of ['Light', 'Medium', 'Dark'] as const) {
    for (let i = 1; i <= 28; i++) {
      out.push({
        id: `PivotStyle${category}${i}` as ExcelPivotStyleId,
        category,
        index: i,
        label: `Pivot Style ${category} ${i}`,
      });
    }
  }
  return out;
}

export const excelPivotStyles: readonly PivotStyleSpec[] = buildPivotStyleSpecs();

const excelPivotStyleByLower = new Map<string, ExcelPivotStyleId>(
  excelPivotStyles.map(spec => [spec.id.toLowerCase(), spec.id]),
);

const legacyPivotPalettes: Readonly<Record<string, ResolvedPivotStylePalette>> = {
  Blue: {
    headerFill: '1E4471',
    rowHeaderFill: '1A3B63',
    subtotalFill: '1A3B63',
    totalFill: '163150',
    bandFill: '1A2634',
    accentBorder: '4F81BD',
    filterFill: '1C2836',
  },
  Green: {
    headerFill: '214E36',
    rowHeaderFill: '1C422E',
    subtotalFill: '1C422E',
    totalFill: '173826',
    bandFill: '192920',
    accentBorder: '548235',
    filterFill: '1B2A21',
  },
  Orange: {
    headerFill: '693714',
    rowHeaderFill: '5A2F11',
    subtotalFill: '5A2F11',
    totalFill: '4B270E',
    bandFill: '2D2018',
    accentBorder: 'C65911',
    filterFill: '2E2118',
  },
  Purple: {
    headerFill: '462D66',
    rowHeaderFill: '3C2658',
    subtotalFill: '3C2658',
    totalFill: '32204A',
    bandFill: '251E30',
    accentBorder: '8064A2',
    filterFill: '261F31',
  },
};

export interface ResolvedPivotStylePalette {
  readonly headerFill?: string;
  readonly headerText?: string;
  readonly rowHeaderFill?: string;
  readonly rowHeaderText?: string;
  readonly subtotalFill?: string;
  readonly subtotalText?: string;
  readonly totalFill?: string;
  readonly totalText?: string;
  readonly bandFill?: string;
  readonly plainFill?: string;
  readonly bodyText?: string;
  readonly accentBorder?: string;
  readonly filterFill?: string;
  readonly filterText?: string;
  readonly hasInnerGrid?: boolean;
  readonly hasHorizontalLines?: boolean;
  readonly dividerColor?: string;
}

export function normalizeOoxmlPivotStyle(name: string | undefined): PivotStyleId | undefined {
  if (!name) return undefined;
  const trimmed = name.trim();
  if (!trimmed) return undefined;
  if (trimmed.toLowerCase() === 'none') return 'None';
  const pivotMatch = excelPivotStyleByLower.get(trimmed.toLowerCase());
  if (pivotMatch) return pivotMatch;
  return normalizeOoxmlTableStyle(trimmed);
}

export function isValidPivotStyle(
  style: string,
  customStyles?: readonly CustomTableStyle[],
): style is PivotStyleId {
  if (excelPivotStyleByLower.has(style.toLowerCase()) && /^PivotStyle(Light|Medium|Dark)([1-9]|1\d|2[0-8])$/u.test(style)) {
    return true;
  }
  return isValidTableStyle(style, customStyles);
}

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

export function resolvePivotStylePalette(
  styleId: PivotStyleId,
  theme?: WorkbookTheme,
  customStyles?: readonly CustomTableStyle[],
): ResolvedPivotStylePalette {
  const legacy = legacyPivotPalettes[styleId];
  if (legacy) return legacy;
  if (styleId === 'None') return {};

  const match = /^PivotStyle(Light|Medium|Dark)(\d+)$/u.exec(styleId);
  if (!match) {
    const p = resolveTableStylePalette(styleId as TableStyleId, theme, customStyles);
    const subtotalFill = p.strongFill ?? p.bandFill ?? p.plainFill;
    const subtotalText = p.strongText ?? p.bodyText;
    const rowHeaderFill = p.strongFill ?? p.headerFill;
    const rowHeaderText = p.strongText ?? p.headerText;
    const totalFill = p.totalFill ?? p.headerFill;
    const totalText = p.totalText ?? p.headerText;
    const accentBorder = p.borderRgb ?? p.dividerColor;
    const filterFill = p.plainFill ?? p.bandFill;
    return {
      ...(p.headerFill && { headerFill: p.headerFill }),
      ...(p.headerText && { headerText: p.headerText }),
      ...(rowHeaderFill && { rowHeaderFill }),
      ...(rowHeaderText && { rowHeaderText }),
      ...(totalFill && { totalFill }),
      ...(totalText && { totalText }),
      ...(subtotalFill && { subtotalFill }),
      ...(subtotalText && { subtotalText }),
      ...(p.bandFill && { bandFill: p.bandFill }),
      ...(p.plainFill && { plainFill: p.plainFill }),
      ...(p.bodyText && { bodyText: p.bodyText }),
      ...(accentBorder && { accentBorder }),
      ...(filterFill && { filterFill }),
      ...(p.bodyText && { filterText: p.bodyText }),
      ...(p.hasInnerGrid && { hasInnerGrid: true }),
      ...(p.hasHorizontalLines && { hasHorizontalLines: true }),
      ...(p.dividerColor && { dividerColor: p.dividerColor }),
    };
  }

  const activeTheme = theme ?? defaultWorkbookTheme;
  const c = activeTheme.colors;
  const category = match[1] as PivotStyleCategory;
  const idx = Number.parseInt(match[2]!, 10);
  const colIdx = (idx - 1) % 7;
  const slot = slotColorForIndex(colIdx, activeTheme);

  if (category === 'Light') {
    if (idx <= 7) {
      const tint = colIdx === 0 ? (idx === 1 ? 'FFFFFF' : 'E7E6E6') : applyThemeTint(slot, 0.8);
      return {
        headerFill: 'FFFFFF',
        headerText: slot,
        rowHeaderFill: tint,
        rowHeaderText: '172B4D',
        subtotalFill: tint,
        subtotalText: '172B4D',
        totalFill: 'FFFFFF',
        totalText: slot,
        bandFill: tint,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: tint,
        filterText: '172B4D',
        ...(idx > 1 && { hasHorizontalLines: true }),
      };
    }
    if (idx <= 14) {
      const tint = colIdx === 0 ? 'E7E6E6' : applyThemeTint(slot, 0.8);
      return {
        headerFill: tint,
        headerText: '172B4D',
        rowHeaderFill: tint,
        rowHeaderText: '172B4D',
        subtotalFill: tint,
        subtotalText: '172B4D',
        totalFill: tint,
        totalText: '172B4D',
        bandFill: colIdx === 0 ? 'F2F2F2' : applyThemeTint(slot, 0.9),
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: tint,
        filterText: '172B4D',
        hasHorizontalLines: true,
      };
    }
    if (idx <= 21) {
      const hdrFill = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
      const band = colIdx === 0 ? 'F2F2F2' : applyThemeTint(slot, 0.9);
      return {
        headerFill: hdrFill,
        headerText: '172B4D',
        rowHeaderFill: hdrFill,
        rowHeaderText: '172B4D',
        subtotalFill: hdrFill,
        subtotalText: '172B4D',
        totalFill: hdrFill,
        totalText: '172B4D',
        bandFill: band,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: hdrFill,
        filterText: '172B4D',
        hasInnerGrid: true,
      };
    }
    // Light 22..28: solid accent header, white body with crisp grid
    const hdrText = contrastTextRgb(slot);
    const band = colIdx === 0 ? 'E7E6E6' : applyThemeTint(slot, 0.85);
    return {
      headerFill: slot,
      headerText: hdrText,
      rowHeaderFill: band,
      rowHeaderText: '172B4D',
      subtotalFill: band,
      subtotalText: '172B4D',
      totalFill: band,
      totalText: '172B4D',
      bandFill: band,
      plainFill: 'FFFFFF',
      bodyText: '172B4D',
      accentBorder: slot,
      filterFill: band,
      filterText: '172B4D',
      hasInnerGrid: true,
    };
  }

  if (category === 'Medium') {
    const hdrText = contrastTextRgb(slot);
    if (idx <= 7) {
      const band = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
      return {
        headerFill: slot,
        headerText: hdrText,
        rowHeaderFill: band,
        rowHeaderText: '172B4D',
        subtotalFill: band,
        subtotalText: '172B4D',
        totalFill: 'FFFFFF',
        totalText: '172B4D',
        bandFill: band,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: band,
        filterText: '172B4D',
        hasHorizontalLines: true,
      };
    }
    if (idx <= 14) {
      const band = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
      return {
        headerFill: slot,
        headerText: hdrText,
        rowHeaderFill: band,
        rowHeaderText: '172B4D',
        subtotalFill: band,
        subtotalText: '172B4D',
        totalFill: band,
        totalText: '172B4D',
        bandFill: band,
        plainFill: 'FFFFFF',
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: band,
        filterText: '172B4D',
        hasHorizontalLines: true,
      };
    }
    if (idx <= 21) {
      const band = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.6);
      const plain = colIdx === 0 ? 'E6E6E6' : applyThemeTint(slot, 0.8);
      return {
        headerFill: slot,
        headerText: hdrText,
        rowHeaderFill: band,
        rowHeaderText: '172B4D',
        subtotalFill: band,
        subtotalText: '172B4D',
        totalFill: slot,
        totalText: hdrText,
        bandFill: band,
        plainFill: plain,
        bodyText: '172B4D',
        accentBorder: slot,
        filterFill: plain,
        filterText: '172B4D',
        hasInnerGrid: true,
        dividerColor: 'FFFFFF',
      };
    }
    // Medium 22..28: soft pastel header, tinted body with crisp grid
    const hdrFill = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.6);
    const band = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.8);
    const plain = colIdx === 0 ? 'EFEFEF' : applyThemeTint(slot, 0.9);
    return {
      headerFill: hdrFill,
      headerText: '172B4D',
      rowHeaderFill: band,
      rowHeaderText: '172B4D',
      subtotalFill: band,
      subtotalText: '172B4D',
      totalFill: hdrFill,
      totalText: '172B4D',
      bandFill: band,
      plainFill: plain,
      bodyText: '172B4D',
      accentBorder: colIdx === 0 ? '000000' : applyThemeTint(slot, -0.2),
      filterFill: plain,
      filterText: '172B4D',
      hasInnerGrid: true,
    };
  }

  // Dark 1..28
  if (idx === 1) {
    return {
      headerFill: c.dk1,
      headerText: 'FFFFFF',
      rowHeaderFill: 'D9D9D9',
      rowHeaderText: '172B4D',
      subtotalFill: 'D9D9D9',
      subtotalText: '172B4D',
      totalFill: c.dk1,
      totalText: 'FFFFFF',
      bandFill: '808080',
      plainFill: 'BFBFBF',
      bodyText: '172B4D',
      accentBorder: '404040',
      filterFill: 'D9D9D9',
      filterText: '172B4D',
      hasHorizontalLines: true,
      dividerColor: 'FFFFFF',
    };
  }
  if (idx <= 7) {
    // Dark 2..7: dark-shaded accent header & Grand Total row, light-tinted subtotal/row-header, soft tinted body
    const headerFill = applyThemeTint(slot, -0.5);
    const subtotalFill = applyThemeTint(slot, 0.8);
    const plainFill = applyThemeTint(slot, 0.6);
    const bandFill = applyThemeTint(slot, 0.4);
    return {
      headerFill,
      headerText: 'FFFFFF',
      rowHeaderFill: subtotalFill,
      rowHeaderText: '172B4D',
      subtotalFill,
      subtotalText: '172B4D',
      totalFill: headerFill,
      totalText: 'FFFFFF',
      bandFill,
      plainFill,
      bodyText: '172B4D',
      accentBorder: slot,
      filterFill: subtotalFill,
      filterText: '172B4D',
      hasHorizontalLines: true,
      dividerColor: 'FFFFFF',
    };
  }
  if (idx <= 14) {
    // Dark 8..14: solid dark header & total, white body with accent divider
    const headerFill = colIdx === 0 ? c.dk1 : applyThemeTint(slot, -0.25);
    const hdrText = contrastTextRgb(headerFill);
    const subFill = colIdx === 0 ? 'BFBFBF' : applyThemeTint(slot, 0.7);
    return {
      headerFill,
      headerText: hdrText,
      rowHeaderFill: subFill,
      rowHeaderText: '172B4D',
      subtotalFill: subFill,
      subtotalText: '172B4D',
      totalFill: headerFill,
      totalText: hdrText,
      bandFill: colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.85),
      plainFill: 'FFFFFF',
      bodyText: '172B4D',
      accentBorder: slot,
      filterFill: subFill,
      filterText: '172B4D',
      hasHorizontalLines: true,
    };
  }
  if (idx <= 21) {
    // Dark 15..21: dark header & total with crisp mid-dark stripes
    const headerFill = colIdx === 0 ? c.dk1 : applyThemeTint(slot, -0.4);
    const subFill = colIdx === 0 ? '595959' : applyThemeTint(slot, -0.2);
    const bandFill = colIdx === 0 ? '404040' : applyThemeTint(slot, -0.3);
    const plainFill = colIdx === 0 ? '262626' : applyThemeTint(slot, -0.5);
    return {
      headerFill,
      headerText: 'FFFFFF',
      rowHeaderFill: subFill,
      rowHeaderText: 'FFFFFF',
      subtotalFill: subFill,
      subtotalText: 'FFFFFF',
      totalFill: headerFill,
      totalText: 'FFFFFF',
      bandFill,
      plainFill,
      bodyText: 'FFFFFF',
      accentBorder: slot,
      filterFill: subFill,
      filterText: 'FFFFFF',
      hasInnerGrid: true,
      dividerColor: 'FFFFFF',
    };
  }
  // Dark 22..28: dark header, light-tinted subtotal, medium-tinted striped body
  const headerFill = colIdx === 0 ? c.dk1 : applyThemeTint(slot, -0.35);
  const subFill = colIdx === 0 ? 'D9D9D9' : applyThemeTint(slot, 0.6);
  const bandFill = colIdx === 0 ? 'E7E6E6' : applyThemeTint(slot, 0.8);
  const plainFill = colIdx === 0 ? 'F2F2F2' : applyThemeTint(slot, 0.9);
  return {
    headerFill,
    headerText: 'FFFFFF',
    rowHeaderFill: subFill,
    rowHeaderText: '172B4D',
    subtotalFill: subFill,
    subtotalText: '172B4D',
    totalFill: headerFill,
    totalText: 'FFFFFF',
    bandFill,
    plainFill,
    bodyText: '172B4D',
    accentBorder: slot,
    filterFill: subFill,
    filterText: '172B4D',
    hasInnerGrid: true,
  };
}
