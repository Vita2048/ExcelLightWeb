import { referenceBox, scanFormulaHighlightTokens } from '../../core/formula-references';
import { documentLimits, type WorkbookDocument } from '../../core/workbook';
import { resolveStructuredReference, resolveWorkbookName } from '../../core/workbook-names';
import { ordinalNameKey } from '../../core/workbook-validation';
import type { Area } from '../../grid/grid-selection';

export const formulaHighlightPalette = [
  '#5ca8ff',
  '#f46b6b',
  '#b47cff',
  '#4cd47e',
  '#f5a642',
  '#45d0d8',
  '#f071b8',
  '#d4d84c',
] as const;

export interface FormulaReferenceHighlight {
  readonly start: number;
  readonly end: number;
  readonly sheetId: string;
  readonly area: Area;
  readonly color: string;
}

export function formulaReferenceHighlights(
  source: string,
  document: WorkbookDocument,
  targetSheetId: string,
  formulaLocation?: { readonly sheetId: string; readonly row: number; readonly column: number },
): readonly FormulaReferenceHighlight[] {
  const { refs, structuredRefs, names } = scanFormulaHighlightTokens(source);
  if (!refs.length && !structuredRefs.length && !names.length) return [];

  const sheetsByName = new Map(document.sheets.map(sheet => [ordinalNameKey(sheet.name), sheet.id]));
  const raw: { start: number; end: number; sheetId: string; area: Area }[] = [];

  for (const ref of refs) {
    if (ref.endSheet !== undefined) continue;
    const sheetId = ref.sheet === undefined ? targetSheetId : sheetsByName.get(ordinalNameKey(ref.sheet));
    if (!sheetId) continue;
    const area = referenceBox(ref);
    if (area.bottom > documentLimits.rows || area.right > documentLimits.columns) continue;
    raw.push({ start: ref.start, end: ref.end, sheetId, area });
  }

  for (const sRef of structuredRefs) {
    const resolved = resolveStructuredReference(document, sRef, formulaLocation);
    if (!resolved || resolved.invalid) continue;
    raw.push({
      start: sRef.start,
      end: sRef.end,
      sheetId: resolved.sheetId,
      area: {
        top: resolved.row,
        left: resolved.column,
        bottom: resolved.row + resolved.rows - 1,
        right: resolved.column + resolved.columns - 1,
      },
    });
  }

  for (const nameSpan of names) {
    const resolved = resolveWorkbookName(document, nameSpan.name, formulaLocation?.sheetId);
    if (!resolved || resolved.invalid) continue;
    raw.push({
      start: nameSpan.start,
      end: nameSpan.end,
      sheetId: resolved.sheetId,
      area: {
        top: resolved.row,
        left: resolved.column,
        bottom: resolved.row + resolved.rows - 1,
        right: resolved.column + resolved.columns - 1,
      },
    });
  }

  if (!raw.length) return [];
  raw.sort((a, b) => a.start - b.start);

  const colorByKey = new Map<string, string>();
  const highlights: FormulaReferenceHighlight[] = [];
  for (const item of raw) {
    const key = `${item.sheetId}:${item.area.top}:${item.area.left}:${item.area.bottom}:${item.area.right}`;
    let color = colorByKey.get(key);
    if (!color) {
      color = formulaHighlightPalette[colorByKey.size % formulaHighlightPalette.length]!;
      colorByKey.set(key, color);
    }
    highlights.push({ start: item.start, end: item.end, sheetId: item.sheetId, area: item.area, color });
  }
  return highlights;
}
