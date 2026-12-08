import { columnLetters } from '../../core/formula-references';
import {
  hyperlinkLimits,
  isValidHyperlinkTarget,
  normalizeHyperlink,
  parseCellReferenceOrRange,
  sortHyperlinks,
  type CellHyperlink,
} from '../../core/hyperlink';
import { cellKey } from '../../core/workbook';
import { exchangeCodes, type XlsxReport } from './xlsx-report';
import { attr, childElements, escapeAttribute, firstChild, relationshipNamespace, type Element } from './xlsx-xml';

export const hyperlinkRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

export interface BuiltHyperlinkRelationship {
  readonly id: string;
  readonly target: string;
}

export function readSheetHyperlinks(
  rawSheet: Element,
  externalRels: ReadonlyMap<string, string>,
  report: XlsxReport,
): readonly CellHyperlink[] {
  const hyperlinksEl = firstChild(rawSheet, 'hyperlinks');
  if (!hyperlinksEl) return [];

  const byKey = new Map<number, CellHyperlink>();
  let skipped = false;

  for (const el of childElements(hyperlinksEl, 'hyperlink')) {
    const ref = attr(el, 'ref');
    const extent = ref ? parseCellReferenceOrRange(ref) : undefined;
    if (!extent) {
      skipped = true;
      continue;
    }

    const rId = el.getAttributeNS(relationshipNamespace, 'id') || attr(el, 'r:id');
    const rawLocation = attr(el, 'location')?.trim();
    const rawTooltip = attr(el, 'tooltip')?.trim();

    let resolvedTarget: string | undefined;
    if (rId) {
      const target = externalRels.get(rId)?.trim();
      if (!target || !isValidHyperlinkTarget(target)) {
        skipped = true;
        continue;
      }
      resolvedTarget = target;
    }

    const location = rawLocation ? rawLocation.slice(0, hyperlinkLimits.locationLength) : undefined;
    if (!resolvedTarget && !location) {
      skipped = true;
      continue;
    }

    if (extent.rows * extent.columns > hyperlinkLimits.hyperlinksPerSheet) {
      skipped = true;
      continue;
    }

    const tooltip = rawTooltip ? rawTooltip.slice(0, hyperlinkLimits.tooltipLength) : undefined;

    for (let r = extent.row; r < extent.row + extent.rows; r++) {
      for (let c = extent.column; c < extent.column + extent.columns; c++) {
        if (byKey.size >= hyperlinkLimits.hyperlinksPerSheet) {
          skipped = true;
          break;
        }
        const coord = { row: r, column: c };
        const key = cellKey(coord);
        if (byKey.has(key)) continue;
        byKey.set(
          key,
          normalizeHyperlink({
            row: r,
            column: c,
            ...(resolvedTarget ? { target: resolvedTarget } : {}),
            ...(location ? { location } : {}),
            ...(tooltip ? { tooltip } : {}),
          }),
        );
      }
      if (byKey.size >= hyperlinkLimits.hyperlinksPerSheet) break;
    }
  }

  if (skipped) {
    report.add(
      exchangeCodes.hyperlinks,
      'Unsupported, unresolved, or unsafe hyperlinks (such as non-http(s)/mailto schemes) were omitted.',
    );
  }

  return sortHyperlinks([...byKey.values()]);
}

export function buildHyperlinksXml(
  hyperlinks: readonly CellHyperlink[] | undefined,
  startRelId: number,
): { readonly xml: string; readonly relationships: readonly BuiltHyperlinkRelationship[] } {
  if (!hyperlinks?.length) {
    return { xml: '', relationships: [] };
  }

  let nextId = startRelId;
  const relationships: BuiltHyperlinkRelationship[] = [];
  const itemsXml = sortHyperlinks(hyperlinks).map(link => {
    const ref = `${columnLetters(link.column)}${link.row}`;
    let attrs = `ref="${ref}"`;
    if (link.target) {
      const id = `rId${nextId++}`;
      relationships.push({ id, target: link.target });
      attrs += ` r:id="${id}"`;
    }
    if (link.location) {
      attrs += ` location="${escapeAttribute(link.location.slice(0, hyperlinkLimits.locationLength))}"`;
    }
    if (link.tooltip) {
      attrs += ` tooltip="${escapeAttribute(link.tooltip.slice(0, hyperlinkLimits.tooltipLength))}"`;
    }
    return `<hyperlink ${attrs}/>`;
  }).join('');

  return {
    xml: `<hyperlinks>${itemsXml}</hyperlinks>`,
    relationships,
  };
}
