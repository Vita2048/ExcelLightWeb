import {
  defaultHyperlinkTextRgb,
  findHyperlinkAt,
  hyperlinkLimits,
  isValidHyperlinkTarget,
  normalizeHyperlink,
  resolveHyperlinkAnchor,
  sortHyperlinks,
  type CellHyperlink,
} from '../core/hyperlink';
import { assertSheetPermission } from '../core/protection';
import {
  cellKey,
  DocumentError,
  documentLimits,
  findCell,
  findColumnStyle,
  findRowStyle,
  isCoordinate,
  type CellContent,
  type CellExtent,
  type CellStyle,
  type Coordinate,
  type DocumentId,
  type SheetDocument,
  type WorkbookDocument,
} from '../core/workbook';
import { equalDto } from '../core/workbook-delta';
import { requireDocument } from '../core/workbook-validation';
import type { WorkbookSnapshot } from './workbook-protocol';
import type { CellEdit, SetCellsCommand } from './workbook-session';

export interface HyperlinkInput {
  readonly target?: string;
  readonly location?: string;
  readonly tooltip?: string;
  readonly displayText?: string;
}

function sheetById(document: WorkbookDocument, sheetId: DocumentId): SheetDocument {
  const sheet = document.sheets.find(s => s.id === sheetId);
  requireDocument(sheet, 'The worksheet no longer exists.');
  return sheet;
}

function extentContainsCoord(extent: CellExtent, coord: Coordinate): boolean {
  return coord.row >= extent.row &&
    coord.row < extent.row + extent.rows &&
    coord.column >= extent.column &&
    coord.column < extent.column + extent.columns;
}

function withHyperlinkStyle(style: CellStyle | undefined): CellStyle {
  return {
    ...(style ?? {}),
    underline: true,
    textRgb: style?.textRgb ?? defaultHyperlinkTextRgb,
  };
}

function stripDefaultHyperlinkStyle(
  style: CellStyle | undefined,
  inherited: CellStyle | undefined,
): CellStyle | undefined {
  if (!style) return undefined;
  const { underline, textRgb, ...rest } = style;
  const next: CellStyle = {
    ...rest,
    ...(underline !== undefined && underline !== true ? { underline } : {}),
    ...(textRgb !== undefined && textRgb !== defaultHyperlinkTextRgb ? { textRgb } : {}),
  };
  if (Object.keys(next).length > 0) {
    return equalDto(next, inherited) ? undefined : next;
  }
  return inherited ? {} : undefined;
}

export function setHyperlink(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  coord: Coordinate,
  input: HyperlinkInput,
): SetCellsCommand {
  const sheet = sheetById(basis.document, sheetId);
  assertSheetPermission(sheet, 'insertHyperlinks');
  const anchor = resolveHyperlinkAnchor(sheet, coord);
  requireDocument(isCoordinate(anchor), 'Hyperlink coordinate is outside workbook limits.');

  const existingCell = findCell(sheet, anchor);
  requireDocument(
    !existingCell?.spillOwner && existingCell?.spillKind !== 'pivot',
    'Cannot add a hyperlink to a spilled or PivotTable cell.',
  );

  const rawTarget = input.target?.trim();
  const rawLocation = input.location?.trim();
  const rawTooltip = input.tooltip?.trim();

  if (rawTarget) {
    if (!isValidHyperlinkTarget(rawTarget)) {
      throw new DocumentError('Enter a valid web address (http:// or https://) or e-mail address (mailto:).');
    }
  }
  if (rawLocation && rawLocation.length > hyperlinkLimits.locationLength) {
    throw new DocumentError('Hyperlink location is too long.');
  }
  requireDocument(
    Boolean(rawTarget || rawLocation),
    'Enter a web address, document location, or e-mail address.',
  );

  const nextLink = normalizeHyperlink({
    row: anchor.row,
    column: anchor.column,
    ...(rawTarget ? { target: rawTarget } : {}),
    ...(rawLocation ? { location: rawLocation } : {}),
    ...(rawTooltip ? { tooltip: rawTooltip } : {}),
  });

  const existingLink = findHyperlinkAt(sheet, anchor);
  const priorLinks = sheet.hyperlinks ?? [];
  const nextLinks = sortHyperlinks(
    existingLink
      ? priorLinks.map(item => (item.row === anchor.row && item.column === anchor.column ? nextLink : item))
      : [...priorLinks, nextLink],
  );

  const fallbackText = (nextLink.target ?? nextLink.location ?? '').slice(0, documentLimits.textLength);
  const existingDefaultText = existingLink
    ? (existingLink.target ?? existingLink.location ?? '').slice(0, documentLimits.textLength)
    : undefined;
  const existingMatchesDefault = existingDefaultText !== undefined &&
    existingCell?.content.kind === 'text' &&
    existingCell.content.value === existingDefaultText;

  let nextContent: CellContent;
  if (input.displayText !== undefined) {
    nextContent = input.displayText.length > 0
      ? { kind: 'text', value: input.displayText.slice(0, documentLimits.textLength) }
      : { kind: 'text', value: fallbackText };
  } else if (!existingCell || existingCell.content.kind === 'blank' || existingMatchesDefault) {
    nextContent = { kind: 'text', value: fallbackText };
  } else {
    nextContent = existingCell.content;
  }

  const nextStyle = existingLink && existingCell?.style !== undefined
    ? existingCell.style
    : withHyperlinkStyle(existingCell?.style);

  const edits: CellEdit[] = [];
  const contentChanged = !equalDto(nextContent, existingCell?.content ?? { kind: 'blank' });
  const styleChanged = !equalDto(nextStyle, existingCell?.style);
  if (contentChanged || styleChanged) {
    edits.push({
      target: { sheetId, row: anchor.row, column: anchor.column },
      content: nextContent,
      preserveStyle: false,
      ...(nextStyle !== undefined ? { style: nextStyle } : {}),
    });
  }

  return {
    kind: 'set-cells',
    label: existingLink ? 'Edit Hyperlink' : 'Insert Hyperlink',
    edits,
    hyperlinks: [{ sheetId, hyperlinks: nextLinks }],
  };
}

export function setHyperlinksRange(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  extents: readonly CellExtent[],
  input: HyperlinkInput,
): SetCellsCommand {
  const sheet = sheetById(basis.document, sheetId);
  const rawTarget = input.target?.trim();
  const rawLocation = input.location?.trim();
  const rawTooltip = input.tooltip?.trim();

  if (rawTarget && !isValidHyperlinkTarget(rawTarget)) {
    throw new DocumentError('Enter a valid web address (http:// or https://) or e-mail address (mailto:).');
  }
  requireDocument(
    Boolean(rawTarget || rawLocation),
    'Enter a web address, document location, or e-mail address.',
  );

  const anchors = new Map<number, Coordinate>();
  for (const extent of extents) {
    requireDocument(extent.rows * extent.columns <= 10_000, 'Selection is too large for a single hyperlink operation.');
    for (let r = extent.row; r < extent.row + extent.rows; r++) {
      for (let c = extent.column; c < extent.column + extent.columns; c++) {
        const anchor = resolveHyperlinkAnchor(sheet, { row: r, column: c });
        anchors.set(cellKey(anchor), anchor);
      }
    }
  }
  if (anchors.size === 1) {
    const [only] = anchors.values();
    return setHyperlink(basis, sheetId, only!, input);
  }

  const linkMap = new Map<number, CellHyperlink>((sheet.hyperlinks ?? []).map(item => [cellKey(item), item]));
  const edits: CellEdit[] = [];
  const fallbackText = (rawTarget ?? rawLocation ?? '').slice(0, documentLimits.textLength);

  for (const [key, anchor] of anchors) {
    const existingCell = findCell(sheet, anchor);
    requireDocument(
      !existingCell?.spillOwner && existingCell?.spillKind !== 'pivot',
      'Cannot add a hyperlink to a spilled or PivotTable cell.',
    );
    const existingLink = linkMap.get(key);
    const nextLink = normalizeHyperlink({
      row: anchor.row,
      column: anchor.column,
      ...(rawTarget ? { target: rawTarget } : {}),
      ...(rawLocation ? { location: rawLocation } : {}),
      ...(rawTooltip ? { tooltip: rawTooltip } : {}),
    });
    linkMap.set(key, nextLink);

    const existingDefaultText = existingLink
      ? (existingLink.target ?? existingLink.location ?? '').slice(0, documentLimits.textLength)
      : undefined;
    const existingMatchesDefault = existingDefaultText !== undefined &&
      existingCell?.content.kind === 'text' &&
      existingCell.content.value === existingDefaultText;

    const nextContent: CellContent = input.displayText !== undefined
      ? {
        kind: 'text',
        value: input.displayText.length > 0
          ? input.displayText.slice(0, documentLimits.textLength)
          : fallbackText,
      }
      : (!existingCell || existingCell.content.kind === 'blank' || existingMatchesDefault)
        ? { kind: 'text', value: fallbackText }
        : existingCell.content;
    const nextStyle = existingLink && existingCell?.style !== undefined
      ? existingCell.style
      : withHyperlinkStyle(existingCell?.style);

    if (!equalDto(nextContent, existingCell?.content ?? { kind: 'blank' }) || !equalDto(nextStyle, existingCell?.style)) {
      edits.push({
        target: { sheetId, row: anchor.row, column: anchor.column },
        content: nextContent,
        preserveStyle: false,
        ...(nextStyle !== undefined ? { style: nextStyle } : {}),
      });
    }
  }

  const nextLinks = sortHyperlinks([...linkMap.values()]);
  requireDocument(nextLinks.length <= hyperlinkLimits.hyperlinksPerSheet, `A worksheet may contain at most ${hyperlinkLimits.hyperlinksPerSheet} hyperlinks.`);

  return {
    kind: 'set-cells',
    label: 'Insert Hyperlink',
    edits,
    hyperlinks: [{ sheetId, hyperlinks: nextLinks }],
  };
}

export function removeHyperlinks(
  basis: WorkbookSnapshot,
  sheetId: DocumentId,
  extents: readonly CellExtent[],
  options?: { readonly clearStyle?: boolean },
): SetCellsCommand | undefined {
  const sheet = sheetById(basis.document, sheetId);
  assertSheetPermission(sheet, 'insertHyperlinks');
  if (!sheet.hyperlinks?.length || extents.length === 0) return undefined;
  const removed: CellHyperlink[] = [];
  const remaining: CellHyperlink[] = [];
  for (const link of sheet.hyperlinks) {
    if (extents.some(extent => extentContainsCoord(extent, link))) {
      removed.push(link);
    } else {
      remaining.push(link);
    }
  }
  if (removed.length === 0) return undefined;

  const edits: CellEdit[] = [];
  if (options?.clearStyle) {
    for (const link of removed) {
      const cell = findCell(sheet, link);
      if (!cell?.style) continue;
      const inherited = findRowStyle(sheet, cell.row) ?? findColumnStyle(sheet, cell.column);
      const nextStyle = stripDefaultHyperlinkStyle(cell.style, inherited);
      if (!equalDto(nextStyle, cell.style)) {
        edits.push({
          target: { sheetId, row: cell.row, column: cell.column },
          content: cell.content,
          preserveStyle: false,
          ...(nextStyle !== undefined ? { style: nextStyle } : {}),
        });
      }
    }
  }

  return {
    kind: 'set-cells',
    label: options?.clearStyle ? 'Remove Hyperlink' : 'Clear Hyperlinks',
    edits,
    hyperlinks: [{ sheetId, hyperlinks: remaining }],
  };
}
