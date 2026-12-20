import type { Element } from '@xmldom/xmldom';
import {
  commentDefaults,
  commentLimits,
  normalizeComment,
  sortComments,
  type CellComment,
} from '../../core/comment';
import { columnLetters } from '../../core/formula-references';
import {
  cellKey,
  documentLimits,
  inRange,
  type AxisDimension,
  type Coordinate,
  type SheetDocument,
} from '../../core/workbook';
import { attr, childElements, escapeAttribute, escapeText, firstChild, parseXmlPart } from './xlsx-xml';

export const commentsRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
export const vmlDrawingRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing';
export const commentsContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
export const vmlDrawingContentType = 'application/vnd.openxmlformats-officedocument.vmlDrawing';

const defaultColWidthPx = 96;
const defaultRowHeightPx = 26;

type SheetGeometry = Pick<SheetDocument, 'rows' | 'columns' | 'merges' | 'defaultRowHeight' | 'defaultColumnWidth'>;

function axisSizePx(dims: readonly AxisDimension[], defaultSize: number, index1Based: number): number {
  const dim = dims.find(d => d.index === index1Based);
  if (dim?.hidden) return 0;
  return dim?.size ?? defaultSize;
}

function axisStartPx(dims: readonly AxisDimension[], defaultSize: number, index1Based: number): number {
  let offset = (index1Based - 1) * defaultSize;
  for (const dim of dims) {
    if (dim.index >= index1Based) continue;
    const actual = dim.hidden ? 0 : (dim.size ?? defaultSize);
    offset += actual - defaultSize;
  }
  return offset;
}

function axisTrackAtPx(
  dims: readonly AxisDimension[],
  defaultSize: number,
  maxIndex: number,
  targetPx: number,
): { index0: number; offsetPx: number } {
  const clamped = Math.max(0, targetPx);
  const byIndex = new Map<number, AxisDimension>();
  let maxCustom = 0;
  for (const dim of dims) {
    byIndex.set(dim.index, dim);
    if (dim.index > maxCustom) maxCustom = dim.index;
  }
  let cursor = 0;
  const scanLimit = Math.min(maxIndex, maxCustom);
  for (let i = 1; i <= scanLimit; i++) {
    const dim = byIndex.get(i);
    const size = dim?.hidden ? 0 : (dim?.size ?? defaultSize);
    if (clamped < cursor + size) {
      return { index0: i - 1, offsetPx: Math.round(clamped - cursor) };
    }
    cursor += size;
  }
  const remaining = clamped - cursor;
  const extraSteps = Math.floor(remaining / defaultSize);
  const index1 = Math.min(maxIndex, scanLimit + 1 + extraSteps);
  const offsetPx = Math.round(remaining - extraSteps * defaultSize);
  return { index0: Math.max(0, index1 - 1), offsetPx: Math.max(0, offsetPx) };
}

function parseCellReference(ref: string | undefined): Coordinate | undefined {
  if (!ref) return undefined;
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$/u.exec(ref.trim());
  if (!match) return undefined;
  let column = 0;
  for (const ch of match[1]!.toUpperCase()) {
    column = column * 26 + (ch.charCodeAt(0) - 64);
  }
  const row = Number(match[2]);
  if (!inRange(row, 1, documentLimits.rows) || !inRange(column, 1, documentLimits.columns)) {
    return undefined;
  }
  return { row, column };
}

function collectTextElement(node: Element): string {
  const runs = childElements(node, 'r');
  if (runs.length > 0) {
    let joined = '';
    for (const run of runs) {
      const t = firstChild(run, 't');
      if (t) joined += t.textContent ?? '';
    }
    return joined;
  }
  const t = firstChild(node, 't');
  return t ? (t.textContent ?? '') : (node.textContent ?? '');
}

function stripAuthorPrefix(rawText: string, author: string): string {
  if (!author) return rawText;
  const normalized = rawText.replaceAll('\r\n', '\n');
  const withNewline = `${author}:\n`;
  if (normalized.startsWith(withNewline)) return normalized.slice(withNewline.length);
  const exact = `${author}:`;
  if (normalized === exact) return '';
  return rawText;
}

interface ParsedVmlNote {
  readonly visible: boolean;
  readonly offsetX?: number;
  readonly offsetY?: number;
  readonly width?: number;
  readonly height?: number;
}

function parseVmlAnchorGeometry(
  anchorText: string,
  row: number,
  column: number,
  sheet: SheetGeometry | undefined,
): Pick<ParsedVmlNote, 'offsetX' | 'offsetY' | 'width' | 'height'> | undefined {
  const parts = anchorText.split(',').map(part => Number(part.trim()));
  if (parts.length !== 8 || parts.some(n => !Number.isFinite(n))) return undefined;
  const [leftCol0, leftOff, topRow0, topOff, rightCol0, rightOff, bottomRow0, bottomOff] = parts as [
    number, number, number, number, number, number, number, number,
  ];
  const cols = sheet?.columns ?? [];
  const rows = sheet?.rows ?? [];
  const defaultCol = sheet?.defaultColumnWidth ?? defaultColWidthPx;
  const defaultRow = sheet?.defaultRowHeight ?? defaultRowHeightPx;

  const boxLeftPx = axisStartPx(cols, defaultCol, Math.max(1, leftCol0 + 1)) + leftOff;
  const boxTopPx = axisStartPx(rows, defaultRow, Math.max(1, topRow0 + 1)) + topOff;
  const boxRightPx = axisStartPx(cols, defaultCol, Math.max(1, rightCol0 + 1)) + rightOff;
  const boxBottomPx = axisStartPx(rows, defaultRow, Math.max(1, bottomRow0 + 1)) + bottomOff;

  const width = Math.max(
    commentLimits.minWidth,
    Math.min(commentLimits.maxDimension, Math.round(boxRightPx - boxLeftPx)),
  );
  const height = Math.max(
    commentLimits.minHeight,
    Math.min(commentLimits.maxDimension, Math.round(boxBottomPx - boxTopPx)),
  );

  const merge = sheet?.merges.find(m => m.row === row && m.column === column);
  const anchorRightCol = merge ? merge.column + merge.columns - 1 : column;
  const anchorRightPx = axisStartPx(cols, defaultCol, anchorRightCol) + axisSizePx(cols, defaultCol, anchorRightCol);
  const anchorTopPx = axisStartPx(rows, defaultRow, row);

  const offsetX = Math.max(
    -commentLimits.maxOffset,
    Math.min(commentLimits.maxOffset, Math.round(boxLeftPx - anchorRightPx)),
  );
  const offsetY = Math.max(
    -commentLimits.maxOffset,
    Math.min(commentLimits.maxOffset, Math.round(boxTopPx - anchorTopPx)),
  );

  return { offsetX, offsetY, width, height };
}

function parseVmlNotes(
  vmlBytes: Uint8Array | undefined,
  sheet: SheetGeometry | undefined,
): ReadonlyMap<number, ParsedVmlNote> {
  const notesByKey = new Map<number, ParsedVmlNote>();
  if (!vmlBytes) return notesByKey;
  let root: Element;
  try {
    root = parseXmlPart(vmlBytes, 'The XLSX VML drawing part').root;
  } catch {
    return notesByKey;
  }
  const shapes = childElements(root, 'shape');
  for (const shape of shapes) {
    const clientData = childElements(shape, 'ClientData').find(el => attr(el, 'ObjectType') === 'Note');
    if (!clientData) continue;
    const rowEl = firstChild(clientData, 'Row');
    const colEl = firstChild(clientData, 'Column');
    if (!rowEl || !colEl) continue;
    const row = Number((rowEl.textContent ?? '').trim()) + 1;
    const column = Number((colEl.textContent ?? '').trim()) + 1;
    if (!inRange(row, 1, documentLimits.rows) || !inRange(column, 1, documentLimits.columns)) continue;
    const visEl = firstChild(clientData, 'Visible');
    let visible = false;
    if (visEl !== undefined) {
      const val = (visEl.textContent ?? '').trim().toLowerCase();
      if (val !== 'false' && val !== '0') {
        visible = true;
      }
    }
    const anchorEl = firstChild(clientData, 'Anchor');
    const geometry = anchorEl?.textContent
      ? parseVmlAnchorGeometry(anchorEl.textContent, row, column, sheet)
      : undefined;
    notesByKey.set(cellKey({ row, column }), {
      visible,
      ...(geometry ? geometry : {}),
    });
  }
  return notesByKey;
}

export function readSheetComments(
  commentsBytes: Uint8Array,
  vmlBytes?: Uint8Array,
  sheet?: SheetGeometry,
): readonly CellComment[] {
  const { root } = parseXmlPart(commentsBytes, 'The XLSX comments part');
  const authorsEl = firstChild(root, 'authors');
  const authors = authorsEl ? childElements(authorsEl, 'author').map(el => (el.textContent ?? '').slice(0, commentLimits.authorLength)) : [];
  const notesByKey = parseVmlNotes(vmlBytes, sheet);
  const listEl = firstChild(root, 'commentList');
  if (!listEl) return [];

  const seen = new Set<number>();
  const result: CellComment[] = [];
  for (const commentEl of childElements(listEl, 'comment')) {
    const coord = parseCellReference(attr(commentEl, 'ref'));
    if (!coord) continue;
    const key = cellKey(coord);
    if (seen.has(key)) continue;
    seen.add(key);

    const authorIdx = Number(attr(commentEl, 'authorId') ?? '0');
    const author = Number.isInteger(authorIdx) && authorIdx >= 0 && authorIdx < authors.length
      ? authors[authorIdx]!
      : '';
    const textEl = firstChild(commentEl, 'text');
    const rawBody = textEl ? collectTextElement(textEl) : '';
    const text = stripAuthorPrefix(rawBody, author).replaceAll('\r\n', '\n').slice(0, commentLimits.textLength);
    const vmlNote = notesByKey.get(key);
    const visible = vmlNote?.visible === true;

    result.push(normalizeComment({
      row: coord.row,
      column: coord.column,
      author,
      text,
      ...(visible ? { visible: true } : {}),
      ...(vmlNote?.offsetX !== undefined ? { offsetX: vmlNote.offsetX } : {}),
      ...(vmlNote?.offsetY !== undefined ? { offsetY: vmlNote.offsetY } : {}),
      ...(vmlNote?.width !== undefined ? { width: vmlNote.width } : {}),
      ...(vmlNote?.height !== undefined ? { height: vmlNote.height } : {}),
    }));
    if (result.length >= commentLimits.commentsPerSheet) break;
  }
  return sortComments(result);
}

export function buildCommentsXml(comments: readonly CellComment[]): string {
  const authors: string[] = [];
  const authorIds = new Map<string, number>();
  for (const comment of comments) {
    if (!authorIds.has(comment.author)) {
      authorIds.set(comment.author, authors.length);
      authors.push(comment.author);
    }
  }
  if (authors.length === 0) authors.push('');

  const authorsXml = authors.map(author => `<author>${escapeText(author)}</author>`).join('');
  const commentsXml = sortComments(comments).map(comment => {
    const ref = `${columnLetters(comment.column)}${comment.row}`;
    const authorId = authorIds.get(comment.author) ?? 0;
    const bodyXml = comment.author
      ? `<r><rPr><b/><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">${escapeText(comment.author)}:</t></r>` +
        `<r><rPr><sz val="9"/><rFont val="Tahoma"/></rPr><t xml:space="preserve">\n${escapeText(comment.text)}</t></r>`
      : `<t xml:space="preserve">${escapeText(comment.text)}</t>`;
    return `<comment ref="${ref}" authorId="${authorId}"><text>${bodyXml}</text></comment>`;
  }).join('');

  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<authors>${authorsXml}</authors>` +
    `<commentList>${commentsXml}</commentList>` +
    '</comments>';
}

export function buildCommentsVmlXml(
  comments: readonly CellComment[],
  sheet?: SheetGeometry,
): string {
  const cols = sheet?.columns ?? [];
  const rows = sheet?.rows ?? [];
  const defaultCol = sheet?.defaultColumnWidth ?? defaultColWidthPx;
  const defaultRow = sheet?.defaultRowHeight ?? defaultRowHeightPx;

  const shapesXml = sortComments(comments).map((comment, index) => {
    const r0 = comment.row - 1;
    const c0 = comment.column - 1;
    const shapeId = 1025 + index;

    const merge = sheet?.merges.find(m => m.row === comment.row && m.column === comment.column);
    const anchorRightCol = merge ? merge.column + merge.columns - 1 : comment.column;
    const anchorRightPx = axisStartPx(cols, defaultCol, anchorRightCol) + axisSizePx(cols, defaultCol, anchorRightCol);
    const anchorTopPx = axisStartPx(rows, defaultRow, comment.row);

    const boxLeftPx = Math.max(0, anchorRightPx + (comment.offsetX ?? commentDefaults.offsetX));
    const boxTopPx = Math.max(0, anchorTopPx + (comment.offsetY ?? commentDefaults.offsetY));
    const boxRightPx = boxLeftPx + (comment.width ?? commentDefaults.width);
    const boxBottomPx = boxTopPx + (comment.height ?? commentDefaults.height);

    const leftTrack = axisTrackAtPx(cols, defaultCol, documentLimits.columns, boxLeftPx);
    const topTrack = axisTrackAtPx(rows, defaultRow, documentLimits.rows, boxTopPx);
    const rightTrack = axisTrackAtPx(cols, defaultCol, documentLimits.columns, boxRightPx);
    const bottomTrack = axisTrackAtPx(rows, defaultRow, documentLimits.rows, boxBottomPx);

    const anchor = `${leftTrack.index0}, ${leftTrack.offsetPx}, ${topTrack.index0}, ${topTrack.offsetPx}, ${rightTrack.index0}, ${rightTrack.offsetPx}, ${bottomTrack.index0}, ${bottomTrack.offsetPx}`;
    const widthPt = Math.round(((comment.width ?? commentDefaults.width) * 0.75) * 100) / 100;
    const heightPt = Math.round(((comment.height ?? commentDefaults.height) * 0.75) * 100) / 100;

    return `<v:shape id="_x0000_s${shapeId}" type="#_x0000_t202" style="position:absolute;width:${widthPt}pt;height:${heightPt}pt;z-index:${index + 1};visibility:${comment.visible ? 'visible' : 'hidden'}" fillcolor="#ffffe1" o:insetmode="auto">` +
      '<v:fill color2="#ffffe1"/>' +
      '<v:shadow on="t" color="black" obscured="t"/>' +
      '<v:path o:connecttype="none"/>' +
      '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"/></v:textbox>' +
      '<x:ClientData ObjectType="Note">' +
      '<x:MoveWithCells/><x:SizeWithCells/>' +
      `<x:Anchor>${escapeAttribute(anchor)}</x:Anchor>` +
      '<x:AutoFill>False</x:AutoFill>' +
      `<x:Row>${r0}</x:Row><x:Column>${c0}</x:Column>` +
      (comment.visible ? '<x:Visible/>' : '') +
      '</x:ClientData></v:shape>';
  }).join('');

  return '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>' +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">' +
    '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    shapesXml +
    '</xml>';
}
