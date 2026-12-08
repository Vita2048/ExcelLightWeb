import type { Element } from '@xmldom/xmldom';
import {
  commentLimits,
  normalizeComment,
  sortComments,
  type CellComment,
} from '../../core/comment';
import { columnLetters } from '../../core/formula-references';
import { cellKey, documentLimits, inRange, type Coordinate } from '../../core/workbook';
import { attr, childElements, escapeAttribute, escapeText, firstChild, parseXmlPart } from './xlsx-xml';

export const commentsRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
export const vmlDrawingRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing';
export const commentsContentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
export const vmlDrawingContentType = 'application/vnd.openxmlformats-officedocument.vmlDrawing';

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

function parseVmlVisibility(vmlBytes: Uint8Array | undefined): ReadonlyMap<number, boolean> {
  const visibleByKey = new Map<number, boolean>();
  if (!vmlBytes) return visibleByKey;
  let root: Element;
  try {
    root = parseXmlPart(vmlBytes, 'The XLSX VML drawing part').root;
  } catch {
    return visibleByKey;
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
    if (visEl !== undefined) {
      const val = (visEl.textContent ?? '').trim().toLowerCase();
      if (val !== 'false' && val !== '0') {
        visibleByKey.set(cellKey({ row, column }), true);
      }
    }
  }
  return visibleByKey;
}

export function readSheetComments(
  commentsBytes: Uint8Array,
  vmlBytes?: Uint8Array,
): readonly CellComment[] {
  const { root } = parseXmlPart(commentsBytes, 'The XLSX comments part');
  const authorsEl = firstChild(root, 'authors');
  const authors = authorsEl ? childElements(authorsEl, 'author').map(el => (el.textContent ?? '').slice(0, commentLimits.authorLength)) : [];
  const visibleByKey = parseVmlVisibility(vmlBytes);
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
    const visible = visibleByKey.get(key) === true;

    result.push(normalizeComment({
      row: coord.row,
      column: coord.column,
      author,
      text,
      ...(visible ? { visible: true } : {}),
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

export function buildCommentsVmlXml(comments: readonly CellComment[]): string {
  const shapesXml = sortComments(comments).map((comment, index) => {
    const r0 = comment.row - 1;
    const c0 = comment.column - 1;
    const shapeId = 1025 + index;
    const anchor = `${c0 + 1}, 15, ${Math.max(0, r0 - 1)}, 10, ${c0 + 3}, 15, ${r0 + 3}, 10`;
    return `<v:shape id="_x0000_s${shapeId}" type="#_x0000_t202" style="position:absolute;width:135pt;height:72pt;z-index:${index + 1};visibility:${comment.visible ? 'visible' : 'hidden'}" fillcolor="#ffffe1" o:insetmode="auto">` +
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
