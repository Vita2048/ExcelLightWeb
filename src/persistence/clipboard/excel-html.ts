import { clipboardTextLimit, inferEntryNumberFormat, parseEntry, type ClipboardBlock } from '../../application/editing-commands';
import type { NumberSeparators } from '../../core/formats/cell-format';
import type { CellHyperlink } from '../../core/hyperlink';
import {
  documentLimits,
  formulaErrors,
  type CellBorder,
  type CellCache,
  type CellContent,
  type CellDocument,
  type CellExtent,
  type CellStyle,
} from '../../core/workbook';

export interface ParseExcelHtmlOptions {
  readonly sessionId: string;
  readonly authoredRevision: number;
  readonly sheetId: string;
  readonly locale?: string | undefined;
  readonly makeId: () => string;
  readonly numberSeparators?: NumberSeparators | undefined;
}

const errorSet = new Set<string>(formulaErrors);

const namedColors: Readonly<Record<string, string>> = {
  black: '000000',
  white: 'FFFFFF',
  red: 'FF0000',
  green: '008000',
  blue: '0000FF',
  yellow: 'FFFF00',
  cyan: '00FFFF',
  aqua: '00FFFF',
  magenta: 'FF00FF',
  fuchsia: 'FF00FF',
  gray: '808080',
  grey: '808080',
  silver: 'C0C0C0',
  maroon: '800000',
  olive: '808000',
  lime: '00FF00',
  teal: '008080',
  navy: '000080',
  purple: '800080',
  orange: 'FFA500',
  brown: 'A52A2A',
};

const ignoredBgValues = new Set(['transparent', 'none', 'window', 'initial', 'inherit', 'auto', '']);
const defaultLightTextValues = new Set(['windowtext', 'black', '#000', '#000000', 'rgb(0,0,0)', 'auto', 'initial', 'inherit', '']);

/** Fast check whether an HTML clipboard payload carries a bounded HTML table. */
export function isExcelHtmlTable(html: string): boolean {
  if (!html || html.length > clipboardTextLimit) return false;
  return /<table(?:\s|>)/iu.test(html);
}

function decodeHtmlEntities(raw: string): string {
  return raw.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/giu, (match, entity: string) => {
    if (entity[0] === '#') {
      const code = entity[1]?.toLowerCase() === 'x'
        ? Number.parseInt(entity.slice(2), 16)
        : Number.parseInt(entity.slice(1), 10);
      if (Number.isInteger(code) && code >= 0 && code <= 0x10ffff) {
        return String.fromCodePoint(code);
      }
      return match;
    }
    switch (entity.toLowerCase()) {
      case 'amp': return '&';
      case 'lt': return '<';
      case 'gt': return '>';
      case 'quot': return '"';
      case 'apos': return "'";
      case 'nbsp': return ' ';
      case 'ndash': return '–';
      case 'mdash': return '—';
      case 'lsquo': return '‘';
      case 'rsquo': return '’';
      case 'ldquo': return '“';
      case 'rdquo': return '”';
      case 'hellip': return '…';
      default: return match;
    }
  });
}

function parseAttributes(attrText: string): Map<string, string> {
  const attrs = new Map<string, string>();
  const re = /([a-zA-Z_:][\w:.-]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/gu;
  let m: RegExpExecArray | null;
  while ((m = re.exec(attrText)) !== null) {
    const key = m[1]!.toLowerCase();
    const rawVal = m[2] ?? m[3] ?? m[4] ?? '';
    attrs.set(key, decodeHtmlEntities(rawVal));
  }
  return attrs;
}

type CssMap = Map<string, string>;

function parseDeclarations(text: string): CssMap {
  const map: CssMap = new Map();
  let quote = '';
  let start = 0;
  const push = (segment: string) => {
    const colon = segment.indexOf(':');
    if (colon <= 0) return;
    const prop = segment.slice(0, colon).trim().toLowerCase();
    const val = segment.slice(colon + 1).trim();
    if (prop && val) map.set(prop, val);
  };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (quote) {
      if (ch === '\\') { i++; continue; }
      if (ch === quote) quote = '';
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === ';') {
      push(text.slice(start, i));
      start = i + 1;
    }
  }
  push(text.slice(start));
  return map;
}

function parseStyleSheets(html: string): { readonly tdBase: CssMap; readonly classes: Map<string, CssMap> } {
  const tdBase: CssMap = new Map();
  const classes = new Map<string, CssMap>();
  const styleRe = /<style\b[^>]*>([\s\S]*?)<\/style>/giu;
  let sm: RegExpExecArray | null;
  while ((sm = styleRe.exec(html)) !== null) {
    const css = sm[1]!
      .replace(/<!--|-->/gu, '')
      .replace(/\/\*[\s\S]*?\*\//gu, '');
    const ruleRe = /([^{}]+)\{([^{}]*)\}/gu;
    let rm: RegExpExecArray | null;
    while ((rm = ruleRe.exec(css)) !== null) {
      const selectors = rm[1]!.split(',').map(s => s.trim().toLowerCase()).filter(Boolean);
      const decls = parseDeclarations(rm[2]!);
      if (decls.size === 0) continue;
      for (const sel of selectors) {
        if (sel === 'td' || sel === 'th') {
          for (const [k, v] of decls) tdBase.set(k, v);
        } else if (sel.startsWith('.') && /^[.\w-]+$/u.test(sel)) {
          const name = sel.slice(1);
          let target = classes.get(name);
          if (!target) {
            target = new Map();
            classes.set(name, target);
          }
          for (const [k, v] of decls) target.set(k, v);
        } else if (/^(?:td|th)\.[\w-]+$/u.test(sel)) {
          const name = sel.slice(sel.indexOf('.') + 1);
          let target = classes.get(name);
          if (!target) {
            target = new Map();
            classes.set(name, target);
          }
          for (const [k, v] of decls) target.set(k, v);
        }
      }
    }
  }
  return { tdBase, classes };
}

function parseColor(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const cleaned = raw.trim().toLowerCase().replace(/\s*!important$/u, '');
  if (!cleaned || cleaned === 'none' || cleaned === 'transparent' || cleaned === 'auto' || cleaned === 'windowtext' || cleaned === 'window') {
    return undefined;
  }
  if (/^#[0-9a-f]{6}$/u.test(cleaned)) {
    return cleaned.slice(1).toUpperCase();
  }
  if (/^#[0-9a-f]{3}$/u.test(cleaned)) {
    const [, r, g, b] = cleaned;
    return `${r}${r}${g}${g}${b}${b}`.toUpperCase();
  }
  const rgbMatch = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([\d.]+))?\s*\)$/u.exec(cleaned);
  if (rgbMatch) {
    if (rgbMatch[4] !== undefined && Number(rgbMatch[4]) === 0) return undefined;
    const toHex = (s: string) => Math.max(0, Math.min(255, Number.parseInt(s, 10))).toString(16).padStart(2, '0');
    return (toHex(rgbMatch[1]!) + toHex(rgbMatch[2]!) + toHex(rgbMatch[3]!)).toUpperCase();
  }
  return namedColors[cleaned];
}

function parseLengthPx(raw: string | undefined): number | undefined {
  if (!raw) return undefined;
  const m = /^([\d.]+)\s*(pt|px|in|cm|mm)?$/iu.exec(raw.trim());
  if (!m) return undefined;
  const val = Number(m[1]);
  if (!Number.isFinite(val) || val <= 0) return undefined;
  switch ((m[2] ?? 'px').toLowerCase()) {
    case 'pt': return val * (96 / 72);
    case 'in': return val * 96;
    case 'cm': return val * (96 / 2.54);
    case 'mm': return val * (96 / 25.4);
    default: return val;
  }
}

function parseFontSizePt(raw: string | undefined): number | undefined {
  if (!raw) return undefined;
  const m = /^([\d.]+)\s*(pt|px)?$/iu.exec(raw.trim());
  if (!m) return undefined;
  const val = Number(m[1]);
  if (!Number.isFinite(val) || val <= 0) return undefined;
  const pt = (m[2] ?? 'pt').toLowerCase() === 'px' ? val * (72 / 96) : val;
  return Math.max(6, Math.min(72, Math.round(pt * 2) / 2));
}

function parseFontFamily(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const first = raw.split(',')[0]?.trim().replace(/^['"]|['"]$/gu, '').trim();
  return first && first.length <= 64 ? first : undefined;
}

const namedMsoFormats: Readonly<Record<string, string>> = {
  'short date': 'm/d/yyyy',
  'medium date': 'd-mmm-yy',
  'long date': 'dddd, mmmm dd, yyyy',
  'short time': 'h:mm',
  'long time': 'h:mm:ss',
  percent: '0.00%',
  fixed: '0.00',
  standard: '#,##0.00',
};

function parseMsoNumberFormat(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  let value = raw.trim();
  if ((value.startsWith('"') && value.endsWith('"')) || (value.startsWith("'") && value.endsWith("'"))) {
    value = value.slice(1, -1);
  }
  // Decode CSS hex unicode escapes such as \0022 (") or \00a0 (NBSP)
  value = value.replace(/\\([0-9a-f]{1,6})\s?/giu, (match, hex: string) => {
    const code = Number.parseInt(hex, 16);
    return Number.isInteger(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : match;
  });
  // Unescape double-escaped and single-escaped Excel CSS format characters
  value = value
    .replace(/\\([\\$#,.%/:;\-@"' ])/gu, '$1')
    .replace(/\\([\\$#,.%/:;\-@"' ])/gu, '$1')
    .trim();
  // Remove redundant literal backslash before "$" if it still slipped through (e.g. "\$#,##0.00")
  if (value.startsWith('\\$')) value = value.slice(1);
  const named = namedMsoFormats[value.toLowerCase()];
  if (named) return named;
  if (!value || /^general$/iu.test(value) || value.length > documentLimits.numberFormatLength) {
    return undefined;
  }
  return value;
}

function parseBorderSpec(raw: string | undefined): CellBorder | undefined {
  if (!raw) return undefined;
  const cleaned = raw.trim().replace(/\s*!important$/u, '');
  if (!cleaned || /^none$/iu.test(cleaned) || /^0(?:pt|px|in|cm|mm)?(?:\s|$)/iu.test(cleaned)) return undefined;
  const tokens = cleaned.match(/rgba?\([^)]+\)|[^\s]+/giu) ?? [];
  let widthPt: number | undefined;
  let styleToken: string | undefined;
  let color: string | undefined;
  for (const tok of tokens) {
    const lower = tok.toLowerCase();
    if (lower === 'none' || lower === 'hidden') return undefined;
    if (lower === 'solid' || lower === 'dashed' || lower === 'dotted' || lower === 'double') {
      styleToken = lower;
    } else if (lower === 'hairline' || lower === 'thin' || lower === 'medium' || lower === 'thick') {
      if (lower === 'hairline') widthPt = 0.25;
      else if (lower === 'thin') widthPt = 0.5;
      else if (lower === 'medium') widthPt = 1.5;
      else widthPt = 2.5;
    } else if (/^[\d.]+(?:pt|px)?$/iu.test(lower)) {
      const px = parseLengthPx(lower);
      if (px !== undefined) widthPt = px * (72 / 96);
    } else {
      const parsed = parseColor(tok);
      if (parsed) color = parsed;
    }
  }
  if (!styleToken && widthPt === undefined) return undefined;
  if (widthPt === 0) return undefined;
  let style = 'thin';
  if (styleToken === 'double') style = 'double';
  else if (styleToken === 'dotted') style = 'dotted';
  else if (styleToken === 'dashed') style = widthPt !== undefined && widthPt >= 1.25 ? 'mediumDashed' : 'dashed';
  else if (widthPt !== undefined && widthPt <= 0.4) style = 'hair';
  else if (widthPt !== undefined && widthPt >= 2) style = 'thick';
  else if (widthPt !== undefined && widthPt >= 1.25) style = 'medium';
  return color && color !== '000000' ? { style, rgb: color } : { style };
}

function buildCellStyle(decls: CssMap, explicitColor: boolean): CellStyle | undefined {
  const style: Record<string, unknown> = {};

  const fontFamily = parseFontFamily(decls.get('font-family'));
  if (fontFamily) style.fontFamily = fontFamily;

  const fontSize = parseFontSizePt(decls.get('font-size'));
  if (fontSize !== undefined) style.fontSize = fontSize;

  const fontWeight = decls.get('font-weight')?.toLowerCase();
  if (fontWeight === 'bold' || fontWeight === '700' || fontWeight === '800' || fontWeight === '900' || fontWeight === '600') {
    style.bold = true;
  }

  const fontStyle = decls.get('font-style')?.toLowerCase();
  if (fontStyle === 'italic' || fontStyle === 'oblique') {
    style.italic = true;
  }

  const textDec = decls.get('text-decoration')?.toLowerCase() ?? '';
  if (textDec.includes('underline')) {
    style.underline = true;
  }
  if (textDec.includes('line-through')) {
    style.strikethrough = true;
  }

  const rawBg = decls.get('background-color') ?? decls.get('background');
  let fillRgb: string | undefined;
  if (rawBg) {
    const bgToken = rawBg.trim().toLowerCase().replace(/\s*!important$/u, '').match(/rgba?\([^)]+\)|[^\s]+/iu)?.[0] ?? '';
    if (!ignoredBgValues.has(bgToken)) {
      fillRgb = parseColor(bgToken);
      if (fillRgb) style.fillRgb = fillRgb;
    }
  }

  const rawColor = decls.get('color');
  const normalizedRawColor = rawColor?.trim().toLowerCase().replace(/\s+/gu, '') ?? '';
  const colorRgb = parseColor(rawColor);
  if (colorRgb) {
    const isDefaultBlack = defaultLightTextValues.has(normalizedRawColor);
    if (explicitColor || fillRgb !== undefined || !isDefaultBlack) {
      if (!(isDefaultBlack && fillRgb === undefined)) {
        style.textRgb = colorRgb;
      }
    }
  }

  const numFmt = parseMsoNumberFormat(decls.get('mso-number-format'));
  if (numFmt) style.numberFormat = numFmt;

  const textAlign = decls.get('text-align')?.toLowerCase();
  if (textAlign === 'left' || textAlign === 'center' || textAlign === 'right' || textAlign === 'justify') {
    style.alignment = textAlign;
  }

  const vAlign = decls.get('vertical-align')?.toLowerCase();
  if (vAlign === 'top' || vAlign === 'middle' || vAlign === 'bottom') {
    style.verticalAlignment = vAlign === 'middle' ? 'center' : vAlign;
  }

  const whiteSpace = decls.get('white-space')?.toLowerCase();
  if (whiteSpace === 'normal' || whiteSpace === 'pre-wrap' || whiteSpace === 'pre-line') {
    style.wrap = true;
  }

  const paddingLeft = parseLengthPx(decls.get('padding-left'));
  if (paddingLeft !== undefined && paddingLeft >= 9) {
    style.indent = Math.min(15, Math.round(paddingLeft / 9));
  }

  const shorthandBorder = parseBorderSpec(decls.get('border'));
  const borderDetails: Partial<Record<'top' | 'right' | 'bottom' | 'left', CellBorder>> = {};
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const rawSide = decls.get(`border-${side}`);
    const parsed = rawSide !== undefined ? parseBorderSpec(rawSide) : shorthandBorder;
    if (parsed) borderDetails[side] = parsed;
  }
  if (Object.keys(borderDetails).length > 0) {
    style.borderDetails = borderDetails;
  }

  return Object.keys(style).length > 0 ? (style as CellStyle) : undefined;
}

function safeHref(raw: string | undefined): string | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim();
  if (!trimmed || trimmed.length > 2048) return undefined;
  if (/^(?:https?:|mailto:)/iu.test(trimmed)) return trimmed;
  return undefined;
}

function extractCellTextAndLink(innerHtml: string): { readonly text: string; readonly link?: { readonly target: string; readonly tooltip?: string } } {
  let link: { readonly target: string; readonly tooltip?: string } | undefined;
  const anchorMatch = /<a\b([^>]*)>/iu.exec(innerHtml);
  if (anchorMatch) {
    const attrs = parseAttributes(anchorMatch[1]!);
    const target = safeHref(attrs.get('href'));
    if (target) {
      const tooltip = attrs.get('title')?.trim();
      link = tooltip ? { target, tooltip } : { target };
    }
  }
  const stripped = innerHtml
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/giu, '')
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/giu, '')
    .replace(/<!--[\s\S]*?-->/gu, '')
    .replace(/<br\s*\/?>/giu, '\u0000')
    .replace(/<\/(?:p|div)>/giu, '\u0000')
    .replace(/<[^>]+>/gu, '');
  let text = decodeHtmlEntities(stripped)
    // Desktop Excel wraps long lines inside HTML source with raw CRLF + indentation;
    // real Alt+Enter line breaks are encoded as <br> (preserved via the sentinel above).
    .replace(/[ \t]*[\r\n]+[ \t]*/gu, ' ')
    .replaceAll('\u0000', '\n');
  if (text.includes('\n')) {
    text = text.replace(/^[ \t]*\n|\n[ \t]*$/gu, '');
  }
  return link ? { text, link } : { text };
}

function parseExcelCellValue(
  attrs: Map<string, string>,
  text: string,
  style: CellStyle | undefined,
  options: ParseExcelHtmlOptions,
): { readonly content: CellContent; readonly cache?: CellCache } {
  const fmla = attrs.get('x:fmla')?.trim();
  const xNum = attrs.get('x:num')?.trim();
  const xBool = attrs.get('x:bool')?.trim();
  const hasXStr = attrs.has('x:str');
  const trimmed = text.trim();

  if (fmla && fmla.startsWith('=')) {
    let cache: CellCache | undefined;
    if (xNum !== undefined && xNum !== '' && Number.isFinite(Number(xNum))) {
      cache = { kind: 'number', value: Number(xNum) };
    } else if (xBool !== undefined && xBool !== '') {
      cache = { kind: 'boolean', value: xBool === 'TRUE' || xBool === '1' || xBool.toLowerCase() === 'true' };
    } else if (errorSet.has(trimmed.toUpperCase())) {
      cache = { kind: 'error', value: trimmed.toUpperCase() as typeof formulaErrors[number] };
    } else if (trimmed !== '') {
      cache = { kind: 'text', value: text };
    }
    return {
      content: { kind: 'formula', source: fmla },
      ...(cache ? { cache } : {}),
    };
  }

  if (xNum !== undefined && xNum !== '' && Number.isFinite(Number(xNum))) {
    return { content: { kind: 'number', value: Number(xNum) } };
  }
  if (xBool !== undefined && xBool !== '') {
    return { content: { kind: 'boolean', value: xBool === 'TRUE' || xBool === '1' || xBool.toLowerCase() === 'true' } };
  }
  if (hasXStr) {
    return { content: text === '' ? { kind: 'blank' } : { kind: 'text', value: text } };
  }
  if (trimmed === '') {
    return { content: { kind: 'blank' } };
  }
  const parsed = parseEntry(text, style, options.locale, {
    makeId: options.makeId,
    ...(options.numberSeparators ? { numberSeparators: options.numberSeparators } : {}),
  });
  return { content: parsed };
}

interface ParsedCell {
  readonly row: number;
  readonly col: number;
  readonly cell: CellDocument | null;
  readonly style: CellStyle | null;
  readonly link?: CellHyperlink;
}

/**
 * Parses a desktop Excel `text/html` clipboard payload into an external `ClipboardBlock`
 * so Paste and Paste Special work without touching the DOM or executing scripts.
 */
export function parseExcelHtmlClipboard(html: string, options: ParseExcelHtmlOptions): ClipboardBlock | null {
  if (!isExcelHtmlTable(html)) return null;

  const { tdBase, classes } = parseStyleSheets(html);
  const tableMatch = /<table\b[^>]*>([\s\S]*?)<\/table>/iu.exec(html);
  if (!tableMatch) return null;
  const tableHtml = tableMatch[1]!;

  // Extract <col> widths in px.
  const columnWidths: (number | undefined)[] = [];
  const colRe = /<col\b([^>]*)>/giu;
  let colMatch: RegExpExecArray | null;
  while ((colMatch = colRe.exec(tableHtml)) !== null && columnWidths.length < documentLimits.columns) {
    const attrs = parseAttributes(colMatch[1]!);
    const spanRaw = Number.parseInt(attrs.get('span') ?? '1', 10);
    const span = Number.isInteger(spanRaw) && spanRaw > 0 ? Math.min(spanRaw, documentLimits.columns - columnWidths.length) : 1;
    let widthPx = parseLengthPx(attrs.get('width'));
    if (widthPx === undefined) {
      const styleAttr = attrs.get('style');
      if (styleAttr) {
        widthPx = parseLengthPx(parseDeclarations(styleAttr).get('width'));
      }
    }
    const clamped = widthPx !== undefined ? Math.max(16, Math.min(2000, Math.round(widthPx))) : undefined;
    for (let s = 0; s < span; s++) columnWidths.push(clamped);
  }

  // Parse <tr> rows and <td>/<th> cells with colspan/rowspan occupancy tracking.
  const occupied = new Set<string>();
  const parsedCells: ParsedCell[] = [];
  const merges: CellExtent[] = [];
  const hyperlinks: CellHyperlink[] = [];
  let maxRow = 0;
  let maxCol = 0;
  let rowIndex = 0;

  const trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/giu;
  let trMatch: RegExpExecArray | null;
  while ((trMatch = trRe.exec(tableHtml)) !== null) {
    rowIndex++;
    if (rowIndex > documentLimits.rows) break;
    let colIndex = 1;
    const cellRe = /<(td|th)\b([^>]*)>([\s\S]*?)<\/\1>/giu;
    let cellMatch: RegExpExecArray | null;
    while ((cellMatch = cellRe.exec(trMatch[1]!)) !== null) {
      while (occupied.has(`${rowIndex}:${colIndex}`)) colIndex++;
      if (colIndex > documentLimits.columns) break;
      if (parsedCells.length >= documentLimits.cells) return null;

      const attrs = parseAttributes(cellMatch[2]!);
      const colSpanRaw = Number.parseInt(attrs.get('colspan') ?? '1', 10);
      const rowSpanRaw = Number.parseInt(attrs.get('rowspan') ?? '1', 10);
      const colSpan = Number.isInteger(colSpanRaw) && colSpanRaw > 0 ? Math.min(colSpanRaw, documentLimits.columns - colIndex + 1) : 1;
      const rowSpan = Number.isInteger(rowSpanRaw) && rowSpanRaw > 0 ? Math.min(rowSpanRaw, documentLimits.rows - rowIndex + 1) : 1;

      for (let r = rowIndex; r < rowIndex + rowSpan; r++) {
        for (let c = colIndex; c < colIndex + colSpan; c++) {
          if (r === rowIndex && c === colIndex) continue;
          occupied.add(`${r}:${c}`);
        }
      }
      if (rowSpan > 1 || colSpan > 1) {
        merges.push({ row: rowIndex, column: colIndex, rows: rowSpan, columns: colSpan });
      }

      // Cascade styles: td base -> class rules -> inline style.
      const decls: CssMap = new Map(tdBase);
      let explicitColor = false;
      const classAttr = attrs.get('class');
      if (classAttr) {
        for (const cls of classAttr.trim().toLowerCase().split(/\s+/u)) {
          const rule = classes.get(cls);
          if (!rule) continue;
          for (const [k, v] of rule) {
            decls.set(k, v);
            if (k === 'color') explicitColor = true;
          }
        }
      }
      const inlineStyle = attrs.get('style');
      if (inlineStyle) {
        for (const [k, v] of parseDeclarations(inlineStyle)) {
          decls.set(k, v);
          if (k === 'color') explicitColor = true;
        }
      }

      const rawStyle = buildCellStyle(decls, explicitColor);
      const { text, link } = extractCellTextAndLink(cellMatch[3]!);
      const { content, cache } = parseExcelCellValue(attrs, text, rawStyle, options);
      const inferredFormat = content.kind === 'number' || (content.kind === 'formula' && cache?.kind === 'number')
        ? inferEntryNumberFormat(text, rawStyle, options.numberSeparators)
        : undefined;
      const style: CellStyle | undefined = inferredFormat
        ? { ...rawStyle, numberFormat: inferredFormat }
        : rawStyle;

      const cellDoc: CellDocument | null = content.kind === 'blank' && !style
        ? null
        : {
            id: options.makeId(),
            row: rowIndex,
            column: colIndex,
            content,
            ...(style ? { style } : {}),
            ...(cache ? { cache } : {}),
          };

      const hyperlink: CellHyperlink | undefined = link
        ? { row: rowIndex, column: colIndex, target: link.target, ...(link.tooltip ? { tooltip: link.tooltip } : {}) }
        : undefined;
      if (hyperlink) hyperlinks.push(hyperlink);

      parsedCells.push({
        row: rowIndex,
        col: colIndex,
        cell: cellDoc,
        style: style ?? null,
        ...(hyperlink ? { link: hyperlink } : {}),
      });

      maxRow = Math.max(maxRow, rowIndex + rowSpan - 1);
      maxCol = Math.max(maxCol, colIndex + colSpan - 1);
      colIndex += colSpan;
    }
  }

  if (maxRow === 0 || maxCol === 0) return null;
  if (maxRow * maxCol > documentLimits.cells) return null;

  const cells: (CellDocument | null)[] = Array(maxRow * maxCol).fill(null);
  const styles: (CellStyle | null)[] = Array(maxRow * maxCol).fill(null);
  for (const entry of parsedCells) {
    const idx = (entry.row - 1) * maxCol + (entry.col - 1);
    cells[idx] = entry.cell;
    styles[idx] = entry.style;
  }

  const normalizedWidths = columnWidths.length > 0
    ? Array.from({ length: maxCol }, (_, i) => columnWidths[i])
    : undefined;

  return {
    sessionId: options.sessionId,
    authoredRevision: options.authoredRevision,
    range: { sheetId: options.sheetId, row: 1, column: 1, rows: maxRow, columns: maxCol },
    cells,
    styles,
    merges,
    ...(normalizedWidths ? { columnWidths: normalizedWidths } : {}),
    ...(hyperlinks.length > 0 ? { hyperlinks } : {}),
    cut: false,
    external: true,
  };
}
