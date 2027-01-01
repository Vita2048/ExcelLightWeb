import type { EvaluatedCellConditionalFormat } from '../calculation/conditional-format';
import { resolveRunCellStyle, type CellTextRun } from '../core/rich-text';
import type { CellFill, CellStyle } from '../core/workbook';
export { effectiveCellStyle } from '../core/table-style';

export interface RichTextDrawOptions {
  readonly runs: readonly CellTextRun[];
  readonly defaultColor: string;
  readonly forcedColors: boolean;
}

export interface DefaultCellFont {
  readonly fontFamily?: string | undefined;
  readonly fontSize?: number | undefined;
}

export function cellFont(style: CellStyle | undefined, fallback: string, scale = 1, defaultFont?: DefaultCellFont): { css: string; size: number; shift: number } {
  const normalSize = (style?.fontSize ?? defaultFont?.fontSize ?? 10.5) * 4 / 3 * scale;
  const size = style?.script ? normalSize * .75 : normalSize;
  const fontFamily = style?.fontFamily ?? defaultFont?.fontFamily;
  const family = fontFamily ? '"' + fontFamily.replace(/["\\]/gu, '\\$&') + '", ' : '';
  const weight = style?.bold ? '700 ' : '';
  const italic = style?.italic ? 'italic ' : '';
  const shift = style?.script ? normalSize * (style.script === 'superscript' ? -.25 : .25) : 0;
  return { css: italic + weight + size + 'px ' + family + fallback, size, shift };
}

export function drawCellText(context: CanvasRenderingContext2D, text: string, style: CellStyle | undefined,
  fallback: string, scale: number, x: number, y: number, alignment: 'left' | 'right' | 'center', bottom: number,
  defaultFont?: DefaultCellFont) {
  const { css, size, shift } = cellFont(style, fallback, scale, defaultFont);
  context.font = css;
  context.textAlign = alignment;
  context.textBaseline = 'middle';
  context.fillText(text, x, y + shift);
  if (!text || !style || !(style.underline || style.strikethrough)) return;
  const metrics = context.measureText(text);
  const width = metrics.width;
  const start = alignment === 'right' ? x - width : alignment === 'center' ? x - width / 2 : x;
  const thickness = Math.max(1, size / 15);
  if (style.strikethrough) context.fillRect(start, y + shift - size * .05, width, thickness);
  if (!style.underline) return;
  const stroke = Math.max(1, Math.round(thickness));
  const double = style.doubleUnderline || style.underlineKind === 'doubleAccounting';
  const belowText = y + shift + Math.max(size * .3, metrics.actualBoundingBoxDescent + stroke);
  const firstY = Math.round(belowText + (style.underlineKind ? size * .14 : 0));
  if (double) {
    const step = Math.max(2, stroke * 2);
    const lowerY = Math.min(Math.floor(bottom - stroke), firstY + step);
    const upperY = lowerY - step;
    context.fillRect(start, upperY, width, stroke);
    context.fillRect(start, lowerY, width, stroke);
  } else {
    const underlineY = Math.min(Math.floor(bottom - stroke), firstY);
    context.fillRect(start, underlineY, width, stroke);
  }
}

interface TextBox { readonly x: number; readonly y: number; readonly width: number; readonly height: number }

/**
 * Rounds a General-formatted decimal number (trimming trailing zeros) to fit inside `maxWidth`,
 * falling back to scientific notation and then `###` when the integer part is too wide.
 */
export function fitGeneralNumberText(
  text: string,
  maxWidth: number,
  measureWidth: (value: string) => number,
): string {
  if (maxWidth <= 0 || measureWidth(text) <= maxWidth) return text;
  const match = /^([+-]?\d+)(?:([.,])(\d+))?$/u.exec(text);
  if (!match) return text;
  const decSep = match[2] ?? '.';
  const num = Number(text.replace(',', '.'));
  if (!Number.isFinite(num)) return text;

  if (match[3]) {
    for (let d = match[3].length - 1; d >= 0; d--) {
      let cand = num.toFixed(d);
      if (d > 0) cand = cand.replace(/\.?0+$/u, '');
      if (decSep !== '.') cand = cand.replace('.', decSep);
      if (measureWidth(cand) <= maxWidth) return cand;
    }
  }

  for (let d = 5; d >= 0; d--) {
    let cand = num.toExponential(d).replace(/e([+-])(\d+)$/u, (_, s: string, e: string) => 'E' + s + e.padStart(2, '0'));
    if (decSep !== '.') cand = cand.replace('.', decSep);
    if (measureWidth(cand) <= maxWidth) return cand;
  }

  const hashWidth = Math.max(1, measureWidth('#'));
  return '#'.repeat(Math.max(1, Math.floor(maxWidth / hashWidth)));
}

/**
 * Matches Excel's `###` overflow behavior:
 * - General-formatted numbers round decimals, fall back to scientific notation, then `###`.
 * - Formatted numbers (dates, times, currency, percentages, etc.), booleans, and errors display
 *   repeated `#` filling `maxWidth` whenever the formatted string does not fit.
 * - Plain text and blank values never turn into `###`.
 */
export function fitCellOverflowText(
  text: string,
  valueKind: string,
  style: CellStyle | undefined,
  maxWidth: number,
  measureWidth: (value: string) => number,
): string {
  if (maxWidth <= 0 || !text) return text;
  if (valueKind === 'number') {
    const isGeneral = !style?.numberFormat || /^general$/iu.test(style.numberFormat.trim());
    if (isGeneral) return fitGeneralNumberText(text, maxWidth, measureWidth);
    if (measureWidth(text) <= maxWidth) return text;
    const hashWidth = Math.max(1, measureWidth('#'));
    return '#'.repeat(Math.max(1, Math.floor(maxWidth / hashWidth)));
  }
  if (valueKind === 'boolean' || valueKind === 'error') {
    if (measureWidth(text) <= maxWidth) return text;
    const hashWidth = Math.max(1, measureWidth('#'));
    return '#'.repeat(Math.max(1, Math.floor(maxWidth / hashWidth)));
  }
  return text;
}

export function drawAlignedText(ctx: CanvasRenderingContext2D, text: string, style: CellStyle | undefined,
  fallback: string, scale: number, box: TextBox, valueKind: string,
  inheritedFont?: string, inheritedDirection?: CanvasDirection, richText?: RichTextDrawOptions,
  defaultFont?: DefaultCellFont) {
  if (!text) return;
  if (richText && richText.runs.length > 0) {
    drawRichAlignedText(ctx, text, style, fallback, scale, box, valueKind, richText, defaultFont);
    return;
  }
  const align = style?.alignment ?? (valueKind === 'number' || style?.readingOrder === 'rtl' ? 'right' :
    valueKind === 'boolean' || valueKind === 'error' ? 'center' : 'left');
  const vertical = style?.verticalAlignment ?? 'bottom';
  const normal = cellFont(style, fallback, scale, defaultFont);
  const padding = 3 * scale;
  const indent = (style?.indent ?? 0) * normal.size * 1.5;
  const left = box.x + padding + (style?.alignment === 'left' || align === 'distributed' ? indent : 0);
  const right = box.x + box.width - padding - (style?.alignment === 'right' || align === 'distributed' ? indent : 0);
  const top = box.y + padding;
  const bottom = box.y + box.height - padding;
  const width = right - left, height = bottom - top;
  if (width <= 0 || height <= 0) return;
  const stacked = style?.textRotation === 255;
  const angle = stacked ? 0 : -(style?.textRotation ?? 0) * Math.PI / 180;
  const wrap = !stacked && !angle && (style?.wrap || align === 'justify' || align === 'distributed' ||
    vertical === 'justify' || vertical === 'distributed');
  const horizontal = align === 'right' ? 'right' :
    ['center', 'centerContinuous', 'distributed'].includes(align) ? 'center' : 'left';
  const dir: CanvasDirection = style?.readingOrder === 'rtl' ? 'rtl' : style?.readingOrder === 'ltr' ? 'ltr' :
    /^\s*[\u0590-\u08ff]/u.test(text) ? 'rtl' : 'ltr';
  if (dir !== inheritedDirection) ctx.direction = dir;
  if (normal.css !== inheritedFont) ctx.font = normal.css;
  if (!inheritedFont) ctx.textBaseline = 'middle';
  const baseHeight = normal.size * 1.18;
  const x = horizontal === 'right' ? right : horizontal === 'center' ? left + width / 2 : left;
  if (!stacked && !angle && !wrap && !style?.shrinkToFit && !style?.underline && !style?.strikethrough &&
      align !== 'fill' && align !== 'distributed' && align !== 'justify' &&
      vertical !== 'distributed' && vertical !== 'justify' && !text.includes('\n') && !text.includes('\r')) {
    const displayText = fitCellOverflowText(text, valueKind, style, width, value => ctx.measureText(value).width);
    ctx.textAlign = horizontal;
    if (vertical === 'bottom') {
      const baselineY = box.y + box.height - Math.round(normal.size * 0.27) - 1 * scale + normal.shift;
      ctx.textBaseline = 'alphabetic';
      ctx.fillText(displayText, x, baselineY);
      ctx.textBaseline = 'middle';
    } else {
      const start = baseHeight > height && vertical !== 'top'
        ? box.y + (box.height - baseHeight) / 2
        : top + (vertical === 'top' ? 0 : (height - baseHeight) / 2);
      ctx.fillText(displayText, x, start + baseHeight / 2 + normal.shift);
    }
    return;
  }
  const measure = (value: string) => ctx.measureText(value).width;
  const lines = stacked ? Array.from(text.replace(/\r\n?/gu, '\n'), glyph => glyph === '\n' ? '' : glyph) :
    text.split(/\r\n|\r|\n/u).flatMap(line => wrap ? wrapText(line, width, measure) : [line]);
  let fontScale = scale;
  const needsShrink = !stacked && !wrap && !!style?.shrinkToFit && align !== 'fill';
  const cos = angle ? Math.abs(Math.cos(angle)) : 1;
  const sin = angle ? Math.abs(Math.sin(angle)) : 0;
  const textWidth = angle || needsShrink ? lines.reduce((maximum, line) => Math.max(maximum, measure(line)), 0) : 0;
  const projectedWidth = angle ? textWidth * cos + baseHeight * lines.length * sin : textWidth;
  if (needsShrink && projectedWidth > width) fontScale *= width / projectedWidth;
  const shrink = fontScale / scale;
  const lineHeight = baseHeight * shrink;
  const textHeight = lineHeight * lines.length;
  const verticalOrigin = (size: number) => {
    if (size > height && vertical !== 'top' && vertical !== 'justify') {
      return box.y + (box.height - size) / 2;
    }
    const extra = Math.max(0, height - size);
    return top + (vertical === 'top' || vertical === 'justify' ? 0 :
      vertical === 'center' || vertical === 'distributed' ? extra / 2 : extra);
  };
  if (stacked) {
    // Number formats can add invisible padding. Align the painted glyphs, including decimal separators.
    let first = -1, last = -1;
    let inkTop = Infinity, inkBottom = -Infinity;
    for (const [index, glyph] of lines.entries()) {
      const { actualBoundingBoxAscent: ascent, actualBoundingBoxDescent: descent } = ctx.measureText(glyph);
      if (ascent + descent <= 0) continue;
      if (first < 0) first = index;
      last = index;
      const baseline = index * lineHeight + normal.shift;
      inkTop = Math.min(inkTop, baseline - ascent);
      inkBottom = Math.max(inkBottom, baseline + descent);
    }
    if (first < 0) return;
    const inkHeight = inkBottom - inkTop;
    const slots = last - first + 1;
    const extra = Math.max(0, height - inkHeight);
    const gap = vertical === 'distributed' ? extra / slots :
      vertical === 'justify' && slots > 1 ? extra / (slots - 1) : 0;
    const inkStart = vertical === 'distributed' ? top + gap / 2 :
      vertical === 'top' ? top : vertical === 'center' ? top + (height - inkHeight) / 2 :
        vertical === 'justify' ? top : bottom - inkHeight;
    for (let index = first; index <= last; index++) {
      const baseline = inkStart - inkTop + index * lineHeight + (index - first) * gap;
      drawCellText(ctx, lines[index]!, style, fallback, fontScale, x, baseline, horizontal, bottom);
    }
    return;
  }
  if (angle) {
    const rotatedWidth = projectedWidth * shrink;
    const rotatedHeight = textWidth * shrink * sin + textHeight * cos;
    const centerX = horizontal === 'right' ? x - rotatedWidth / 2 : horizontal === 'left' ? x + rotatedWidth / 2 : x;
    const words = lines[0]!.trim().split(/\s+/u);
    const spread = Math.abs(style?.textRotation ?? 0) === 90 && vertical === 'distributed' && lines.length === 1 &&
      words.length > 1 && words.reduce((sum, word) => sum + measure(word) * shrink, 0) <= height;
    ctx.translate(centerX, spread ? top + height / 2 : verticalOrigin(rotatedHeight) + rotatedHeight / 2);
    ctx.rotate(angle);
    if (spread && drawSpaced(lines[0]!, height, -height / 2, 0, false)) return;
    lines.forEach((line, index) => drawCellText(ctx, line, style, fallback, fontScale,
      0, lineHeight * (index + .5) - textHeight / 2, 'center', textHeight / 2 + lineHeight));
    return;
  }
  const extra = Math.max(0, height - textHeight);
  const gap = vertical === 'distributed' ? extra / lines.length :
    vertical === 'justify' && lines.length > 1 ? extra / (lines.length - 1) : 0;
  const start = vertical === 'distributed' ? top + gap / 2 : verticalOrigin(textHeight);
  const underlineBottom = box.y + box.height - 1;
  lines.forEach((line, index) => {
    const baseline = start + (lineHeight + gap) * index + lineHeight / 2;
    if (align === 'fill' && line) {
      const count = Math.max(1, Math.min(Math.floor(width / (measure(line) || 1)), Math.floor(32768 / line.length)));
      drawCellText(ctx, line.repeat(count), style, fallback, scale, left, baseline, 'left', underlineBottom, defaultFont);
      return;
    }
    if ((align === 'distributed' || align === 'justify' && (style?.justifyLastLine || index < lines.length - 1)) &&
        drawSpaced(line, width, left, baseline, align === 'distributed')) return;
    const lineToDraw = !wrap && !needsShrink && align !== 'fill' && lines.length === 1
      ? fitCellOverflowText(line, valueKind, style, width, measure)
      : line;
    drawCellText(ctx, lineToDraw, style, fallback, fontScale, x, baseline, horizontal, underlineBottom, defaultFont);
  });

  function drawSpaced(line: string, area: number, start: number, baseline: number, distribute: boolean) {
    const words = line.trim().split(/\s+/u);
    const parts = words.length === 1 && distribute ? Array.from(line.trim()) : words;
    if (parts.length < 2) return false;
    ctx.font = cellFont(style, fallback, fontScale, defaultFont).css;
    const rtl = ctx.direction === 'rtl';
    if (rtl) parts.reverse();
    const widths = parts.map(measure);
    const spare = area - widths.reduce((sum, value) => sum + value, 0);
    if (spare < 0) return false;
    const space = spare / (parts.length - (distribute ? 0 : 1));
    let offset = start + (distribute ? space / 2 : 0);
    parts.forEach((part, index) => {
      drawCellText(ctx, part, style, fallback, fontScale, offset, baseline, 'left', baseline + lineHeight, defaultFont);
      offset += widths[index]! + space;
    });
    return true;
  }
}

interface MeasuredRichSegment {
  readonly text: string;
  readonly style: CellStyle | undefined;
  readonly font: { readonly css: string; readonly size: number; readonly shift: number };
  readonly normalSize: number;
  readonly color: string;
  readonly width: number;
  readonly ascent: number;
  readonly descent: number;
}

interface MeasuredRichLine {
  readonly segments: readonly MeasuredRichSegment[];
  readonly width: number;
  readonly height: number;
  readonly maxAscent: number;
  readonly maxDescent: number;
}

function measureRichSegment(
  ctx: CanvasRenderingContext2D,
  text: string,
  runStyle: CellStyle | undefined,
  fallback: string,
  scale: number,
  color: string,
  defaultFont?: DefaultCellFont,
): MeasuredRichSegment {
  const normalSize = (runStyle?.fontSize ?? defaultFont?.fontSize ?? 10.5) * 4 / 3 * scale;
  const font = cellFont(runStyle, fallback, scale, defaultFont);
  ctx.font = font.css;
  ctx.textBaseline = 'alphabetic';
  const metrics = ctx.measureText(text);
  const sample = text.trim() ? metrics : ctx.measureText('Mg');
  const hasBoxMetrics = sample.actualBoundingBoxAscent > 0;
  const ascent = (hasBoxMetrics ? sample.actualBoundingBoxAscent : font.size * 0.78) - font.shift;
  const descent = (hasBoxMetrics ? Math.max(0, sample.actualBoundingBoxDescent) : font.size * 0.22) + font.shift;
  return {
    text,
    style: runStyle,
    font,
    normalSize,
    color,
    width: metrics.width,
    ascent,
    descent,
  };
}

function trimEndRichSegments(segments: MeasuredRichSegment[]): MeasuredRichSegment[] {
  const out = [...segments];
  while (out.length > 0) {
    const last = out[out.length - 1]!;
    const trimmed = last.text.trimEnd();
    if (trimmed === last.text) break;
    if (trimmed.length === 0) {
      out.pop();
      continue;
    }
    out[out.length - 1] = {
      ...last,
      text: trimmed,
    };
    break;
  }
  return out;
}

function finalizeRichLine(ctx: CanvasRenderingContext2D, segments: MeasuredRichSegment[], baseNormalSize: number): MeasuredRichLine {
  if (segments.length === 0) {
    return { segments: [], width: 0, height: baseNormalSize * 1.18, maxAscent: baseNormalSize * 0.78, maxDescent: baseNormalSize * 0.22 };
  }
  let width = 0;
  let maxNormal = baseNormalSize;
  let maxAscent = 0;
  let maxDescent = 0;
  const measured = segments.map(seg => {
    ctx.font = seg.font.css;
    const segWidth = ctx.measureText(seg.text).width;
    width += segWidth;
    if (seg.normalSize > maxNormal) maxNormal = seg.normalSize;
    if (seg.ascent > maxAscent) maxAscent = seg.ascent;
    if (seg.descent > maxDescent) maxDescent = seg.descent;
    return segWidth === seg.width ? seg : { ...seg, width: segWidth };
  });
  const height = Math.max(maxNormal * 1.18, (maxAscent + maxDescent) * 1.15);
  return { segments: measured, width, height, maxAscent, maxDescent };
}

function layoutRichLines(
  ctx: CanvasRenderingContext2D,
  runs: readonly CellTextRun[],
  baseStyle: CellStyle | undefined,
  fallback: string,
  scale: number,
  maxWidth: number,
  wrap: boolean,
  stacked: boolean,
  defaultColor: string,
  forcedColors: boolean,
  defaultFont?: DefaultCellFont,
): MeasuredRichLine[] {
  const baseNormalSize = (baseStyle?.fontSize ?? 10.5) * 4 / 3 * scale;
  const resolvedRuns = runs.map(run => {
    const runStyle = resolveRunCellStyle(baseStyle, run.style);
    const color = forcedColors ? defaultColor : (runStyle?.textRgb ? '#' + runStyle.textRgb : defaultColor);
    return { text: run.text, runStyle, color };
  });

  if (stacked) {
    const glyphLines: MeasuredRichLine[] = [];
    for (const run of resolvedRuns) {
      for (const ch of Array.from(run.text.replace(/\r\n?/gu, '\n'))) {
        if (ch === '\n') {
          glyphLines.push(finalizeRichLine(ctx, [], baseNormalSize));
        } else {
          const seg = measureRichSegment(ctx, ch, run.runStyle, fallback, scale, run.color, defaultFont);
          glyphLines.push(finalizeRichLine(ctx, [seg], baseNormalSize));
        }
      }
    }
    return glyphLines.length > 0 ? glyphLines : [finalizeRichLine(ctx, [], baseNormalSize)];
  }

  // Split runs across explicit newlines into logical paragraphs.
  const paragraphs: { text: string; runStyle: CellStyle | undefined; color: string }[][] = [[]];
  for (const run of resolvedRuns) {
    const parts = run.text.split(/\r\n|\r|\n/u);
    for (let i = 0; i < parts.length; i++) {
      if (i > 0) paragraphs.push([]);
      if (parts[i]!.length > 0) {
        paragraphs[paragraphs.length - 1]!.push({ text: parts[i]!, runStyle: run.runStyle, color: run.color });
      }
    }
  }

  const lines: MeasuredRichLine[] = [];
  for (const paragraph of paragraphs) {
    if (!wrap) {
      const segs = paragraph.map(part => measureRichSegment(ctx, part.text, part.runStyle, fallback, scale, part.color, defaultFont));
      lines.push(finalizeRichLine(ctx, segs, baseNormalSize));
      continue;
    }

    let current: MeasuredRichSegment[] = [];
    let currentWidth = 0;
    const flushLine = () => {
      const trimmed = trimEndRichSegments(current);
      lines.push(finalizeRichLine(ctx, trimmed, baseNormalSize));
      current = [];
      currentWidth = 0;
    };

    for (const part of paragraph) {
      const tokens = part.text.split(/(\s+)/u).filter(tok => tok.length > 0);
      for (const token of tokens) {
        const seg = measureRichSegment(ctx, token, part.runStyle, fallback, scale, part.color, defaultFont);
        if (currentWidth + seg.width <= maxWidth) {
          current.push(seg);
          currentWidth += seg.width;
          continue;
        }
        if (current.some(s => s.text.trim().length > 0)) {
          flushLine();
        } else {
          current = [];
          currentWidth = 0;
        }
        if (token.trim() === '') continue;
        if (seg.width <= maxWidth) {
          current.push(seg);
          currentWidth = seg.width;
          continue;
        }
        for (const glyph of Array.from(token)) {
          const gSeg = measureRichSegment(ctx, glyph, part.runStyle, fallback, scale, part.color, defaultFont);
          if (current.length > 0 && currentWidth + gSeg.width > maxWidth) {
            flushLine();
          }
          current.push(gSeg);
          currentWidth += gSeg.width;
        }
      }
    }
    lines.push(finalizeRichLine(ctx, trimEndRichSegments(current), baseNormalSize));
  }

  return lines.length > 0 ? lines : [finalizeRichLine(ctx, [], baseNormalSize)];
}

function paintRichLine(
  ctx: CanvasRenderingContext2D,
  line: MeasuredRichLine,
  startX: number,
  lineTop: number,
  bottomLimit: number,
): void {
  const span = line.maxAscent + line.maxDescent;
  const alphabeticY = lineTop + (line.height - span) / 2 + line.maxAscent;
  let cursorX = startX;
  ctx.textAlign = 'left';
  ctx.textBaseline = 'alphabetic';

  for (const seg of line.segments) {
    const segY = alphabeticY + seg.font.shift;
    ctx.font = seg.font.css;
    ctx.fillStyle = seg.color;
    ctx.fillText(seg.text, cursorX, segY);

    if (seg.style?.underline || seg.style?.strikethrough) {
      const thickness = Math.max(1, seg.font.size / 15);
      if (seg.style.strikethrough) {
        ctx.fillRect(cursorX, segY - seg.font.size * 0.3, seg.width, thickness);
      }
      if (seg.style.underline) {
        const stroke = Math.max(1, Math.round(thickness));
        const double = seg.style.doubleUnderline || seg.style.underlineKind === 'doubleAccounting';
        const metrics = ctx.measureText(seg.text);
        const descent = Math.max(seg.font.size * 0.14, metrics.actualBoundingBoxDescent + stroke);
        const firstY = Math.round(segY + descent + (seg.style.underlineKind ? seg.font.size * 0.14 : 0));
        if (double) {
          const step = Math.max(2, stroke * 2);
          const lowerY = Math.min(Math.floor(bottomLimit - stroke), firstY + step);
          const upperY = lowerY - step;
          ctx.fillRect(cursorX, upperY, seg.width, stroke);
          ctx.fillRect(cursorX, lowerY, seg.width, stroke);
        } else {
          const underlineY = Math.min(Math.floor(bottomLimit - stroke), firstY);
          ctx.fillRect(cursorX, underlineY, seg.width, stroke);
        }
      }
    }
    cursorX += seg.width;
  }
}

function drawRichAlignedText(
  ctx: CanvasRenderingContext2D,
  text: string,
  style: CellStyle | undefined,
  fallback: string,
  scale: number,
  box: TextBox,
  valueKind: string,
  richText: RichTextDrawOptions,
  defaultFont?: DefaultCellFont,
): void {
  const align = style?.alignment ?? (valueKind === 'number' || style?.readingOrder === 'rtl' ? 'right' :
    valueKind === 'boolean' || valueKind === 'error' ? 'center' : 'left');
  const vertical = style?.verticalAlignment ?? 'bottom';
  const normal = cellFont(style, fallback, scale, defaultFont);
  const padding = 3 * scale;
  const indent = (style?.indent ?? 0) * normal.size * 1.5;
  const left = box.x + padding + (style?.alignment === 'left' || align === 'distributed' ? indent : 0);
  const right = box.x + box.width - padding - (style?.alignment === 'right' || align === 'distributed' ? indent : 0);
  const top = box.y + padding;
  const bottom = box.y + box.height - padding;
  const width = right - left;
  const height = bottom - top;
  if (width <= 0 || height <= 0) return;

  const stacked = style?.textRotation === 255;
  const angle = stacked ? 0 : -(style?.textRotation ?? 0) * Math.PI / 180;
  const wrap = !stacked && !angle && (style?.wrap || align === 'justify' || align === 'distributed' ||
    vertical === 'justify' || vertical === 'distributed');
  const horizontal = align === 'right' ? 'right' :
    ['center', 'centerContinuous', 'distributed'].includes(align) ? 'center' : 'left';
  const dir: CanvasDirection = style?.readingOrder === 'rtl' ? 'rtl' : style?.readingOrder === 'ltr' ? 'ltr' :
    /^\s*[\u0590-\u08ff]/u.test(text) ? 'rtl' : 'ltr';

  ctx.save();
  ctx.textBaseline = 'alphabetic';
  if (dir !== ctx.direction) ctx.direction = dir;

  let lines = layoutRichLines(
    ctx,
    richText.runs,
    style,
    fallback,
    scale,
    width,
    wrap,
    stacked,
    richText.defaultColor,
    richText.forcedColors,
    defaultFont,
  );

  const needsShrink = !stacked && !wrap && !!style?.shrinkToFit && align !== 'fill';
  const cos = angle ? Math.abs(Math.cos(angle)) : 1;
  const sin = angle ? Math.abs(Math.sin(angle)) : 0;
  const maxLineWidth = lines.reduce((m, l) => Math.max(m, l.width), 0);
  const totalHeight = lines.reduce((sum, l) => sum + l.height, 0);
  const projectedWidth = angle ? maxLineWidth * cos + totalHeight * sin : maxLineWidth;
  if (needsShrink && projectedWidth > width && projectedWidth > 0) {
    const shrunkScale = scale * (width / projectedWidth);
    lines = layoutRichLines(
      ctx,
      richText.runs,
      style,
      fallback,
      shrunkScale,
      width,
      false,
      false,
      richText.defaultColor,
      richText.forcedColors,
      defaultFont,
    );
  }

  const finalHeight = lines.reduce((sum, l) => sum + l.height, 0);
  const finalMaxWidth = lines.reduce((m, l) => Math.max(m, l.width), 0);
  const verticalOrigin = (size: number) => {
    if (size > height && vertical !== 'top' && vertical !== 'justify') {
      return box.y + (box.height - size) / 2;
    }
    const extra = Math.max(0, height - size);
    return top + (vertical === 'top' || vertical === 'justify' ? 0 :
      vertical === 'center' || vertical === 'distributed' ? extra / 2 : extra);
  };

  if (angle) {
    const rotatedWidth = finalMaxWidth * cos + finalHeight * sin;
    const rotatedHeight = finalMaxWidth * sin + finalHeight * cos;
    const anchorX = horizontal === 'right' ? right : horizontal === 'center' ? left + width / 2 : left;
    const centerX = horizontal === 'right' ? anchorX - rotatedWidth / 2 : horizontal === 'left' ? anchorX + rotatedWidth / 2 : anchorX;
    ctx.translate(centerX, verticalOrigin(rotatedHeight) + rotatedHeight / 2);
    ctx.rotate(angle);
    let yOffset = -finalHeight / 2;
    for (const line of lines) {
      paintRichLine(ctx, line, -line.width / 2, yOffset, finalHeight / 2 + line.height);
      yOffset += line.height;
    }
    ctx.restore();
    return;
  }

  const extra = Math.max(0, height - finalHeight);
  const gap = vertical === 'distributed' ? extra / lines.length :
    vertical === 'justify' && lines.length > 1 ? extra / (lines.length - 1) : 0;
  let lineTop = vertical === 'distributed' ? top + gap / 2 : verticalOrigin(finalHeight);

  for (const line of lines) {
    const startX =
      stacked
        ? (horizontal === 'right' ? right - line.width : horizontal === 'center' ? left + (width - line.width) / 2 : left)
        : horizontal === 'right'
          ? right - line.width
          : horizontal === 'center'
            ? left + (width - line.width) / 2
            : left;
    paintRichLine(ctx, line, startX, lineTop, box.y + box.height - 1);
    lineTop += line.height + gap;
  }
  ctx.restore();
}

/**
 * Measures rich-text width and wrapped height in CSS pixels at 100% zoom for AutoFit.
 */
export function measureRichTextDimensions(
  ctx: CanvasRenderingContext2D,
  runs: readonly CellTextRun[],
  baseStyle: CellStyle | undefined,
  fallback: string,
  maxWidth: number,
  wrap: boolean,
): { readonly maxLineWidth: number; readonly totalHeight: number } {
  ctx.save();
  ctx.textBaseline = 'alphabetic';
  const lines = layoutRichLines(ctx, runs, baseStyle, fallback, 1, maxWidth, wrap, false, '#ffffff', false);
  ctx.restore();
  return {
    maxLineWidth: lines.reduce((max, line) => Math.max(max, line.width), 0),
    totalHeight: lines.reduce((sum, line) => sum + line.height, 0),
  };
}

function wrapText(text: string, width: number, measure: (line: string) => number): string[] {
  const lines: string[] = [];
  let line = '';
  for (const word of text.split(/(\s+)/u)) {
    if (measure(line + word) <= width) { line += word; continue; }
    if (line.trimEnd()) lines.push(line.trimEnd());
    line = '';
    if (word.trim() === '') continue;
    if (measure(word) <= width) { line = word; continue; }
    for (const glyph of word) {
      if (line && measure(line + glyph) > width) { lines.push(line); line = ''; }
      line += glyph;
    }
  }
  lines.push(line.trimEnd());
  return lines;
}

function patternInk(pattern: string, x: number, y: number): boolean {
  const width = pattern.startsWith('dark') ? 2 : 1;
  const vertical = x % 4 < width;
  const horizontal = y % 4 < width;
  const down = (x - y + 8) % 4 < width;
  const up = (x + y) % 4 < width;
  switch (pattern) {
    case 'darkGray': return (x + y) % 4 !== 0;
    case 'mediumGray': return (x + y) % 2 === 0;
    case 'lightGray': return x % 2 === 0 && y % 2 === 0;
    case 'gray125': return x % 4 === 0 && y % 2 === 0;
    case 'gray0625': return x % 4 === 0 && y % 4 === 0;
    case 'darkHorizontal': case 'lightHorizontal': return horizontal;
    case 'darkVertical': case 'lightVertical': return vertical;
    case 'darkDown': case 'lightDown': return down;
    case 'darkUp': case 'lightUp': return up;
    case 'darkGrid': case 'lightGrid': return vertical || horizontal;
    case 'darkTrellis': case 'lightTrellis': return down || up;
    default: return false;
  }
}

export function cellFillCssBackground(
  fillRgb: string | undefined,
  fillDetails: CellFill | undefined,
): {
  readonly backgroundColor?: string;
  readonly backgroundImage?: string;
  readonly backgroundRepeat?: string;
  readonly backgroundSize?: string;
} {
  if (!fillDetails) return {};
  const paper = (fillRgb ?? 'FFFFFF').replace(/^#/u, '');
  const shading = fillDetails.shading;
  if (shading) {
    const end = (fillDetails.gradientRgb ?? '5B9BD5').replace(/^#/u, '');
    const variant = fillDetails.variant ?? 0;
    if (shading === 'center' || shading === 'corner') {
      const reversed = shading === 'center' && variant % 2 === 1;
      const start = reversed ? end : paper;
      const finish = reversed ? paper : end;
      const at = shading === 'center'
        ? 'center'
        : `${variant % 2 ? 'right' : 'left'} ${variant >= 2 ? 'bottom' : 'top'}`;
      return {
        backgroundColor: `#${paper}`,
        backgroundImage: `radial-gradient(circle at ${at}, #${start}, #${finish})`,
      };
    }
    const angle = shading === 'horizontal' ? '180deg'
      : shading === 'vertical' ? '90deg'
      : shading === 'diagonalDown' ? '135deg'
      : '45deg';
    const [first, second] = variant % 2 ? [end, paper] : [paper, end];
    const stops = variant >= 2
      ? `#${first} 0%, #${second} 50%, #${first} 100%`
      : `#${first} 0%, #${second} 100%`;
    return {
      backgroundColor: `#${paper}`,
      backgroundImage: `linear-gradient(${angle}, ${stops})`,
    };
  }
  if (fillDetails.pattern === 'none') return {};
  const ink = (fillDetails.patternRgb ?? '000000').replace(/^#/u, '');
  let d = '';
  for (let row = 0; row < 8; row++) {
    for (let col = 0; col < 8; col++) {
      if (patternInk(fillDetails.pattern, col, row)) {
        d += `M${col} ${row}h1v1h-1z`;
      }
    }
  }
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8" shape-rendering="crispEdges">` +
    `<rect width="8" height="8" fill="#${paper}"/>` +
    (d ? `<path d="${d}" fill="#${ink}"/>` : '') +
    `</svg>`;
  return {
    backgroundColor: `#${paper}`,
    backgroundImage: `url("data:image/svg+xml,${encodeURIComponent(svg)}")`,
    backgroundRepeat: 'repeat',
    backgroundSize: '8px 8px',
  };
}

const patterns = new WeakMap<CanvasRenderingContext2D, Map<string, CanvasPattern>>();
function canvasPattern(context: CanvasRenderingContext2D, name: string, ink: string, paper: string) {
  let cache = patterns.get(context);
  if (!cache) patterns.set(context, cache = new Map());
  const key = name + ink + paper;
  const saved = cache.get(key);
  if (saved) return saved;
  const tile = context.canvas.ownerDocument.createElement('canvas');
  tile.width = tile.height = 8;
  const pixels = tile.getContext('2d')!;
  pixels.fillStyle = '#' + paper;
  pixels.fillRect(0, 0, 8, 8);
  pixels.fillStyle = '#' + ink;
  for (let row = 0; row < 8; row++) {
    for (let column = 0; column < 8; column++) {
      if (patternInk(name, column, row)) pixels.fillRect(column, row, 1, 1);
    }
  }
  const pattern = context.createPattern(tile, 'repeat')!;
  if (cache.size >= 128) cache.delete(cache.keys().next().value!);
  cache.set(key, pattern);
  return pattern;
}

function pathGradient(context: CanvasRenderingContext2D, x: number, y: number, width: number, height: number,
  center: boolean, variant: number, first: string, second: string) {
  const channels = (rgb: string) => [0, 2, 4].map(index => Number.parseInt(rgb.slice(index, index + 2), 16));
  const reversed = center && variant % 2 === 1;
  const start = channels(reversed ? second : first), end = channels(reversed ? first : second);
  for (let step = 64; step > 0; step--) {
    const t = step / 64, w = width * t, h = height * t;
    const left = x + (center ? (width - w) / 2 : variant % 2 ? width - w : 0);
    const top = y + (center ? (height - h) / 2 : variant >= 2 ? height - h : 0);
    context.fillStyle = 'rgb(' + start.map((value, index) => Math.round(value + (end[index]! - value) * t)).join(',') + ')';
    context.fillRect(left, top, w, h);
  }
}

export function drawCellFill(context: CanvasRenderingContext2D, style: CellStyle | undefined, x: number, y: number,
  width: number, height: number, scale = 1, fallback?: string) {
  const fill = style?.fillDetails;
  const paper = style?.fillRgb ?? 'FFFFFF';
  const shading = fill?.shading;
  if (shading) {
    const variant = fill?.variant ?? 0;
    const end = fill?.gradientRgb ?? '5B9BD5';
    if (shading === 'center' || shading === 'corner') {
      pathGradient(context, x, y, width, height, shading === 'center', variant, paper, end);
      return;
    }
    const dx = shading === 'horizontal' ? 0 : 1;
    const dy = shading === 'diagonalUp' ? -1 : shading === 'vertical' ? 0 : 1;
    const radius = (width * dx + height * Math.abs(dy)) / (2 * (dx * dx + dy * dy));
    const cx = x + width / 2, cy = y + height / 2;
    const gradient = context.createLinearGradient(cx - dx * radius, cy - dy * radius, cx + dx * radius, cy + dy * radius);
    const [first, second] = variant % 2 ? [end, paper] : [paper, end];
    gradient.addColorStop(0, '#' + first);
    if (variant >= 2) gradient.addColorStop(.5, '#' + second);
    gradient.addColorStop(1, '#' + (variant >= 2 ? first : second));
    context.fillStyle = gradient;
  } else if (fill && fill.pattern !== 'none') {
    const pattern = canvasPattern(context, fill.pattern, fill.patternRgb ?? '000000', paper);
    pattern.setTransform(new DOMMatrix([scale, 0, 0, scale, x, y]));
    context.fillStyle = pattern;
  } else {
    if (!style?.fillRgb && !fallback) return;
    context.fillStyle = style?.fillRgb ? '#' + style.fillRgb : fallback!;
  }
  context.fillRect(x, y, width, height);
}

export function usesLightPaper(style?: CellStyle): boolean {
  const effect = style?.fillDetails;
  const paper = style?.fillRgb ?? (effect && (effect.shading || effect.pattern !== 'none') ? 'FFFFFF' : '');
  if (!paper) return false;
  const rgb = Number.parseInt(paper, 16);
  const red = (rgb >> 16) & 255;
  const green = (rgb >> 8) & 255;
  const blue = rgb & 255;
  return red * .2126 + green * .7152 + blue * .0722 > 170;
}

export function applyConditionalFormatStyle(
  baseStyle: CellStyle | undefined,
  cf: EvaluatedCellConditionalFormat | undefined,
): CellStyle | undefined {
  if (!cf || (!cf.dxf && cf.colorScaleFillRgb === undefined)) return baseStyle;
  let result: CellStyle | undefined = baseStyle;
  if (cf.dxf) {
    const { borderDetails: dxfBorders, ...dxfRest } = cf.dxf;
    const mergedBorders = dxfBorders
      ? { ...(baseStyle?.borderDetails ?? {}), ...dxfBorders }
      : baseStyle?.borderDetails;
    const hasDxfFill = cf.dxf.fillRgb !== undefined || cf.dxf.fillDetails !== undefined;
    const baseWithoutFill = hasDxfFill && baseStyle
      ? (({ fillRgb: _fr, fillDetails: _fd, ...rest }) => rest)(baseStyle)
      : baseStyle;
    result = {
      ...(baseWithoutFill ?? {}),
      ...dxfRest,
      ...(mergedBorders ? { borderDetails: mergedBorders } : {}),
    };
  }
  if (cf.colorScaleFillRgb !== undefined) {
    const { fillDetails: _fd, ...withoutDetails } = result ?? {};
    result = {
      ...withoutDetails,
      fillRgb: cf.colorScaleFillRgb,
    };
  }
  return result;
}
