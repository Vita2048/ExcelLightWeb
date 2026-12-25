import type { DrawingTextRun, DrawingTextStyle } from '../../core/drawing';

export interface TextWarpEnvelope {
  /** Normalized top Y in [0, 1] */
  readonly top: number;
  /** Normalized bottom Y in [0, 1] (always strictly > top) */
  readonly bottom: number;
}

export interface TextWarpHorizontalEnvelope {
  /** Normalized left X in [0, 1] */
  readonly left: number;
  /** Normalized right X in [0, 1] (always strictly > left) */
  readonly right: number;
}

function clamp01(v: number): number {
  return v < 0 ? 0 : v > 1 ? 1 : v;
}

function finalizeEnvelope(topRaw: number, bottomRaw: number): TextWarpEnvelope {
  const top = clamp01(topRaw);
  const bottom = Math.max(top + 0.04, clamp01(bottomRaw));
  return { top: Math.min(top, bottom - 0.04), bottom };
}

/**
 * Evaluates the normalized top and bottom Y envelope curves at horizontal position t in [0, 1]
 * for any of the 36 Excel WordArt Warp presets. Pure math — unit-testable without DOM.
 */
export function evaluateTextWarpEnvelope(presetId: string, tRaw: number): TextWarpEnvelope {
  const t = clamp01(tRaw);
  const u = t * 2 - 1; // [-1, 1]
  const arc = Math.sin(t * Math.PI); // 0 -> 1 -> 0
  const wave = Math.sin(t * Math.PI * 2); // 0 -> 1 -> 0 -> -1 -> 0
  const dwave = Math.sin(t * Math.PI * 4);
  const tri = 1 - Math.abs(u); // 0 -> 1 -> 0

  switch (presetId) {
    case 'square':
      return finalizeEnvelope(0.06, 0.94);

    case 'fade-right':
      return finalizeEnvelope(0.06 + t * 0.24, 0.94 - t * 0.24);
    case 'fade-left':
      return finalizeEnvelope(0.3 - t * 0.24, 0.7 + t * 0.24);
    case 'fade-up':
    case 'fade-down':
      return finalizeEnvelope(0.08, 0.92);

    case 'slant-up':
      return finalizeEnvelope(0.34 - t * 0.28, 0.94 - t * 0.28);
    case 'slant-down':
      return finalizeEnvelope(0.06 + t * 0.28, 0.66 + t * 0.28);

    case 'cascade-up':
      return finalizeEnvelope(0.38 - t * 0.3, 0.94 - t * 0.14);
    case 'cascade-down':
      return finalizeEnvelope(0.08 + t * 0.3, 0.8 + t * 0.14);

    case 'arch-up-pour':
      return finalizeEnvelope(0.56 - arc * 0.5, 0.94 - arc * 0.36);
    case 'arch-down-pour':
      return finalizeEnvelope(0.06 + arc * 0.36, 0.44 + arc * 0.5);

    case 'circle-pour':
      return finalizeEnvelope(0.5 - Math.sqrt(Math.max(0.02, 1 - u * u)) * 0.44, 0.5 + Math.sqrt(Math.max(0.02, 1 - u * u)) * 0.44);
    case 'button-pour':
      return finalizeEnvelope(0.3 - arc * 0.22, 0.7 + arc * 0.22);

    case 'curve-up':
      return finalizeEnvelope(
        0.38 - 0.34 * Math.sin(t * Math.PI),
        0.96 - 0.34 * Math.sin((1 - t) * Math.PI * 0.62),
      );
    case 'curve-down':
      return finalizeEnvelope(
        0.04 + 0.34 * Math.sin(t * Math.PI * 0.62),
        0.62 + 0.34 * Math.sin(t * Math.PI),
      );

    case 'can-up':
      return finalizeEnvelope(0.28 - arc * 0.22, 0.92 - arc * 0.22);
    case 'can-down':
      return finalizeEnvelope(0.08 + arc * 0.22, 0.72 + arc * 0.22);

    case 'wave-1':
      return finalizeEnvelope(0.18 - wave * 0.14, 0.82 - wave * 0.14);
    case 'wave-2':
      return finalizeEnvelope(0.18 + wave * 0.14, 0.82 + wave * 0.14);
    case 'double-wave-1':
      return finalizeEnvelope(0.18 - dwave * 0.12, 0.82 - dwave * 0.12);
    case 'double-wave-2':
      return finalizeEnvelope(0.18 + dwave * 0.12, 0.82 + dwave * 0.12);

    case 'inflate':
      return finalizeEnvelope(0.28 - arc * 0.24, 0.72 + arc * 0.24);
    case 'deflate':
      return finalizeEnvelope(0.06 + arc * 0.22, 0.94 - arc * 0.22);

    case 'inflate-bottom':
      return finalizeEnvelope(0.1, 0.64 + arc * 0.3);
    case 'deflate-bottom':
      return finalizeEnvelope(0.1, 0.94 - arc * 0.3);

    case 'inflate-top':
      return finalizeEnvelope(0.36 - arc * 0.3, 0.9);
    case 'deflate-top':
      return finalizeEnvelope(0.06 + arc * 0.3, 0.9);

    case 'deflate-inflate':
      return finalizeEnvelope(0.28 - arc * 0.22, 0.88 - arc * 0.14);
    case 'deflate-inflate-deflate':
      return finalizeEnvelope(0.18 + Math.cos(t * Math.PI * 2) * 0.12, 0.82 - Math.cos(t * Math.PI * 2) * 0.12);

    case 'triangle-up':
      return finalizeEnvelope(0.68 - tri * 0.62, 0.92);
    case 'triangle-down':
      return finalizeEnvelope(0.08, 0.32 + tri * 0.62);

    case 'chevron-up':
      return finalizeEnvelope(0.42 - tri * 0.36, 0.92 - tri * 0.36);
    case 'chevron-down':
      return finalizeEnvelope(0.08 + tri * 0.36, 0.58 + tri * 0.36);

    case 'ring-inside':
      return finalizeEnvelope(0.26 - arc * 0.2, 0.74 + arc * 0.2);
    case 'ring-outside':
      return finalizeEnvelope(0.1 + arc * 0.18, 0.9 - arc * 0.18);

    case 'stop': {
      const oct = Math.min(1, Math.min(t, 1 - t) * 4);
      const inset = (1 - oct) * 0.2;
      return finalizeEnvelope(0.06 + inset, 0.94 - inset);
    }

    default:
      return finalizeEnvelope(0.08, 0.92);
  }
}

/**
 * Evaluates horizontal perspective trapezoid envelope at vertical position s in [0, 1]
 * for presets whose left/right edges taper vertically.
 */
export function evaluateTextWarpHorizontal(presetId: string, sRaw: number): TextWarpHorizontalEnvelope | undefined {
  const s = clamp01(sRaw);
  switch (presetId) {
    case 'fade-up': {
      const inset = (1 - s) * 0.2;
      return { left: inset, right: 1 - inset };
    }
    case 'fade-down': {
      const inset = s * 0.2;
      return { left: inset, right: 1 - inset };
    }
    case 'ring-inside': {
      const inset = Math.sin(s * Math.PI) * 0.08;
      return { left: inset, right: 1 - inset };
    }
    case 'ring-outside': {
      const inset = (1 - Math.sin(s * Math.PI)) * 0.08;
      return { left: inset, right: 1 - inset };
    }
    default:
      return undefined;
  }
}

export interface RenderWarpedTextOptions {
  readonly width: number;
  readonly height: number;
  readonly presetId: string;
  readonly text: string;
  readonly textStyle?: DrawingTextStyle | undefined;
  readonly textRuns?: readonly DrawingTextRun[] | undefined;
  readonly scale?: number;
  readonly dpr?: number;
  readonly defaultFontFamily?: string;
  readonly defaultColor?: string;
  readonly blackAndWhite?: boolean;
}

interface StyledToken {
  readonly text: string;
  readonly font: string;
  readonly sizePx: number;
  readonly color: string;
  readonly underline: boolean;
  readonly width: number;
}

function layoutRichLines(
  ctx: CanvasRenderingContext2D,
  text: string,
  textStyle: DrawingTextStyle | undefined,
  textRuns: readonly DrawingTextRun[] | undefined,
  maxWidth: number,
  scale: number,
  defaultFontFamily: string,
  defaultColor: string,
  blackAndWhite: boolean,
): { readonly lines: StyledToken[][]; readonly lineHeights: number[]; readonly contentW: number; readonly contentH: number } {
  const sourceRuns: readonly DrawingTextRun[] = textRuns && textRuns.length > 0
    ? textRuns
    : [{ text, ...(textStyle ? { style: textStyle } : {}) }];

  const makeFont = (s?: DrawingTextStyle) => {
    const sizePt = s?.fontSize ?? textStyle?.fontSize ?? 11;
    const sizePx = Math.max(6, sizePt * (4 / 3) * scale);
    const weight = (s?.bold ?? textStyle?.bold) ? '700 ' : '';
    const italic = (s?.italic ?? textStyle?.italic) ? 'italic ' : '';
    const family = s?.fontFamily ?? textStyle?.fontFamily ?? defaultFontFamily;
    return { font: `${italic}${weight}${sizePx}px ${family}`, sizePx };
  };

  const lines: StyledToken[][] = [[]];
  for (const run of sourceRuns) {
    const s = run.style;
    const { font, sizePx } = makeFont(s);
    const rawColor = s?.colorRgb ?? textStyle?.colorRgb;
    const color = blackAndWhite
      ? '#000000'
      : rawColor
        ? (rawColor.startsWith('#') ? rawColor : `#${rawColor}`)
        : defaultColor;
    const underline = Boolean(s?.underline ?? textStyle?.underline);
    ctx.font = font;

    const segments = run.text.replace(/\r\n?/g, '\n').split('\n');
    for (let si = 0; si < segments.length; si++) {
      if (si > 0) lines.push([]);
      const seg = segments[si]!;
      if (!seg) continue;
      const tokens = seg.match(/\S+\s*|\s+/g) ?? [];
      for (const tok of tokens) {
        const current = lines[lines.length - 1]!;
        const currentW = current.reduce((sum, p) => sum + p.width, 0);
        const tokW = ctx.measureText(tok).width;
        if (current.length > 0 && currentW + tokW > maxWidth && tok.trim().length > 0) {
          lines.push([]);
        }
        const target = lines[lines.length - 1]!;
        const finalTok = target.length === 0 ? tok.replace(/^\s+/, '') : tok;
        if (!finalTok) continue;
        target.push({ text: finalTok, font, sizePx, color, underline, width: ctx.measureText(finalTok).width });
      }
    }
  }

  const baseLinePx = Math.max(8, (textStyle?.fontSize ?? 11) * (4 / 3) * scale * 1.25);
  const lineHeights = lines.map(line => Math.max(baseLinePx, ...line.map(p => p.sizePx * 1.25)));
  const contentW = Math.max(
    1,
    ...lines.map(line => line.reduce((sum, p) => sum + p.width, 0)),
  );
  const contentH = Math.max(1, lineHeights.reduce((sum, h) => sum + h, 0));
  return { lines, lineHeights, contentW, contentH };
}

/**
 * Renders rich text runs into targetCanvas distorted by the given Excel WordArt Warp envelope.
 */
export function renderWarpedTextToCanvas(
  targetCanvas: HTMLCanvasElement,
  options: RenderWarpedTextOptions,
): void {
  if (typeof document === 'undefined') return;
  const w = Math.max(1, Math.round(options.width));
  const h = Math.max(1, Math.round(options.height));
  const scale = options.scale ?? 1;
  const dpr = Math.max(1, Math.min(2, options.dpr ?? (typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1)));
  const defaultFontFamily = options.defaultFontFamily ?? 'Calibri, Segoe UI, sans-serif';
  const defaultColor = options.defaultColor ?? '#FFFFFF';
  const blackAndWhite = options.blackAndWhite ?? false;

  const pxW = Math.max(1, Math.round(w * dpr));
  const pxH = Math.max(1, Math.round(h * dpr));
  if (targetCanvas.width !== pxW) targetCanvas.width = pxW;
  if (targetCanvas.height !== pxH) targetCanvas.height = pxH;

  const dstCtx = targetCanvas.getContext('2d');
  if (!dstCtx) return;
  dstCtx.setTransform(1, 0, 0, 1, 0, 0);
  dstCtx.clearRect(0, 0, pxW, pxH);

  if (!options.text && (!options.textRuns || options.textRuns.length === 0)) return;

  // Render rich text onto an unwarped offscreen canvas at high DPI
  const srcCanvas = document.createElement('canvas');
  const srcCtx = srcCanvas.getContext('2d');
  if (!srcCtx) return;

  // Measure unwarped layout at base scale, then supersample vector glyphs before slicing to prevent blur.
  const baseLayout = layoutRichLines(
    srcCtx,
    options.text,
    options.textStyle,
    options.textRuns,
    Math.max(24, w * 0.94),
    scale,
    defaultFontFamily,
    defaultColor,
    blackAndWhite,
  );
  const superScale = Math.max(
    2,
    Math.min(
      4,
      Math.max(pxW / Math.max(1, baseLayout.contentW), pxH / Math.max(1, baseLayout.contentH)) * 1.5,
    ),
  );
  const layout = layoutRichLines(
    srcCtx,
    options.text,
    options.textStyle,
    options.textRuns,
    Math.max(24, w * 0.94) * superScale,
    scale * superScale,
    defaultFontFamily,
    defaultColor,
    blackAndWhite,
  );

  // Measure tight vertical ink bounds per line using actualBoundingBox metrics when available.
  const lineMetrics = layout.lines.map((line, i) => {
    const lh = layout.lineHeights[i]!;
    const maxSizePx = line.reduce((m, p) => Math.max(m, p.sizePx), 8);
    let maxAsc = 0;
    let maxDesc = 0;
    for (const tok of line) {
      srcCtx.font = tok.font;
      const m = srcCtx.measureText(tok.text);
      const asc = Number.isFinite(m.actualBoundingBoxAscent) && m.actualBoundingBoxAscent > 0
        ? m.actualBoundingBoxAscent
        : tok.sizePx * 0.78;
      const desc = Number.isFinite(m.actualBoundingBoxDescent) && m.actualBoundingBoxDescent >= 0
        ? m.actualBoundingBoxDescent
        : tok.sizePx * 0.2;
      if (asc > maxAsc) maxAsc = asc;
      if (desc > maxDesc) maxDesc = desc;
    }
    const ascent = maxAsc > 0 ? maxAsc : maxSizePx * 0.78;
    const descent = maxDesc > 0 ? maxDesc : maxSizePx * 0.2;
    return {
      ascent,
      descent,
      height: layout.lines.length === 1 ? Math.max(1, ascent + descent) : lh,
    };
  });

  const pad = Math.ceil(2 * superScale);
  const totalInkH = lineMetrics.reduce((sum, lm) => sum + lm.height, 0);
  const srcLogicalW = Math.max(1, Math.ceil(layout.contentW + pad * 2));
  const srcLogicalH = Math.max(1, Math.ceil(totalInkH + pad * 2));
  srcCanvas.width = srcLogicalW;
  srcCanvas.height = srcLogicalH;

  srcCtx.setTransform(1, 0, 0, 1, 0, 0);
  srcCtx.clearRect(0, 0, srcLogicalW, srcLogicalH);
  srcCtx.textAlign = 'left';
  srcCtx.textBaseline = 'alphabetic';

  const outlineRgb = !blackAndWhite && options.textStyle?.outlineColorRgb
    ? `#${options.textStyle.outlineColorRgb}`
    : undefined;

  let y = pad;
  for (let i = 0; i < layout.lines.length; i++) {
    const line = layout.lines[i]!;
    const lm = lineMetrics[i]!;
    const lineW = line.reduce((sum, p) => sum + p.width, 0);
    let x = pad + (layout.contentW - lineW) * 0.5;
    // Shared alphabetic baseline so mixed-size runs align cleanly along the warped curve.
    const baselineY = y + lm.ascent;
    for (const tok of line) {
      srcCtx.font = tok.font;
      if (outlineRgb) {
        srcCtx.strokeStyle = outlineRgb;
        srcCtx.lineWidth = Math.max(1, tok.sizePx * 0.08);
        srcCtx.lineJoin = 'round';
        srcCtx.strokeText(tok.text, x, baselineY);
      }
      srcCtx.fillStyle = tok.color;
      srcCtx.fillText(tok.text, x, baselineY);
      if (tok.underline) {
        srcCtx.fillRect(x, baselineY + Math.max(1, tok.sizePx * 0.1), tok.width, Math.max(1, tok.sizePx * 0.06));
      }
      x += tok.width;
    }
    y += lm.height;
  }

  // Optional horizontal perspective pass for trapezoid presets (fade-up, fade-down, ring-inside, ring-outside)
  const hasHoriz = evaluateTextWarpHorizontal(options.presetId, 0.5) !== undefined;
  if (hasHoriz) {
    const midCanvas = document.createElement('canvas');
    midCanvas.width = srcCanvas.width;
    midCanvas.height = srcCanvas.height;
    const midCtx = midCanvas.getContext('2d');
    if (midCtx) {
      const sh = srcCanvas.height;
      const sw = srcCanvas.width;
      const sliceH = Math.max(1, Math.round(dpr));
      for (let sy = 0; sy < sh; sy += sliceH) {
        const s = (sy + sliceH * 0.5) / sh;
        const hEnv = evaluateTextWarpHorizontal(options.presetId, s);
        if (!hEnv) continue;
        const dx = hEnv.left * sw;
        const dw = Math.max(1, (hEnv.right - hEnv.left) * sw);
        const curH = Math.min(sliceH, sh - sy);
        midCtx.drawImage(srcCanvas, 0, sy, sw, curH, dx, sy, dw, curH);
      }
      srcCtx.setTransform(1, 0, 0, 1, 0, 0);
      srcCtx.clearRect(0, 0, sw, sh);
      srcCtx.drawImage(midCanvas, 0, 0);
    }
  }

  // Vertical envelope slice remapping onto destination canvas
  const sw = srcCanvas.width;
  const sh = srcCanvas.height;
  const sliceW = 1;
  const dstSteps = Math.max(1, pxW);

  if (options.textStyle?.glow && options.textStyle.glow.size > 0 && !blackAndWhite) {
    dstCtx.shadowColor = `#${options.textStyle.glow.colorRgb}`;
    dstCtx.shadowBlur = Math.max(2, options.textStyle.glow.size * 0.65 * scale * dpr);
  } else if (options.textStyle?.shadow === 'drop' && !blackAndWhite) {
    dstCtx.shadowColor = 'rgba(0,0,0,0.45)';
    dstCtx.shadowBlur = 3 * dpr;
    dstCtx.shadowOffsetX = 1.5 * dpr;
    dstCtx.shadowOffsetY = 2 * dpr;
  }

  dstCtx.imageSmoothingEnabled = true;
  dstCtx.imageSmoothingQuality = 'high';

  for (let dx = 0; dx < dstSteps; dx += sliceW) {
    const t = (dx + 0.5) / dstSteps;
    const env = evaluateTextWarpEnvelope(options.presetId, t);
    const sx = (dx / dstSteps) * sw;
    const srcSliceW = Math.min(sw - sx, Math.max(0.5, sw / dstSteps));
    const dy = env.top * pxH;
    const dh = Math.max(1, (env.bottom - env.top) * pxH);
    dstCtx.drawImage(srcCanvas, sx, 0, srcSliceW, sh, dx, dy, sliceW, dh);
  }
}
