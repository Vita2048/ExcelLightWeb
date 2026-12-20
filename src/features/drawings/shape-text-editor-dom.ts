import type { CSSProperties } from 'react';
import type { DrawingTextRun, DrawingTextStyle } from '../../core/drawing';
import { resolvedTextRuns } from '../../core/shape-text-runs';
import { buildTextEffectStyles } from './text-effects';

export function buildTextRunSpanStyle(style: DrawingTextStyle | undefined, scale: number): CSSProperties {
  if (!style) return {};
  const fx = buildTextEffectStyles(style, scale);
  return {
    ...(style.fontFamily !== undefined && { fontFamily: style.fontFamily }),
    ...(style.fontSize !== undefined && { fontSize: `${style.fontSize * scale}pt` }),
    ...(style.bold !== undefined && { fontWeight: style.bold ? 700 : 400 }),
    ...(style.italic !== undefined && { fontStyle: style.italic ? 'italic' : 'normal' }),
    ...(style.underline !== undefined && { textDecoration: style.underline ? 'underline' : 'none' }),
    ...(style.colorRgb !== undefined && { color: `#${style.colorRgb}` }),
    ...(style.outlineColorRgb !== undefined && {
      WebkitTextStroke: `${Math.max(0.75, scale)}px #${style.outlineColorRgb}`,
    }),
    ...fx.style,
  };
}

export function renderRunsIntoEditorDom(
  root: HTMLElement,
  text: string,
  runs: readonly DrawingTextRun[] | undefined,
  scale: number,
): void {
  root.textContent = '';
  if (!text) return;
  const resolved = resolvedTextRuns(text, runs);
  for (const run of resolved) {
    const span = document.createElement('span');
    span.dataset.textRun = 'true';
    span.textContent = run.text;
    const css = buildTextRunSpanStyle(run.style, scale);
    Object.assign(span.style, css);
    root.appendChild(span);
  }
}
