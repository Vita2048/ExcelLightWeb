import type { CSSProperties } from 'react';
import { resolveRunCellStyle, resolvedCellTextRuns, type CellTextRun } from '../../core/rich-text';
import type { CellStyle } from '../../core/workbook';

export function cellRunCss(style: CellStyle | undefined): CSSProperties {
  if (!style) return {};
  const decorations: string[] = [];
  if (style.underline) decorations.push('underline');
  if (style.strikethrough) decorations.push('line-through');
  const scriptSize = style.script ? (style.fontSize ?? 11) * 0.65 : undefined;
  return {
    ...(style.fontFamily !== undefined && { fontFamily: style.fontFamily }),
    ...((scriptSize ?? style.fontSize) !== undefined && { fontSize: `${scriptSize ?? style.fontSize}pt` }),
    fontWeight: style.bold ? 700 : 400,
    fontStyle: style.italic ? 'italic' : 'normal',
    ...(decorations.length > 0 && {
      textDecorationLine: decorations.join(' '),
      ...(style.doubleUnderline && { textDecorationStyle: 'double' as const }),
      ...(style.underlineKind === 'singleAccounting' || style.underlineKind === 'doubleAccounting'
        ? { textUnderlineOffset: '0.35em' }
        : {}),
    }),
    ...(style.textRgb !== undefined && { color: `#${style.textRgb}` }),
    ...(style.script === 'superscript' && { verticalAlign: 'super' }),
    ...(style.script === 'subscript' && { verticalAlign: 'sub' }),
  };
}

export function renderCellRuns(
  root: HTMLElement,
  text: string,
  runs: readonly CellTextRun[] | undefined,
  baseStyle: CellStyle | undefined,
): void {
  root.replaceChildren();
  if (!text) return;
  for (const run of resolvedCellTextRuns(text, runs)) {
    const span = document.createElement('span');
    span.dataset.textRun = 'true';
    span.textContent = run.text;
    Object.assign(span.style, cellRunCss(resolveRunCellStyle(baseStyle, run.style)));
    root.appendChild(span);
  }
}

export function leavesCellEditor(related: EventTarget | null): boolean {
  if (!(related instanceof HTMLElement)) return true;
  if (related.dataset.cellEditor) return false;
  return !related.closest(
    '.ribbon, .ribbon-flyout, .ribbon-palette, dialog, [popover], .cell-text-mini-toolbar, .cell-text-mini-popover, .shape-mini-toolbar, .shape-mini-color-popover',
  );
}
