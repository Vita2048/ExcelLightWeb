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

function collectLinearSegments(root: HTMLElement): readonly (
  | { readonly kind: 'text'; readonly node: Text; readonly length: number }
  | { readonly kind: 'br'; readonly node: HTMLElement; readonly length: number }
)[] {
  const out: (
    | { readonly kind: 'text'; readonly node: Text; readonly length: number }
    | { readonly kind: 'br'; readonly node: HTMLElement; readonly length: number }
  )[] = [];
  const walk = (node: Node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const textNode = node as Text;
      const len = textNode.nodeValue?.length ?? 0;
      out.push({ kind: 'text', node: textNode, length: len });
      return;
    }
    if (node.nodeType === Node.ELEMENT_NODE) {
      const el = node as HTMLElement;
      if (el.tagName === 'BR') {
        out.push({ kind: 'br', node: el, length: 1 });
        return;
      }
      if ((el.tagName === 'DIV' || el.tagName === 'P') && el !== root && out.length > 0) {
        const last = out[out.length - 1];
        if (last && !(last.kind === 'text' && last.node.nodeValue?.endsWith('\n')) && last.kind !== 'br') {
          out.push({ kind: 'br', node: el, length: 0 });
        }
      }
      for (let i = 0; i < el.childNodes.length; i++) {
        walk(el.childNodes[i]!);
      }
    }
  };
  walk(root);
  return out;
}

export function readEditorPlainText(root: HTMLElement): string {
  const segs = collectLinearSegments(root);
  let text = '';
  for (let i = 0; i < segs.length; i++) {
    const seg = segs[i]!;
    if (seg.kind === 'text') {
      text += seg.node.nodeValue ?? '';
    } else if (seg.kind === 'br') {
      // Ignore a trailing browser placeholder <br> inside an empty/block container
      const isTrailingBr = i === segs.length - 1 && seg.node.tagName === 'BR';
      if (!isTrailingBr) text += '\n';
    }
  }
  return text;
}

export function readEditorSelectionOffsets(root: HTMLElement): { readonly start: number; readonly end: number } {
  const selection = window.getSelection();
  if (!selection || selection.rangeCount === 0) return { start: 0, end: 0 };
  const range = selection.getRangeAt(0);
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) {
    return { start: 0, end: 0 };
  }

  const measureOffset = (container: Node, offset: number): number => {
    const preRange = document.createRange();
    preRange.selectNodeContents(root);
    try {
      preRange.setEnd(container, offset);
    } catch {
      return 0;
    }
    const fragment = preRange.cloneContents();
    const tmp = document.createElement('div');
    tmp.appendChild(fragment);
    return readEditorPlainText(tmp).length;
  };

  const a = measureOffset(range.startContainer, range.startOffset);
  const b = range.collapsed ? a : measureOffset(range.endContainer, range.endOffset);
  return { start: Math.min(a, b), end: Math.max(a, b) };
}

export function restoreEditorSelectionOffsets(root: HTMLElement, start: number, end: number): void {
  const selection = window.getSelection();
  if (!selection) return;
  const totalLen = readEditorPlainText(root).length;
  const targetStart = Math.max(0, Math.min(totalLen, start));
  const targetEnd = Math.max(targetStart, Math.min(totalLen, end));

  const locate = (target: number): { readonly node: Node; readonly offset: number } => {
    let pos = 0;
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let lastText: Text | null = null;
    let current = walker.nextNode() as Text | null;
    while (current) {
      lastText = current;
      const len = current.nodeValue?.length ?? 0;
      if (pos + len >= target) {
        return { node: current, offset: Math.max(0, target - pos) };
      }
      pos += len;
      current = walker.nextNode() as Text | null;
    }
    if (lastText) {
      return { node: lastText, offset: lastText.nodeValue?.length ?? 0 };
    }
    return { node: root, offset: 0 };
  };

  const startPos = locate(targetStart);
  const endPos = targetEnd === targetStart ? startPos : locate(targetEnd);
  const range = document.createRange();
  range.setStart(startPos.node, startPos.offset);
  range.setEnd(endPos.node, endPos.offset);
  selection.removeAllRanges();
  selection.addRange(range);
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
