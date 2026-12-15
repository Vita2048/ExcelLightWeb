import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import type { DrawingTextHorizontalAlign, DrawingTextStyle, DrawingTextVerticalAlign } from '../../core/drawing';
import type { DrawingTextStylePatch } from '../../application/drawing-commands';
import { fontFamilies, fontSizes } from '../../core/formats/appearance';

const miniPaletteColors: readonly string[] = [
  'FFFFFF', '000000', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47',
  'FF0000', 'C00000', '0070C0', '00B050', '7030A0', 'FFFF00',
];

export function ShapeTextMiniToolbar({
  anchorElement,
  textStyle,
  isTextBox,
  onUpdateTextStyle,
  onStepFontSize,
  onReturnEditorFocus,
  onToolbarBlur,
}: {
  readonly anchorElement: HTMLElement | null;
  readonly textStyle: DrawingTextStyle | undefined;
  readonly isTextBox: boolean;
  readonly onUpdateTextStyle: (patch: DrawingTextStylePatch) => void;
  readonly onStepFontSize?: ((direction: 1 | -1) => void) | undefined;
  readonly onReturnEditorFocus: () => void;
  readonly onToolbarBlur: (relatedTarget: EventTarget | null) => void;
}) {
  const toolbarRef = useRef<HTMLDivElement>(null);
  const [colorMenuOpen, setColorMenuOpen] = useState(false);

  const family = textStyle?.fontFamily ?? 'Calibri';
  const size = textStyle?.fontSize ?? 11;
  const bold = textStyle?.bold === true;
  const italic = textStyle?.italic === true;
  const underline = textStyle?.underline === true;
  const align: DrawingTextHorizontalAlign = textStyle?.align ?? (isTextBox ? 'left' : 'center');
  const verticalAlign: DrawingTextVerticalAlign = textStyle?.verticalAlign ?? (isTextBox ? 'top' : 'middle');
  const colorRgb = textStyle?.colorRgb ?? 'FFFFFF';

  useLayoutEffect(() => {
    const toolbar = toolbarRef.current;
    if (!toolbar || !anchorElement) return;
    const position = () => {
      const anchorRect = anchorElement.getBoundingClientRect();
      const boxRect = toolbar.getBoundingClientRect();
      const margin = 8;
      const top = anchorRect.top - boxRect.height - 10 >= margin
        ? anchorRect.top - boxRect.height - 10
        : Math.min(window.innerHeight - boxRect.height - margin, anchorRect.bottom + 10);
      const left = Math.max(
        margin,
        Math.min(anchorRect.left, window.innerWidth - boxRect.width - margin),
      );
      toolbar.style.top = `${Math.round(top)}px`;
      toolbar.style.left = `${Math.round(left)}px`;
    };
    position();
    window.addEventListener('resize', position);
    return () => window.removeEventListener('resize', position);
  }, [anchorElement, colorMenuOpen]);

  useEffect(() => {
    if (!colorMenuOpen) return;
    const dismiss = (event: PointerEvent) => {
      const target = event.target as HTMLElement | null;
      if (!target?.closest('.shape-mini-toolbar, .shape-mini-color-popover')) {
        setColorMenuOpen(false);
      }
    };
    window.addEventListener('pointerdown', dismiss, true);
    return () => window.removeEventListener('pointerdown', dismiss, true);
  }, [colorMenuOpen]);

  function stepFontSize(direction: 1 | -1) {
    if (onStepFontSize) {
      onStepFontSize(direction);
    } else {
      const next = direction > 0
        ? fontSizes.find(v => v > size) ?? 72
        : [...fontSizes].reverse().find(v => v < size) ?? 6;
      onUpdateTextStyle({ fontSize: next });
    }
    onReturnEditorFocus();
  }

  function nextVerticalAlign(current: DrawingTextVerticalAlign): DrawingTextVerticalAlign {
    return current === 'top' ? 'middle' : current === 'middle' ? 'bottom' : 'top';
  }

  const familyOptions = (fontFamilies as readonly string[]).includes(family)
    ? fontFamilies
    : [family, ...fontFamilies];
  const sizeOptions = (fontSizes as readonly number[]).includes(size)
    ? fontSizes
    : [...fontSizes, size].sort((a, b) => a - b);

  return createPortal(
    <div
      ref={toolbarRef}
      role="toolbar"
      aria-label="Shape text formatting"
      className="shape-mini-toolbar"
      onPointerDown={event => event.stopPropagation()}
      onBlur={event => onToolbarBlur(event.relatedTarget)}
    >
      <div className="shape-mini-row">
        <select
          className="shape-mini-select family"
          aria-label="Shape font family"
          value={family}
          onChange={event => {
            onUpdateTextStyle({ fontFamily: event.currentTarget.value });
            onReturnEditorFocus();
          }}
        >
          {familyOptions.map(name => (
            <option key={name} value={name}>{name}</option>
          ))}
        </select>
        <select
          className="shape-mini-select size"
          aria-label="Shape font size"
          value={String(size)}
          onChange={event => {
            const parsed = Number(event.currentTarget.value);
            if (Number.isFinite(parsed)) onUpdateTextStyle({ fontSize: parsed });
            onReturnEditorFocus();
          }}
        >
          {sizeOptions.map(pt => (
            <option key={pt} value={String(pt)}>{pt}</option>
          ))}
        </select>
        <button
          type="button"
          className="shape-mini-btn"
          aria-label="Increase font size"
          title="Increase Font Size"
          onMouseDown={event => event.preventDefault()}
          onClick={() => stepFontSize(1)}
        >
          <span className="mini-size-step">A<sup>^</sup></span>
        </button>
        <button
          type="button"
          className="shape-mini-btn"
          aria-label="Decrease font size"
          title="Decrease Font Size"
          onMouseDown={event => event.preventDefault()}
          onClick={() => stepFontSize(-1)}
        >
          <span className="mini-size-step">A<sup>v</sup></span>
        </button>
        <button
          type="button"
          className="shape-mini-btn"
          aria-label={`Vertical align: ${verticalAlign}`}
          title={`Vertical align: ${verticalAlign} (click to cycle)`}
          onMouseDown={event => event.preventDefault()}
          onClick={() => {
            onUpdateTextStyle({ verticalAlign: nextVerticalAlign(verticalAlign) });
            onReturnEditorFocus();
          }}
        >
          <svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true">
            <line x1="2" y1={verticalAlign === 'top' ? 3 : verticalAlign === 'middle' ? 8 : 13} x2="14" y2={verticalAlign === 'top' ? 3 : verticalAlign === 'middle' ? 8 : 13} stroke="currentColor" strokeWidth="1.4" />
            <line x1="4" y1="6" x2="12" y2="6" stroke="currentColor" strokeWidth="1.2" opacity={verticalAlign === 'top' ? 1 : 0.65} />
            <line x1="4" y1="10" x2="12" y2="10" stroke="currentColor" strokeWidth="1.2" opacity={verticalAlign === 'bottom' ? 1 : 0.65} />
          </svg>
        </button>
      </div>
      <div className="shape-mini-row">
        <button
          type="button"
          className={'shape-mini-btn' + (bold ? ' active' : '')}
          aria-label="Shape Bold"
          aria-pressed={bold}
          title="Bold"
          onMouseDown={event => event.preventDefault()}
          onClick={() => {
            onUpdateTextStyle({ bold: bold ? undefined : true });
            onReturnEditorFocus();
          }}
        >
          <strong>B</strong>
        </button>
        <button
          type="button"
          className={'shape-mini-btn' + (italic ? ' active' : '')}
          aria-label="Shape Italic"
          aria-pressed={italic}
          title="Italic"
          onMouseDown={event => event.preventDefault()}
          onClick={() => {
            onUpdateTextStyle({ italic: italic ? undefined : true });
            onReturnEditorFocus();
          }}
        >
          <em>I</em>
        </button>
        <button
          type="button"
          className={'shape-mini-btn' + (underline ? ' active' : '')}
          aria-label="Shape Underline"
          aria-pressed={underline}
          title="Underline"
          onMouseDown={event => event.preventDefault()}
          onClick={() => {
            onUpdateTextStyle({ underline: underline ? undefined : true });
            onReturnEditorFocus();
          }}
        >
          <span style={{ textDecoration: 'underline' }}>U</span>
        </button>
        <button
          type="button"
          className={'shape-mini-btn' + (align === 'left' ? ' active' : '')}
          aria-label="Shape Align Left"
          aria-pressed={align === 'left'}
          title="Align Left"
          onMouseDown={event => event.preventDefault()}
          onClick={() => {
            onUpdateTextStyle({ align: 'left' });
            onReturnEditorFocus();
          }}
        >
          <svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true">
            <path d="M2 3.5 H14 M2 6.5 H10 M2 9.5 H14 M2 12.5 H9" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
          </svg>
        </button>
        <button
          type="button"
          className={'shape-mini-btn' + (align === 'center' ? ' active' : '')}
          aria-label="Shape Center"
          aria-pressed={align === 'center'}
          title="Center"
          onMouseDown={event => event.preventDefault()}
          onClick={() => {
            onUpdateTextStyle({ align: 'center' });
            onReturnEditorFocus();
          }}
        >
          <svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true">
            <path d="M2 3.5 H14 M4 6.5 H12 M2 9.5 H14 M4.5 12.5 H11.5" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
          </svg>
        </button>
        <button
          type="button"
          className={'shape-mini-btn' + (align === 'right' ? ' active' : '')}
          aria-label="Shape Align Right"
          aria-pressed={align === 'right'}
          title="Align Right"
          onMouseDown={event => event.preventDefault()}
          onClick={() => {
            onUpdateTextStyle({ align: 'right' });
            onReturnEditorFocus();
          }}
        >
          <svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true">
            <path d="M2 3.5 H14 M6 6.5 H14 M2 9.5 H14 M7 12.5 H14" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" />
          </svg>
        </button>
        <div className="shape-mini-color-anchor">
          <button
            type="button"
            className="shape-mini-btn color"
            aria-label="Shape font color"
            aria-haspopup="menu"
            aria-expanded={colorMenuOpen}
            title="Font Color"
            onMouseDown={event => event.preventDefault()}
            onClick={() => {
              setColorMenuOpen(v => !v);
              onReturnEditorFocus();
            }}
          >
            <span className="mini-color-letter">A</span>
            <span className="mini-color-bar" style={{ backgroundColor: `#${colorRgb}` }} />
          </button>
          {colorMenuOpen && (
            <div
              role="menu"
              aria-label="Shape font color swatches"
              className="shape-mini-color-popover"
              onMouseDown={event => event.preventDefault()}
            >
              {miniPaletteColors.map(hex => (
                <button
                  key={hex}
                  type="button"
                  role="menuitem"
                  aria-label={`Color #${hex}`}
                  className={'shape-mini-color-swatch' + (colorRgb === hex ? ' selected' : '')}
                  style={{ backgroundColor: `#${hex}` }}
                  onMouseDown={event => event.preventDefault()}
                  onClick={() => {
                    onUpdateTextStyle({ colorRgb: hex });
                    setColorMenuOpen(false);
                    onReturnEditorFocus();
                  }}
                />
              ))}
            </div>
          )}
        </div>
      </div>
    </div>,
    document.body,
  );
}
