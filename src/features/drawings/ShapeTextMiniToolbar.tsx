import { useLayoutEffect, useRef } from 'react';
import { createPortal } from 'react-dom';
import type { DrawingTextHorizontalAlign, DrawingTextStyle, DrawingTextVerticalAlign } from '../../core/drawing';
import type { DrawingTextStylePatch } from '../../application/drawing-commands';
import { fontSizes } from '../../core/formats/appearance';
import { MiniTextToolbarView } from '../shared/MiniTextToolbarView';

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

  const size = textStyle?.fontSize ?? 11;
  const bold = textStyle?.bold === true;
  const italic = textStyle?.italic === true;
  const align: DrawingTextHorizontalAlign = textStyle?.align ?? (isTextBox ? 'left' : 'center');
  const verticalAlign: DrawingTextVerticalAlign = textStyle?.verticalAlign ?? (isTextBox ? 'top' : 'middle');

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
  }, [anchorElement]);

  function stepFontSize(direction: 1 | -1) {
    if (onStepFontSize) {
      onStepFontSize(direction);
    } else {
      const next = direction > 0
        ? fontSizes.find(v => v > size) ?? 72
        : [...fontSizes].reverse().find(v => v < size) ?? 6;
      onUpdateTextStyle({ fontSize: next });
    }
  }

  return createPortal(
    <MiniTextToolbarView
      toolbarRef={toolbarRef}
      ariaLabel="Shape text formatting"
      prefix="Shape "
      rootProps={{ onBlur: event => onToolbarBlur(event.relatedTarget) }}
      family={textStyle?.fontFamily ?? 'Calibri'}
      size={size}
      bold={bold}
      italic={italic}
      colorRgb={textStyle?.colorRgb ?? 'FFFFFF'}
      horizontal={align}
      vertical={verticalAlign}
      onFamily={fontFamily => onUpdateTextStyle({ fontFamily })}
      onSize={fontSize => onUpdateTextStyle({ fontSize })}
      onStep={stepFontSize}
      onBold={() => onUpdateTextStyle({ bold: bold ? undefined : true })}
      onItalic={() => onUpdateTextStyle({ italic: italic ? undefined : true })}
      onColor={colorRgb => onUpdateTextStyle({ colorRgb })}
      onHorizontal={value => onUpdateTextStyle({ align: value })}
      onVertical={value => onUpdateTextStyle({ verticalAlign: value })}
      onReturnEditorFocus={onReturnEditorFocus}
    />,
    document.body,
  );
}
