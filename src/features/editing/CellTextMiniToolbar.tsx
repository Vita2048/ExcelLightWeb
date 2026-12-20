import { useLayoutEffect, useRef } from 'react';
import { createPortal } from 'react-dom';
import type { AppearancePatch } from '../../core/formats/appearance';
import type { CellStyle } from '../../core/workbook';
import type { AlignmentAction } from '../../application/alignment-commands';
import { MiniTextToolbarView } from '../shared/MiniTextToolbarView';
import type { MiniHorizontal, MiniVertical } from '../shared/MiniToolbarAlignIcons';

export interface CellTextMiniMixed {
  readonly fontFamily: boolean;
  readonly fontSize: boolean;
  readonly bold: boolean;
  readonly italic: boolean;
}

export function CellTextMiniToolbar({
  anchor,
  style,
  mixed,
  onApply,
  onAlign,
  onStepFontSize,
  onReturnEditorFocus,
}: {
  readonly anchor: { readonly top: number; readonly left: number; readonly bottom: number };
  readonly style: CellStyle | undefined;
  readonly mixed: CellTextMiniMixed;
  readonly onApply: (patch: AppearancePatch) => void;
  readonly onAlign?: (action: AlignmentAction) => void;
  readonly onStepFontSize: (direction: 1 | -1) => void;
  readonly onReturnEditorFocus: () => void;
}) {
  const toolbarRef = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    const toolbar = toolbarRef.current;
    if (!toolbar) return;
    const box = toolbar.getBoundingClientRect();
    const margin = 8;
    const top = anchor.top - box.height - 8 >= margin
      ? anchor.top - box.height - 8
      : Math.min(window.innerHeight - box.height - margin, anchor.bottom + 8);
    const left = Math.max(margin, Math.min(anchor.left, window.innerWidth - box.width - margin));
    toolbar.style.top = `${Math.round(top)}px`;
    toolbar.style.left = `${Math.round(left)}px`;
  }, [anchor]);

  const alignment = style?.alignment;
  const horizontal: MiniHorizontal | undefined = alignment === 'left' || alignment === 'center' || alignment === 'right' ? alignment : undefined;
  const verticalValue = style?.verticalAlignment ?? 'bottom';
  const vertical: MiniVertical | undefined = verticalValue === 'center' ? 'middle'
    : verticalValue === 'top' || verticalValue === 'bottom' ? verticalValue : undefined;

  return createPortal(
    <MiniTextToolbarView
      toolbarRef={toolbarRef}
      ariaLabel="Cell text formatting"
      className="cell-text-mini-toolbar"
      prefix=""
      rootProps={{ onDoubleClick: event => event.stopPropagation() }}
      family={style?.fontFamily ?? 'Segoe UI'}
      familyMixed={mixed.fontFamily}
      size={style?.fontSize ?? 11}
      sizeMixed={mixed.fontSize}
      bold={!!style?.bold}
      boldMixed={mixed.bold}
      italic={!!style?.italic}
      italicMixed={mixed.italic}
      colorRgb={style?.textRgb ?? 'FFFFFF'}
      horizontal={horizontal}
      vertical={vertical}
      onFamily={fontFamily => onApply({ fontFamily })}
      onSize={fontSize => onApply({ fontSize })}
      onStep={onStepFontSize}
      onBold={() => onApply({ bold: mixed.bold || !style?.bold ? true : undefined })}
      onItalic={() => onApply({ italic: mixed.italic || !style?.italic ? true : undefined })}
      onColor={textRgb => onApply({ textRgb })}
      onHorizontal={onAlign && (value => onAlign({ kind: 'horizontal', value }))}
      onVertical={onAlign && (value => onAlign({ kind: 'vertical', value: value === 'middle' ? 'center' : value }))}
      onReturnEditorFocus={onReturnEditorFocus}
    />,
    document.body,
  );
}
