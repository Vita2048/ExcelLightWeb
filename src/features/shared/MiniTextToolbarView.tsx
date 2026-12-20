import { useEffect, useState, type HTMLAttributes, type Ref } from 'react';
import { fontFamilies, fontSizes } from '../../core/formats/appearance';
import {
  HorizontalAlignIcon, VerticalAlignIcon, horizontalLabels, verticalLabels,
  type MiniHorizontal, type MiniVertical,
} from './MiniToolbarAlignIcons';

const miniPaletteColors: readonly string[] = [
  'FFFFFF', '000000', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47',
  'FF0000', 'C00000', '0070C0', '00B050', '7030A0', 'FFFF00',
];

export interface MiniTextToolbarViewProps {
  readonly toolbarRef: Ref<HTMLDivElement>;
  readonly ariaLabel: string;
  readonly className?: string;
  /** Accessible-name prefix, e.g. "Shape " (empty for cells). */
  readonly prefix: string;
  readonly rootProps?: HTMLAttributes<HTMLDivElement>;
  readonly family: string;
  readonly familyMixed?: boolean;
  readonly size: number;
  readonly sizeMixed?: boolean;
  readonly bold: boolean;
  readonly boldMixed?: boolean;
  readonly italic: boolean;
  readonly italicMixed?: boolean;
  readonly colorRgb: string;
  readonly horizontal: MiniHorizontal | undefined;
  readonly vertical: MiniVertical | undefined;
  readonly onFamily: (family: string) => void;
  readonly onSize: (size: number) => void;
  readonly onStep: (direction: 1 | -1) => void;
  readonly onBold: () => void;
  readonly onItalic: () => void;
  readonly onColor: (rgb: string) => void;
  readonly onHorizontal?: ((value: MiniHorizontal) => void) | undefined;
  readonly onVertical?: ((value: MiniVertical) => void) | undefined;
  readonly onReturnEditorFocus: () => void;
}

/** One Excel-style mini toolbar shared by cell and shape text editing. */
export function MiniTextToolbarView(props: MiniTextToolbarViewProps) {
  const [colorOpen, setColorOpen] = useState(false);
  const { prefix } = props;
  const familyOptions = (fontFamilies as readonly string[]).includes(props.family) ? fontFamilies : [props.family, ...fontFamilies];
  const sizeOptions = (fontSizes as readonly number[]).includes(props.size)
    ? fontSizes
    : [...fontSizes, props.size].sort((a, b) => a - b);

  useEffect(() => {
    if (!colorOpen) return;
    const dismiss = (event: PointerEvent) => {
      const target = event.target;
      if (!(target instanceof Element) || !target.closest('.shape-mini-toolbar, .shape-mini-color-popover')) setColorOpen(false);
    };
    window.addEventListener('pointerdown', dismiss, true);
    return () => window.removeEventListener('pointerdown', dismiss, true);
  }, [colorOpen]);

  const keep = (event: { preventDefault: () => void }) => event.preventDefault();
  const press = (action: () => void) => () => { action(); props.onReturnEditorFocus(); };

  return (
    <div
      ref={props.toolbarRef}
      role="toolbar"
      aria-label={props.ariaLabel}
      className={'shape-mini-toolbar' + (props.className ? ' ' + props.className : '')}
      onPointerDown={event => event.stopPropagation()}
      {...props.rootProps}
    >
      <div className="shape-mini-main">
        <div className="shape-mini-row">
          <select
            className="shape-mini-select family"
            aria-label={prefix ? `${prefix}font family` : 'Font family'}
            value={props.familyMixed ? '' : props.family}
            onChange={event => press(() => props.onFamily(event.currentTarget.value))()}
          >
            {props.familyMixed && <option value="" />}
            {familyOptions.map(name => <option key={name} value={name}>{name}</option>)}
          </select>
          <select
            className="shape-mini-select size"
            aria-label={prefix ? `${prefix}font size` : 'Font size'}
            value={props.sizeMixed ? '' : String(props.size)}
            onChange={event => {
              const parsed = Number(event.currentTarget.value);
              if (Number.isFinite(parsed)) props.onSize(parsed);
              props.onReturnEditorFocus();
            }}
          >
            {props.sizeMixed && <option value="" />}
            {sizeOptions.map(pt => <option key={pt} value={String(pt)}>{pt}</option>)}
          </select>
        </div>
        <div className="shape-mini-row">
          <button
            type="button"
            className={'shape-mini-btn' + (!props.boldMixed && props.bold ? ' active' : '')}
            aria-label={`${prefix}Bold`}
            aria-pressed={props.boldMixed ? 'mixed' : props.bold}
            title="Bold"
            onMouseDown={keep}
            onClick={press(props.onBold)}
          ><strong>B</strong></button>
          <button
            type="button"
            className={'shape-mini-btn' + (!props.italicMixed && props.italic ? ' active' : '')}
            aria-label={`${prefix}Italic`}
            aria-pressed={props.italicMixed ? 'mixed' : props.italic}
            title="Italic"
            onMouseDown={keep}
            onClick={press(props.onItalic)}
          >
            <svg width="13" height="13" viewBox="0 0 24 24" aria-hidden="true">
              <path d="M10 4 H19 M5 20 H14 M15 4 L9 20" fill="none" stroke="currentColor" strokeWidth="1.9" strokeLinejoin="round" strokeLinecap="round" />
            </svg>
          </button>
          <div className="shape-mini-color-anchor shape-mini-split">
            <button
              type="button"
              className="shape-mini-btn color"
              aria-label={`${prefix}Font Color`}
              title="Font Color"
              onMouseDown={keep}
              onClick={press(() => props.onColor(props.colorRgb))}
            >
              <svg width="13" height="12" viewBox="0 0 24 24" aria-hidden="true">
                <path d="M4 21 L12 2 L20 21 M7 15 H17" fill="none" stroke="currentColor" strokeWidth="1.9" strokeLinejoin="round" strokeLinecap="round" />
              </svg>
              <span className="mini-color-bar" style={{ backgroundColor: `#${props.colorRgb}` }} />
            </button>
            <button
              type="button"
              className="shape-mini-btn narrow"
              aria-label={`${prefix}Font colors menu`}
              aria-haspopup="menu"
              aria-expanded={colorOpen}
              title="Font Color Options"
              onMouseDown={keep}
              onClick={() => { setColorOpen(open => !open); props.onReturnEditorFocus(); }}
            >
              <svg width="8" height="8" viewBox="0 0 8 8" aria-hidden="true">
                <path d="M1.2 2.5 L4 5.3 L6.8 2.5" fill="none" stroke="currentColor" strokeWidth="1.35" strokeLinecap="round" strokeLinejoin="round" />
              </svg>
            </button>
            {colorOpen && (
              <div role="menu" aria-label={`${prefix}Font colors`} className="shape-mini-color-popover cell-text-mini-popover" onMouseDown={keep}>
                {miniPaletteColors.map(rgb => (
                  <button
                    key={rgb}
                    type="button"
                    role="menuitem"
                    aria-label={`Color #${rgb}`}
                    className={'shape-mini-color-swatch' + (props.colorRgb === rgb ? ' selected' : '')}
                    style={{ backgroundColor: `#${rgb}` }}
                    onMouseDown={keep}
                    onClick={() => { props.onColor(rgb); setColorOpen(false); props.onReturnEditorFocus(); }}
                  />
                ))}
              </div>
            )}
          </div>

          <button
            type="button"
            className="shape-mini-btn"
            aria-label={`${prefix}Increase Font Size`}
            title="Increase Font Size"
            onMouseDown={keep}
            onClick={press(() => props.onStep(1))}
          ><span className="mini-size-step">A<sup>^</sup></span></button>
          <button
            type="button"
            className="shape-mini-btn"
            aria-label={`${prefix}Decrease Font Size`}
            title="Decrease Font Size"
            onMouseDown={keep}
            onClick={press(() => props.onStep(-1))}
          ><span className="mini-size-step">A<sup>v</sup></span></button>
        </div>
      </div>
      {props.onHorizontal && props.onVertical && (
        <div className="shape-mini-align">
          {(['top', 'middle', 'bottom'] as const).map(kind => (
            <button
              key={kind}
              type="button"
              className={'shape-mini-btn' + (props.vertical === kind ? ' active' : '')}
              aria-label={`${prefix}${verticalLabels[kind]}`}
              aria-pressed={props.vertical === kind}
              title={verticalLabels[kind]}
              onMouseDown={keep}
              onClick={press(() => props.onVertical?.(kind))}
            ><VerticalAlignIcon kind={kind} /></button>
          ))}
          {(['left', 'center', 'right'] as const).map(kind => (
            <button
              key={kind}
              type="button"
              className={'shape-mini-btn' + (props.horizontal === kind ? ' active' : '')}
              aria-label={`${prefix}${horizontalLabels[kind]}`}
              aria-pressed={props.horizontal === kind}
              title={horizontalLabels[kind]}
              onMouseDown={keep}
              onClick={press(() => props.onHorizontal?.(kind))}
            ><HorizontalAlignIcon kind={kind} /></button>
          ))}
        </div>
      )}
    </div>
  );
}
