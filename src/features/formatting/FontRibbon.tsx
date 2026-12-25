import { memo, useState, useEffect, type ReactNode } from 'react';
import { fontSizes, isFontFamily, parseFontSize, underlineOf, underlineOptions, underlinePatch,
  type AppearancePatch, type Underline } from '../../core/formats/appearance';
import type { CellStyle } from '../../core/workbook';
import { ColorControl } from './ColorControl';
import { RibbonFlyout, RibbonGlyph } from '../shell/RibbonFlyout';
import { fontFamilies } from '../../core/formats/appearance';

function FontInput({ label, value, choices, onCommit }: {
  label: string; value: string; choices: readonly string[]; onCommit: (text: string, focus: boolean) => void;
}) {
  const [draft, setDraft] = useState(value);
  useEffect(() => { setDraft(value); }, [value]);
  return <div className="ribbon-font-input"><input role="combobox" aria-expanded="false" aria-label={label} title={label} value={draft} onChange={event => setDraft(event.currentTarget.value)}
    onBlur={() => { if (draft !== value) { setDraft(value); onCommit(draft, false); } }}
    onKeyDown={event => {
      if (event.key === 'Enter' || event.key === 'Escape') {
        event.preventDefault();
        const next = event.key === 'Enter' ? draft : value;
        setDraft(value);
        onCommit(next, true);
      }
    }} /><RibbonFlyout label={label + ' options'} caption="" items={choices.map(choice => ({ label: choice, select: () => onCommit(choice, true) }))} />
  </div>;
}

export interface FontMixedState {
  readonly fontFamily?: boolean;
  readonly fontSize?: boolean;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
}

export const FontRibbon = memo(function FontRibbon({ style, mixed, defaultFontFamily, defaultFontSize, onApply, onStepFontSize, onDialog, onInvalid, borders, disabled }: {
  style: CellStyle | undefined;
  mixed?: FontMixedState | undefined;
  defaultFontFamily?: string | undefined;
  defaultFontSize?: number | undefined;
  borders: ReactNode;
  onApply: (patch: AppearancePatch, focus?: boolean) => void;
  onStepFontSize?: ((direction: 1 | -1) => void) | undefined;
  onDialog: () => void;
  onInvalid: (message: string, focus: boolean) => void;
  disabled?: boolean;
}) {
  const [lastUnderline, setLastUnderline] = useState<Underline>('Single');
  const [text, setText] = useState<string | undefined>('FF0000');
  const [fill, setFill] = useState<string | undefined>('FFFF00');
  const fallbackFamily = defaultFontFamily ?? 'Segoe UI';
  const fallbackSize = defaultFontSize ?? 11;
  const family = mixed?.fontFamily ? '' : (style?.fontFamily ?? fallbackFamily);
  const size = mixed?.fontSize ? undefined : (style?.fontSize ?? fallbackSize);
  const underline = underlineOf(style);
  function changeSize(direction: 1 | -1) {
    if (onStepFontSize) {
      onStepFontSize(direction);
      return;
    }
    const current = size ?? style?.fontSize ?? fallbackSize;
    const next = direction > 0 ? fontSizes.find(value => value > current) ?? 72 : [...fontSizes].reverse().find(value => value < current) ?? 6;
    onApply({ fontSize: next });
  }
  return <fieldset className="font-ribbon" disabled={disabled}>
    <legend>Font</legend>
    <div className="font-ribbon-row">
      <FontInput key={'family-' + family} label="Font family" value={family} choices={fontFamilies} onCommit={(value, focus) => {
        if (!isFontFamily(value)) onInvalid('Enter a valid font family.', focus);
        else onApply(!mixed?.fontFamily && value.trim() === (style?.fontFamily ?? fallbackFamily) ? {} : { fontFamily: value.trim() }, focus);
      }} />
      <FontInput key={'size-' + String(size)} label="Font size" value={size === undefined ? '' : String(size)} choices={fontSizes.map(String)} onCommit={(value, focus) => {
        const points = parseFontSize(value);
        if (points === undefined) onInvalid('Font size must be 6 to 72 points.', focus);
        else onApply(!mixed?.fontSize && points === (style?.fontSize ?? fallbackSize) ? {} : { fontSize: points }, focus);
      }} />
      <button type="button" aria-label="Increase Font Size" title="Increase Font Size" onClick={() => changeSize(1)}><RibbonGlyph name="fontIncrease" /></button>
      <button type="button" aria-label="Decrease Font Size" title="Decrease Font Size" onClick={() => changeSize(-1)}><RibbonGlyph name="fontDecrease" /></button>
      <button type="button" className="ribbon-launcher" aria-label="Format Cell Font" title="Format Cell Font" onClick={() => onDialog()}><RibbonGlyph name="launcher" size={12} /></button>
    </div>
    <div className="font-ribbon-row">
      <button type="button" aria-label="Bold" aria-pressed={mixed?.bold ? 'mixed' : !!style?.bold} onClick={() => onApply({ bold: mixed?.bold || !style?.bold ? true : undefined })}><RibbonGlyph name="bold" /></button>
      <button type="button" aria-label="Italic" aria-pressed={mixed?.italic ? 'mixed' : !!style?.italic} onClick={() => onApply({ italic: mixed?.italic || !style?.italic ? true : undefined })}><RibbonGlyph name="italic" /></button>
      <div className="ribbon-split">
        <button type="button" aria-label="Underline" aria-pressed={mixed?.underline ? 'mixed' : underline !== 'None'} onClick={() =>
          onApply(underlinePatch(mixed?.underline || underline === 'None' ? lastUnderline : 'None'))}><RibbonGlyph name={underline === 'Double' ? 'doubleUnderline' : 'underline'} /></button>
        <RibbonFlyout label="Underline options" caption="" items={underlineOptions.map(choice => ({
          label: choice, icon: choice.includes('Double') ? 'doubleUnderline' : 'underline', checked: underline === choice, select: () => {
            if (choice !== 'None') setLastUnderline(choice);
            onApply(underlinePatch(choice));
          },
        }))} />
      </div>
      {borders}
      <div className="ribbon-split">
        <button type="button" aria-label="Apply last fill color" title="Apply last fill color" onClick={() => onApply({ fillRgb: fill, fillDetails: undefined })}><span className="ribbon-color-icon" style={{ borderColor: fill ? '#' + fill : 'transparent' }}><RibbonGlyph name="fillColor" /></span></button>
        <ColorControl label="Fill Color" value={fill} ribbon onChange={color => { setFill(color); onApply({ fillRgb: color, fillDetails: undefined }); }} />
      </div>
      <div className="ribbon-split">
        <button type="button" aria-label="Apply last font color" title="Apply last font color" onClick={() => onApply({ textRgb: text })}><span className="ribbon-color-icon" style={{ borderColor: text ? '#' + text : 'currentColor' }}><RibbonGlyph name="fontColor" /></span></button>
        <ColorControl label="Font Color" value={text} ribbon automatic onChange={color => { setText(color); onApply({ textRgb: color }); }} />
      </div>
    </div>
  </fieldset>;
});
