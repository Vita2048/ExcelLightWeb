import type { HeaderFooterSection } from '../../core/page-setup';
import { RibbonFlyout, RibbonGlyph } from '../shell/RibbonFlyout';

export interface HeaderFooterRibbonProps {
  readonly activeBand: 'header' | 'footer';
  readonly differentFirst: boolean;
  readonly differentOddEven: boolean;
  readonly scaleWithDoc: boolean;
  readonly alignWithMargins: boolean;
  readonly onSelectPreset: (band: 'header' | 'footer', section: HeaderFooterSection | undefined) => void;
  readonly onInsertToken: (token: string) => void;
  readonly onGoToBand: (band: 'header' | 'footer') => void;
  readonly onToggleOption: (
    option: 'differentFirst' | 'differentOddEven' | 'scaleWithDoc' | 'alignWithMargins',
    value: boolean,
  ) => void;
}

const HF_PRESETS: readonly { readonly label: string; readonly section: HeaderFooterSection | undefined }[] = [
  { label: '(none)', section: undefined },
  { label: 'Page 1', section: { center: 'Page &[Page]' } },
  { label: 'Page 1 of ?', section: { center: 'Page &[Page] of &[Pages]' } },
  { label: 'Sheet Name', section: { center: '&[Tab]' } },
  { label: 'Workbook Name', section: { center: '&[File]' } },
  { label: 'Date & Sheet', section: { left: '&[Date]', right: '&[Tab]' } },
];

export function HeaderFooterRibbon({
  activeBand,
  differentFirst,
  differentOddEven,
  scaleWithDoc,
  alignWithMargins,
  onSelectPreset,
  onInsertToken,
  onGoToBand,
  onToggleOption,
}: HeaderFooterRibbonProps) {
  return (
    <>
      <fieldset aria-label="Header & Footer">
        <legend>Header &amp; Footer</legend>
        <RibbonFlyout
          label="Header"
          caption={<span>Header</span>}
          icon="Header"
          large
          preserveFocus
          items={HF_PRESETS.map(preset => ({
            label: preset.label,
            select: () => onSelectPreset('header', preset.section),
          }))}
        />
        <RibbonFlyout
          label="Footer"
          caption={<span>Footer</span>}
          icon="Footer"
          large
          preserveFocus
          items={HF_PRESETS.map(preset => ({
            label: preset.label,
            select: () => onSelectPreset('footer', preset.section),
          }))}
        />
      </fieldset>

      <fieldset aria-label="Header & Footer Elements">
        <legend>Header &amp; Footer Elements</legend>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-label="Page Number"
          onMouseDown={e => e.preventDefault()}
          onClick={() => onInsertToken('&[Page]')}
        >
          <RibbonGlyph name="Page Number" size={30} />
          <span className="ribbon-label">Page<br />Number</span>
        </button>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-label="Number of Pages"
          onMouseDown={e => e.preventDefault()}
          onClick={() => onInsertToken('&[Pages]')}
        >
          <RibbonGlyph name="Number of Pages" size={30} />
          <span className="ribbon-label">Number<br />of Pages</span>
        </button>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-label="Current Date"
          onMouseDown={e => e.preventDefault()}
          onClick={() => onInsertToken('&[Date]')}
        >
          <RibbonGlyph name="Current Date" size={30} />
          <span className="ribbon-label">Current<br />Date</span>
        </button>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-label="Current Time"
          onMouseDown={e => e.preventDefault()}
          onClick={() => onInsertToken('&[Time]')}
        >
          <RibbonGlyph name="Current Time" size={30} />
          <span className="ribbon-label">Current<br />Time</span>
        </button>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-label="File Name"
          onMouseDown={e => e.preventDefault()}
          onClick={() => onInsertToken('&[File]')}
        >
          <RibbonGlyph name="File Name" size={30} />
          <span className="ribbon-label">File<br />Name</span>
        </button>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-label="Sheet Name"
          onMouseDown={e => e.preventDefault()}
          onClick={() => onInsertToken('&[Tab]')}
        >
          <RibbonGlyph name="Sheet Name" size={30} />
          <span className="ribbon-label">Sheet<br />Name</span>
        </button>
      </fieldset>

      <fieldset aria-label="Navigation">
        <legend>Navigation</legend>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-label="Go to Header"
          disabled={activeBand === 'header'}
          onMouseDown={e => e.preventDefault()}
          onClick={() => onGoToBand('header')}
        >
          <RibbonGlyph name="Go to Header" size={30} />
          <span className="ribbon-label">Go to<br />Header</span>
        </button>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-label="Go to Footer"
          disabled={activeBand === 'footer'}
          onMouseDown={e => e.preventDefault()}
          onClick={() => onGoToBand('footer')}
        >
          <RibbonGlyph name="Go to Footer" size={30} />
          <span className="ribbon-label">Go to<br />Footer</span>
        </button>
      </fieldset>

      <fieldset aria-label="Options">
        <legend>Options</legend>
        <div className="hf-options-grid">
          <label className="hf-option-check" onMouseDown={e => e.preventDefault()}>
            <input
              type="checkbox"
              checked={differentFirst}
              onChange={e => onToggleOption('differentFirst', e.currentTarget.checked)}
            />
            <span>Different First Page</span>
          </label>
          <label className="hf-option-check" onMouseDown={e => e.preventDefault()}>
            <input
              type="checkbox"
              checked={scaleWithDoc}
              onChange={e => onToggleOption('scaleWithDoc', e.currentTarget.checked)}
            />
            <span>Scale with Document</span>
          </label>
          <label className="hf-option-check" onMouseDown={e => e.preventDefault()}>
            <input
              type="checkbox"
              checked={differentOddEven}
              onChange={e => onToggleOption('differentOddEven', e.currentTarget.checked)}
            />
            <span>Different Odd &amp; Even Pages</span>
          </label>
          <label className="hf-option-check" onMouseDown={e => e.preventDefault()}>
            <input
              type="checkbox"
              checked={alignWithMargins}
              onChange={e => onToggleOption('alignWithMargins', e.currentTarget.checked)}
            />
            <span>Align with Page Margins</span>
          </label>
        </div>
      </fieldset>
    </>
  );
}
