import {
  marginPresets,
  matchingMarginPreset,
  pageSetupLimits,
  paperSizes,
  resolvePageSetup,
  type PageMargins,
  type PageOrientation,
  type PageScaleMode,
  type PaperSizeCode,
  type SheetPageSetup,
} from '../../core/page-setup';
import { RibbonFlyout, RibbonGlyph } from '../shell/RibbonFlyout';
import type { SheetView } from '../shell/Ribbon';

export type PageSetupDialogTab = 'Page' | 'Margins' | 'Header/Footer' | 'Sheet';

export interface PageLayoutRibbonProps {
  readonly pageSetup?: SheetPageSetup | undefined;
  readonly view: SheetView;
  readonly onView: (patch: Partial<SheetView>) => void;
  readonly onOrientation: (orientation: PageOrientation) => void;
  readonly onPaperSize: (paperSize: PaperSizeCode) => void;
  readonly onMargins: (margins: PageMargins) => void;
  readonly onScaleMode: (scaleMode: PageScaleMode) => void;
  readonly onSetPrintArea: () => void;
  readonly onClearPrintArea: () => void;
  readonly onInsertBreak: () => void;
  readonly onRemoveBreak: () => void;
  readonly onResetAllBreaks: () => void;
  readonly onTogglePrintGridlines: (checked: boolean) => void;
  readonly onTogglePrintHeadings: (checked: boolean) => void;
  readonly onOpenPageSetup: (tab: PageSetupDialogTab) => void;
  readonly onFocusGrid?: (() => void) | undefined;
}

const fitPageOptions = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9] as const;

export function PageLayoutRibbon({
  pageSetup,
  view,
  onView,
  onOrientation,
  onPaperSize,
  onMargins,
  onScaleMode,
  onSetPrintArea,
  onClearPrintArea,
  onInsertBreak,
  onRemoveBreak,
  onResetAllBreaks,
  onTogglePrintGridlines,
  onTogglePrintHeadings,
  onOpenPageSetup,
  onFocusGrid,
}: PageLayoutRibbonProps) {
  const resolved = resolvePageSetup(pageSetup);
  const activeMarginPreset = matchingMarginPreset(resolved.margins);
  const isFitTo = resolved.scaleMode.kind === 'fitTo';
  const fitWidth = isFitTo ? resolved.scaleMode.width : 0;
  const fitHeight = isFitTo ? resolved.scaleMode.height : 0;
  const scalePercent = resolved.scaleMode.kind === 'percent' ? resolved.scaleMode.percent : 100;
  const hasPrintArea = resolved.printArea !== undefined;
  const hasManualBreaks = resolved.rowBreaks.length > 0 || resolved.colBreaks.length > 0;

  function handleFitChange(axis: 'width' | 'height', value: number) {
    const nextWidth = axis === 'width' ? value : fitWidth;
    const nextHeight = axis === 'height' ? value : fitHeight;
    if (nextWidth === 0 && nextHeight === 0) {
      onScaleMode({ kind: 'percent', percent: 100 });
    } else {
      onScaleMode({ kind: 'fitTo', width: nextWidth, height: nextHeight });
    }
    onFocusGrid?.();
  }

  function handleScaleChange(raw: string) {
    const parsed = Number.parseInt(raw, 10);
    if (!Number.isFinite(parsed)) return;
    const clamped = Math.max(pageSetupLimits.minScale, Math.min(pageSetupLimits.maxScale, parsed));
    onScaleMode({ kind: 'percent', percent: clamped });
  }

  return (
    <>
      <fieldset className="page-setup-ribbon">
        <legend>Page Setup</legend>
        <RibbonFlyout
          label="Margins"
          caption={<span>Margins</span>}
          icon="Margins"
          large
          items={[
            ...marginPresets.map(preset => ({
              label: preset.label,
              icon: preset.id === 'normal' ? 'Normal Margins' : preset.id === 'wide' ? 'Wide Margins' : 'Narrow Margins',
              detail: preset.detail,
              checked: activeMarginPreset === preset.id,
              select: () => {
                onMargins(preset.margins);
                onFocusGrid?.();
              },
            })),
            {
              label: 'Custom Margins...',
              divider: true,
              select: () => onOpenPageSetup('Margins'),
            },
          ]}
        />
        <RibbonFlyout
          label="Orientation"
          caption={<span>Orientation</span>}
          icon="Orientation"
          large
          items={[
            {
              label: 'Portrait',
              icon: 'Portrait',
              checked: resolved.orientation === 'portrait',
              select: () => {
                onOrientation('portrait');
                onFocusGrid?.();
              },
            },
            {
              label: 'Landscape',
              icon: 'Landscape',
              checked: resolved.orientation === 'landscape',
              select: () => {
                onOrientation('landscape');
                onFocusGrid?.();
              },
            },
          ]}
        />
        <RibbonFlyout
          label="Size"
          caption={<span>Size</span>}
          icon="Size"
          large
          items={[
            ...paperSizes.map(paper => ({
              label: paper.label,
              detail: paper.dimensionsLabel,
              checked: resolved.paperSize === paper.code,
              select: () => {
                onPaperSize(paper.code);
                onFocusGrid?.();
              },
            })),
            {
              label: 'More Paper Sizes...',
              divider: true,
              select: () => onOpenPageSetup('Page'),
            },
          ]}
        />
        <RibbonFlyout
          label="Print Area"
          caption={<span>Print<br />Area</span>}
          icon="Print Area"
          large
          items={[
            {
              label: 'Set Print Area',
              icon: 'Print Area',
              select: () => {
                onSetPrintArea();
                onFocusGrid?.();
              },
            },
            {
              label: 'Clear Print Area',
              icon: 'Clear Print Area',
              disabled: !hasPrintArea,
              select: () => {
                onClearPrintArea();
                onFocusGrid?.();
              },
            },
          ]}
        />
        <RibbonFlyout
          label="Breaks"
          caption={<span>Breaks</span>}
          icon="Breaks"
          large
          items={[
            {
              label: 'Insert Page Break',
              icon: 'Insert Page Break',
              select: () => {
                onInsertBreak();
                onFocusGrid?.();
              },
            },
            {
              label: 'Remove Page Break',
              icon: 'Remove Page Break',
              disabled: !hasManualBreaks,
              select: () => {
                onRemoveBreak();
                onFocusGrid?.();
              },
            },
            {
              label: 'Reset All Page Breaks',
              icon: 'Reset All Page Breaks',
              divider: true,
              disabled: !hasManualBreaks,
              select: () => {
                onResetAllBreaks();
                onFocusGrid?.();
              },
            },
          ]}
        />
        <button
          type="button"
          className="ribbon-command ribbon-large"
          onClick={() => onOpenPageSetup('Sheet')}
        >
          <RibbonGlyph name="Print Titles" size={30} />
          <span>Print<br />Titles</span>
        </button>
        <button
          type="button"
          className="ribbon-launcher"
          title="Page Setup"
          aria-label="Page Setup"
          onClick={() => onOpenPageSetup('Page')}
        >
          <RibbonGlyph name="launcher" size={12} />
        </button>
      </fieldset>

      <fieldset className="scale-to-fit-ribbon">
        <legend>Scale to Fit</legend>
        <div className="scale-to-fit-rows">
          <label className="scale-to-fit-row">
            <RibbonGlyph name="Scale Width" size={16} />
            <span className="scale-to-fit-label">Width:</span>
            <select
              aria-label="Fit to Width"
              value={fitWidth}
              onChange={event => handleFitChange('width', Number(event.currentTarget.value))}
            >
              {fitPageOptions.map(count => (
                <option key={count} value={count}>
                  {count === 0 ? 'Automatic' : count === 1 ? '1 page' : `${count} pages`}
                </option>
              ))}
            </select>
          </label>
          <label className="scale-to-fit-row">
            <RibbonGlyph name="Scale Height" size={16} />
            <span className="scale-to-fit-label">Height:</span>
            <select
              aria-label="Fit to Height"
              value={fitHeight}
              onChange={event => handleFitChange('height', Number(event.currentTarget.value))}
            >
              {fitPageOptions.map(count => (
                <option key={count} value={count}>
                  {count === 0 ? 'Automatic' : count === 1 ? '1 page' : `${count} pages`}
                </option>
              ))}
            </select>
          </label>
          <label className="scale-to-fit-row">
            <RibbonGlyph name="Scale Percent" size={16} />
            <span className="scale-to-fit-label">Scale:</span>
            <span className="scale-to-fit-percent">
              <input
                type="number"
                aria-label="Scale Percent"
                min={pageSetupLimits.minScale}
                max={pageSetupLimits.maxScale}
                step={5}
                disabled={isFitTo}
                value={scalePercent}
                onChange={event => handleScaleChange(event.currentTarget.value)}
              />
              <span className="scale-to-fit-unit">%</span>
            </span>
          </label>
        </div>
        <button
          type="button"
          className="ribbon-launcher"
          title="Scale to Fit"
          aria-label="Scale to Fit"
          onClick={() => onOpenPageSetup('Page')}
        >
          <RibbonGlyph name="launcher" size={12} />
        </button>
      </fieldset>

      <fieldset className="sheet-options-ribbon">
        <legend>Sheet Options</legend>
        <div className="sheet-options-grid">
          <div className="sheet-options-col">
            <span className="sheet-options-title">Gridlines</span>
            <label>
              <input
                type="checkbox"
                checked={view.gridlines}
                onChange={event => {
                  onView({ gridlines: event.currentTarget.checked });
                  onFocusGrid?.();
                }}
              /> View
            </label>
            <label>
              <input
                type="checkbox"
                checked={resolved.sheetOptions.printGridlines}
                onChange={event => {
                  onTogglePrintGridlines(event.currentTarget.checked);
                  onFocusGrid?.();
                }}
              /> Print
            </label>
          </div>
          <div className="sheet-options-col">
            <span className="sheet-options-title">Headings</span>
            <label>
              <input
                type="checkbox"
                checked={view.headings}
                onChange={event => {
                  onView({ headings: event.currentTarget.checked });
                  onFocusGrid?.();
                }}
              /> View
            </label>
            <label>
              <input
                type="checkbox"
                checked={resolved.sheetOptions.printHeadings}
                onChange={event => {
                  onTogglePrintHeadings(event.currentTarget.checked);
                  onFocusGrid?.();
                }}
              /> Print
            </label>
          </div>
        </div>
        <button
          type="button"
          className="ribbon-launcher"
          title="Sheet Options"
          aria-label="Sheet Options"
          onClick={() => onOpenPageSetup('Sheet')}
        >
          <RibbonGlyph name="launcher" size={12} />
        </button>
      </fieldset>
    </>
  );
}
