import { useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import { resolveMeasurementUnit } from './measurement-unit';
import { ThemesRibbonGroup, type ThemesRibbonGroupProps } from './ThemesRibbonGroup';
import {
  formatMarginPresetDetail,
  formatPaperDimensions,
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
import { positionRibbonPopup, RibbonFlyout, RibbonGlyph } from '../shell/RibbonFlyout';
import type { SheetView } from '../shell/Ribbon';

export type PageSetupDialogTab = 'Page' | 'Margins' | 'Header/Footer' | 'Sheet';

export interface PageLayoutRibbonProps {
  readonly pageSetup?: SheetPageSetup | undefined;
  readonly locale?: string | undefined;
  readonly rulerUnits?: import('../../core/page-setup').RulerUnitsPreference | undefined;
  readonly view: SheetView;
  readonly onView: (patch: Partial<SheetView>) => void;
  readonly onOrientation: (orientation: PageOrientation) => void;
  readonly onPaperSize: (paperSize: PaperSizeCode) => void;
  readonly onMargins: (margins: PageMargins) => void;
  readonly onScaleMode: (scaleMode: PageScaleMode, preserveFocus?: boolean) => void;
  readonly onSetPrintArea: () => void;
  readonly onClearPrintArea: () => void;
  readonly onInsertBreak: () => void;
  readonly onRemoveBreak: () => void;
  readonly onResetAllBreaks: () => void;
  readonly onTogglePrintGridlines: (checked: boolean) => void;
  readonly onTogglePrintHeadings: (checked: boolean) => void;
  readonly onOpenPageSetup: (tab: PageSetupDialogTab) => void;
  readonly onFocusGrid?: (() => void) | undefined;
  readonly themes?: ThemesRibbonGroupProps | undefined;
  readonly isChartSheet?: boolean;
}

const fitPageOptions = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9] as const;

function fitOptionLabel(count: number): string {
  return count === 0 ? 'Automatic' : count === 1 ? '1 page' : `${count} pages`;
}

function ScaleFitDropdown({
  ariaLabel,
  value,
  onSelect,
  onMorePages,
  onFocusGrid,
}: {
  readonly ariaLabel: string;
  readonly value: number;
  readonly onSelect: (count: number) => void;
  readonly onMorePages: () => void;
  readonly onFocusGrid?: (() => void) | undefined;
}) {
  const id = useId();
  const [open, setOpen] = useState(false);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    if (!open) return;
    const button = triggerRef.current;
    const panel = menuRef.current;
    if (!button || !panel) return;
    const position = () => positionRibbonPopup(button, panel);
    position();
    function onPointerDown(event: PointerEvent) {
      if (event.target instanceof Node && (panel!.contains(event.target) || button!.contains(event.target))) return;
      setOpen(false);
    }
    function onKeyDown(event: KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        setOpen(false);
        button!.focus();
      }
    }
    window.addEventListener('resize', position);
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [open]);

  const currentLabel = fitPageOptions.includes(value as (typeof fitPageOptions)[number])
    ? fitOptionLabel(value)
    : `${value} pages`;

  return (
    <div className="scale-to-fit-dropdown">
      <button
        ref={triggerRef}
        type="button"
        className="scale-to-fit-trigger"
        aria-label={ariaLabel}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? id : undefined}
        onClick={() => setOpen(prev => !prev)}
      >
        <span className="scale-to-fit-trigger-text">{currentLabel}</span>
        <span className="ribbon-chevron" aria-hidden="true" />
      </button>
      {open &&
        createPortal(
          <div ref={menuRef} id={id} className="ribbon-flyout scale-to-fit-menu" role="menu" aria-label={ariaLabel}>
            {fitPageOptions.map(count => (
              <button
                key={count}
                type="button"
                role="menuitemcheckbox"
                aria-checked={value === count}
                className="ribbon-flyout-row"
                onClick={() => {
                  setOpen(false);
                  onSelect(count);
                  onFocusGrid?.();
                }}
              >
                <span className="ribbon-flyout-check" aria-hidden="true">{value === count ? '✓' : ''}</span>
                <span className="ribbon-flyout-label">{fitOptionLabel(count)}</span>
              </button>
            ))}
            <div className="ribbon-flyout-separator" role="separator" />
            <button
              type="button"
              role="menuitem"
              className="ribbon-flyout-row"
              onClick={() => {
                setOpen(false);
                onMorePages();
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true">
                <RibbonGlyph name="More Pages" size={16} />
              </span>
              <span className="ribbon-flyout-label">More Pages...</span>
            </button>
          </div>,
          document.body,
        )}
    </div>
  );
}

export function PageLayoutRibbon({
  pageSetup,
  locale,
  rulerUnits,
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
  themes,
  isChartSheet = false,
}: PageLayoutRibbonProps) {
  const resolved = resolvePageSetup(pageSetup);
  const unit = resolveMeasurementUnit(rulerUnits, locale);
  const activeMarginPreset = matchingMarginPreset(resolved.margins);
  const isFitTo = resolved.scaleMode.kind === 'fitTo';
  const fitWidth = isFitTo ? resolved.scaleMode.width : 0;
  const fitHeight = isFitTo ? resolved.scaleMode.height : 0;
  const scalePercent = resolved.scaleMode.kind === 'percent' ? resolved.scaleMode.percent : 100;
  const [scaleDraft, setScaleDraft] = useState(String(scalePercent));
  const scaleFocusedRef = useRef(false);
  const skipScaleBlurRef = useRef(false);
  const hasPrintArea = resolved.printArea !== undefined;
  const hasManualBreaks = resolved.rowBreaks.length > 0 || resolved.colBreaks.length > 0;

  if (!scaleFocusedRef.current && scaleDraft !== String(scalePercent)) {
    setScaleDraft(String(scalePercent));
  }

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

  function commitScaleDraft(raw: string, preserveFocus: boolean) {
    const parsed = Number.parseInt(raw, 10);
    if (!Number.isFinite(parsed)) {
      setScaleDraft(String(scalePercent));
      return;
    }
    const clamped = Math.max(pageSetupLimits.minScale, Math.min(pageSetupLimits.maxScale, parsed));
    setScaleDraft(String(clamped));
    if (clamped !== scalePercent || isFitTo) {
      onScaleMode({ kind: 'percent', percent: clamped }, preserveFocus);
    }
  }

  return (
    <>
      {themes && <ThemesRibbonGroup {...themes} onFocusGrid={onFocusGrid} />}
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
              detail: formatMarginPresetDetail(preset.margins, unit, locale),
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
              detail: formatPaperDimensions(paper, unit, locale),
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
          captionLines={['Print', 'Area']}
          icon="Print Area"
          large
          disabled={isChartSheet}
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
          disabled={isChartSheet}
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
          disabled={isChartSheet}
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

      <fieldset className="scale-to-fit-ribbon" disabled={isChartSheet}>
        <legend>Scale to Fit</legend>
        <div className="scale-to-fit-rows">
          <div className="scale-to-fit-row">
            <RibbonGlyph name="Scale Width" size={16} />
            <span className="scale-to-fit-label">Width:</span>
            <ScaleFitDropdown
              ariaLabel="Fit to Width"
              value={fitWidth}
              onSelect={count => handleFitChange('width', count)}
              onMorePages={() => onOpenPageSetup('Page')}
              onFocusGrid={onFocusGrid}
            />
          </div>
          <div className="scale-to-fit-row">
            <RibbonGlyph name="Scale Height" size={16} />
            <span className="scale-to-fit-label">Height:</span>
            <ScaleFitDropdown
              ariaLabel="Fit to Height"
              value={fitHeight}
              onSelect={count => handleFitChange('height', count)}
              onMorePages={() => onOpenPageSetup('Page')}
              onFocusGrid={onFocusGrid}
            />
          </div>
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
                value={scaleDraft}
                onFocus={event => {
                  scaleFocusedRef.current = true;
                  event.currentTarget.select();
                }}
                onChange={event => setScaleDraft(event.currentTarget.value)}
                onKeyDown={event => {
                  event.stopPropagation();
                  if (event.key === 'Enter') {
                    event.preventDefault();
                    skipScaleBlurRef.current = true;
                    scaleFocusedRef.current = false;
                    commitScaleDraft(event.currentTarget.value, false);
                    event.currentTarget.blur();
                    onFocusGrid?.();
                  } else if (event.key === 'Escape') {
                    event.preventDefault();
                    skipScaleBlurRef.current = true;
                    scaleFocusedRef.current = false;
                    setScaleDraft(String(scalePercent));
                    event.currentTarget.blur();
                    onFocusGrid?.();
                  }
                }}
                onBlur={event => {
                  scaleFocusedRef.current = false;
                  if (skipScaleBlurRef.current) {
                    skipScaleBlurRef.current = false;
                    return;
                  }
                  commitScaleDraft(event.currentTarget.value, true);
                }}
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

      <fieldset className="sheet-options-ribbon" disabled={isChartSheet}>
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
