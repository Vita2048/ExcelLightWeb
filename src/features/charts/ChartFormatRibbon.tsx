import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import type { ChartDocument, ChartLineDash, ChartPlacement } from '../../core/chart';
import type { ChartReorderAction, ChartUpdatePatch } from '../../application/chart-commands';
import type { ResolvedChartData } from '../../charts/chart-data';
import { ColorPickerDialog, DashesIcon, MoreLinesIcon, RibbonColorPalette, WeightIcon } from '../formatting/ColorControl';
import { RibbonWeightSubmenu } from '../formatting/RibbonWeightSubmenu';
import { RibbonLargeSplitButton } from '../shell/RibbonControls';
import { positionRibbonPopup, RibbonFlyout } from '../shell/RibbonFlyout';
import {
  dashArrayFor,
  listChartElements,
  serializeSelectedElementKey,
  type ChartSelectedElement,
} from './chart-chrome';
import {
  BringForwardIcon,
  BringToFrontIcon,
  FormatSelectionIcon,
  ResetStyleIcon,
  SendBackwardIcon,
  SendToBackIcon,
  ShapeFillIcon,
  ShapeOutlineIcon,
} from './chart-ribbon-icons';

export interface ChartFormatRibbonProps {
  readonly chart: ChartDocument;
  readonly data: ResolvedChartData;
  readonly selectedElement: ChartSelectedElement;
  readonly onSelectElement: (element: ChartSelectedElement) => void;
  readonly onUpdateChart: (patch: ChartUpdatePatch) => void;
  readonly onMoveResizeChart: (placement: Partial<ChartPlacement>) => void;
  readonly onReorderChart: (action: ChartReorderAction) => void;
  readonly onOpenFormatPane: (element?: ChartSelectedElement) => void;
  readonly onResetToStyle: () => void;
  readonly isChartSheet?: boolean;
}

const outlineDashes: readonly { readonly id: ChartLineDash; readonly label: string }[] = [
  { id: 'solid', label: 'Solid' },
  { id: 'roundDot', label: 'Round Dot' },
  { id: 'squareDot', label: 'Square Dot' },
  { id: 'dash', label: 'Dash' },
  { id: 'dashDot', label: 'Dash Dot' },
  { id: 'longDash', label: 'Long Dash' },
  { id: 'longDashDot', label: 'Long Dash Dot' },
  { id: 'longDashDotDot', label: 'Long Dash Dot Dot' },
];

export function ChartFormatRibbon({
  chart,
  data,
  selectedElement,
  onSelectElement,
  onUpdateChart,
  onMoveResizeChart,
  onReorderChart,
  onOpenFormatPane,
  onResetToStyle,
  isChartSheet = false,
}: ChartFormatRibbonProps) {
  const choices = listChartElements(chart, data);
  const selectedKey = serializeSelectedElementKey(selectedElement);
  const [widthDraft, setWidthDraft] = useState(String(Math.round(chart.placement.width)));
  const [heightDraft, setHeightDraft] = useState(String(Math.round(chart.placement.height)));

  const [fillOpen, setFillOpen] = useState(false);
  const [fillCustomOpen, setFillCustomOpen] = useState(false);
  const [recentFillColors, setRecentFillColors] = useState<string[]>([]);
  const fillId = useId();
  const fillTrigger = useRef<HTMLButtonElement>(null);
  const fillMenu = useRef<HTMLDivElement>(null);

  const [outlineOpen, setOutlineOpen] = useState(false);
  const [outlineCustomOpen, setOutlineCustomOpen] = useState(false);
  const [outlineSub, setOutlineSub] = useState<'weight' | 'dashes' | undefined>(undefined);
  const [recentOutlineColors, setRecentOutlineColors] = useState<string[]>([]);
  const outlineId = useId();
  const outlineTrigger = useRef<HTMLButtonElement>(null);
  const outlineMenu = useRef<HTMLDivElement>(null);
  const outlineSubMenu = useRef<HTMLDivElement>(null);
  const weightTrigger = useRef<HTMLButtonElement>(null);
  const dashesTrigger = useRef<HTMLButtonElement>(null);

  useEffect(() => {
    setWidthDraft(String(Math.round(chart.placement.width)));
    setHeightDraft(String(Math.round(chart.placement.height)));
  }, [chart.id, chart.placement.width, chart.placement.height]);

  useLayoutEffect(() => {
    if (!fillOpen) return;
    const btn = fillTrigger.current!;
    const panel = fillMenu.current!;
    const pos = () => positionRibbonPopup(btn, panel);
    const dismiss = (event: Event) => {
      const target = event.target as Node;
      if (!panel.contains(target) && !btn.contains(target)) setFillOpen(false);
    };
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        setFillOpen(false);
        btn.focus();
      }
    };
    pos();
    window.addEventListener('resize', pos);
    document.addEventListener('pointerdown', dismiss, true);
    document.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('resize', pos);
      document.removeEventListener('pointerdown', dismiss, true);
      document.removeEventListener('keydown', onKey);
    };
  }, [fillOpen]);

  useLayoutEffect(() => {
    if (!outlineOpen) {
      setOutlineSub(undefined);
      return;
    }
    const btn = outlineTrigger.current!;
    const panel = outlineMenu.current!;
    const pos = () => positionRibbonPopup(btn, panel);
    const dismiss = (event: Event) => {
      const target = event.target as Node;
      if (!panel.contains(target) && !outlineSubMenu.current?.contains(target) && !btn.contains(target)) {
        setOutlineOpen(false);
      }
    };
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        setOutlineOpen(false);
        btn.focus();
      }
    };
    pos();
    window.addEventListener('resize', pos);
    document.addEventListener('pointerdown', dismiss, true);
    document.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('resize', pos);
      document.removeEventListener('pointerdown', dismiss, true);
      document.removeEventListener('keydown', onKey);
    };
  }, [outlineOpen]);

  useLayoutEffect(() => {
    if (!outlineSub || !outlineOpen) return;
    const anchor = outlineSub === 'weight' ? weightTrigger.current : dashesTrigger.current;
    const subPanel = outlineSubMenu.current;
    if (anchor && subPanel) positionRibbonPopup(anchor, subPanel, true);
  }, [outlineSub, outlineOpen]);

  function applyShapeColor(mode: 'fill' | 'border', value: string | undefined, transparency?: number) {
    const cleanTrans = transparency !== undefined && transparency > 0 ? transparency : undefined;
    if (selectedElement.kind === 'plotArea') {
      const current = chart.plotAreaStyle ?? {};
      if (mode === 'fill') {
        const { fillRgb: _prev, fillTransparency: _prevT, ...rest } = current;
        onUpdateChart({
          plotAreaStyle: value !== undefined
            ? { ...rest, fillRgb: value, ...(cleanTrans !== undefined ? { fillTransparency: cleanTrans } : {}) }
            : rest,
        });
      } else {
        const { borderRgb: _prev, borderTransparency: _prevT, ...rest } = current;
        onUpdateChart({
          plotAreaStyle: value !== undefined
            ? { ...rest, borderRgb: value, ...(cleanTrans !== undefined ? { borderTransparency: cleanTrans } : {}) }
            : rest,
        });
      }
      return;
    }
    if (selectedElement.kind === 'series') {
      onUpdateChart({
        series: chart.series.map(s => {
          if (s.id !== selectedElement.seriesId) return s;
          if (mode === 'fill') {
            const { fillRgb: _prev, fillTransparency: _prevT, ...rest } = s;
            return value && value !== 'none'
              ? { ...rest, fillRgb: value, ...(cleanTrans !== undefined ? { fillTransparency: cleanTrans } : {}) }
              : rest;
          }
          const { borderRgb: _prev, borderTransparency: _prevT, ...rest } = s;
          return value && value !== 'none'
            ? { ...rest, borderRgb: value, ...(cleanTrans !== undefined ? { borderTransparency: cleanTrans } : {}) }
            : rest;
        }),
      });
      return;
    }
    const current = chart.chartAreaStyle ?? {};
    if (mode === 'fill') {
      const { fillRgb: _prev, fillTransparency: _prevT, ...rest } = current;
      onUpdateChart({
        chartAreaStyle: value !== undefined
          ? { ...rest, fillRgb: value, ...(cleanTrans !== undefined ? { fillTransparency: cleanTrans } : {}) }
          : rest,
      });
    } else {
      const { borderRgb: _prev, borderTransparency: _prevT, ...rest } = current;
      onUpdateChart({
        chartAreaStyle: value !== undefined
          ? { ...rest, borderRgb: value, ...(cleanTrans !== undefined ? { borderTransparency: cleanTrans } : {}) }
          : rest,
      });
    }
  }

  function applyOutlineStroke(patch: { readonly width?: number; readonly dash?: ChartLineDash }) {
    if (selectedElement.kind === 'plotArea') {
      const current = chart.plotAreaStyle ?? {};
      onUpdateChart({
        plotAreaStyle: {
          ...current,
          ...(patch.width !== undefined && { borderWidth: patch.width }),
          ...(patch.dash !== undefined && { borderDash: patch.dash }),
        },
      });
      return;
    }
    if (selectedElement.kind === 'series') {
      onUpdateChart({
        series: chart.series.map(s => {
          if (s.id !== selectedElement.seriesId) return s;
          return {
            ...s,
            ...(patch.width !== undefined && { lineWidth: patch.width }),
            ...(patch.dash !== undefined && { lineDash: patch.dash }),
          };
        }),
      });
      return;
    }
    const current = chart.chartAreaStyle ?? {};
    onUpdateChart({
      chartAreaStyle: {
        ...current,
        ...(patch.width !== undefined && { borderWidth: patch.width }),
        ...(patch.dash !== undefined && { borderDash: patch.dash }),
      },
    });
  }

  function activeFillHex(): string | undefined {
    const raw = selectedElement.kind === 'plotArea'
      ? chart.plotAreaStyle?.fillRgb
      : selectedElement.kind === 'series'
        ? chart.series.find(s => s.id === selectedElement.seriesId)?.fillRgb
        : chart.chartAreaStyle?.fillRgb;
    return raw && raw !== 'none' ? raw.replace(/^#/, '') : undefined;
  }

  function activeFillTransparency(): number {
    if (selectedElement.kind === 'plotArea') return chart.plotAreaStyle?.fillTransparency ?? 0;
    if (selectedElement.kind === 'series') return chart.series.find(s => s.id === selectedElement.seriesId)?.fillTransparency ?? 0;
    return chart.chartAreaStyle?.fillTransparency ?? 0;
  }

  function activeOutlineInfo(): { readonly hex?: string; readonly transparency: number; readonly width: number; readonly dash: ChartLineDash } {
    if (selectedElement.kind === 'plotArea') {
      const rgb = chart.plotAreaStyle?.borderRgb;
      return {
        ...(rgb && rgb !== 'none' ? { hex: rgb.replace(/^#/, '') } : {}),
        transparency: chart.plotAreaStyle?.borderTransparency ?? 0,
        width: chart.plotAreaStyle?.borderWidth ?? 1,
        dash: chart.plotAreaStyle?.borderDash ?? 'solid',
      };
    }
    if (selectedElement.kind === 'series') {
      const ser = chart.series.find(s => s.id === selectedElement.seriesId);
      const rgb = ser?.borderRgb;
      return {
        ...(rgb && rgb !== 'none' ? { hex: rgb.replace(/^#/, '') } : {}),
        transparency: ser?.borderTransparency ?? 0,
        width: ser?.lineWidth ?? 2,
        dash: ser?.lineDash ?? 'solid',
      };
    }
    const rgb = chart.chartAreaStyle?.borderRgb;
    return {
      ...(rgb && rgb !== 'none' ? { hex: rgb.replace(/^#/, '') } : {}),
      transparency: chart.chartAreaStyle?.borderTransparency ?? 0,
      width: chart.chartAreaStyle?.borderWidth ?? 1,
      dash: chart.chartAreaStyle?.borderDash ?? 'solid',
    };
  }

  function commitDimension(which: 'width' | 'height') {
    const raw = Number(which === 'width' ? widthDraft : heightDraft);
    if (!Number.isFinite(raw)) {
      setWidthDraft(String(Math.round(chart.placement.width)));
      setHeightDraft(String(Math.round(chart.placement.height)));
      return;
    }
    const clamped = Math.round(Math.max(which === 'width' ? 120 : 90, Math.min(4096, raw)));
    if (which === 'width') {
      setWidthDraft(String(clamped));
      if (clamped !== Math.round(chart.placement.width)) onMoveResizeChart({ width: clamped });
    } else {
      setHeightDraft(String(clamped));
      if (clamped !== Math.round(chart.placement.height)) onMoveResizeChart({ height: clamped });
    }
  }

  const fillHex = activeFillHex();
  const outlineInfo = activeOutlineInfo();

  return (
    <>
      <fieldset>
        <legend>Current Selection</legend>
        <div className="ribbon-stack chart-format-selection">
          <select
            className="chart-format-select"
            aria-label="Chart Elements"
            value={choices.some(c => c.key === selectedKey) ? selectedKey : 'chartArea'}
            onChange={event => {
              const found = choices.find(c => c.key === event.currentTarget.value);
              if (found) onSelectElement(found.element);
            }}
          >
            {choices.map(choice => (
              <option key={choice.key} value={choice.key}>{choice.label}</option>
            ))}
          </select>
          <button type="button" className="ribbon-command" onClick={() => onOpenFormatPane(selectedElement)}>
            <FormatSelectionIcon />
            Format Selection
          </button>
          <button type="button" className="ribbon-command" onClick={onResetToStyle}>
            <ResetStyleIcon />
            Reset to Match Style
          </button>
        </div>
      </fieldset>

      <fieldset>
        <legend>Shape Styles</legend>
        <div className="ribbon-stack">
          <button
            ref={fillTrigger}
            type="button"
            className="ribbon-command"
            aria-label="Shape Fill"
            aria-haspopup="menu"
            aria-expanded={fillOpen}
            aria-controls={fillOpen ? fillId : undefined}
            onClick={() => {
              setOutlineOpen(false);
              setFillOpen(o => !o);
            }}
          >
            <ShapeFillIcon color={fillHex ? '#' + fillHex : undefined} />
            Shape Fill
            <span className="ribbon-chevron" aria-hidden="true" />
          </button>

          {fillOpen && createPortal(
            <div
              ref={fillMenu}
              id={fillId}
              role="group"
              aria-label="Shape Fill"
              className="ribbon-palette chart-shape-palette"
            >
            <RibbonColorPalette
              value={fillHex}
              topAction={{
                label: 'Automatic',
                onSelect: () => {
                  applyShapeColor('fill', undefined);
                  setFillOpen(false);
                },
              }}
              onSelect={hex => {
                applyShapeColor('fill', '#' + hex);
                setFillOpen(false);
              }}
              moreColorsLabel="More Fill Colors…"
              onMoreColors={() => {
                setFillOpen(false);
                setFillCustomOpen(true);
              }}
              footerSlot={
                <button
                  type="button"
                  className="ribbon-palette-action"
                  onClick={() => {
                    applyShapeColor('fill', 'none');
                    setFillOpen(false);
                  }}
                >
                  No Fill
                </button>
              }
            />
            </div>,
            document.body,
          )}

          {fillCustomOpen && (
            <ColorPickerDialog
              label="More Fill Colors"
              value={fillHex}
              transparency={activeFillTransparency()}
              automatic={false}
              ribbon
              customOnly
              recentColors={recentFillColors}
              onClose={() => setFillCustomOpen(false)}
              onChange={(hex, custom, trans) => {
                if (hex && custom) setRecentFillColors(c => [hex, ...c.filter(x => x !== hex)].slice(0, 8));
                applyShapeColor('fill', hex ? '#' + hex : undefined, trans);
                setFillCustomOpen(false);
              }}
            />
          )}

          <button
            ref={outlineTrigger}
            type="button"
            className="ribbon-command"
            aria-label="Shape Outline"
            aria-haspopup="menu"
            aria-expanded={outlineOpen}
            aria-controls={outlineOpen ? outlineId : undefined}
            onClick={() => {
              setFillOpen(false);
              setOutlineOpen(o => !o);
            }}
          >
            <ShapeOutlineIcon color={outlineInfo.hex ? '#' + outlineInfo.hex : undefined} />
            Shape Outline
            <span className="ribbon-chevron" aria-hidden="true" />
          </button>

          {outlineOpen && createPortal(
            <>
              <div
                ref={outlineMenu}
                id={outlineId}
                role="group"
                aria-label="Shape Outline"
                className="ribbon-palette chart-shape-palette"
              >
                <RibbonColorPalette
                  value={outlineInfo.hex}
                  topAction={{
                    label: 'Automatic',
                    onSelect: () => {
                      applyShapeColor('border', undefined);
                      setOutlineOpen(false);
                    },
                  }}
                  onSelect={hex => {
                    applyShapeColor('border', '#' + hex);
                    setOutlineOpen(false);
                  }}
                  moreColorsLabel="More Outline Colors…"
                  onMoreColors={() => {
                    setOutlineOpen(false);
                    setOutlineCustomOpen(true);
                  }}
                  footerSlot={
                    <button
                      type="button"
                      className="ribbon-palette-action"
                      onClick={() => {
                        applyShapeColor('border', 'none');
                        setOutlineOpen(false);
                      }}
                    >
                      No Outline
                    </button>
                  }
                />
                <div className="ribbon-flyout-divider">
                  <button
                    ref={weightTrigger}
                    type="button"
                    className="ribbon-palette-action chart-outline-subtrigger has-icon"
                    aria-haspopup="menu"
                    aria-expanded={outlineSub === 'weight'}
                    onMouseEnter={() => setOutlineSub('weight')}
                    onClick={() => setOutlineSub('weight')}
                  >
                    <span className="ribbon-palette-action-icon" aria-hidden="true"><WeightIcon /></span>
                    <span>Weight</span>
                    <span className="ribbon-submenu-chevron" aria-hidden="true" />
                  </button>
                  <button
                    ref={dashesTrigger}
                    type="button"
                    className="ribbon-palette-action chart-outline-subtrigger has-icon"
                    aria-haspopup="menu"
                    aria-expanded={outlineSub === 'dashes'}
                    onMouseEnter={() => setOutlineSub('dashes')}
                    onClick={() => setOutlineSub('dashes')}
                  >
                    <span className="ribbon-palette-action-icon" aria-hidden="true"><DashesIcon /></span>
                    <span>Dashes</span>
                    <span className="ribbon-submenu-chevron" aria-hidden="true" />
                  </button>
                </div>
              </div>

              {outlineSub && (
                <div
                  ref={outlineSubMenu}
                  role="menu"
                  aria-label={outlineSub === 'weight' ? 'Outline Weight' : 'Outline Dashes'}
                  className="ribbon-flyout chart-outline-submenu"
                >
                    {outlineSub === 'weight'
                      ? (
                        <RibbonWeightSubmenu
                          currentWeight={outlineInfo.width}
                          onSelectWeight={pt => {
                            applyOutlineStroke({ width: pt });
                            setOutlineOpen(false);
                          }}
                          footerLabel="More Lines…"
                          onFooterAction={() => {
                            setOutlineOpen(false);
                            onOpenFormatPane(selectedElement);
                          }}
                        />
                      )
                      : outlineDashes.map(d => (
                      <button
                        key={d.id}
                        type="button"
                        role="menuitemradio"
                        aria-checked={outlineInfo.dash === d.id}
                        aria-label={d.label}
                        onClick={() => {
                          applyOutlineStroke({ dash: d.id });
                          setOutlineOpen(false);
                        }}
                      >
                        <svg width="110" height="12" viewBox="0 0 110 12" aria-hidden="true">
                          <line
                            x1="2"
                            y1="6"
                            x2="108"
                            y2="6"
                            stroke="currentColor"
                            strokeWidth="2"
                            strokeDasharray={dashArrayFor(d.id, 2)}
                          />
                        </svg>
                      </button>
                    ))}
                  {outlineSub === 'dashes' && (
                    <div className="ribbon-flyout-divider" role="none">
                      <button
                        type="button"
                        role="menuitem"
                        className="ribbon-weight-footer"
                        onClick={() => {
                          setOutlineOpen(false);
                          onOpenFormatPane(selectedElement);
                        }}
                      >
                        <span className="ribbon-palette-action-icon" aria-hidden="true"><MoreLinesIcon /></span>
                        <span>More Lines…</span>
                      </button>
                    </div>
                  )}
                </div>
              )}
            </>,
            document.body,
          )}

          {outlineCustomOpen && (
            <ColorPickerDialog
              label="More Outline Colors"
              value={outlineInfo.hex}
              transparency={outlineInfo.transparency}
              automatic
              ribbon
              customOnly
              recentColors={recentOutlineColors}
              onClose={() => setOutlineCustomOpen(false)}
              onChange={(hex, custom, trans) => {
                if (hex && custom) setRecentOutlineColors(c => [hex, ...c.filter(x => x !== hex)].slice(0, 8));
                applyShapeColor('border', hex ? '#' + hex : undefined, trans);
                setOutlineCustomOpen(false);
              }}
            />
          )}
        </div>
      </fieldset>

      <fieldset disabled={isChartSheet}>
        <legend>Arrange</legend>
        <RibbonLargeSplitButton
          primaryLabel="Bring Forward"
          primaryTitle="Bring Forward"
          iconNode={<BringForwardIcon size={28} />}
          onPrimaryClick={() => onReorderChart('bringForward')}
          menuLabel="Bring Forward options"
          captionLines={['Bring', 'Forward']}
          items={[
            { label: 'Bring Forward', iconNode: <BringForwardIcon size={20} />, select: () => onReorderChart('bringForward') },
            { label: 'Bring to Front', iconNode: <BringToFrontIcon size={20} />, select: () => onReorderChart('bringToFront') },
          ]}
        />
        <RibbonLargeSplitButton
          primaryLabel="Send Backward"
          primaryTitle="Send Backward"
          iconNode={<SendBackwardIcon size={28} />}
          onPrimaryClick={() => onReorderChart('sendBackward')}
          menuLabel="Send Backward options"
          captionLines={['Send', 'Backward']}
          items={[
            { label: 'Send Backward', iconNode: <SendBackwardIcon size={20} />, select: () => onReorderChart('sendBackward') },
            { label: 'Send to Back', iconNode: <SendToBackIcon size={20} />, select: () => onReorderChart('sendToBack') },
          ]}
        />
      </fieldset>

      <fieldset disabled={isChartSheet}>
        <legend>Size</legend>
        <div className="ribbon-stack chart-format-size">
          <label>
            <span>Height:</span>
            <input
              type="number"
              min={90}
              max={4096}
              aria-label="Height"
              value={heightDraft}
              onChange={event => setHeightDraft(event.currentTarget.value)}
              onBlur={() => commitDimension('height')}
              onKeyDown={event => { if (event.key === 'Enter') commitDimension('height'); }}
            />
            <span className="chart-size-unit">px</span>
          </label>
          <label>
            <span>Width:</span>
            <input
              type="number"
              min={120}
              max={4096}
              aria-label="Width"
              value={widthDraft}
              onChange={event => setWidthDraft(event.currentTarget.value)}
              onBlur={() => commitDimension('width')}
              onKeyDown={event => { if (event.key === 'Enter') commitDimension('width'); }}
            />
            <span className="chart-size-unit">px</span>
          </label>
        </div>
      </fieldset>
    </>
  );
}
