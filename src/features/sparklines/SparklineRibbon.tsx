import { useEffect, useId, useLayoutEffect, useRef, useState, type KeyboardEvent } from 'react';
import { createPortal } from 'react-dom';
import type { SparklineColorKey, SparklineColors, SparklineGroup, SparklineType } from '../../core/sparkline';
import type { SparklineGroupPatch } from '../../application/sparkline-commands';
import { PagerChevronIcon } from '../drawings/DrawingRibbonShared';
import { ColorPalette, ColorPickerDialog, ribbonColors, standards } from '../formatting/ColorControl';
import { positionRibbonPopup, RibbonFlyout, type RibbonItem } from '../shell/RibbonFlyout';
import { ColumnSparklineGlyph, LineSparklineGlyph, WinLossSparklineGlyph } from './InsertSparklinesRibbon';

export interface SparklineStylePreset {
  readonly id: string;
  readonly label: string;
  readonly colors: SparklineColors;
}

export const sparklineStylePresets: readonly SparklineStylePreset[] = Object.freeze([
  { id: 'accent1', label: 'Sparkline Style Accent 1, Darker 25%', colors: { series: '5B9BD5', negative: 'E05A5A', high: 'FFC000', low: 'E05A5A', first: '70AD47', last: '70AD47', markers: '5B9BD5', axis: '8E96A4' } },
  { id: 'accent2', label: 'Sparkline Style Accent 2, Darker 25%', colors: { series: 'ED7D31', negative: '4EA1FF', high: 'FFD966', low: 'E05A5A', first: 'A9D08E', last: 'A9D08E', markers: 'ED7D31', axis: '8E96A4' } },
  { id: 'accent3', label: 'Sparkline Style Accent 3, Darker 25%', colors: { series: 'A5A5A5', negative: 'E05A5A', high: '5B9BD5', low: 'E05A5A', first: '70AD47', last: '70AD47', markers: 'D9D9D9', axis: '8E96A4' } },
  { id: 'accent4', label: 'Sparkline Style Accent 4, Darker 25%', colors: { series: 'FFC000', negative: 'E05A5A', high: '70AD47', low: 'E05A5A', first: '5B9BD5', last: '5B9BD5', markers: 'FFC000', axis: '8E96A4' } },
  { id: 'accent5', label: 'Sparkline Style Accent 5, Darker 25%', colors: { series: '4472C4', negative: 'FF6B6B', high: 'FFE066', low: 'FF6B6B', first: '63E6BE', last: '63E6BE', markers: '74C0FC', axis: '8E96A4' } },
  { id: 'accent6', label: 'Sparkline Style Accent 6, Darker 25%', colors: { series: '70AD47', negative: 'E05A5A', high: 'FFC000', low: 'E05A5A', first: '5B9BD5', last: '5B9BD5', markers: 'A9D08E', axis: '8E96A4' } },
  { id: 'colorful1', label: 'Sparkline Style Colorful #1', colors: { series: '38BDF8', negative: 'F87171', high: 'FACC15', low: 'F87171', first: '4ADE80', last: '4ADE80', markers: '38BDF8', axis: '94A3B8' } },
  { id: 'colorful2', label: 'Sparkline Style Colorful #2', colors: { series: 'A78BFA', negative: 'FB7185', high: 'FDE047', low: 'FB7185', first: '34D399', last: '34D399', markers: 'C4B5FD', axis: '94A3B8' } },
  { id: 'colorful3', label: 'Sparkline Style Colorful #3', colors: { series: '2DD4BF', negative: 'FB923C', high: 'FACC15', low: 'FB923C', first: '60A5FA', last: '60A5FA', markers: '5EEAD4', axis: '94A3B8' } },
  { id: 'colorful4', label: 'Sparkline Style Colorful #4', colors: { series: 'F472B6', negative: '60A5FA', high: 'FACC15', low: 'F87171', first: '4ADE80', last: '4ADE80', markers: 'F9A8D4', axis: '94A3B8' } },
  { id: 'dark1', label: 'Sparkline Style Dark #1', colors: { series: 'E2E8F0', negative: 'EF4444', high: 'F59E0B', low: 'EF4444', first: '22C55E', last: '22C55E', markers: 'E2E8F0', axis: '64748B' } },
  { id: 'dark2', label: 'Sparkline Style Dark #2', colors: { series: '93C5FD', negative: 'F43F5E', high: 'FDE047', low: 'F43F5E', first: '86EFAC', last: '86EFAC', markers: 'BFDBFE', axis: '64748B' } },
]);

export const sparklineWeightPresets: readonly number[] = Object.freeze([0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6]);

export interface SparklineRibbonProps {
  readonly group: SparklineGroup;
  readonly canGroup: boolean;
  readonly canUngroup: boolean;
  readonly onUpdateGroup: (patch: SparklineGroupPatch) => void;
  readonly onOpenEditGroupData: () => void;
  readonly onOpenEditSingleData: () => void;
  readonly onOpenHiddenEmpty: () => void;
  readonly onOpenDateAxis: () => void;
  readonly onOpenCustomAxis: (bound: 'min' | 'max') => void;
  readonly onGroup: () => void;
  readonly onUngroup: () => void;
  readonly onClear: (scope: 'selected' | 'groups') => void;
}

function EditDataGlyph({ size = 28 }: { readonly size?: number }) {
  return (
    <svg className="ribbon-glyph" width={size} height={size} viewBox="0 0 28 28" aria-hidden="true">
      <rect x="4" y="5" width="18" height="16" fill="none" stroke="#b0b6c0" strokeWidth="1.4" />
      <polyline points="6,16 10,12 14,15 19,9" fill="none" stroke="#4ea1ff" strokeWidth="1.8" />
      <path d="M16 21 L23 14 L25 16 L18 23 L15 24 Z" fill="#4ea1ff" stroke="#182230" strokeWidth="0.9" />
    </svg>
  );
}

function GroupSparklinesGlyph() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 16 16" aria-hidden="true">
      <rect x="2" y="2" width="7" height="7" fill="none" stroke="#b0b6c0" strokeWidth="1.3" />
      <rect x="7" y="7" width="7" height="7" fill="none" stroke="#4ea1ff" strokeWidth="1.3" />
    </svg>
  );
}

function UngroupSparklinesGlyph() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 16 16" aria-hidden="true">
      <rect x="1.5" y="1.5" width="5.5" height="5.5" fill="none" stroke="#b0b6c0" strokeWidth="1.3" strokeDasharray="2 1.2" />
      <rect x="9" y="9" width="5.5" height="5.5" fill="none" stroke="#b0b6c0" strokeWidth="1.3" strokeDasharray="2 1.2" />
    </svg>
  );
}

function AxisGlyph() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 28 28" aria-hidden="true">
      <path d="M4 18 H24 M6 5 V21" stroke="#b0b6c0" strokeWidth="1.5" fill="none" />
      <path d="M9 18 V21 M14 18 V21 M19 18 V21 M23 18 V21" stroke="#b0b6c0" strokeWidth="1.2" />
      <polyline points="7,14 12,8 17,12 22,7" fill="none" stroke="#4ea1ff" strokeWidth="1.8" />
    </svg>
  );
}

function MarkerColorGlyph() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 16 16" aria-hidden="true">
      <rect x="2" y="2" width="5.5" height="5.5" fill="#4ea1ff" />
      <rect x="8.5" y="2" width="5.5" height="5.5" fill="#ffc000" />
      <rect x="2" y="8.5" width="5.5" height="5.5" fill="#e05a5a" />
      <rect x="8.5" y="8.5" width="5.5" height="5.5" fill="#70ad47" />
    </svg>
  );
}

function PresetPreviewSvg({ type, colors }: { readonly type: SparklineType; readonly colors: SparklineColors }) {
  const series = `#${colors.series ?? '5B9BD5'}`;
  const high = `#${colors.high ?? 'FFC000'}`;
  const neg = `#${colors.negative ?? 'E05A5A'}`;
  if (type === 'column') {
    return (
      <svg width="44" height="22" viewBox="0 0 44 22" aria-hidden="true">
        <rect x="3" y="10" width="5" height="9" fill={series} />
        <rect x="11" y="5" width="5" height="14" fill={high} />
        <rect x="19" y="13" width="5" height="6" fill={neg} />
        <rect x="27" y="7" width="5" height="12" fill={series} />
        <rect x="35" y="11" width="5" height="8" fill={series} />
      </svg>
    );
  }
  if (type === 'stacked') {
    return (
      <svg width="44" height="22" viewBox="0 0 44 22" aria-hidden="true">
        <rect x="3" y="5" width="5" height="6" fill={series} />
        <rect x="11" y="5" width="5" height="6" fill={series} />
        <rect x="19" y="11" width="5" height="6" fill={neg} />
        <rect x="27" y="11" width="5" height="6" fill={neg} />
        <rect x="35" y="5" width="5" height="6" fill={series} />
      </svg>
    );
  }
  return (
    <svg width="44" height="22" viewBox="0 0 44 22" aria-hidden="true">
      <polyline points="3,15 11,7 19,16 28,9 36,13 41,5" fill="none" stroke={series} strokeWidth="1.6" />
      <rect x="39.5" y="3.5" width="3" height="3" fill={high} />
    </svg>
  );
}

function SparklineColorFlyout({
  group,
  onUpdateGroup,
}: {
  readonly group: SparklineGroup;
  readonly onUpdateGroup: (patch: SparklineGroupPatch) => void;
}) {
  const id = useId();
  const [open, setOpen] = useState(false);
  const [weightOpen, setWeightOpen] = useState(false);
  const [pickerOpen, setPickerOpen] = useState(false);
  const trigger = useRef<HTMLButtonElement>(null);
  const panel = useRef<HTMLDivElement>(null);
  const weightTrigger = useRef<HTMLButtonElement>(null);
  const weightPanel = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    if (!open) return;
    const button = trigger.current!;
    const menu = panel.current!;
    const position = () => positionRibbonPopup(button, menu);
    function dismiss(event: PointerEvent | FocusEvent) {
      const target = event.target as Node;
      if (!menu.contains(target) && !weightPanel.current?.contains(target) && !button.contains(target)) {
        setOpen(false);
        setWeightOpen(false);
      }
    }
    position();
    menu.querySelector('button')?.focus({ preventScroll: true });
    window.addEventListener('resize', position);
    document.addEventListener('pointerdown', dismiss);
    document.addEventListener('focusin', dismiss);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('pointerdown', dismiss);
      document.removeEventListener('focusin', dismiss);
    };
  }, [open]);

  useLayoutEffect(() => {
    if (!weightOpen || !weightTrigger.current || !weightPanel.current) return;
    const anchor = weightTrigger.current;
    const menu = weightPanel.current;
    const position = () => positionRibbonPopup(anchor, menu, true);
    position();
    menu.querySelector('button')?.focus({ preventScroll: true });
    window.addEventListener('resize', position);
    return () => window.removeEventListener('resize', position);
  }, [weightOpen]);

  function setSeriesColor(color?: string) {
    const nextColors: SparklineColors = { ...(group.colors ?? {}) };
    if (color) {
      onUpdateGroup({ colors: { ...nextColors, series: color } });
    } else {
      const { series: _removed, ...rest } = nextColors;
      onUpdateGroup({ colors: Object.keys(rest).length ? rest : undefined });
    }
    setOpen(false);
    setWeightOpen(false);
    trigger.current?.focus();
  }

  function setWeight(weight: number) {
    onUpdateGroup({ lineWeight: weight });
    setOpen(false);
    setWeightOpen(false);
    trigger.current?.focus();
  }

  const currentWeight = group.lineWeight ?? 0.75;
  const currentSeries = group.colors?.series;

  return (
    <>
      <button
        type="button"
        ref={trigger}
        className="ribbon-command"
        aria-label="Sparkline Color"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? id : undefined}
        onClick={() => { setOpen(prev => !prev); setWeightOpen(false); }}
      >
        <span
          className="sparkline-color-swatch"
          aria-hidden="true"
          style={{ background: `#${currentSeries ?? '5B9BD5'}` }}
        />
        Sparkline Color
        <span className="ribbon-chevron" aria-hidden="true" />
      </button>
      {open && createPortal(
        <>
          <div
            ref={panel}
            id={id}
            role="menu"
            aria-label="Sparkline Color"
            className="ribbon-palette sparkline-color-menu"
            onKeyDown={(event: KeyboardEvent<HTMLDivElement>) => {
              if (event.key === 'Escape') {
                event.preventDefault();
                setOpen(false);
                setWeightOpen(false);
                trigger.current?.focus();
              }
            }}
          >
            <button type="button" className="ribbon-palette-action" onClick={() => setSeriesColor(undefined)}>
              Automatic
            </button>
            <fieldset className="ribbon-theme-colors">
              <legend>Theme Colors</legend>
              <ColorPalette colors={ribbonColors} value={currentSeries} onChange={setSeriesColor} />
            </fieldset>
            <fieldset>
              <legend>Standard Colors</legend>
              <ColorPalette colors={standards} value={currentSeries} onChange={setSeriesColor} />
            </fieldset>
            <button
              type="button"
              className="ribbon-palette-action"
              onClick={() => { setOpen(false); setWeightOpen(false); setPickerOpen(true); }}
            >
              More Colors...
            </button>
            <div className="ribbon-flyout-divider">
              <button
                ref={weightTrigger}
                type="button"
                role="menuitem"
                className="ribbon-palette-action sparkline-submenu-row"
                aria-haspopup="menu"
                aria-expanded={weightOpen}
                disabled={group.type !== 'line'}
                onClick={() => setWeightOpen(prev => !prev)}
                onKeyDown={event => {
                  if (event.key === 'ArrowRight' && group.type === 'line') {
                    event.preventDefault();
                    setWeightOpen(true);
                  }
                }}
              >
                <span>Weight</span>
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            </div>
          </div>
          {weightOpen && (
            <div
              ref={weightPanel}
              role="menu"
              aria-label="Weight"
              className="ribbon-flyout"
              onKeyDown={event => {
                if (event.key === 'Escape' || event.key === 'ArrowLeft') {
                  event.preventDefault();
                  setWeightOpen(false);
                  weightTrigger.current?.focus();
                } else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
                  event.preventDefault();
                  const buttons = [...event.currentTarget.querySelectorAll('button')];
                  const idx = buttons.indexOf(document.activeElement as HTMLButtonElement);
                  const next = (idx + buttons.length + (event.key === 'ArrowDown' ? 1 : -1)) % buttons.length;
                  buttons[next]?.focus();
                }
              }}
            >
              {sparklineWeightPresets.map(w => (
                <button
                  key={w}
                  type="button"
                  role="menuitemcheckbox"
                  aria-checked={Math.abs(currentWeight - w) < 0.01}
                  onClick={() => setWeight(w)}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true">
                    {Math.abs(currentWeight - w) < 0.01 && <span className="ribbon-flyout-check">✓</span>}
                  </span>
                  <span className="ribbon-flyout-label">{w} pt</span>
                </button>
              ))}
            </div>
          )}
        </>,
        document.body,
      )}
      {pickerOpen && (
        <ColorPickerDialog
          customOnly
          ribbon
          automatic
          label="Sparkline Color"
          value={currentSeries}
          recentColors={[]}
          onChange={color => setSeriesColor(color)}
          onClose={() => { setPickerOpen(false); trigger.current?.focus(); }}
        />
      )}
    </>
  );
}

const markerColorEntries: readonly { readonly key: SparklineColorKey; readonly label: string }[] = [
  { key: 'negative', label: 'Negative Points' },
  { key: 'markers', label: 'Markers' },
  { key: 'high', label: 'High Point' },
  { key: 'low', label: 'Low Point' },
  { key: 'first', label: 'First Point' },
  { key: 'last', label: 'Last Point' },
];

function MarkerColorFlyout({
  group,
  onUpdateGroup,
}: {
  readonly group: SparklineGroup;
  readonly onUpdateGroup: (patch: SparklineGroupPatch) => void;
}) {
  const id = useId();
  const [open, setOpen] = useState(false);
  const [activeKey, setActiveKey] = useState<{ key: SparklineColorKey; label: string; anchor: HTMLButtonElement }>();
  const [pickerTarget, setPickerTarget] = useState<{ key: SparklineColorKey; label: string }>();
  const trigger = useRef<HTMLButtonElement>(null);
  const panel = useRef<HTMLDivElement>(null);
  const palettePanel = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    if (!open) return;
    const button = trigger.current!;
    const menu = panel.current!;
    const position = () => positionRibbonPopup(button, menu);
    function dismiss(event: PointerEvent | FocusEvent) {
      const target = event.target as Node;
      if (!menu.contains(target) && !palettePanel.current?.contains(target) && !button.contains(target)) {
        setOpen(false);
        setActiveKey(undefined);
      }
    }
    position();
    menu.querySelector('button')?.focus({ preventScroll: true });
    window.addEventListener('resize', position);
    document.addEventListener('pointerdown', dismiss);
    document.addEventListener('focusin', dismiss);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('pointerdown', dismiss);
      document.removeEventListener('focusin', dismiss);
    };
  }, [open]);

  useLayoutEffect(() => {
    if (!activeKey || !palettePanel.current) return;
    const menu = palettePanel.current;
    const position = () => positionRibbonPopup(activeKey.anchor, menu, true);
    position();
    menu.querySelector('button')?.focus({ preventScroll: true });
    window.addEventListener('resize', position);
    return () => window.removeEventListener('resize', position);
  }, [activeKey]);

  function setMarkerColor(key: SparklineColorKey, color?: string) {
    const nextColors: Record<string, string> = { ...(group.colors ?? {}) };
    if (color) {
      nextColors[key] = color;
    } else {
      delete nextColors[key];
    }
    onUpdateGroup({ colors: Object.keys(nextColors).length ? (nextColors as SparklineColors) : undefined });
    setOpen(false);
    setActiveKey(undefined);
    trigger.current?.focus();
  }

  return (
    <>
      <button
        type="button"
        ref={trigger}
        className="ribbon-command"
        aria-label="Marker Color"
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? id : undefined}
        onClick={() => { setOpen(prev => !prev); setActiveKey(undefined); }}
      >
        <MarkerColorGlyph />
        Marker Color
        <span className="ribbon-chevron" aria-hidden="true" />
      </button>
      {open && createPortal(
        <>
          <div
            ref={panel}
            id={id}
            role="menu"
            aria-label="Marker Color"
            className="ribbon-flyout"
            onKeyDown={event => {
              if (event.key === 'Escape') {
                event.preventDefault();
                setOpen(false);
                setActiveKey(undefined);
                trigger.current?.focus();
                return;
              }
              const buttons = [...event.currentTarget.querySelectorAll('button')];
              const idx = buttons.indexOf(document.activeElement as HTMLButtonElement);
              if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
                event.preventDefault();
                const next = (idx + buttons.length + (event.key === 'ArrowDown' ? 1 : -1)) % buttons.length;
                buttons[next]?.focus();
              } else if (event.key === 'ArrowRight' && idx >= 0) {
                event.preventDefault();
                const entry = markerColorEntries[idx]!;
                setActiveKey({ key: entry.key, label: entry.label, anchor: buttons[idx]! });
              }
            }}
          >
            {markerColorEntries.map((entry, idx) => (
              <div key={entry.key} role="none" className={idx === 2 ? 'ribbon-flyout-divider' : undefined}>
                <button
                  type="button"
                  role="menuitem"
                  aria-haspopup="menu"
                  aria-expanded={activeKey?.key === entry.key}
                  onClick={event => setActiveKey({ key: entry.key, label: entry.label, anchor: event.currentTarget })}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true">
                    <span
                      className="sparkline-color-swatch"
                      style={{ background: `#${group.colors?.[entry.key] ?? (entry.key === 'negative' || entry.key === 'low' ? 'E05A5A' : entry.key === 'high' ? 'FFC000' : entry.key === 'first' || entry.key === 'last' ? '70AD47' : '5B9BD5')}` }}
                    />
                  </span>
                  <span className="ribbon-flyout-label">{entry.label}</span>
                  <span className="ribbon-submenu-chevron" aria-hidden="true" />
                </button>
              </div>
            ))}
          </div>
          {activeKey && (
            <div
              ref={palettePanel}
              role="menu"
              aria-label={activeKey.label}
              className="ribbon-palette"
              onKeyDown={event => {
                if (event.key === 'Escape' || event.key === 'ArrowLeft') {
                  event.preventDefault();
                  const anchor = activeKey.anchor;
                  setActiveKey(undefined);
                  anchor.focus();
                }
              }}
            >
              <button
                type="button"
                className="ribbon-palette-action"
                onClick={() => setMarkerColor(activeKey.key, undefined)}
              >
                Automatic
              </button>
              <fieldset className="ribbon-theme-colors">
                <legend>Theme Colors</legend>
                <ColorPalette
                  colors={ribbonColors}
                  value={group.colors?.[activeKey.key]}
                  onChange={color => setMarkerColor(activeKey.key, color)}
                />
              </fieldset>
              <fieldset>
                <legend>Standard Colors</legend>
                <ColorPalette
                  colors={standards}
                  value={group.colors?.[activeKey.key]}
                  onChange={color => setMarkerColor(activeKey.key, color)}
                />
              </fieldset>
              <button
                type="button"
                className="ribbon-palette-action"
                onClick={() => {
                  const target = { key: activeKey.key, label: activeKey.label };
                  setOpen(false);
                  setActiveKey(undefined);
                  setPickerTarget(target);
                }}
              >
                More Colors...
              </button>
            </div>
          )}
        </>,
        document.body,
      )}
      {pickerTarget && (
        <ColorPickerDialog
          customOnly
          ribbon
          automatic
          label={pickerTarget.label}
          value={group.colors?.[pickerTarget.key]}
          recentColors={[]}
          onChange={color => setMarkerColor(pickerTarget.key, color)}
          onClose={() => { setPickerTarget(undefined); trigger.current?.focus(); }}
        />
      )}
    </>
  );
}

export function SparklineRibbon({
  group,
  canGroup,
  canUngroup,
  onUpdateGroup,
  onOpenEditGroupData,
  onOpenEditSingleData,
  onOpenHiddenEmpty,
  onOpenDateAxis,
  onOpenCustomAxis,
  onGroup,
  onUngroup,
  onClear,
}: SparklineRibbonProps) {
  const stylesPerPage = 6;
  const totalStylePages = Math.max(1, Math.ceil(sparklineStylePresets.length / stylesPerPage));
  const [stylePage, setStylePage] = useState(0);
  const [moreStylesOpen, setMoreStylesOpen] = useState(false);
  const styleBoxRef = useRef<HTMLDivElement>(null);
  const moreStylesBtnRef = useRef<HTMLButtonElement>(null);
  const moreMenuRef = useRef<HTMLDivElement>(null);
  const moreStylesId = useId();
  const visiblePresets = sparklineStylePresets.slice(
    stylePage * stylesPerPage,
    stylePage * stylesPerPage + stylesPerPage,
  );

  useLayoutEffect(() => {
    if (!moreStylesOpen || !styleBoxRef.current || !moreMenuRef.current) return;
    positionRibbonPopup(styleBoxRef.current, moreMenuRef.current);
  }, [moreStylesOpen]);

  useEffect(() => {
    if (!moreStylesOpen) return;
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (moreMenuRef.current?.contains(target) || moreStylesBtnRef.current?.contains(target)) return;
      setMoreStylesOpen(false);
    };
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        setMoreStylesOpen(false);
        moreStylesBtnRef.current?.focus();
      }
    };
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [moreStylesOpen]);

  const editDataItems: readonly RibbonItem[] = [
    { label: 'Edit Group Location & Data...', iconNode: <EditDataGlyph size={18} />, select: onOpenEditGroupData },
    { label: "Edit Single Sparkline's Data...", select: onOpenEditSingleData },
    { label: 'Hidden & Empty Cells...', divider: true, select: onOpenHiddenEmpty },
  ];

  const minType = group.minAxisType ?? 'individual';
  const maxType = group.maxAxisType ?? 'individual';
  const axisItems: readonly RibbonItem[] = [
    {
      label: 'General Axis Type',
      group: 'Horizontal Axis Options',
      checked: !group.dateAxis,
      select: () => onUpdateGroup({ dateAxis: false, dateAxisRange: undefined }),
    },
    {
      label: 'Date Axis Type...',
      group: 'Horizontal Axis Options',
      checked: group.dateAxis === true,
      select: onOpenDateAxis,
    },
    {
      label: 'Show Axis',
      group: 'Horizontal Axis Options',
      divider: true,
      checked: group.displayXAxis === true,
      select: () => onUpdateGroup({ displayXAxis: !group.displayXAxis }),
    },
    {
      label: 'Plot Data Right-to-Left',
      group: 'Horizontal Axis Options',
      checked: group.rightToLeft === true,
      select: () => onUpdateGroup({ rightToLeft: !group.rightToLeft }),
    },
    {
      label: 'Automatic for Each Sparkline',
      group: 'Vertical Axis Minimum Value Options',
      checked: minType === 'individual',
      select: () => onUpdateGroup({ minAxisType: 'individual', manualMin: undefined }),
    },
    {
      label: 'Same for All Sparklines',
      group: 'Vertical Axis Minimum Value Options',
      checked: minType === 'group',
      select: () => onUpdateGroup({ minAxisType: 'group', manualMin: undefined }),
    },
    {
      label: 'Custom Value...',
      group: 'Vertical Axis Minimum Value Options',
      checked: minType === 'custom',
      select: () => onOpenCustomAxis('min'),
    },
    {
      label: 'Automatic for Each Sparkline',
      group: 'Vertical Axis Maximum Value Options',
      checked: maxType === 'individual',
      select: () => onUpdateGroup({ maxAxisType: 'individual', manualMax: undefined }),
    },
    {
      label: 'Same for All Sparklines',
      group: 'Vertical Axis Maximum Value Options',
      checked: maxType === 'group',
      select: () => onUpdateGroup({ maxAxisType: 'group', manualMax: undefined }),
    },
    {
      label: 'Custom Value...',
      group: 'Vertical Axis Maximum Value Options',
      checked: maxType === 'custom',
      select: () => onOpenCustomAxis('max'),
    },
  ];

  const clearItems: readonly RibbonItem[] = [
    { label: 'Clear Selected Sparklines', icon: 'Clear', select: () => onClear('selected') },
    { label: 'Clear Selected Sparkline Groups', icon: 'Clear', select: () => onClear('groups') },
  ];

  return (
    <>
      <fieldset>
        <legend>Sparkline</legend>
        <RibbonFlyout label="Edit Data" iconNode={<EditDataGlyph />} large items={editDataItems} />
      </fieldset>

      <fieldset>
        <legend>Type</legend>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-pressed={group.type === 'line'}
          onClick={() => onUpdateGroup({ type: 'line' })}
        >
          <LineSparklineGlyph />
          Line
        </button>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-pressed={group.type === 'column'}
          onClick={() => onUpdateGroup({ type: 'column' })}
        >
          <ColumnSparklineGlyph />
          Column
        </button>
        <button
          type="button"
          className="ribbon-command ribbon-large"
          aria-pressed={group.type === 'stacked'}
          onClick={() => onUpdateGroup({ type: 'stacked' })}
        >
          <WinLossSparklineGlyph />
          Win/Loss
        </button>
      </fieldset>

      <fieldset>
        <legend>Show</legend>
        <div className="sparkline-show-grid">
          <label>
            <input
              type="checkbox"
              checked={group.high === true}
              onChange={e => onUpdateGroup({ high: e.currentTarget.checked })}
            />
            High Point
          </label>
          <label>
            <input
              type="checkbox"
              checked={group.first === true}
              onChange={e => onUpdateGroup({ first: e.currentTarget.checked })}
            />
            First Point
          </label>
          <label>
            <input
              type="checkbox"
              checked={group.low === true}
              onChange={e => onUpdateGroup({ low: e.currentTarget.checked })}
            />
            Low Point
          </label>
          <label>
            <input
              type="checkbox"
              checked={group.last === true}
              onChange={e => onUpdateGroup({ last: e.currentTarget.checked })}
            />
            Last Point
          </label>
          <label>
            <input
              type="checkbox"
              checked={group.negative === true}
              onChange={e => onUpdateGroup({ negative: e.currentTarget.checked })}
            />
            Negative Points
          </label>
          <label>
            <input
              type="checkbox"
              checked={group.markers === true}
              onChange={e => onUpdateGroup({ markers: e.currentTarget.checked })}
            />
            Markers
          </label>
        </div>
      </fieldset>

      <fieldset>
        <legend>Style</legend>
        <div ref={styleBoxRef} className="shape-format-styles-box">
          <div className="shape-styles-gallery sparkline-styles-gallery" role="listbox" aria-label="Sparkline Styles">
            {visiblePresets.map(preset => (
              <button
                key={preset.id}
                type="button"
                role="option"
                aria-selected={group.stylePreset === preset.id}
                aria-label={preset.label}
                title={preset.label}
                className={'sparkline-style-swatch' + (group.stylePreset === preset.id ? ' selected' : '')}
                onClick={() => onUpdateGroup({ stylePreset: preset.id, colors: preset.colors })}
              >
                <PresetPreviewSvg type={group.type} colors={preset.colors} />
              </button>
            ))}
          </div>
          <div className="shape-format-gallery-pager" aria-label="Sparkline Styles navigation">
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Previous sparkline styles"
              disabled={stylePage <= 0}
              onClick={() => setStylePage(p => Math.max(0, p - 1))}
            >
              <PagerChevronIcon kind="up" />
            </button>
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Next sparkline styles"
              disabled={stylePage >= totalStylePages - 1}
              onClick={() => setStylePage(p => Math.min(totalStylePages - 1, p + 1))}
            >
              <PagerChevronIcon kind="down" />
            </button>
            <button
              ref={moreStylesBtnRef}
              type="button"
              className="shape-format-pager-btn"
              aria-label="More Sparkline Styles"
              aria-haspopup="menu"
              aria-expanded={moreStylesOpen}
              aria-controls={moreStylesOpen ? moreStylesId : undefined}
              onClick={() => setMoreStylesOpen(prev => !prev)}
            >
              <PagerChevronIcon kind="more" />
            </button>
          </div>
        </div>
        {moreStylesOpen && createPortal(
          <div
            ref={moreMenuRef}
            id={moreStylesId}
            role="menu"
            aria-label="More Sparkline Styles"
            className="ribbon-flyout sparkline-styles-more-popover"
          >
            {sparklineStylePresets.map(preset => (
              <button
                key={preset.id}
                type="button"
                role="menuitemradio"
                aria-checked={group.stylePreset === preset.id}
                aria-label={preset.label}
                title={preset.label}
                className={'sparkline-style-swatch' + (group.stylePreset === preset.id ? ' selected' : '')}
                onClick={() => {
                  setMoreStylesOpen(false);
                  onUpdateGroup({ stylePreset: preset.id, colors: preset.colors });
                }}
              >
                <PresetPreviewSvg type={group.type} colors={preset.colors} />
              </button>
            ))}
          </div>,
          document.body,
        )}
        <div className="ribbon-stack">
          <SparklineColorFlyout group={group} onUpdateGroup={onUpdateGroup} />
          <MarkerColorFlyout group={group} onUpdateGroup={onUpdateGroup} />
        </div>
      </fieldset>

      <fieldset>
        <legend>Group</legend>
        <RibbonFlyout label="Axis" iconNode={<AxisGlyph />} large items={axisItems} />
        <div className="ribbon-stack">
          <button
            type="button"
            className="ribbon-command"
            disabled={!canGroup}
            onClick={onGroup}
          >
            <GroupSparklinesGlyph />
            Group
          </button>
          <button
            type="button"
            className="ribbon-command"
            disabled={!canUngroup}
            onClick={onUngroup}
          >
            <UngroupSparklinesGlyph />
            Ungroup
          </button>
          <RibbonFlyout label="Clear" icon="Clear" items={clearItems} />
        </div>
      </fieldset>
    </>
  );
}
