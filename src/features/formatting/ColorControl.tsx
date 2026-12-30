import { useId, useMemo, useRef, useState, type PointerEvent as ReactPointerEvent, type ReactNode } from 'react';
import { DialogActions, DialogTabs, ModalDialog } from '../dialogs';
import { RibbonGlyph, useRibbonPopover } from '../shell/RibbonFlyout';
import { parseColor } from '../../core/formats/appearance';

const theme = ['FFFFFF', '000000', 'E7E6E6', '1F4E79', '5B9BD5', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646'];
export const standards = ['C00000', 'FF0000', 'FFC000', 'FFFF00', '92D050', '00B050', '00B0F0', '0070C0', '002060', '7030A0'];
const ribbonTheme = ['FFFFFF', '000000', 'E7E6E6', '0E2841', '156082', 'E97132', '196B24', '0F9ED5', 'A02B93', '4EA72E'];
const tints = [0, .68, .46, .24, .02, -.2];

function tintColor(rgb: string, tint: number) {
  return [0, 2, 4].map(index => {
    const channel = Number.parseInt(rgb.slice(index, index + 2), 16);
    const offset = tint >= 0 ? (255 - channel) * tint : channel * tint;
    return Math.round(channel + offset).toString(16).padStart(2, '0').toUpperCase();
  }).join('');
}

const themeColors = tints.flatMap(tint => theme.map(rgb => tintColor(rgb, tint)));
export const ribbonColors = ribbonTheme.concat(Array.from({ length: 5 }, (_, row) => ribbonTheme.map((rgb, column) =>
  tintColor(rgb, (column === 0 ? [-.05, -.15, -.25, -.35, -.5] : column === 1 ? [.5, .35, .25, .15, .05] :
    [.8, .6, .4, -.25, -.5])[row]!))).flat());

export function MoreColorsIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <path
        d="M8 1.5C4.4 1.5 1.5 4.2 1.5 7.5c0 3 2.5 5.4 5.5 5.4.8 0 1.3-.4 1.3-1.1 0-.4-.2-.8-.2-1.2 0-.6.5-1.1 1.2-1.1h1.6c2 0 3.6-1.4 3.6-3.3 0-2.7-2.9-4.7-6.5-4.7z"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.2"
      />
      <circle cx="5.2" cy="5.6" r="1.1" fill="#FF4D4F" />
      <circle cx="8" cy="4.2" r="1.1" fill="#FFC53D" />
      <circle cx="10.8" cy="5.6" r="1.1" fill="#52C41A" />
      <circle cx="4.6" cy="8.7" r="1.1" fill="#40A9FF" />
    </svg>
  );
}

export function WeightIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <rect x="2" y="2.5" width="12" height="1" fill="#40A9FF" />
      <rect x="2" y="5" width="12" height="1.8" fill="#40A9FF" />
      <rect x="2" y="8.2" width="12" height="2.4" fill="#40A9FF" />
      <rect x="2" y="12" width="12" height="3" fill="#40A9FF" />
    </svg>
  );
}

export function MoreLinesIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <rect x="1.5" y="2" width="13" height="11.5" rx="1" fill="none" stroke="currentColor" strokeWidth="1.1" />
      <line x1="3.5" y1="5" x2="12.5" y2="5" stroke="currentColor" strokeWidth="1" />
      <line x1="3.5" y1="7.7" x2="12.5" y2="7.7" stroke="currentColor" strokeWidth="1.2" strokeDasharray="2 1.5" />
      <line x1="3.5" y1="10.4" x2="12.5" y2="10.4" stroke="currentColor" strokeWidth="1.5" strokeDasharray="1 1.5" />
    </svg>
  );
}

export function DashesIcon() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <line x1="3" y1="7" x2="21" y2="7" stroke="currentColor" strokeWidth="1.5" />
      <line x1="3" y1="12" x2="21" y2="12" stroke="currentColor" strokeWidth="1.5" strokeDasharray="3 2" />
      <line x1="3" y1="17" x2="21" y2="17" stroke="currentColor" strokeWidth="1.5" strokeDasharray="6 2.5" />
    </svg>
  );
}

export function ColorPalette({ value, colors = [...themeColors, ...standards], onChange }: {
  value: string | undefined;
  colors?: readonly string[];
  onChange: (color: string) => void;
}) {
  return <div className="color-palette">
    {colors.map((color, index) => <button key={index} type="button" title={'#' + color} className="color-swatch"
      aria-label={'Color #' + color} aria-pressed={value === color} style={{ background: '#' + color }}
      onClick={() => onChange(color)} />)}
  </div>;
}

export interface RibbonColorPaletteProps {
  readonly value: string | undefined;
  readonly topAction?: { readonly label: string; readonly onSelect: () => void; readonly role?: 'menuitem'; readonly icon?: ReactNode };
  readonly recentColors?: readonly string[];
  readonly moreColorsLabel?: string;
  readonly moreColorsRole?: 'menuitem';
  readonly onSelect: (color: string) => void;
  readonly onMoreColors?: () => void;
  readonly footerSlot?: ReactNode;
}

export function RibbonColorPalette({
  value,
  topAction,
  recentColors,
  moreColorsLabel = 'More Colors…',
  moreColorsRole,
  onSelect,
  onMoreColors,
  footerSlot,
}: RibbonColorPaletteProps) {
  return <>
    {topAction && (
      <button
        type="button"
        className={'ribbon-palette-action' + (topAction.icon ? ' has-icon' : '')}
        {...(topAction.role !== undefined && { role: topAction.role })}
        onClick={topAction.onSelect}
      >
        {topAction.icon && <span className="ribbon-palette-action-icon" aria-hidden="true">{topAction.icon}</span>}
        <span>{topAction.label}</span>
      </button>
    )}
    <fieldset className="ribbon-theme-colors">
      <legend>Theme Colors</legend>
      <ColorPalette colors={ribbonColors} value={value} onChange={onSelect} />
    </fieldset>
    <fieldset>
      <legend>Standard Colors</legend>
      <ColorPalette colors={standards} value={value} onChange={onSelect} />
    </fieldset>
    {recentColors && recentColors.length > 0 && (
      <fieldset>
        <legend>Recent Colors</legend>
        <ColorPalette colors={recentColors} value={value} onChange={onSelect} />
      </fieldset>
    )}
    {onMoreColors && (
      <button
        type="button"
        className="ribbon-palette-action has-icon"
        {...(moreColorsRole !== undefined && { role: moreColorsRole })}
        onClick={onMoreColors}
      >
        <span className="ribbon-palette-action-icon" aria-hidden="true"><MoreColorsIcon /></span>
        <span>{moreColorsLabel}</span>
      </button>
    )}
    {footerSlot}
  </>;
}

export function TabColorPalette({ value, onSelect, onMoreColors }: {
  value: string | undefined;
  onSelect: (color?: string) => void;
  onMoreColors: () => void;
}) {
  return <RibbonColorPalette
    value={value}
    topAction={{ label: 'No Color', role: 'menuitem', onSelect: () => onSelect(undefined) }}
    moreColorsRole="menuitem"
    onSelect={color => onSelect(color)}
    onMoreColors={onMoreColors}
  />;
}

export function ColorControl({ label, value, automatic, automaticColor, ribbon = false, display = 'label', recentColors, dropdown = false, icon, disabled = false, onChange }: {
  label: string;
  value: string | undefined;
  automatic?: boolean;
  automaticColor?: string;
  ribbon?: boolean;
  display?: 'label' | 'value' | 'bar' | 'text';
  recentColors?: readonly string[];
  dropdown?: boolean;
  icon?: string;
  disabled?: boolean;
  onChange: (color?: string, custom?: boolean) => void;
}) {
  const [open, setOpen] = useState(false);
  const button = useRef<HTMLButtonElement>(null);
  const popup = useRef<HTMLDivElement>(null);
  const id = useId();
  const asFlyout = ribbon || dropdown;
  const combo = display === 'value' || display === 'bar';
  const hasPalettePopover = asFlyout || combo;
  const bar = display === 'bar' || (display === 'value' && value !== undefined);
  useRibbonPopover(button, popup, dropdown);
  function choose(color?: string) {
    popup.current?.hidePopover();
    button.current?.focus();
    onChange(color);
  }
  return <>
    {asFlyout ? <button type="button" ref={button} className="ribbon-command" aria-label={label}
      disabled={disabled} popoverTarget={id}>
      {icon && <><RibbonGlyph name={icon} size={22} />{label.replace(/^Border /u, '')}</>}
      <span className={icon ? 'ribbon-submenu-chevron' : 'ribbon-chevron'} aria-hidden="true" />
    </button> : <button type="button" ref={button} className={'appearance-color' + (combo ? ' appearance-combo' : '')} aria-label={label}
      disabled={disabled}
      aria-description={combo ? value ? 'Selected color #' + value : automatic ? 'Automatic' : 'No Color' : undefined}
      {...(hasPalettePopover
        ? { popoverTarget: id }
        : { 'aria-haspopup': 'dialog' as const, 'aria-expanded': open, onClick: () => { if (!disabled) setOpen(true); } })}>
      {display !== 'text' && <span aria-hidden="true" className={'color-swatch' + (bar ? ' color-swatch-bar' : '')}
        style={{ background: value ? '#' + value : display === 'bar' && automaticColor ? '#' + automaticColor : display === 'value' ? '#fff' : undefined }} />}
      {!combo ? label : !bar && (automatic ? 'Automatic' : 'No Color')}
    </button>}
    {hasPalettePopover && <div ref={popup} popover="auto" id={id} className="ribbon-palette" role="group" aria-label={label}>
      <RibbonColorPalette
        value={value}
        topAction={{ label: automatic ? 'Automatic' : ribbon ? 'No Fill' : 'No Color', onSelect: () => choose() }}
        {...(recentColors && { recentColors })}
        onSelect={choose}
        onMoreColors={() => { popup.current?.hidePopover(); setOpen(true); }}
      />
    </div>}
    {open && <ColorPickerDialog customOnly={asFlyout} ribbon={ribbon} label={label} value={value} recentColors={recentColors ?? []} automatic={automatic === true} onClose={() => {
      setOpen(false);
      button.current?.focus();
    }} onChange={onChange} />}
  </>;
}

// --- Color conversion helpers ---
function clampByte(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function rgbToHex(r: number, g: number, b: number): string {
  return [r, g, b].map(v => clampByte(v).toString(16).padStart(2, '0').toUpperCase()).join('');
}

function hexToRgb(hex: string): [number, number, number] {
  const clean = hex.replace(/^#/u, '');
  return [
    Number.parseInt(clean.slice(0, 2), 16) || 0,
    Number.parseInt(clean.slice(2, 4), 16) || 0,
    Number.parseInt(clean.slice(4, 6), 16) || 0,
  ];
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, Math.round(l * 100)];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return [Math.round((h / 6) * 360) % 360, Math.round(s * 100), Math.round(l * 100)];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  const hn = (((h % 360) + 360) % 360) / 360;
  const sn = Math.max(0, Math.min(100, s)) / 100;
  const ln = Math.max(0, Math.min(100, l)) / 100;
  if (sn === 0) {
    const v = clampByte(ln * 255);
    return [v, v, v];
  }
  const q = ln < 0.5 ? ln * (1 + sn) : ln + sn - ln * sn;
  const p = 2 * ln - q;
  const hue2rgb = (t: number) => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };
  return [
    clampByte(hue2rgb(hn + 1 / 3) * 255),
    clampByte(hue2rgb(hn) * 255),
    clampByte(hue2rgb(hn - 1 / 3) * 255),
  ];
}

function hexPoints(cx: number, cy: number, r: number): string {
  const pts: string[] = [];
  for (let i = 0; i < 6; i++) {
    const angle = (Math.PI / 180) * (60 * i - 30);
    pts.push(`${(cx + r * Math.cos(angle)).toFixed(2)},${(cy + r * Math.sin(angle)).toFixed(2)}`);
  }
  return pts.join(' ');
}

interface HexSwatch {
  readonly hex: string;
  readonly cx: number;
  readonly cy: number;
}

function buildStandardHexes(): readonly HexSwatch[] {
  const radius = 6;
  const r = 7.4;
  const spacing = r * Math.sqrt(3) + 0.6;
  const swatches: HexSwatch[] = [];
  const centerX = 110;
  const centerY = 100;
  for (let q = -radius; q <= radius; q++) {
    const r1 = Math.max(-radius, -q - radius);
    const r2 = Math.min(radius, -q + radius);
    for (let s = r1; s <= r2; s++) {
      const cx = centerX + spacing * (q + s / 2);
      const cy = centerY + spacing * (s * Math.sqrt(3) / 2);
      const dist = Math.max(Math.abs(q), Math.abs(s), Math.abs(-q - s));
      if (dist === 0) {
        swatches.push({ hex: 'FFFFFF', cx, cy });
      } else {
        const angle = Math.atan2(cy - centerY, cx - centerX);
        const hue = ((angle * 180) / Math.PI + 360) % 360;
        const sat = Math.min(100, Math.round((dist / radius) * 100));
        const lum = dist <= 2 ? 96 - dist * 10 : dist <= 4 ? 65 - (dist - 3) * 10 : 50 - (dist - 4) * 12;
        const [red, green, blue] = hslToRgb(hue, sat, lum);
        swatches.push({ hex: rgbToHex(red, green, blue), cx, cy });
      }
    }
  }
  return swatches;
}

const STANDARD_HEX_SWATCHES = buildStandardHexes();
const GRAYSCALE_HEX_VALUES = [
  'FFFFFF', 'EAEAEA', 'D4D4D4', 'BFBFBF', 'A9A9A9', '949494', '7F7F7F',
  '6A6A6A', '545454', '3F3F3F', '2A2A2A', '151515', '000000',
];

export function applyColorTransparency(color: string, transparency?: number): string {
  if (!transparency || transparency <= 0 || color === 'none' || color === 'transparent') return color;
  const clean = color.trim().replace(/^#/u, '');
  if (!/^[0-9a-fA-F]{6}$/u.test(clean)) return color;
  const r = Number.parseInt(clean.slice(0, 2), 16);
  const g = Number.parseInt(clean.slice(2, 4), 16);
  const b = Number.parseInt(clean.slice(4, 6), 16);
  const t = Math.max(0, Math.min(100, Math.round(transparency)));
  const alpha = Number(((100 - t) / 100).toFixed(3));
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

export function ColorPickerDialog({ label, value, automatic, ribbon, recentColors, customOnly, transparency, onChange, onClose }: {
  label: string;
  value: string | undefined;
  automatic: boolean;
  ribbon: boolean;
  recentColors: readonly string[];
  customOnly: boolean;
  transparency?: number;
  onChange: (value?: string, custom?: boolean, transparency?: number) => void;
  onClose: () => void;
}) {
  const showTransparency = transparency !== undefined;
  const initialTransparency = showTransparency ? Math.max(0, Math.min(100, Math.round(transparency))) : 0;
  const initialHex = value ? value.toUpperCase() : '000000';
  const [tab, setTab] = useState<'standard' | 'custom'>(customOnly ? 'custom' : 'standard');
  const [hexText, setHexText] = useState('#' + initialHex);
  const [colorModel, setColorModel] = useState<'RGB' | 'HSL'>('RGB');
  const [transVal, setTransVal] = useState(initialTransparency);
  const transSliderId = useId();
  const parsedRgb = parseColor(hexText);
  const currentHex = parsedRgb ?? initialHex;
  const [rVal, gVal, bVal] = useMemo(() => hexToRgb(currentHex), [currentHex]);
  const [hVal, sVal, lVal] = useMemo(() => rgbToHsl(rVal, gVal, bVal), [rVal, gVal, bVal]);
  const spectrumRef = useRef<HTMLDivElement>(null);
  const lumRef = useRef<HTMLDivElement>(null);

  function setFromHex(hex: string) {
    setHexText('#' + hex.toUpperCase());
  }

  function setFromRgb(r: number, g: number, b: number) {
    setHexText('#' + rgbToHex(r, g, b));
  }

  function setFromHsl(h: number, s: number, l: number) {
    const [r, g, b] = hslToRgb(h, s, l);
    setHexText('#' + rgbToHex(r, g, b));
  }

  function pickSpectrum(event: ReactPointerEvent<HTMLDivElement>) {
    const rect = spectrumRef.current?.getBoundingClientRect();
    if (!rect || rect.width <= 0 || rect.height <= 0) return;
    const xRatio = Math.max(0, Math.min(1, (event.clientX - rect.left) / rect.width));
    const yRatio = Math.max(0, Math.min(1, (event.clientY - rect.top) / rect.height));
    setFromHsl(Math.round(xRatio * 360), Math.round((1 - yRatio) * 100), lVal);
  }

  function pickLum(event: ReactPointerEvent<HTMLDivElement>) {
    const rect = lumRef.current?.getBoundingClientRect();
    if (!rect || rect.height <= 0) return;
    const yRatio = Math.max(0, Math.min(1, (event.clientY - rect.top) / rect.height));
    setFromHsl(hVal, sVal, Math.round((1 - yRatio) * 100));
  }

  function handleSubmit(event: React.FormEvent<HTMLFormElement>) {
    event.preventDefault();
    if (!parsedRgb) return;
    onChange(parsedRgb, true, showTransparency ? transVal : undefined);
    onClose();
  }

  const tabs = [
    { id: 'standard' as const, label: 'Standard' },
    { id: 'custom' as const, label: 'Custom' },
  ];

  const [midR, midG, midB] = hslToRgb(hVal, sVal, 50);
  const midHex = '#' + rgbToHex(midR, midG, midB);

  return (
    <ModalDialog
      title={label}
      size="sm"
      rawBody
      className="colors-dialog"
      onSubmit={handleSubmit}
      onCancel={onClose}
      stopSubmitPropagation
      stopCancelPropagation
      subHeader={
        <DialogTabs
          tabs={tabs}
          activeTab={tab}
          onSelect={next => setTab(next)}
          ariaLabel="Color picker modes"
        />
      }
      footer={
        <DialogActions
          confirmLabel="OK"
          confirmAriaLabel="Apply custom color"
          disabled={!parsedRgb}
          onCancel={onClose}
          leftSlot={!customOnly ? (
            <button
              type="button"
              onClick={() => { onChange(undefined, false); onClose(); }}
            >
              {automatic ? 'Automatic' : ribbon ? 'No Fill' : 'No Color'}
            </button>
          ) : undefined}
        />
      }
    >
      <div className={'el-dialog-tabpane colors-dialog-pane' + (showTransparency ? ' has-transparency' : '')}>
        <div className="colors-dialog-main">
          {tab === 'standard' ? (
            <div className="colors-standard-panel">
              <span className="colors-section-label">Colors:</span>
              <svg className="colors-hex-grid" viewBox="0 0 220 200" role="group" aria-label="Standard color honeycomb">
                {STANDARD_HEX_SWATCHES.map(swatch => (
                  <polygon
                    key={`${swatch.cx.toFixed(1)}-${swatch.cy.toFixed(1)}`}
                    points={hexPoints(swatch.cx, swatch.cy, 7.6)}
                    fill={'#' + swatch.hex}
                    stroke={currentHex === swatch.hex ? '#FFFFFF' : 'rgba(0,0,0,0.2)'}
                    strokeWidth={currentHex === swatch.hex ? 1.8 : 0.4}
                    role="button"
                    tabIndex={-1}
                    aria-label={'Color #' + swatch.hex}
                    onClick={() => setFromHex(swatch.hex)}
                  />
                ))}
              </svg>
              <div className="colors-grayscale-row" role="group" aria-label="Grayscale colors">
                {GRAYSCALE_HEX_VALUES.map(hex => (
                  <button
                    key={hex}
                    type="button"
                    className={'colors-gray-swatch' + (currentHex === hex ? ' is-selected' : '')}
                    style={{ background: '#' + hex }}
                    aria-label={'Color #' + hex}
                    title={'#' + hex}
                    onClick={() => setFromHex(hex)}
                  />
                ))}
              </div>
              {recentColors.length > 0 && (
                <fieldset className="colors-recent-group">
                  <legend>Recent</legend>
                  <ColorPalette colors={recentColors} value={currentHex} onChange={setFromHex} />
                </fieldset>
              )}
            </div>
          ) : (
            <div className="colors-custom-panel">
              <span className="colors-section-label">Colors:</span>
              <div className="colors-spectrum-row">
                <div
                  ref={spectrumRef}
                  className="colors-spectrum-box"
                  onPointerDown={e => {
                    e.currentTarget.setPointerCapture(e.pointerId);
                    pickSpectrum(e);
                  }}
                  onPointerMove={e => {
                    if (e.buttons === 1) pickSpectrum(e);
                  }}
                >
                  <span
                    className="colors-spectrum-marker"
                    style={{
                      left: `${(hVal / 360) * 100}%`,
                      top: `${(1 - sVal / 100) * 100}%`,
                    }}
                    aria-hidden="true"
                  />
                </div>
                <div
                  ref={lumRef}
                  className="colors-lum-bar"
                  style={{ background: `linear-gradient(to bottom, #FFFFFF, ${midHex}, #000000)` }}
                  onPointerDown={e => {
                    e.currentTarget.setPointerCapture(e.pointerId);
                    pickLum(e);
                  }}
                  onPointerMove={e => {
                    if (e.buttons === 1) pickLum(e);
                  }}
                >
                  <span
                    className="colors-lum-marker"
                    style={{ top: `${(1 - lVal / 100) * 100}%` }}
                    aria-hidden="true"
                  />
                </div>
              </div>
              <div className="colors-fields">
                <div className="colors-fields-meta">
                  <label>
                    <span>Model:</span>
                    <select aria-label="Color model" value={colorModel} onChange={e => setColorModel(e.currentTarget.value as 'RGB' | 'HSL')}>
                      <option value="RGB">RGB</option>
                      <option value="HSL">HSL</option>
                    </select>
                  </label>
                  <label>
                    <span>Hex:</span>
                    <input
                      type="text"
                      aria-label="Custom color hex"
                      maxLength={7}
                      placeholder="#RRGGBB"
                      value={hexText}
                      onChange={e => setHexText(e.currentTarget.value)}
                    />
                  </label>
                </div>
                <div className="colors-fields-channels">
                  {colorModel === 'RGB' ? (
                    <>
                      <label>
                        <span>R:</span>
                        <input type="number" aria-label="Red" min={0} max={255} value={rVal} onChange={e => setFromRgb(Number(e.currentTarget.value), gVal, bVal)} />
                      </label>
                      <label>
                        <span>G:</span>
                        <input type="number" aria-label="Green" min={0} max={255} value={gVal} onChange={e => setFromRgb(rVal, Number(e.currentTarget.value), bVal)} />
                      </label>
                      <label>
                        <span>B:</span>
                        <input type="number" aria-label="Blue" min={0} max={255} value={bVal} onChange={e => setFromRgb(rVal, gVal, Number(e.currentTarget.value))} />
                      </label>
                    </>
                  ) : (
                    <>
                      <label>
                        <span>H:</span>
                        <input type="number" aria-label="Hue" min={0} max={359} value={hVal} onChange={e => setFromHsl(Number(e.currentTarget.value), sVal, lVal)} />
                      </label>
                      <label>
                        <span>S:</span>
                        <input type="number" aria-label="Saturation" min={0} max={100} value={sVal} onChange={e => setFromHsl(hVal, Number(e.currentTarget.value), lVal)} />
                      </label>
                      <label>
                        <span>L:</span>
                        <input type="number" aria-label="Luminance" min={0} max={100} value={lVal} onChange={e => setFromHsl(hVal, sVal, Number(e.currentTarget.value))} />
                      </label>
                    </>
                  )}
                </div>
              </div>
            </div>
          )}
        </div>
        {showTransparency && (
          <div className="colors-transparency-row">
            <label className="colors-transparency-label" htmlFor={transSliderId}>Transparency:</label>
            <div className="colors-transparency-track">
              <div
                className="colors-transparency-gradient"
                style={{ background: `linear-gradient(to right, #${currentHex}, transparent)` }}
                aria-hidden="true"
              />
              <input
                id={transSliderId}
                type="range"
                min={0}
                max={100}
                aria-label="Transparency"
                value={transVal}
                onChange={e => setTransVal(Math.max(0, Math.min(100, Math.round(Number(e.currentTarget.value) || 0))))}
              />
            </div>
            <div className="colors-transparency-value">
              <input
                type="number"
                min={0}
                max={100}
                aria-label="Transparency percent"
                value={transVal}
                onChange={e => {
                  const n = Number(e.currentTarget.value);
                  if (Number.isFinite(n)) setTransVal(Math.max(0, Math.min(100, Math.round(n))));
                }}
              />
              <span>%</span>
            </div>
          </div>
        )}
        <div className="colors-preview-bar" aria-label="Color preview">
          <span>Current</span>
          <div className="colors-preview-split">
            <div
              className="colors-preview-current"
              style={{ background: showTransparency ? applyColorTransparency('#' + initialHex, initialTransparency) : '#' + initialHex }}
            />
            <div
              className="colors-preview-new"
              style={{ background: showTransparency ? applyColorTransparency('#' + currentHex, transVal) : '#' + currentHex }}
            />
          </div>
          <span>New</span>
        </div>
      </div>
    </ModalDialog>
  );
}
