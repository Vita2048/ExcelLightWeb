import { useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  builtInColorPalettes,
  builtInEffectPresets,
  builtInFontPairs,
  builtInThemes,
  resolveWorkbookTheme,
  type ThemeEffectPreset,
  type WorkbookTheme,
  type WorkbookThemeColors,
  type WorkbookThemeFonts,
} from '../../core/theme';
import { positionRibbonPopup } from '../shell/RibbonFlyout';

export interface ThemesRibbonGroupProps {
  readonly theme?: WorkbookTheme | undefined;
  readonly onApplyTheme: (theme: WorkbookTheme) => void;
  readonly onApplyThemeColors: (colors: WorkbookThemeColors) => void;
  readonly onApplyThemeFonts: (fonts: WorkbookThemeFonts) => void;
  readonly onApplyThemeEffects: (effects: ThemeEffectPreset, effectsName?: string) => void;
  readonly onFocusGrid?: (() => void) | undefined;
}

function useMenuPopup() {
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

  return { id, open, setOpen, triggerRef, menuRef };
}

function ColorSwatchStrip({ colors }: { readonly colors: WorkbookThemeColors }) {
  const accents = [colors.accent1, colors.accent2, colors.accent3, colors.accent4, colors.accent5, colors.accent6];
  return (
    <span className="theme-swatch-strip" aria-hidden="true">
      {accents.map((hex, i) => (
        <span key={i} className="theme-swatch-chip" style={{ backgroundColor: `#${hex}` }} />
      ))}
    </span>
  );
}

function ThemesIcon() {
  return (
    <svg viewBox="0 0 28 28" width="28" height="28" aria-hidden="true">
      <rect x="3" y="4" width="12" height="10" rx="1.5" fill="#4472C4" stroke="#E8EAED" strokeWidth="1" />
      <rect x="15" y="4" width="10" height="5" rx="1" fill="#ED7D31" />
      <rect x="15" y="9" width="10" height="5" rx="1" fill="#70AD47" />
      <rect x="3" y="16" width="22" height="8" rx="1.5" fill="#2A2D32" stroke="#9AA0A6" strokeWidth="1" />
      <text x="14" y="22.5" textAnchor="middle" fill="#F1F3F4" fontSize="8" fontWeight="700">Aa</text>
    </svg>
  );
}

function ColorsIcon() {
  return (
    <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true">
      <rect x="1" y="2" width="4.5" height="5.5" fill="#4472C4" />
      <rect x="5.8" y="2" width="4.5" height="5.5" fill="#ED7D31" />
      <rect x="10.6" y="2" width="4.4" height="5.5" fill="#FFC000" />
      <rect x="1" y="8.5" width="4.5" height="5.5" fill="#70AD47" />
      <rect x="5.8" y="8.5" width="4.5" height="5.5" fill="#5B9BD5" />
      <rect x="10.6" y="8.5" width="4.4" height="5.5" fill="#A5A5A5" />
    </svg>
  );
}

function FontsIcon() {
  return (
    <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true">
      <text x="1.5" y="12" fill="#F1F3F4" fontSize="11" fontWeight="700">A</text>
      <text x="9.5" y="12" fill="#9AA0A6" fontSize="9" fontWeight="400">a</text>
    </svg>
  );
}

function ThemeEffectPreviewSvg({
  preset,
  accent,
}: {
  readonly preset: ThemeEffectPreset;
  readonly accent: string;
}) {
  const uid = useId().replace(/:/gu, '');
  const baseHex = `#${accent.replace(/^#/u, '')}`;
  const isGlass = preset === 'smokeyGlass' || preset === 'frostedGlass' || preset === 'milkGlass' || preset === 'glossy' || preset === 'reflection';
  const hasBevel = preset === 'office2007' || preset === 'bandedEdges' || preset === 'frostedGlass' || preset === 'inset' || preset === 'riblet' || preset === 'glossy';
  const hasTopShadow = preset === 'topShadow';
  const hasExtremeShadow = preset === 'extremeShadow';
  const hasGlow = preset === 'glowEdge';
  const hasGrunge = preset === 'grungeTexture';
  const hasReflection = preset === 'reflection';
  const hasInnerFrame = preset === 'bandedEdges' || preset === 'riblet' || preset === 'inset';
  const isSubtle = preset === 'subtle';
  const fillId = `eff-fill-${uid}`;
  const sheenId = `eff-sheen-${uid}`;
  const shadowId = `eff-shdw-${uid}`;
  const reflId = `eff-refl-${uid}`;

  const ringStroke = isSubtle ? '#1B5E8A' : hasGlow ? baseHex : '#144D75';
  const ringWidth = preset === 'milkGlass' || preset === 'glossy' ? 4 : preset === 'bandedEdges' ? 3.2 : 2.6;
  const arrowFill = hasGrunge ? '#9AA5B1' : preset === 'smokeyGlass' ? '#95A2AD' : '#B7C6D4';
  const arrowStroke = isSubtle ? '#4D657A' : preset === 'glowEdge' ? '#E0F2FE' : '#526A7E';

  return (
    <svg viewBox="0 0 64 46" width="60" height="44" aria-hidden="true" className="theme-effect-svg">
      <defs>
        <linearGradient id={fillId} x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor={isGlass ? '#5EA5CE' : preset === 'inset' ? '#0B3E5E' : baseHex} stopOpacity={preset === 'milkGlass' ? 0.85 : 1} />
          <stop offset="52%" stopColor={preset === 'smokeyGlass' ? '#244A64' : baseHex} stopOpacity={preset === 'frostedGlass' ? 0.88 : 1} />
          <stop offset="100%" stopColor={preset === 'inset' ? '#2D7BA6' : '#0E3F5E'} />
        </linearGradient>
        <linearGradient id={sheenId} x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor="#FFFFFF" stopOpacity={preset === 'glossy' ? 0.72 : preset === 'milkGlass' ? 0.65 : 0.42} />
          <stop offset="100%" stopColor="#FFFFFF" stopOpacity="0" />
        </linearGradient>
        <linearGradient id={reflId} x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor={baseHex} stopOpacity="0.45" />
          <stop offset="100%" stopColor={baseHex} stopOpacity="0" />
        </linearGradient>
        <filter id={shadowId} x="-35%" y="-35%" width="170%" height="180%">
          {hasGlow ? (
            <>
              <feGaussianBlur in="SourceAlpha" stdDeviation="2.6" result="blur" />
              <feFlood floodColor={baseHex} floodOpacity="0.85" result="color" />
              <feComposite in="color" in2="blur" operator="in" result="glow" />
              <feMerge>
                <feMergeNode in="glow" />
                <feMergeNode in="SourceGraphic" />
              </feMerge>
            </>
          ) : hasTopShadow ? (
            <feDropShadow dx="0" dy="-3.2" stdDeviation="2.2" floodColor="#000000" floodOpacity="0.5" />
          ) : hasExtremeShadow ? (
            <feDropShadow dx="2.5" dy="5" stdDeviation="3.4" floodColor="#000000" floodOpacity="0.62" />
          ) : isSubtle ? (
            <feDropShadow dx="0" dy="0" stdDeviation="0" floodOpacity="0" />
          ) : (
            <feDropShadow dx="1" dy="2.2" stdDeviation="1.6" floodColor="#000000" floodOpacity={preset === 'office' ? 0.28 : 0.42} />
          )}
        </filter>
      </defs>

      {/* Optional lower reflection */}
      {hasReflection && (
        <g opacity="0.55" transform="translate(0, 81) scale(1, -0.82)">
          <rect x="26" y="42" width="31" height="10" rx="3" fill={`url(#${reflId})`} />
        </g>
      )}

      {/* Left outline ring */}
      <circle
        cx="22"
        cy="23"
        r="15"
        fill="none"
        stroke={ringStroke}
        strokeWidth={ringWidth}
        strokeOpacity={preset === 'frostedGlass' ? 0.72 : 1}
        filter={!isSubtle ? `url(#${shadowId})` : undefined}
      />
      {preset === 'glossy' && (
        <circle cx="22" cy="23" r="12.5" fill="none" stroke="#FFFFFF" strokeOpacity="0.6" strokeWidth="1" />
      )}

      {/* Upper-right rounded rectangle */}
      <g filter={!isSubtle ? `url(#${shadowId})` : undefined}>
        <rect
          x="26"
          y="7"
          width="31"
          height="26"
          rx={preset === 'bandedEdges' || preset === 'riblet' ? 2.5 : 4.5}
          fill={isSubtle ? baseHex : `url(#${fillId})`}
          stroke={preset === 'glowEdge' ? '#7DD3FC' : preset === 'smokeyGlass' ? '#334155' : '#0E3A54'}
          strokeWidth={preset === 'glowEdge' ? 1.4 : isSubtle ? 0.75 : 1}
        />
        {hasInnerFrame && (
          <rect
            x="30"
            y="11"
            width="23"
            height="18"
            rx="1.5"
            fill={preset === 'inset' ? '#072A40' : '#0B3E5E'}
            fillOpacity={preset === 'bandedEdges' ? 0.45 : 0.65}
            stroke={preset === 'riblet' ? '#60A5FA' : '#000000'}
            strokeOpacity={preset === 'riblet' ? 0.65 : 0.35}
            strokeWidth="1"
          />
        )}
        {hasBevel && (
          <rect
            x="27.2"
            y="8.2"
            width="28.6"
            height="11"
            rx="3.2"
            fill={`url(#${sheenId})`}
          />
        )}
        {hasGrunge && (
          <g fill="#E2E8F0" fillOpacity="0.65">
            <circle cx="31" cy="11" r="1.2" />
            <circle cx="37" cy="14" r="0.9" />
            <circle cx="44" cy="10" r="1.3" />
            <circle cx="51" cy="15" r="1.0" />
            <circle cx="34" cy="21" r="1.1" />
            <circle cx="48" cy="23" r="1.2" />
            <circle cx="40" cy="27" r="0.9" />
            <circle cx="53" cy="28" r="1.1" />
            <circle cx="30" cy="29" r="0.8" />
          </g>
        )}
      </g>

      {/* Foreground right-pointing arrow */}
      <polygon
        points="16,22 33,22 33,15 47,27.5 33,40 33,33 16,33"
        fill={arrowFill}
        stroke={arrowStroke}
        strokeWidth="0.9"
        strokeLinejoin="round"
        filter={!isSubtle ? `url(#${shadowId})` : undefined}
      />
      {hasGrunge && (
        <g fill="#FFFFFF" fillOpacity="0.55">
          <circle cx="22" cy="26" r="1.0" />
          <circle cx="29" cy="29" r="0.8" />
          <circle cx="36" cy="23" r="1.1" />
          <circle cx="40" cy="28" r="0.9" />
        </g>
      )}
    </svg>
  );
}

function EffectsIcon() {
  return (
    <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true">
      <polygon points="8,1.5 14,5 14,11 8,14.5 2,11 2,5" fill="#3B82F6" fillOpacity="0.45" stroke="#93C5FD" strokeWidth="1" />
      <polyline points="2,5 8,8.5 14,5" fill="none" stroke="#DBEAFE" strokeWidth="0.9" />
      <line x1="8" y1="8.5" x2="8" y2="14.5" stroke="#DBEAFE" strokeWidth="0.9" />
    </svg>
  );
}

export function ThemesRibbonGroup({
  theme,
  onApplyTheme,
  onApplyThemeColors,
  onApplyThemeFonts,
  onApplyThemeEffects,
  onFocusGrid,
}: ThemesRibbonGroupProps) {
  const active = resolveWorkbookTheme(theme);
  const themesMenu = useMenuPopup();
  const colorsMenu = useMenuPopup();
  const fontsMenu = useMenuPopup();
  const effectsMenu = useMenuPopup();

  return (
    <fieldset className="themes-ribbon-group">
      <legend>Themes</legend>

      <button
        ref={themesMenu.triggerRef}
        type="button"
        className="ribbon-command ribbon-large"
        aria-label="Themes"
        aria-haspopup="menu"
        aria-expanded={themesMenu.open}
        aria-controls={themesMenu.open ? themesMenu.id : undefined}
        onClick={() => themesMenu.setOpen(prev => !prev)}
      >
        <ThemesIcon />
        <span>Themes<br /><span className="ribbon-chevron" aria-hidden="true" /></span>
      </button>
      {themesMenu.open &&
        createPortal(
          <div
            ref={themesMenu.menuRef}
            id={themesMenu.id}
            className="ribbon-flyout theme-gallery-menu"
            role="menu"
            aria-label="Themes"
          >
            <div className="theme-gallery-grid">
              {builtInThemes.map(preset => {
                const selected = preset.name === active.name;
                return (
                  <button
                    key={preset.name}
                    type="button"
                    role="menuitemradio"
                    aria-checked={selected}
                    title={preset.name}
                    className={`theme-gallery-card${selected ? ' is-selected' : ''}`}
                    onClick={() => {
                      themesMenu.setOpen(false);
                      onApplyTheme(preset);
                      onFocusGrid?.();
                    }}
                  >
                    <span
                      className="theme-card-preview"
                      style={{
                        background: `#${preset.colors.lt1}`,
                        borderColor: `#${preset.colors.lt2}`,
                      }}
                    >
                      <span
                        className="theme-card-aa"
                        style={{
                          fontFamily: preset.fonts.major,
                          color: `#${preset.colors.dk2}`,
                        }}
                      >
                        Aa
                      </span>
                      <ColorSwatchStrip colors={preset.colors} />
                      <span
                        className="theme-card-sidebar"
                        aria-hidden="true"
                        style={{
                          background: `linear-gradient(180deg, #${preset.colors.dk2} 0%, #${preset.colors.accent1} 100%)`,
                        }}
                      />
                    </span>
                    <span className="theme-card-label">{preset.name}</span>
                  </button>
                );
              })}
            </div>
          </div>,
          document.body,
        )}

      <div className="themes-stacked-controls">
        <button
          ref={colorsMenu.triggerRef}
          type="button"
          className="ribbon-command ribbon-compact"
          aria-label="Colors"
          aria-haspopup="menu"
          aria-expanded={colorsMenu.open}
          aria-controls={colorsMenu.open ? colorsMenu.id : undefined}
          onClick={() => colorsMenu.setOpen(prev => !prev)}
        >
          <ColorsIcon />
          <span>Colors</span>
          <span className="ribbon-chevron" aria-hidden="true" />
        </button>
        {colorsMenu.open &&
          createPortal(
            <div
              ref={colorsMenu.menuRef}
              id={colorsMenu.id}
              className="ribbon-flyout theme-list-menu"
              role="menu"
              aria-label="Theme Colors"
            >
              {builtInColorPalettes.map(palette => {
                const selected = palette.name === active.colors.name;
                return (
                  <button
                    key={palette.name}
                    type="button"
                    role="menuitemradio"
                    aria-checked={selected}
                    className={`theme-list-item${selected ? ' is-selected' : ''}`}
                    onClick={() => {
                      colorsMenu.setOpen(false);
                      onApplyThemeColors(palette);
                      onFocusGrid?.();
                    }}
                  >
                    <ColorSwatchStrip colors={palette} />
                    <span className="theme-list-label">{palette.name}</span>
                  </button>
                );
              })}
            </div>,
            document.body,
          )}

        <button
          ref={fontsMenu.triggerRef}
          type="button"
          className="ribbon-command ribbon-compact"
          aria-label="Fonts"
          aria-haspopup="menu"
          aria-expanded={fontsMenu.open}
          aria-controls={fontsMenu.open ? fontsMenu.id : undefined}
          onClick={() => fontsMenu.setOpen(prev => !prev)}
        >
          <FontsIcon />
          <span>Fonts</span>
          <span className="ribbon-chevron" aria-hidden="true" />
        </button>
        {fontsMenu.open &&
          createPortal(
            <div
              ref={fontsMenu.menuRef}
              id={fontsMenu.id}
              className="ribbon-flyout theme-list-menu"
              role="menu"
              aria-label="Theme Fonts"
            >
              {builtInFontPairs.map(pair => {
                const selected = pair.name === active.fonts.name;
                return (
                  <button
                    key={pair.name}
                    type="button"
                    role="menuitemradio"
                    aria-checked={selected}
                    className={`theme-list-item theme-font-item${selected ? ' is-selected' : ''}`}
                    onClick={() => {
                      fontsMenu.setOpen(false);
                      onApplyThemeFonts(pair);
                      onFocusGrid?.();
                    }}
                  >
                    <span className="theme-font-sample" style={{ fontFamily: pair.major }}>Aa</span>
                    <span className="theme-font-meta">
                      <span className="theme-list-label">{pair.name}</span>
                      <span className="theme-font-sub">{pair.major} / {pair.minor}</span>
                    </span>
                  </button>
                );
              })}
            </div>,
            document.body,
          )}

        <button
          ref={effectsMenu.triggerRef}
          type="button"
          className="ribbon-command ribbon-compact"
          aria-label="Effects"
          aria-haspopup="menu"
          aria-expanded={effectsMenu.open}
          aria-controls={effectsMenu.open ? effectsMenu.id : undefined}
          onClick={() => effectsMenu.setOpen(prev => !prev)}
        >
          <EffectsIcon />
          <span>Effects</span>
          <span className="ribbon-chevron" aria-hidden="true" />
        </button>
        {effectsMenu.open &&
          createPortal(
            <div
              ref={effectsMenu.menuRef}
              id={effectsMenu.id}
              className="ribbon-flyout theme-effects-menu"
              role="menu"
              aria-label="Theme Effects"
            >
              <div className="theme-effects-grid">
                {builtInEffectPresets.map(effect => {
                  const selected = effect.id === active.effects;
                  return (
                    <button
                      key={effect.id}
                      type="button"
                      role="menuitemradio"
                      aria-checked={selected}
                      title={`${effect.label} — ${effect.description}`}
                      className={`theme-effect-card${selected ? ' is-selected' : ''}`}
                      onClick={() => {
                        effectsMenu.setOpen(false);
                        onApplyThemeEffects(effect.id, effect.label);
                        onFocusGrid?.();
                      }}
                    >
                      <span className="theme-effect-preview">
                        <ThemeEffectPreviewSvg preset={effect.id} accent={active.colors.accent1} />
                      </span>
                      <span className="theme-card-label">{effect.label}</span>
                    </button>
                  );
                })}
              </div>
            </div>,
            document.body,
          )}
      </div>
    </fieldset>
  );
}
