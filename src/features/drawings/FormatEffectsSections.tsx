import { useId, useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import type { PictureEffects } from '../../core/drawing';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import {
  bevelPresets,
  buildPictureVisualStyles,
  glowColors,
  glowSizes,
  reflectionPresets,
  rotation3dPresets,
  shadowPresets,
  softEdgeSizes,
} from './picture-effects';

export type EffectPaneSectionKey =
  | 'shadow'
  | 'reflection'
  | 'glow'
  | 'softEdges'
  | 'bevel'
  | 'rotation3d';

export function VisualDropdownPicker({
  ariaLabel,
  menuLabel,
  preview,
  children,
}: {
  readonly ariaLabel: string;
  readonly menuLabel: string;
  readonly preview: ReactNode;
  readonly children: (close: () => void) => ReactNode;
}) {
  const [open, setOpen] = useState(false);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const menuId = useId();

  useLayoutEffect(() => {
    if (!open || !triggerRef.current || !menuRef.current) return;
    const position = () => {
      if (triggerRef.current && menuRef.current) {
        positionRibbonPopup(triggerRef.current, menuRef.current);
      }
    };
    const onPointerDown = (event: globalThis.PointerEvent) => {
      const target = event.target as Node;
      if (!triggerRef.current?.contains(target) && !menuRef.current?.contains(target)) {
        setOpen(false);
      }
    };
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        setOpen(false);
        triggerRef.current?.focus();
      }
    };
    position();
    window.addEventListener('pointerdown', onPointerDown, true);
    window.addEventListener('resize', position);
    window.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener('pointerdown', onPointerDown, true);
      window.removeEventListener('resize', position);
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [open]);

  return (
    <div className="format-dash-picker">
      <button
        ref={triggerRef}
        type="button"
        className="format-dash-trigger format-shape-visual-trigger"
        aria-label={ariaLabel}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? menuId : undefined}
        onClick={() => setOpen(cur => !cur)}
      >
        <span className="format-shape-visual-preview">{preview}</span>
        <span className="format-dash-chevron" aria-hidden="true">▾</span>
      </button>
      {open && createPortal(
        <div
          ref={menuRef}
          id={menuId}
          role="menu"
          aria-label={menuLabel}
          className="ribbon-flyout picture-effects-submenu format-shape-visual-popup"
          onPointerDown={event => event.stopPropagation()}
        >
          {children(() => setOpen(false))}
        </div>,
        document.body,
      )}
    </div>
  );
}

export function DrawingEffectsPaneSections({
  fx,
  labelPrefix = '',
  isSectionOpen,
  onUpdateFx,
  extraGlowControls,
  extraSoftEdgeControls,
}: {
  readonly fx: PictureEffects;
  readonly labelPrefix?: string;
  readonly isSectionOpen: (section: EffectPaneSectionKey, defaultOpen?: boolean) => boolean;
  readonly onUpdateFx: (patch: Partial<{ [K in keyof PictureEffects]: PictureEffects[K] | undefined }>) => void;
  readonly extraGlowControls?: ReactNode;
  readonly extraSoftEdgeControls?: ReactNode;
}) {
  const activeShadow = shadowPresets.find(s => s.id === (fx.shadow ?? 'none')) ?? shadowPresets[0]!;
  const activeReflection = reflectionPresets.find(r => r.id === (fx.reflection ?? 'none')) ?? reflectionPresets[0]!;
  const activeBevel = bevelPresets.find(b => b.id === (fx.bevel ?? 'none')) ?? bevelPresets[0]!;
  const activeRotation3d = rotation3dPresets.find(r => r.id === (fx.rotation3d ?? 'none')) ?? rotation3dPresets[0]!;

  return (
    <>
      <details className="format-chart-section" open={isSectionOpen('shadow', true)}>
        <summary>Shadow</summary>
        <div className="format-chart-group">
          <div className="format-chart-field-row">
            <span>Presets</span>
            <VisualDropdownPicker
              ariaLabel={`${labelPrefix}Shadow Presets`}
              menuLabel="Shadow Presets"
              preview={(
                <span
                  className="format-shape-effect-chip"
                  title={activeShadow.label}
                  style={activeShadow.id !== 'none' ? { boxShadow: activeShadow.cssShadow } : undefined}
                />
              )}
            >
              {close => (
                <>
                  <div className="picture-gallery-heading">No Shadow</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={!fx.shadow || fx.shadow === 'none'}
                      aria-label="No Shadow"
                      title="No Shadow"
                      className={'picture-effect-swatch' + (!fx.shadow || fx.shadow === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateFx({ shadow: undefined });
                        close();
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  {(['outer', 'inner', 'perspective'] as const).map(group => (
                    <div key={group} className="effect-submenu-section">
                      <div className="picture-gallery-heading">
                        {group === 'outer' ? 'Outer' : group === 'inner' ? 'Inner' : 'Perspective'}
                      </div>
                      <div className="picture-thumb-grid cols-3">
                        {shadowPresets.filter(s => s.group === group).map(item => (
                          <button
                            key={item.id}
                            type="button"
                            role="menuitemradio"
                            aria-checked={(fx.shadow ?? 'none') === item.id}
                            aria-label={item.label}
                            title={item.label}
                            className={'picture-effect-swatch' + ((fx.shadow ?? 'none') === item.id ? ' selected' : '')}
                            onClick={() => {
                              onUpdateFx({ shadow: item.id });
                              close();
                            }}
                          >
                            <span className="effect-chip" style={{ boxShadow: item.cssShadow }} />
                          </button>
                        ))}
                      </div>
                    </div>
                  ))}
                </>
              )}
            </VisualDropdownPicker>
          </div>
        </div>
      </details>

      <details className="format-chart-section" open={isSectionOpen('reflection', false)}>
        <summary>Reflection</summary>
        <div className="format-chart-group">
          <div className="format-chart-field-row">
            <span>Presets</span>
            <VisualDropdownPicker
              ariaLabel={`${labelPrefix}Reflection Presets`}
              menuLabel="Reflection Presets"
              preview={activeReflection.id === 'none' ? (
                <span className="format-shape-effect-chip" title="No Reflection" />
              ) : (
                <span className="format-shape-effect-chip-reflect" title={activeReflection.label}>
                  <span className="format-shape-effect-chip-top" />
                  <span className="format-shape-effect-chip-bottom" style={{ opacity: activeReflection.startOpacity }} />
                </span>
              )}
            >
              {close => (
                <>
                  <div className="picture-gallery-heading">No Reflection</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={!fx.reflection || fx.reflection === 'none'}
                      aria-label="No Reflection"
                      title="No Reflection"
                      className={'picture-effect-swatch' + (!fx.reflection || fx.reflection === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateFx({ reflection: undefined });
                        close();
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Reflection Variations</div>
                    <div className="picture-thumb-grid cols-3">
                      {reflectionPresets.filter(r => r.id !== 'none').map(item => (
                        <button
                          key={item.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={(fx.reflection ?? 'none') === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + ((fx.reflection ?? 'none') === item.id ? ' selected' : '')}
                          onClick={() => {
                            onUpdateFx({ reflection: item.id });
                            close();
                          }}
                        >
                          <span className="effect-chip-reflect">
                            <span className="effect-chip-top" />
                            <span className="effect-chip-bottom" style={{ opacity: item.startOpacity }} />
                          </span>
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}
            </VisualDropdownPicker>
          </div>
        </div>
      </details>

      <details className="format-chart-section" open={isSectionOpen('glow', true)}>
        <summary>Glow</summary>
        <div className="format-chart-group">
          <div className="format-chart-field-row">
            <span>Presets</span>
            <VisualDropdownPicker
              ariaLabel={`${labelPrefix}Glow Presets`}
              menuLabel="Glow Presets"
              preview={(
                <span
                  className="format-shape-effect-chip"
                  title={fx.glow ? `${fx.glow.size} pt glow` : 'No Glow'}
                  style={fx.glow ? { boxShadow: `0 0 ${Math.round(fx.glow.size / 3 + 2)}px #${fx.glow.colorRgb}` } : undefined}
                />
              )}
            >
              {close => (
                <>
                  <div className="picture-gallery-heading">No Glow</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={!fx.glow}
                      aria-label="No Glow"
                      title="No Glow"
                      className={'picture-effect-swatch' + (!fx.glow ? ' selected' : '')}
                      onClick={() => {
                        onUpdateFx({ glow: undefined });
                        close();
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Glow Variations</div>
                    <div className="picture-thumb-grid cols-6">
                      {glowSizes.flatMap(size =>
                        glowColors.map(color => {
                          const active = fx.glow?.colorRgb === color.rgb && fx.glow?.size === size;
                          const itemLabel = `${color.name}, ${size} pt glow`;
                          return (
                            <button
                              key={`${color.rgb}-${size}`}
                              type="button"
                              role="menuitemradio"
                              aria-checked={active}
                              aria-label={itemLabel}
                              title={itemLabel}
                              className={'picture-effect-swatch' + (active ? ' selected' : '')}
                              onClick={() => {
                                onUpdateFx({ glow: { colorRgb: color.rgb, size } });
                                close();
                              }}
                            >
                              <span
                                className="effect-chip"
                                style={{ boxShadow: `0 0 ${Math.round(size / 2 + 2)}px #${color.rgb}` }}
                              />
                            </button>
                          );
                        }),
                      )}
                    </div>
                  </div>
                </>
              )}
            </VisualDropdownPicker>
          </div>
          {extraGlowControls}
        </div>
      </details>

      <details className="format-chart-section" open={isSectionOpen('softEdges', false)}>
        <summary>Soft Edges</summary>
        <div className="format-chart-group">
          <div className="format-chart-field-row">
            <span>Presets</span>
            <VisualDropdownPicker
              ariaLabel={`${labelPrefix}Soft Edges Presets`}
              menuLabel="Soft Edges Presets"
              preview={(
                <span
                  className="format-shape-effect-chip"
                  title={fx.softEdges ? `${fx.softEdges} Point` : 'No Soft Edges'}
                  style={fx.softEdges ? { filter: `blur(${Math.min(3, fx.softEdges / 6)}px)` } : undefined}
                />
              )}
            >
              {close => (
                <>
                  <div className="picture-gallery-heading">No Soft Edges</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={(fx.softEdges ?? 0) === 0}
                      aria-label="No Soft Edges"
                      title="No Soft Edges"
                      className={'picture-effect-swatch' + ((fx.softEdges ?? 0) === 0 ? ' selected' : '')}
                      onClick={() => {
                        onUpdateFx({ softEdges: undefined });
                        close();
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Soft Edge Variations</div>
                    <div className="picture-thumb-grid cols-3">
                      {softEdgeSizes.filter(item => item.pt > 0).map(item => (
                        <button
                          key={item.pt}
                          type="button"
                          role="menuitemradio"
                          aria-checked={(fx.softEdges ?? 0) === item.pt}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + ((fx.softEdges ?? 0) === item.pt ? ' selected' : '')}
                          onClick={() => {
                            onUpdateFx({ softEdges: item.pt });
                            close();
                          }}
                        >
                          <span
                            className="effect-chip"
                            style={{ filter: `blur(${Math.min(4, item.pt / 5)}px)` }}
                          />
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}
            </VisualDropdownPicker>
          </div>
          {extraSoftEdgeControls}
        </div>
      </details>

      <details className="format-chart-section" open={isSectionOpen('bevel', true)}>
        <summary>Bevel</summary>
        <div className="format-chart-group">
          <div className="format-chart-field-row">
            <span>Presets</span>
            <VisualDropdownPicker
              ariaLabel={`${labelPrefix}Bevel Presets`}
              menuLabel="Bevel Presets"
              preview={(
                <span
                  className="format-shape-effect-chip"
                  title={activeBevel.label}
                  style={activeBevel.cssInset ? { boxShadow: activeBevel.cssInset } : undefined}
                />
              )}
            >
              {close => (
                <>
                  <div className="picture-gallery-heading">No Bevel</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={!fx.bevel || fx.bevel === 'none'}
                      aria-label="No Bevel"
                      title="No Bevel"
                      className={'picture-effect-swatch' + (!fx.bevel || fx.bevel === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateFx({ bevel: undefined });
                        close();
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Bevel</div>
                    <div className="picture-thumb-grid cols-4">
                      {bevelPresets.filter(b => b.id !== 'none').map(item => (
                        <button
                          key={item.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={(fx.bevel ?? 'none') === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + ((fx.bevel ?? 'none') === item.id ? ' selected' : '')}
                          onClick={() => {
                            onUpdateFx({ bevel: item.id });
                            close();
                          }}
                        >
                          <span className="effect-chip" style={{ boxShadow: item.cssInset || undefined }} />
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}
            </VisualDropdownPicker>
          </div>
        </div>
      </details>

      <details className="format-chart-section" open={isSectionOpen('rotation3d', false)}>
        <summary>3-D Rotation</summary>
        <div className="format-chart-group">
          <div className="format-chart-field-row">
            <span>Presets</span>
            <VisualDropdownPicker
              ariaLabel={`${labelPrefix}3-D Rotation Presets`}
              menuLabel="3-D Rotation Presets"
              preview={(
                <span
                  className="format-shape-effect-chip"
                  title={activeRotation3d.label}
                  style={activeRotation3d.transform ? { transform: activeRotation3d.transform } : undefined}
                />
              )}
            >
              {close => (
                <>
                  <div className="picture-gallery-heading">No Rotation</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={!fx.rotation3d || fx.rotation3d === 'none'}
                      aria-label="No Rotation"
                      title="No Rotation"
                      className={'picture-effect-swatch' + (!fx.rotation3d || fx.rotation3d === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateFx({ rotation3d: undefined });
                        close();
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  {(['parallel', 'perspective', 'oblique'] as const).map(group => (
                    <div key={group} className="effect-submenu-section">
                      <div className="picture-gallery-heading">
                        {group === 'parallel' ? 'Parallel' : group === 'perspective' ? 'Perspective' : 'Oblique'}
                      </div>
                      <div className="picture-thumb-grid cols-4">
                        {rotation3dPresets.filter(r => r.group === group).map(item => (
                          <button
                            key={item.id}
                            type="button"
                            role="menuitemradio"
                            aria-checked={(fx.rotation3d ?? 'none') === item.id}
                            aria-label={item.label}
                            title={item.label}
                            className={'picture-effect-swatch' + ((fx.rotation3d ?? 'none') === item.id ? ' selected' : '')}
                            onClick={() => {
                              onUpdateFx({ rotation3d: item.id });
                              close();
                            }}
                          >
                            <span
                              className="effect-chip"
                              style={item.transform ? buildPictureVisualStyles({ effects: { rotation3d: item.id } }).frameStyle : undefined}
                            />
                          </button>
                        ))}
                      </div>
                    </div>
                  ))}
                </>
              )}
            </VisualDropdownPicker>
          </div>
        </div>
      </details>
    </>
  );
}
