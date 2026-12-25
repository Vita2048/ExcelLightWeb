import { useId, useLayoutEffect, useRef, useState, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import {
  drawing3dLightDirections,
  drawing3dLightRigs,
  drawing3dLightRigSpecs,
  drawing3dMaterials,
  drawing3dMaterialSpecs,
  isValidDrawing3dBevelPreset,
  normalizeDrawing3dEffects,
  rotation3dPresetParams,
  type Drawing3dBevel,
  type Drawing3dEffects,
  type Drawing3dLightDirection,
  type Drawing3dLightRig,
  type Drawing3dMaterial,
  type PictureEffects,
} from '../../core/drawing';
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
  const f3d = fx.format3d ?? {};
  const topBevel = f3d.topBevel;
  const bottomBevel = f3d.bottomBevel;
  const activeTopBevel = bevelPresets.find(b => b.id === (topBevel?.preset ?? fx.bevel ?? 'none')) ?? bevelPresets[0]!;
  const activeBottomBevel = bevelPresets.find(b => b.id === (bottomBevel?.preset ?? 'none')) ?? bevelPresets[0]!;

  function updateFormat3d(patch: Partial<{ [K in keyof Drawing3dEffects]: Drawing3dEffects[K] | undefined }>) {
    const merged: Record<string, unknown> = { ...f3d, ...patch };
    for (const key of Object.keys(merged)) {
      if (merged[key] === undefined) delete merged[key];
    }
    const normalized = normalizeDrawing3dEffects(merged as Drawing3dEffects);
    onUpdateFx({ format3d: normalized });
  }

  function updateBevelSlot(
    slot: 'topBevel' | 'bottomBevel',
    next: Drawing3dBevel | undefined,
  ) {
    if (slot === 'topBevel') {
      const merged: Record<string, unknown> = { ...f3d };
      if (next) merged.topBevel = next;
      else delete merged.topBevel;
      onUpdateFx({
        bevel: next?.preset,
        format3d: normalizeDrawing3dEffects(merged as Drawing3dEffects),
      });
    } else {
      updateFormat3d({ bottomBevel: next });
    }
  }

  function reset3dFormat() {
    const {
      topBevel: _tb,
      bottomBevel: _bb,
      extrusionH: _eh,
      extrusionColorRgb: _ec,
      contourW: _cw,
      contourColorRgb: _cc,
      material: _mat,
      lightRig: _lr,
      lightDir: _ld,
      lightAngle: _la,
      ...keepRotation
    } = f3d;
    onUpdateFx({
      bevel: undefined,
      format3d: normalizeDrawing3dEffects(keepRotation),
    });
  }

  function reset3dRotation() {
    const {
      rotX: _rx,
      rotY: _ry,
      rotZ: _rz,
      fov: _fov,
      distanceFromGroundPt: _dg,
      cameraPreset: _cp,
      ...keepFormat
    } = f3d;
    onUpdateFx({
      rotation3d: undefined,
      format3d: normalizeDrawing3dEffects(keepFormat),
    });
  }

  const lightDirLabels: Readonly<Record<Drawing3dLightDirection, string>> = {
    tl: 'Top Left',
    t: 'Top',
    tr: 'Top Right',
    l: 'Left',
    r: 'Right',
    bl: 'Bottom Left',
    b: 'Bottom',
    br: 'Bottom Right',
  };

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
        <summary>3-D Format</summary>
        <div className="format-chart-group">
          <div className="format-chart-field-row">
            <span>Top bevel</span>
            <VisualDropdownPicker
              ariaLabel={`${labelPrefix}Bevel Presets`}
              menuLabel="Top Bevel Presets"
              preview={(
                <span
                  className="format-shape-effect-chip"
                  title={activeTopBevel.label}
                  style={activeTopBevel.cssInset ? { boxShadow: activeTopBevel.cssInset } : undefined}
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
                      aria-checked={!topBevel && (!fx.bevel || fx.bevel === 'none')}
                      aria-label="No Bevel"
                      title="No Bevel"
                      className={'picture-effect-swatch' + (!topBevel && (!fx.bevel || fx.bevel === 'none') ? ' selected' : '')}
                      onClick={() => {
                        updateBevelSlot('topBevel', undefined);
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
                          aria-checked={(topBevel?.preset ?? fx.bevel ?? 'none') === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + ((topBevel?.preset ?? fx.bevel ?? 'none') === item.id ? ' selected' : '')}
                          onClick={() => {
                            if (isValidDrawing3dBevelPreset(item.id)) {
                              updateBevelSlot('topBevel', {
                                preset: item.id,
                                widthPt: topBevel?.widthPt ?? 6,
                                heightPt: topBevel?.heightPt ?? 2,
                              });
                            }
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
          {topBevel && (
            <>
              <label className="format-chart-field-row">
                <span>Top width (pt)</span>
                <input
                  type="number"
                  aria-label={`${labelPrefix}Top Bevel Width`}
                  min={0}
                  max={1584}
                  step={0.5}
                  value={topBevel.widthPt}
                  onChange={e => {
                    const v = Number(e.currentTarget.value);
                    if (Number.isFinite(v) && v >= 0) {
                      updateBevelSlot('topBevel', { ...topBevel, widthPt: v });
                    }
                  }}
                />
              </label>
              <label className="format-chart-field-row">
                <span>Top height (pt)</span>
                <input
                  type="number"
                  aria-label={`${labelPrefix}Top Bevel Height`}
                  min={0}
                  max={1584}
                  step={0.5}
                  value={topBevel.heightPt}
                  onChange={e => {
                    const v = Number(e.currentTarget.value);
                    if (Number.isFinite(v) && v >= 0) {
                      updateBevelSlot('topBevel', { ...topBevel, heightPt: v });
                    }
                  }}
                />
              </label>
            </>
          )}

          <div className="format-chart-field-row">
            <span>Bottom bevel</span>
            <VisualDropdownPicker
              ariaLabel={`${labelPrefix}Bottom Bevel Presets`}
              menuLabel="Bottom Bevel Presets"
              preview={(
                <span
                  className="format-shape-effect-chip"
                  title={activeBottomBevel.label}
                  style={activeBottomBevel.cssInset ? { boxShadow: activeBottomBevel.cssInset } : undefined}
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
                      aria-checked={!bottomBevel}
                      aria-label="No Bottom Bevel"
                      title="No Bottom Bevel"
                      className={'picture-effect-swatch' + (!bottomBevel ? ' selected' : '')}
                      onClick={() => {
                        updateBevelSlot('bottomBevel', undefined);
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
                          aria-checked={(bottomBevel?.preset ?? 'none') === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + ((bottomBevel?.preset ?? 'none') === item.id ? ' selected' : '')}
                          onClick={() => {
                            if (isValidDrawing3dBevelPreset(item.id)) {
                              updateBevelSlot('bottomBevel', {
                                preset: item.id,
                                widthPt: bottomBevel?.widthPt ?? 6,
                                heightPt: bottomBevel?.heightPt ?? 2,
                              });
                            }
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
          {bottomBevel && (
            <>
              <label className="format-chart-field-row">
                <span>Bottom width (pt)</span>
                <input
                  type="number"
                  aria-label={`${labelPrefix}Bottom Bevel Width`}
                  min={0}
                  max={1584}
                  step={0.5}
                  value={bottomBevel.widthPt}
                  onChange={e => {
                    const v = Number(e.currentTarget.value);
                    if (Number.isFinite(v) && v >= 0) {
                      updateBevelSlot('bottomBevel', { ...bottomBevel, widthPt: v });
                    }
                  }}
                />
              </label>
              <label className="format-chart-field-row">
                <span>Bottom height (pt)</span>
                <input
                  type="number"
                  aria-label={`${labelPrefix}Bottom Bevel Height`}
                  min={0}
                  max={1584}
                  step={0.5}
                  value={bottomBevel.heightPt}
                  onChange={e => {
                    const v = Number(e.currentTarget.value);
                    if (Number.isFinite(v) && v >= 0) {
                      updateBevelSlot('bottomBevel', { ...bottomBevel, heightPt: v });
                    }
                  }}
                />
              </label>
            </>
          )}

          <label className="format-chart-field-row">
            <span>Depth (pt)</span>
            <input
              type="number"
              aria-label={`${labelPrefix}3-D Depth`}
              min={0}
              max={1584}
              step={1}
              value={f3d.extrusionH ?? 0}
              onChange={e => {
                const v = Number(e.currentTarget.value);
                if (Number.isFinite(v) && v >= 0) {
                  updateFormat3d({ extrusionH: v > 0 ? v : undefined });
                }
              }}
            />
          </label>
          <label className="format-chart-field-row">
            <span>Depth color</span>
            <input
              type="color"
              aria-label={`${labelPrefix}3-D Depth Color`}
              value={`#${f3d.extrusionColorRgb ?? '2F5597'}`}
              onChange={e => updateFormat3d({ extrusionColorRgb: e.currentTarget.value.slice(1).toUpperCase() })}
            />
          </label>
          <label className="format-chart-field-row">
            <span>Contour (pt)</span>
            <input
              type="number"
              aria-label={`${labelPrefix}3-D Contour`}
              min={0}
              max={1584}
              step={0.5}
              value={f3d.contourW ?? 0}
              onChange={e => {
                const v = Number(e.currentTarget.value);
                if (Number.isFinite(v) && v >= 0) {
                  updateFormat3d({ contourW: v > 0 ? v : undefined });
                }
              }}
            />
          </label>
          <label className="format-chart-field-row">
            <span>Contour color</span>
            <input
              type="color"
              aria-label={`${labelPrefix}3-D Contour Color`}
              value={`#${f3d.contourColorRgb ?? '1F2937'}`}
              onChange={e => updateFormat3d({ contourColorRgb: e.currentTarget.value.slice(1).toUpperCase() })}
            />
          </label>
          <label className="format-chart-field-row">
            <span>Material</span>
            <select
              aria-label={`${labelPrefix}3-D Material`}
              value={f3d.material ?? 'warmMatte'}
              onChange={e => updateFormat3d({ material: e.currentTarget.value as Drawing3dMaterial })}
            >
              {drawing3dMaterials.map(id => (
                <option key={id} value={id}>{drawing3dMaterialSpecs[id].label}</option>
              ))}
            </select>
          </label>
          <label className="format-chart-field-row">
            <span>Lighting</span>
            <select
              aria-label={`${labelPrefix}3-D Lighting`}
              value={f3d.lightRig ?? 'threePt'}
              onChange={e => updateFormat3d({ lightRig: e.currentTarget.value as Drawing3dLightRig })}
            >
              {drawing3dLightRigs.map(id => (
                <option key={id} value={id}>{drawing3dLightRigSpecs[id].label}</option>
              ))}
            </select>
          </label>
          <label className="format-chart-field-row">
            <span>Light dir</span>
            <select
              aria-label={`${labelPrefix}3-D Light Direction`}
              value={f3d.lightDir ?? 't'}
              onChange={e => updateFormat3d({ lightDir: e.currentTarget.value as Drawing3dLightDirection })}
            >
              {drawing3dLightDirections.map(id => (
                <option key={id} value={id}>{lightDirLabels[id]}</option>
              ))}
            </select>
          </label>
          <label className="format-chart-field-row">
            <span>Light angle (°)</span>
            <input
              type="number"
              aria-label={`${labelPrefix}3-D Light Angle`}
              min={0}
              max={360}
              step={5}
              value={f3d.lightAngle ?? 0}
              onChange={e => {
                const v = Number(e.currentTarget.value);
                if (Number.isFinite(v)) updateFormat3d({ lightAngle: v });
              }}
            />
          </label>
          <button
            type="button"
            className="format-chart-delete-btn"
            aria-label={`${labelPrefix}Reset 3-D Format`}
            onClick={reset3dFormat}
          >
            Reset
          </button>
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
                        reset3dRotation();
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
                              const params = rotation3dPresetParams[item.id];
                              const next3d: Drawing3dEffects = {
                                ...f3d,
                                ...(params ? { rotX: params.rotX, rotY: params.rotY, rotZ: params.rotZ, fov: params.fov } : {}),
                                cameraPreset: item.id,
                              };
                              onUpdateFx({
                                rotation3d: item.id,
                                format3d: normalizeDrawing3dEffects(next3d),
                              });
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
          <label className="format-chart-field-row">
            <span>X Rotation (°)</span>
            <input
              type="number"
              aria-label={`${labelPrefix}X Rotation`}
              min={0}
              max={360}
              step={1}
              value={f3d.rotX ?? 0}
              onChange={e => {
                const v = Number(e.currentTarget.value);
                if (Number.isFinite(v)) updateFormat3d({ rotX: v });
              }}
            />
          </label>
          <label className="format-chart-field-row">
            <span>Y Rotation (°)</span>
            <input
              type="number"
              aria-label={`${labelPrefix}Y Rotation`}
              min={0}
              max={360}
              step={1}
              value={f3d.rotY ?? 0}
              onChange={e => {
                const v = Number(e.currentTarget.value);
                if (Number.isFinite(v)) updateFormat3d({ rotY: v });
              }}
            />
          </label>
          <label className="format-chart-field-row">
            <span>Z Rotation (°)</span>
            <input
              type="number"
              aria-label={`${labelPrefix}Z Rotation`}
              min={0}
              max={360}
              step={1}
              value={f3d.rotZ ?? 0}
              onChange={e => {
                const v = Number(e.currentTarget.value);
                if (Number.isFinite(v)) updateFormat3d({ rotZ: v });
              }}
            />
          </label>
          <label className="format-chart-field-row">
            <span>Perspective (°)</span>
            <input
              type="number"
              aria-label={`${labelPrefix}Perspective`}
              min={0}
              max={120}
              step={1}
              value={f3d.fov ?? 0}
              onChange={e => {
                const v = Number(e.currentTarget.value);
                if (Number.isFinite(v) && v >= 0) updateFormat3d({ fov: v > 0 ? Math.min(120, v) : undefined });
              }}
            />
          </label>
          <label className="format-chart-field-row">
            <span>Distance (pt)</span>
            <input
              type="number"
              aria-label={`${labelPrefix}Distance from Ground`}
              min={-1584}
              max={1584}
              step={1}
              value={f3d.distanceFromGroundPt ?? 0}
              onChange={e => {
                const v = Number(e.currentTarget.value);
                if (Number.isFinite(v)) updateFormat3d({ distanceFromGroundPt: v !== 0 ? v : undefined });
              }}
            />
          </label>
          <button
            type="button"
            className="format-chart-delete-btn"
            aria-label={`${labelPrefix}Reset 3-D Rotation`}
            onClick={reset3dRotation}
          >
            Reset
          </button>
        </div>
      </details>
    </>
  );
}
