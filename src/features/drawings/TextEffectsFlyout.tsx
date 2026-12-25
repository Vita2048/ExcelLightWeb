import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import type { DrawingTextStyle } from '../../core/drawing';
import type { DrawingTextStylePatch } from '../../application/drawing-commands';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import {
  bevelPresets,
  glowColors,
  glowSizes,
  reflectionPresets,
  rotation3dPresets,
  shadowPresets,
} from './picture-effects';
import { textTransformPresets } from './text-effects';
import { renderWarpedTextToCanvas } from './text-warp-renderer';

const warpPreviewCache = new Map<string, string>();

function getWarpPreviewDataUrl(presetId: string): string | undefined {
  if (typeof document === 'undefined') return undefined;
  const cached = warpPreviewCache.get(presetId);
  if (cached) return cached;
  const canvas = document.createElement('canvas');
  renderWarpedTextToCanvas(canvas, {
    width: 44,
    height: 30,
    presetId,
    text: 'abcde',
    textStyle: { fontSize: 12, bold: true, colorRgb: '111827' },
    scale: 1,
    dpr: 3,
  });
  try {
    const url = canvas.toDataURL('image/png');
    warpPreviewCache.set(presetId, url);
    return url;
  } catch {
    return undefined;
  }
}

function TransformPreviewTile({ presetId }: { readonly presetId: string }) {
  const url = getWarpPreviewDataUrl(presetId);
  if (!url) {
    return <span className="text-transform-sample">abcde</span>;
  }
  return (
    <img
      src={url}
      alt=""
      width={38}
      height={26}
      draggable={false}
      style={{ display: 'block', objectFit: 'contain' }}
    />
  );
}

export type TextEffectSub = 'shadow' | 'reflection' | 'glow' | 'bevel' | 'rotation3d' | 'transform';

const textEffectCategories: readonly { readonly id: TextEffectSub; readonly label: string }[] = [
  { id: 'shadow', label: 'Shadow' },
  { id: 'reflection', label: 'Reflection' },
  { id: 'glow', label: 'Glow' },
  { id: 'bevel', label: 'Bevel' },
  { id: 'rotation3d', label: '3-D Rotation' },
  { id: 'transform', label: 'Transform' },
];

function TextEffectCategoryIcon({ kind }: { readonly kind: TextEffectSub }) {
  if (kind === 'shadow') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <text x="13" y="18" textAnchor="middle" fontSize="16" fontWeight="700" fill="rgba(0,0,0,0.65)">A</text>
        <text x="11" y="16.5" textAnchor="middle" fontSize="16" fontWeight="700" fill="none" stroke="#c8d0dc" strokeWidth="1.2">A</text>
      </svg>
    );
  }
  if (kind === 'reflection') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <text x="12" y="13" textAnchor="middle" fontSize="13" fontWeight="700" fill="none" stroke="#c8d0dc" strokeWidth="1.1">A</text>
        <text
          x="12"
          y="-15"
          textAnchor="middle"
          fontSize="13"
          fontWeight="700"
          fill="#9aa3b2"
          opacity="0.5"
          transform="scale(1,-0.65)"
        >
          A
        </text>
      </svg>
    );
  }
  if (kind === 'glow') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <text x="12" y="17.5" textAnchor="middle" fontSize="16" fontWeight="700" fill="none" stroke="#60a5fa" strokeWidth="3.2" opacity="0.45">A</text>
        <text x="12" y="17.5" textAnchor="middle" fontSize="16" fontWeight="700" fill="#18202c" stroke="#e5e7eb" strokeWidth="1.1">A</text>
      </svg>
    );
  }
  if (kind === 'bevel') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <text x="12" y="17.5" textAnchor="middle" fontSize="16" fontWeight="700" fill="#9aa3b2" stroke="#e5e7eb" strokeWidth="1.2">A</text>
      </svg>
    );
  }
  if (kind === 'rotation3d') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <text x="12" y="17" textAnchor="middle" fontSize="16" fontWeight="700" fill="#64748b" stroke="#e5e7eb" strokeWidth="1.1" transform="skewX(-12) translate(3,0)">A</text>
      </svg>
    );
  }
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <defs>
        <path id="tx-cat-abc-arc" d="M 2,17 Q 12,8 22,17" />
      </defs>
      <text fontSize="11.5" fontWeight="700" fontStyle="italic" fill="#c8d0dc">
        <textPath href="#tx-cat-abc-arc" startOffset="50%" textAnchor="middle">abc</textPath>
      </text>
    </svg>
  );
}

function TextEffectsButtonIcon() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <text x="12" y="17.5" textAnchor="middle" fontSize="16" fontWeight="700" fill="#60a5fa" stroke="#e5e7eb" strokeWidth="0.7">A</text>
    </svg>
  );
}

export function TextEffectsFlyout({
  textStyle,
  disabled = false,
  onUpdateTextStyle,
  onOpenTrigger,
}: {
  readonly textStyle: DrawingTextStyle | undefined;
  readonly disabled?: boolean;
  readonly onUpdateTextStyle: (patch: DrawingTextStylePatch) => void;
  readonly onOpenTrigger?: () => void;
}) {
  const [open, setOpen] = useState(false);
  const [sub, setSub] = useState<TextEffectSub | undefined>(undefined);
  const effectsId = useId();
  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const subMenuRef = useRef<HTMLDivElement>(null);
  const subTriggers = useRef<Partial<Record<TextEffectSub, HTMLButtonElement | null>>>({});

  useEffect(() => {
    if (!open) {
      setSub(undefined);
      return;
    }
    const onPointer = (event: PointerEvent) => {
      const target = event.target as Node;
      if (!triggerRef.current?.contains(target) && !menuRef.current?.contains(target) && !subMenuRef.current?.contains(target)) {
        setOpen(false);
      }
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setOpen(false);
    };
    window.addEventListener('pointerdown', onPointer, true);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('pointerdown', onPointer, true);
      window.removeEventListener('keydown', onKey);
    };
  }, [open]);

  useLayoutEffect(() => {
    if (!open || !triggerRef.current || !menuRef.current) return;
    positionRibbonPopup(triggerRef.current, menuRef.current);
  }, [open]);

  useLayoutEffect(() => {
    if (!open || !sub || !subMenuRef.current) return;
    const trigger = subTriggers.current[sub] ?? menuRef.current;
    if (trigger) positionRibbonPopup(trigger, subMenuRef.current, true);
  }, [open, sub]);

  const activeShadow = textStyle?.shadowPreset ?? (textStyle?.shadow === 'drop' ? 'outer-br' : 'none');
  const activeReflection = textStyle?.reflection ?? 'none';
  const activeGlow = textStyle?.glow;
  const activeBevel = textStyle?.bevel ?? 'none';
  const activeRotation = textStyle?.rotation3d ?? 'none';
  const activeTransform = textStyle?.transform ?? 'none';

  return (
    <div className="ribbon-menu-anchor">
      <button
        ref={triggerRef}
        type="button"
        className="ribbon-command picture-compact-cmd"
        disabled={disabled}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? effectsId : undefined}
        onClick={() => {
          onOpenTrigger?.();
          setOpen(v => !v);
        }}
      >
        <TextEffectsButtonIcon />
        <span>Text Effects</span>
        <span className="ribbon-chevron" aria-hidden="true" />
      </button>
      {open && createPortal(
        <>
          <div
            ref={menuRef}
            id={effectsId}
            role="menu"
            aria-label="Text Effects"
            className="ribbon-flyout picture-effects-menu"
            onPointerDown={event => event.stopPropagation()}
          >
            {textEffectCategories.map(cat => (
              <button
                key={cat.id}
                ref={el => { subTriggers.current[cat.id] = el; }}
                type="button"
                role="menuitem"
                className="chart-outline-subtrigger"
                aria-haspopup="menu"
                aria-expanded={sub === cat.id}
                onMouseEnter={() => setSub(cat.id)}
                onClick={() => setSub(cat.id)}
              >
                <span className="effect-cat-icon" aria-hidden="true"><TextEffectCategoryIcon kind={cat.id} /></span>
                <span>{cat.label}</span>
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            ))}
          </div>
          {sub && (
            <div
              ref={subMenuRef}
              role="menu"
              aria-label={`Text Effects ${sub}`}
              className="ribbon-flyout picture-effects-submenu text-effects-submenu"
              style={sub === 'transform' ? { maxHeight: 'min(520px, calc(100dvh - 48px))', overflowY: 'auto' } : undefined}
              onPointerDown={event => event.stopPropagation()}
            >
              {sub === 'shadow' && (
                <>
                  <div className="picture-gallery-heading">No Shadow</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={activeShadow === 'none'}
                      aria-label="No Shadow"
                      title="No Shadow"
                      className={'picture-effect-swatch text-effect-swatch' + (activeShadow === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateTextStyle({
                          shadowPreset: undefined,
                          ...(textStyle?.shadow === 'drop' ? { shadow: undefined } : {}),
                        });
                        setOpen(false);
                      }}
                    >
                      <span className="text-effect-glyph">A</span>
                    </button>
                  </div>
                  {(['outer', 'inner', 'perspective'] as const).map(group => {
                    const list = shadowPresets.filter(s => s.group === group);
                    return (
                      <div key={group} className="effect-submenu-section">
                        <div className="picture-gallery-heading">
                          {group === 'outer' ? 'Outer' : group === 'inner' ? 'Inner' : 'Perspective'}
                        </div>
                        <div className="picture-thumb-grid cols-3">
                          {list.map(item => (
                            <button
                              key={item.id}
                              type="button"
                              role="menuitemradio"
                              aria-checked={activeShadow === item.id}
                              aria-label={item.label}
                              title={item.label}
                              className={'picture-effect-swatch text-effect-swatch' + (activeShadow === item.id ? ' selected' : '')}
                              onClick={() => {
                                onUpdateTextStyle({ shadowPreset: item.id });
                                setOpen(false);
                              }}
                            >
                              <span
                                className="text-effect-glyph"
                                style={{ textShadow: item.cssShadow.replace(/^inset\s+/u, '') }}
                              >
                                A
                              </span>
                            </button>
                          ))}
                        </div>
                      </div>
                    );
                  })}
                </>
              )}

              {sub === 'reflection' && (
                <>
                  <div className="picture-gallery-heading">No Reflection</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={activeReflection === 'none'}
                      aria-label="No Reflection"
                      title="No Reflection"
                      className={'picture-effect-swatch text-effect-swatch' + (activeReflection === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateTextStyle({ reflection: undefined });
                        setOpen(false);
                      }}
                    >
                      <span className="text-effect-glyph">A</span>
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
                          aria-checked={activeReflection === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch text-effect-swatch' + (activeReflection === item.id ? ' selected' : '')}
                          onClick={() => {
                            onUpdateTextStyle({ reflection: item.id });
                            setOpen(false);
                          }}
                        >
                          <span className="text-effect-reflect-wrap">
                            <span className="text-effect-glyph">A</span>
                            <span className="text-effect-reflect-mirror" style={{ opacity: item.startOpacity }}>A</span>
                          </span>
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}

              {sub === 'glow' && (
                <>
                  <div className="picture-gallery-heading">No Glow</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={!activeGlow && textStyle?.shadow !== 'glow'}
                      aria-label="No Glow"
                      title="No Glow"
                      className={'picture-effect-swatch text-effect-swatch' + (!activeGlow && textStyle?.shadow !== 'glow' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateTextStyle({
                          glow: undefined,
                          glowColorRgb: undefined,
                          ...(textStyle?.shadow === 'glow' ? { shadow: undefined } : {}),
                        });
                        setOpen(false);
                      }}
                    >
                      <span className="text-effect-glyph">A</span>
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Glow Variations</div>
                    <div className="picture-thumb-grid cols-6">
                      {glowSizes.flatMap(size =>
                        glowColors.map(color => {
                          const active = activeGlow?.colorRgb === color.rgb && activeGlow?.size === size;
                          const itemLabel = `${color.name}, ${size} pt glow`;
                          return (
                            <button
                              key={`${color.rgb}-${size}`}
                              type="button"
                              role="menuitemradio"
                              aria-checked={active}
                              aria-label={itemLabel}
                              title={itemLabel}
                              className={'picture-effect-swatch text-effect-swatch' + (active ? ' selected' : '')}
                              onClick={() => {
                                onUpdateTextStyle({ glow: { colorRgb: color.rgb, size } });
                                setOpen(false);
                              }}
                            >
                              <span
                                className="text-effect-glyph"
                                style={{ textShadow: `0 0 ${Math.round(size / 2 + 2)}px #${color.rgb}` }}
                              >
                                A
                              </span>
                            </button>
                          );
                        }),
                      )}
                    </div>
                  </div>
                </>
              )}

              {sub === 'bevel' && (
                <>
                  <div className="picture-gallery-heading">No Bevel</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={activeBevel === 'none'}
                      aria-label="No Bevel"
                      title="No Bevel"
                      className={'picture-effect-swatch' + (activeBevel === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateTextStyle({ bevel: undefined });
                        setOpen(false);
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
                          aria-checked={activeBevel === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + (activeBevel === item.id ? ' selected' : '')}
                          onClick={() => {
                            onUpdateTextStyle({ bevel: item.id });
                            setOpen(false);
                          }}
                        >
                          <span className="effect-chip" style={{ boxShadow: item.cssInset || undefined }} />
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}

              {sub === 'rotation3d' && (
                <>
                  <div className="picture-gallery-heading">No Rotation</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={activeRotation === 'none'}
                      aria-label="No Rotation"
                      title="No Rotation"
                      className={'picture-effect-swatch' + (activeRotation === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateTextStyle({ rotation3d: undefined });
                        setOpen(false);
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  {(['parallel', 'perspective', 'oblique'] as const).map(group => {
                    const list = rotation3dPresets.filter(r => r.group === group);
                    return (
                      <div key={group} className="effect-submenu-section">
                        <div className="picture-gallery-heading">
                          {group === 'parallel' ? 'Parallel' : group === 'perspective' ? 'Perspective' : 'Oblique'}
                        </div>
                        <div className="picture-thumb-grid cols-4">
                          {list.map(item => (
                            <button
                              key={item.id}
                              type="button"
                              role="menuitemradio"
                              aria-checked={activeRotation === item.id}
                              aria-label={item.label}
                              title={item.label}
                              className={'picture-effect-swatch' + (activeRotation === item.id ? ' selected' : '')}
                              onClick={() => {
                                onUpdateTextStyle({ rotation3d: item.id });
                                setOpen(false);
                              }}
                            >
                              <span className="effect-chip" style={{ transform: item.transform || undefined }} />
                            </button>
                          ))}
                        </div>
                      </div>
                    );
                  })}
                </>
              )}

              {sub === 'transform' && (
                <>
                  <div className="picture-gallery-heading">No Transform</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={activeTransform === 'none'}
                      aria-label="No Transform"
                      title="No Transform"
                      className={'picture-effect-swatch text-effect-swatch' + (activeTransform === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateTextStyle({ transform: undefined });
                        setOpen(false);
                      }}
                    >
                      <span className="text-transform-sample">abcde</span>
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Follow Path</div>
                    <div className="picture-thumb-grid cols-4">
                      {textTransformPresets.filter(t => t.group === 'followPath').map(item => (
                        <button
                          key={item.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={activeTransform === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch text-effect-swatch' + (activeTransform === item.id ? ' selected' : '')}
                          onClick={() => {
                            onUpdateTextStyle({ transform: item.id });
                            setOpen(false);
                          }}
                        >
                          <svg width="34" height="34" viewBox="0 0 100 100" aria-hidden="true">
                            <defs>
                              <path id={`tx-path-${item.id}`} d={item.pathD} />
                            </defs>
                            <text fontSize="18" fontWeight="600" fill="#111827">
                              <textPath href={`#tx-path-${item.id}`} startOffset={item.startOffset ?? '50%'} textAnchor="middle">
                                abcdefg
                              </textPath>
                            </text>
                          </svg>
                        </button>
                      ))}
                    </div>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Warp</div>
                    <div className="picture-thumb-grid cols-4">
                      {textTransformPresets.filter(t => t.group === 'warp').map(item => (
                        <button
                          key={item.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={activeTransform === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch text-effect-swatch' + (activeTransform === item.id ? ' selected' : '')}
                          onClick={() => {
                            onUpdateTextStyle({ transform: item.id });
                            setOpen(false);
                          }}
                        >
                          <TransformPreviewTile presetId={item.id} />
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}
            </div>
          )}
        </>,
        document.body,
      )}
    </div>
  );
}
