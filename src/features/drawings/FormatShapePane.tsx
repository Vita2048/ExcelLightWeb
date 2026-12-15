import { useEffect, useRef, useState } from 'react';
import {
  type ConnectorObject,
  type DrawingBorderStyle,
  type DrawingFillStyle,
  type DrawingLineSketch,
  type DrawingPlacement,
  type DrawingPlacementMode,
  type PictureEffects,
  type ShapeObject,
} from '../../core/drawing';
import type { ConnectorPatch, DrawingMetaPatch, ShapeStylePatch } from '../../application/drawing-commands';
import { DashTypePicker } from '../charts/FormatChartPane';
import { ArrowOptionPreviewSvg, connectorArrowOptions, outlineSketches } from './DrawingRibbonShared';
import { DrawingEffectsPaneSections, VisualDropdownPicker } from './FormatEffectsSections';
import {
  gradientSwatchBackground,
  shapeGradientPresets,
  shapeTexturePresets,
  textureSwatchBackground,
} from './shape-fills';

export type FormatShapeCategory = 'fillLine' | 'effects' | 'sizeProps';
export type FormatShapeSection =
  | 'fill'
  | 'line'
  | 'shadow'
  | 'reflection'
  | 'glow'
  | 'softEdges'
  | 'bevel'
  | 'rotation3d'
  | 'size'
  | 'properties'
  | 'altText';

const categories: readonly {
  readonly id: FormatShapeCategory;
  readonly label: string;
}[] = [
  { id: 'fillLine', label: 'Fill & Line' },
  { id: 'effects', label: 'Effects' },
  { id: 'sizeProps', label: 'Size & Properties' },
];

function ShapeCategoryIcon({ category }: { readonly category: FormatShapeCategory }) {
  if (category === 'fillLine') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
        <path d="M3.5 8 L8 3.5 L12.5 8 L8 12.5 Z" fill="none" stroke="currentColor" strokeWidth="1.3" />
        <path d="M12.8 9.5 C13.5 11 13.8 12.2 13 13 C12.2 13.8 11.4 13 12.2 11 Z" fill="currentColor" />
      </svg>
    );
  }
  if (category === 'effects') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
        <polygon points="8,2.2 13.5,6.2 11.4,13 4.6,13 2.5,6.2" fill="none" stroke="currentColor" strokeWidth="1.4" />
      </svg>
    );
  }
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <rect x="4" y="4" width="9" height="9" fill="none" stroke="currentColor" strokeWidth="1.3" />
      <path d="M2 4 V13 M1 4 H3 M1 13 H3 M4 2 H13 M4 1 V3 M13 1 V3" stroke="currentColor" strokeWidth="1.2" />
    </svg>
  );
}

export function FormatShapePane({
  width,
  drawing,
  initialCategory,
  initialSection,
  requestSeq,
  onUpdateStyle,
  onUpdateConnector,
  onUpdatePlacement,
  onUpdateMeta,
  onClose,
}: {
  readonly width: number;
  readonly drawing: ShapeObject | ConnectorObject;
  readonly initialCategory: FormatShapeCategory;
  readonly initialSection?: FormatShapeSection | undefined;
  readonly requestSeq?: number | undefined;
  readonly onUpdateStyle: (patch: ShapeStylePatch) => void;
  readonly onUpdateConnector?: (patch: ConnectorPatch) => void;
  readonly onUpdatePlacement: (patch: Partial<DrawingPlacement>) => void;
  readonly onUpdateMeta: (patch: DrawingMetaPatch) => void;
  readonly onClose: () => void;
}) {
  const isShape = drawing.kind === 'shape';
  const [category, setCategory] = useState<FormatShapeCategory>(
    !isShape && initialCategory === 'fillLine' ? 'fillLine' : initialCategory,
  );
  const [nameDraft, setNameDraft] = useState(drawing.name);
  const [altDraft, setAltDraft] = useState(drawing.altText ?? '');
  const [fillColorDraft, setFillColorDraft] = useState<string | undefined>(undefined);
  const [outlineColorDraft, setOutlineColorDraft] = useState<string | undefined>(undefined);
  const fillColorDraftRef = useRef<string | undefined>(undefined);
  const outlineColorDraftRef = useRef<string | undefined>(undefined);
  const fillColorInputRef = useRef<HTMLInputElement>(null);
  const outlineColorInputRef = useRef<HTMLInputElement>(null);
  const altDescRef = useRef<HTMLTextAreaElement>(null);
  const gradientThrottleRef = useRef<number | undefined>(undefined);

  useEffect(() => {
    setCategory(initialCategory);
  }, [initialCategory, initialSection, requestSeq, drawing.id]);

  useEffect(() => {
    if (initialSection !== 'altText') return;
    const raf = window.requestAnimationFrame(() => {
      const el = altDescRef.current;
      if (!el || el.disabled) return;
      el.focus({ preventScroll: false });
      const len = el.value.length;
      el.setSelectionRange(len, len);
    });
    return () => window.cancelAnimationFrame(raf);
  }, [initialSection, requestSeq, drawing.id]);

  useEffect(() => {
    setNameDraft(drawing.name);
    setAltDraft(drawing.altText ?? '');
    setFillColorDraft(undefined);
    fillColorDraftRef.current = undefined;
    setOutlineColorDraft(undefined);
    outlineColorDraftRef.current = undefined;
  }, [drawing.id, drawing.name, drawing.altText, isShape ? drawing.fill?.colorRgb : undefined, drawing.outline?.colorRgb]);

  const fx = drawing.effects ?? {};
  const lockAspect = isShape && drawing.lockAspectRatio === true;
  const ratio = drawing.placement.width / Math.max(1, drawing.placement.height);

  const fillKind = isShape ? (drawing.fill?.kind ?? 'solid') : 'none';
  const fillColorRgb = isShape ? (drawing.fill?.colorRgb ?? '4472C4') : '4472C4';
  const fillHex = `#${fillColorRgb}`;
  const currentGradient = isShape
    ? (shapeGradientPresets.find(g => g.id === drawing.fill?.gradientVariant) ?? shapeGradientPresets[1]!)
    : shapeGradientPresets[1]!;
  const currentTexture = isShape
    ? (shapeTexturePresets.find(t => t.id === drawing.fill?.textureId) ?? shapeTexturePresets[0]!)
    : shapeTexturePresets[0]!;

  const hasOutline = drawing.outline !== undefined;
  const outlineHex = `#${drawing.outline?.colorRgb ?? (isShape ? '2F5597' : '5B9BD5')}`;
  const outlineWidth = drawing.outline?.width ?? (isShape ? 1.5 : 2);
  const outlineDash = drawing.outline?.dash ?? 'solid';
  const outlineSketch: DrawingLineSketch = drawing.outline?.sketch ?? 'none';
  const activeSketch = outlineSketches.find(s => s.id === outlineSketch) ?? outlineSketches[0]!;

  function updateFx(patch: Partial<{ [K in keyof PictureEffects]: PictureEffects[K] | undefined }>) {
    if (isShape) onUpdateStyle({ effects: patch });
    else onUpdateConnector?.({ effects: patch });
  }

  function updateFill(nextFill: DrawingFillStyle) {
    if (isShape) onUpdateStyle({ fill: nextFill });
  }

  function previewShapeFill(hex: string) {
    if (!isShape) return;
    if (fillKind === 'solid') {
      document.querySelectorAll(`[data-drawing-id="${drawing.id}"] path[fill]`).forEach(node => {
        const cur = node.getAttribute('fill');
        if (cur && cur !== 'none' && !cur.startsWith('url(')) {
          node.setAttribute('fill', hex);
        }
      });
      return;
    }
    if (fillKind === 'gradient' && gradientThrottleRef.current === undefined) {
      gradientThrottleRef.current = window.setTimeout(() => {
        gradientThrottleRef.current = undefined;
        const latestHex = fillColorDraftRef.current;
        if (latestHex) {
          updateFill({
            ...(drawing.fill ?? { kind: 'gradient' }),
            kind: 'gradient',
            colorRgb: latestHex.slice(1).toUpperCase(),
          });
        }
      }, 150);
    }
  }

  function previewShapeOutline(hex: string) {
    document.querySelectorAll(`[data-drawing-id="${drawing.id}"]`).forEach(el => {
      el.querySelectorAll('path[stroke], marker path').forEach(node => {
        const stroke = node.getAttribute('stroke');
        if (stroke && stroke !== 'none') node.setAttribute('stroke', hex);
        const fill = node.getAttribute('fill');
        if (fill && fill !== 'none' && node.closest('marker')) node.setAttribute('fill', hex);
      });
    });
  }

  function commitFillColorDraft(hexRaw?: string) {
    if (gradientThrottleRef.current !== undefined) {
      window.clearTimeout(gradientThrottleRef.current);
      gradientThrottleRef.current = undefined;
    }
    const hex = hexRaw ?? fillColorDraftRef.current;
    if (!hex || !isShape || (fillKind !== 'solid' && fillKind !== 'gradient')) return;
    fillColorDraftRef.current = undefined;
    setFillColorDraft(undefined);
    const rgb = hex.slice(1).toUpperCase();
    if (rgb !== fillColorRgb) {
      updateFill({
        ...(drawing.fill ?? { kind: fillKind }),
        kind: fillKind,
        colorRgb: rgb,
      });
    }
  }

  function commitOutlineColorDraft(hexRaw?: string) {
    const hex = hexRaw ?? outlineColorDraftRef.current;
    if (!hex) return;
    outlineColorDraftRef.current = undefined;
    setOutlineColorDraft(undefined);
    const rgb = hex.slice(1).toUpperCase();
    if (`#${rgb}` !== outlineHex.toUpperCase()) {
      updateOutline({ colorRgb: rgb });
    }
  }

  const commitFillColorRef = useRef(commitFillColorDraft);
  commitFillColorRef.current = commitFillColorDraft;
  const commitOutlineColorRef = useRef(commitOutlineColorDraft);
  commitOutlineColorRef.current = commitOutlineColorDraft;

  useEffect(() => {
    const fillEl = fillColorInputRef.current;
    const outlineEl = outlineColorInputRef.current;
    const onFillChange = () => {
      if (fillEl) commitFillColorRef.current(fillEl.value);
    };
    const onOutlineChange = () => {
      if (outlineEl) commitOutlineColorRef.current(outlineEl.value);
    };
    fillEl?.addEventListener('change', onFillChange);
    outlineEl?.addEventListener('change', onOutlineChange);
    return () => {
      fillEl?.removeEventListener('change', onFillChange);
      outlineEl?.removeEventListener('change', onOutlineChange);
    };
  }, [category, fillKind, hasOutline]);

  useEffect(() => () => {
    if (gradientThrottleRef.current !== undefined) {
      window.clearTimeout(gradientThrottleRef.current);
    }
  }, []);

  function updateOutline(patch: Partial<DrawingBorderStyle>) {
    const resolvedSketch = patch.sketch ?? drawing.outline?.sketch;
    const next: DrawingBorderStyle = {
      colorRgb: patch.colorRgb ?? drawing.outline?.colorRgb ?? (isShape ? '2F5597' : '5B9BD5'),
      width: patch.width ?? drawing.outline?.width ?? (isShape ? 1.5 : 2),
      dash: patch.dash ?? drawing.outline?.dash ?? 'solid',
      ...(resolvedSketch && resolvedSketch !== 'none' ? { sketch: resolvedSketch } : {}),
    };
    if (isShape) onUpdateStyle({ outline: next });
    else onUpdateConnector?.({ outline: next });
  }

  function updateSize(axis: 'width' | 'height', valueRaw: number) {
    if (!Number.isFinite(valueRaw)) return;
    const clamped = Math.max(16, Math.min(4096, Math.round(valueRaw)));
    if (axis === 'width') {
      if (lockAspect) {
        onUpdatePlacement({
          width: clamped,
          height: Math.max(16, Math.min(4096, Math.round(clamped / ratio))),
        });
      } else {
        onUpdatePlacement({ width: clamped });
      }
    } else if (lockAspect) {
      onUpdatePlacement({
        width: Math.max(16, Math.min(4096, Math.round(clamped * ratio))),
        height: clamped,
      });
    } else {
      onUpdatePlacement({ height: clamped });
    }
  }

  function commitAltName() {
    const trimmed = nameDraft.trim();
    if (!trimmed) {
      setNameDraft(drawing.name);
      return;
    }
    if (trimmed !== drawing.name) {
      onUpdateMeta({ name: trimmed });
    }
  }

  function commitAltDesc() {
    if (altDraft !== (drawing.altText ?? '')) {
      onUpdateMeta({ altText: altDraft || null });
    }
  }

  const isSectionOpen = (section: FormatShapeSection, defaultOpen = false) =>
    initialSection ? (initialSection === section || defaultOpen) : defaultOpen;

  return (
    <aside
      className="format-chart-pane"
      style={{ width }}
      aria-label="Format Shape"
    >
      <div className="format-chart-header">
        <div className="format-chart-title-row">
          <h2>Format Shape</h2>
          <button
            type="button"
            className="icon-button"
            aria-label="Close Format Shape"
            title="Close"
            onClick={onClose}
          >
            ×
          </button>
        </div>
        <div className="format-chart-icon-tabs" role="tablist" aria-label="Format Shape categories">
          {categories.map(item => (
            <button
              key={item.id}
              type="button"
              role="tab"
              aria-selected={category === item.id}
              aria-label={item.label}
              title={item.label}
              className={category === item.id ? 'active' : undefined}
              onClick={() => setCategory(item.id)}
            >
              <ShapeCategoryIcon category={item.id} />
            </button>
          ))}
        </div>
      </div>

      <div className="format-chart-body">
        {category === 'fillLine' && (
          <>
            {isShape && (
              <details className="format-chart-section" open={isSectionOpen('fill', true)}>
                <summary>Fill</summary>
                <div className="format-chart-group">
                  <label className="format-chart-radio">
                    <input
                      type="radio"
                      name="shape-pane-fill-mode"
                      checked={fillKind === 'none'}
                      onChange={() => updateFill({ kind: 'none' })}
                    />
                    <span>No fill</span>
                  </label>
                  <label className="format-chart-radio">
                    <input
                      type="radio"
                      name="shape-pane-fill-mode"
                      checked={fillKind === 'solid'}
                      onChange={() => updateFill({ kind: 'solid', colorRgb: fillColorRgb })}
                    />
                    <span>Solid fill</span>
                  </label>
                  <label className="format-chart-radio">
                    <input
                      type="radio"
                      name="shape-pane-fill-mode"
                      checked={fillKind === 'gradient'}
                      onChange={() => updateFill({
                        kind: 'gradient',
                        colorRgb: fillColorRgb,
                        gradientVariant: drawing.fill?.gradientVariant ?? shapeGradientPresets[1]!.id,
                      })}
                    />
                    <span>Gradient fill</span>
                  </label>
                  <label className="format-chart-radio">
                    <input
                      type="radio"
                      name="shape-pane-fill-mode"
                      checked={fillKind === 'texture'}
                      onChange={() => updateFill({
                        kind: 'texture',
                        textureId: drawing.fill?.textureId ?? shapeTexturePresets[0]!.id,
                      })}
                    />
                    <span>Texture fill</span>
                  </label>
                  {(fillKind === 'solid' || fillKind === 'gradient') && (
                    <label className="format-chart-field-row">
                      <span>Color</span>
                      <input
                        ref={fillColorInputRef}
                        type="color"
                        aria-label="Shape Pane Fill Color"
                        value={fillColorDraft ?? fillHex}
                        onChange={e => {
                          const hex = e.currentTarget.value;
                          fillColorDraftRef.current = hex;
                          setFillColorDraft(hex);
                          previewShapeFill(hex);
                        }}
                        onBlur={() => commitFillColorDraft()}
                      />
                    </label>
                  )}
                  {fillKind === 'gradient' && (
                    <div className="format-chart-field-row">
                      <span>Direction</span>
                      <VisualDropdownPicker
                        ariaLabel="Shape Pane Gradient Direction"
                        menuLabel="Gradient Direction"
                        preview={(
                          <span
                            className="format-shape-visual-swatch"
                            title={currentGradient.label}
                            style={{ background: gradientSwatchBackground(fillColorRgb, currentGradient) }}
                          />
                        )}
                      >
                        {close => (
                          <>
                            {(['light', 'dark'] as const).map(group => (
                              <div key={group} className="effect-submenu-section">
                                <div className="picture-gallery-heading">
                                  {group === 'light' ? 'Light Variations' : 'Dark Variations'}
                                </div>
                                <div className="shape-gradient-grid">
                                  {shapeGradientPresets.filter(g => g.group === group).map(grad => {
                                    const checked = drawing.fill?.gradientVariant === grad.id;
                                    return (
                                      <button
                                        key={grad.id}
                                        type="button"
                                        role="menuitemradio"
                                        aria-checked={checked}
                                        aria-label={grad.label}
                                        title={grad.label}
                                        className={'shape-fill-swatch-tile' + (checked ? ' selected' : '')}
                                        style={{ background: gradientSwatchBackground(fillColorRgb, grad) }}
                                        onClick={() => {
                                          updateFill({
                                            kind: 'gradient',
                                            colorRgb: fillColorRgb,
                                            gradientVariant: grad.id,
                                          });
                                          close();
                                        }}
                                      />
                                    );
                                  })}
                                </div>
                              </div>
                            ))}
                          </>
                        )}
                      </VisualDropdownPicker>
                    </div>
                  )}
                  {fillKind === 'texture' && (
                    <div className="format-chart-field-row">
                      <span>Texture</span>
                      <VisualDropdownPicker
                        ariaLabel="Shape Pane Texture"
                        menuLabel="Textures"
                        preview={(
                          <span
                            className="format-shape-visual-swatch"
                            title={currentTexture.label}
                            style={{ background: textureSwatchBackground(currentTexture) }}
                          />
                        )}
                      >
                        {close => (
                          <>
                            <div className="picture-gallery-heading">Textures</div>
                            <div className="shape-texture-grid">
                              {shapeTexturePresets.map(tex => {
                                const checked = drawing.fill?.textureId === tex.id;
                                return (
                                  <button
                                    key={tex.id}
                                    type="button"
                                    role="menuitemradio"
                                    aria-checked={checked}
                                    aria-label={tex.label}
                                    title={tex.label}
                                    className={'shape-texture-swatch-tile' + (checked ? ' selected' : '')}
                                    style={{ background: textureSwatchBackground(tex) }}
                                    onClick={() => {
                                      updateFill({ kind: 'texture', textureId: tex.id });
                                      close();
                                    }}
                                  />
                                );
                              })}
                            </div>
                          </>
                        )}
                      </VisualDropdownPicker>
                    </div>
                  )}
                  {fillKind === 'picture' && (
                    <p className="format-chart-hint">Picture fill active. Use Ribbon → Shape Fill → Picture… to change image.</p>
                  )}
                </div>
              </details>
            )}

            <details className="format-chart-section" open={isSectionOpen('line', true)}>
              <summary>Line</summary>
              <div className="format-chart-group">
                {isShape && (
                  <label className="format-chart-radio">
                    <input
                      type="radio"
                      name="shape-pane-line-mode"
                      checked={!hasOutline}
                      onChange={() => onUpdateStyle({ outline: null })}
                    />
                    <span>No line</span>
                  </label>
                )}
                <label className="format-chart-radio">
                  <input
                    type="radio"
                    name="shape-pane-line-mode"
                    checked={hasOutline || !isShape}
                    onChange={() => updateOutline({})}
                  />
                  <span>Solid line</span>
                </label>
                {(hasOutline || !isShape) && (
                  <>
                    <label className="format-chart-field-row">
                      <span>Color</span>
                      <input
                        ref={outlineColorInputRef}
                        type="color"
                        aria-label="Shape Pane Outline Color"
                        value={outlineColorDraft ?? outlineHex}
                        onChange={e => {
                          const hex = e.currentTarget.value;
                          outlineColorDraftRef.current = hex;
                          setOutlineColorDraft(hex);
                          previewShapeOutline(hex);
                        }}
                        onBlur={() => commitOutlineColorDraft()}
                      />
                    </label>
                    <label className="format-chart-field-row">
                      <span>Width (pt)</span>
                      <input
                        type="number"
                        aria-label="Shape Pane Outline Width"
                        min={0.25}
                        max={12}
                        step={0.25}
                        value={outlineWidth}
                        onChange={e => {
                          const v = Number(e.currentTarget.value);
                          if (Number.isFinite(v) && v >= 0.25 && v <= 12) updateOutline({ width: v });
                        }}
                      />
                    </label>
                    <div className="format-chart-field-row">
                      <span>Dash type</span>
                      <DashTypePicker
                        ariaLabel="Shape Pane Dash Type"
                        value={outlineDash}
                        onChange={dash => updateOutline({ dash })}
                      />
                    </div>
                    <div className="format-chart-field-row">
                      <span>Sketched style</span>
                      <VisualDropdownPicker
                        ariaLabel="Shape Pane Sketched Style"
                        menuLabel="Sketched style"
                        preview={(
                          <svg width="100" height="14" viewBox="0 0 110 16" aria-hidden="true">
                            <path d={activeSketch.pathD} fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
                          </svg>
                        )}
                      >
                        {close => (
                          <div className="format-shape-stroke-list">
                            {outlineSketches.map(sk => (
                              <button
                                key={sk.id}
                                type="button"
                                role="menuitemradio"
                                aria-checked={outlineSketch === sk.id}
                                aria-label={sk.label}
                                title={sk.label}
                                className={'format-shape-stroke-option' + (outlineSketch === sk.id ? ' selected' : '')}
                                onClick={() => {
                                  updateOutline({ sketch: sk.id });
                                  close();
                                }}
                              >
                                <svg width="110" height="16" viewBox="0 0 110 16" aria-hidden="true">
                                  <path d={sk.pathD} fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
                                </svg>
                              </button>
                            ))}
                          </div>
                        )}
                      </VisualDropdownPicker>
                    </div>
                    {!isShape && (
                      <div className="format-chart-field-row">
                        <span>Arrows</span>
                        <VisualDropdownPicker
                          ariaLabel="Shape Pane Arrows"
                          menuLabel="Connector Arrows"
                          preview={(
                            <ArrowOptionPreviewSvg
                              startArrow={drawing.startArrow ?? 'none'}
                              endArrow={drawing.endArrow ?? 'none'}
                            />
                          )}
                        >
                          {close => (
                            <div className="format-shape-stroke-list">
                              {connectorArrowOptions.map(opt => {
                                const curStart = drawing.startArrow ?? 'none';
                                const curEnd = drawing.endArrow ?? 'none';
                                const checked = curStart === opt.startArrow && curEnd === opt.endArrow;
                                return (
                                  <button
                                    key={opt.label}
                                    type="button"
                                    role="menuitemradio"
                                    aria-checked={checked}
                                    aria-label={opt.label}
                                    title={opt.label}
                                    className={'format-shape-stroke-option' + (checked ? ' selected' : '')}
                                    onClick={() => {
                                      onUpdateConnector?.({ startArrow: opt.startArrow, endArrow: opt.endArrow });
                                      close();
                                    }}
                                  >
                                    <ArrowOptionPreviewSvg startArrow={opt.startArrow} endArrow={opt.endArrow} />
                                  </button>
                                );
                              })}
                            </div>
                          )}
                        </VisualDropdownPicker>
                      </div>
                    )}
                  </>
                )}
              </div>
            </details>
          </>
        )}

        {category === 'effects' && (
          <DrawingEffectsPaneSections
            fx={fx}
            labelPrefix="Shape Pane "
            isSectionOpen={isSectionOpen}
            onUpdateFx={updateFx}
          />
        )}

        {category === 'sizeProps' && (
          <>
            <details className="format-chart-section" open={isSectionOpen('size', true)}>
              <summary>Size</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Height (px)</span>
                  <input
                    type="number"
                    aria-label="Format Shape Height"
                    min={16}
                    max={4096}
                    value={Math.round(drawing.placement.height)}
                    onChange={e => updateSize('height', Number(e.currentTarget.value))}
                  />
                </label>
                <label className="format-chart-field-row">
                  <span>Width (px)</span>
                  <input
                    type="number"
                    aria-label="Format Shape Width"
                    min={16}
                    max={4096}
                    value={Math.round(drawing.placement.width)}
                    onChange={e => updateSize('width', Number(e.currentTarget.value))}
                  />
                </label>
                <label className="format-chart-field-row">
                  <span>Rotation (°)</span>
                  <input
                    type="number"
                    aria-label="Format Shape Rotation"
                    min={0}
                    max={359}
                    value={Math.round(drawing.placement.rotation ?? 0)}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      if (Number.isFinite(val)) {
                        onUpdatePlacement({ rotation: ((Math.round(val) % 360) + 360) % 360 });
                      }
                    }}
                  />
                </label>
                {isShape && (
                  <label className="format-chart-check">
                    <input
                      type="checkbox"
                      checked={lockAspect}
                      onChange={e => onUpdateStyle({ lockAspectRatio: e.currentTarget.checked })}
                    />
                    <span>Lock aspect ratio</span>
                  </label>
                )}
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('properties', true)}>
              <summary>Properties</summary>
              <div className="format-chart-group">
                {(
                  [
                    ['moveAndSize', 'Move and size with cells'],
                    ['moveOnly', 'Move but don’t size with cells'],
                    ['freeFloating', 'Don’t move or size with cells'],
                  ] as const
                ).map(([mode, label]) => (
                  <label key={mode} className="format-chart-radio">
                    <input
                      type="radio"
                      name="shape-pane-placement"
                      checked={(drawing.placement.mode ?? 'moveAndSize') === mode}
                      onChange={() => onUpdatePlacement({ mode: mode as DrawingPlacementMode })}
                    />
                    <span>{label}</span>
                  </label>
                ))}
              </div>
            </details>

            <details
              key={initialSection === 'altText' ? `altText-${requestSeq ?? 0}` : 'altText'}
              className="format-chart-section"
              open={isSectionOpen('altText', false)}
            >
              <summary>Alt Text</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Name</span>
                  <input
                    type="text"
                    aria-label="Shape Name"
                    value={nameDraft}
                    onChange={e => setNameDraft(e.currentTarget.value)}
                    onBlur={commitAltName}
                    onKeyDown={e => { if (e.key === 'Enter') commitAltName(); }}
                  />
                </label>
                <label className="format-picture-textarea-wrap">
                  <span>Description</span>
                  <textarea
                    ref={altDescRef}
                    rows={3}
                    aria-label="Shape Alt Description"
                    value={altDraft}
                    disabled={drawing.decorative === true}
                    onChange={e => setAltDraft(e.currentTarget.value)}
                    onBlur={commitAltDesc}
                  />
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={drawing.decorative === true}
                    onChange={e => onUpdateMeta({ decorative: e.currentTarget.checked })}
                  />
                  <span>Mark as decorative</span>
                </label>
              </div>
            </details>
          </>
        )}
      </div>
    </aside>
  );
}
