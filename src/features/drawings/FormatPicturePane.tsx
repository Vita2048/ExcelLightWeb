import { useEffect, useState } from 'react';
import {
  type DrawingBorderStyle,
  type DrawingPlacement,
  type DrawingPlacementMode,
  type PictureAdjustments,
  type PictureCrop,
  type PictureEffects,
  type PictureObject,
} from '../../core/drawing';
import type { PictureStylePatch } from '../../application/drawing-commands';
import { DashTypePicker } from '../charts/FormatChartPane';
import {
  artisticEffectPresets,
  bevelPresets,
  glowColors,
  glowSizes,
  recolorPresets,
  reflectionPresets,
  rotation3dPresets,
  shadowPresets,
  softEdgeSizes,
} from './picture-effects';

export type FormatPictureCategory = 'fillLine' | 'effects' | 'sizeProps' | 'picture';
export type FormatPictureSection =
  | 'line'
  | 'shadow'
  | 'reflection'
  | 'glow'
  | 'softEdges'
  | 'bevel'
  | 'rotation3d'
  | 'size'
  | 'properties'
  | 'altText'
  | 'corrections'
  | 'color'
  | 'artistic'
  | 'transparency'
  | 'crop';

const categories: readonly {
  readonly id: FormatPictureCategory;
  readonly label: string;
}[] = [
  { id: 'fillLine', label: 'Fill & Line' },
  { id: 'effects', label: 'Effects' },
  { id: 'sizeProps', label: 'Size & Properties' },
  { id: 'picture', label: 'Picture' },
];

function CategoryIcon({ category }: { readonly category: FormatPictureCategory }) {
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
  if (category === 'sizeProps') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
        <rect x="4" y="4" width="9" height="9" fill="none" stroke="currentColor" strokeWidth="1.3" />
        <path d="M2 4 V13 M1 4 H3 M1 13 H3 M4 2 H13 M4 1 V3 M13 1 V3" stroke="currentColor" strokeWidth="1.2" />
      </svg>
    );
  }
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      <rect x="2" y="2.5" width="12" height="11" rx="1" fill="none" stroke="currentColor" strokeWidth="1.3" />
      <circle cx="5.5" cy="6" r="1.1" fill="currentColor" />
      <path d="M3 12 L6.5 8.5 L9 10.5 L11 8.5 L13 12 Z" fill="currentColor" />
    </svg>
  );
}

export function FormatPicturePane({
  width,
  picture,
  initialCategory,
  initialSection,
  onUpdateStyle,
  onUpdatePlacement,
  onResetPicture,
  onClose,
}: {
  readonly width: number;
  readonly picture: PictureObject;
  readonly initialCategory: FormatPictureCategory;
  readonly initialSection?: FormatPictureSection | undefined;
  readonly onUpdateStyle: (patch: PictureStylePatch) => void;
  readonly onUpdatePlacement: (patch: Partial<DrawingPlacement>) => void;
  readonly onResetPicture: (resetSize?: boolean) => void;
  readonly onClose: () => void;
}) {
  const [category, setCategory] = useState<FormatPictureCategory>(initialCategory);
  const [nameDraft, setNameDraft] = useState(picture.name);
  const [altDraft, setAltDraft] = useState(picture.altText ?? '');

  useEffect(() => {
    setCategory(initialCategory);
  }, [initialCategory, initialSection, picture.id]);

  useEffect(() => {
    setNameDraft(picture.name);
    setAltDraft(picture.altText ?? '');
  }, [picture.id, picture.name, picture.altText]);

  const adj = picture.adjustments ?? {};
  const fx = picture.effects ?? {};
  const crop = picture.crop ?? { top: 0, right: 0, bottom: 0, left: 0 };
  const transparencyPct = Math.round((1 - (picture.opacity ?? 1)) * 100);
  const lockAspect = picture.lockAspectRatio !== false;
  const ratio = picture.placement.width / Math.max(1, picture.placement.height);

  function updateAdj(patch: Partial<{ [K in keyof PictureAdjustments]: PictureAdjustments[K] | undefined }>) {
    const merged: Record<string, unknown> = { ...adj };
    for (const [k, v] of Object.entries(patch)) {
      if (v === undefined) delete merged[k];
      else merged[k] = v;
    }
    onUpdateStyle({
      adjustments: Object.keys(merged).length > 0 ? (merged as PictureAdjustments) : null,
    });
  }

  function updateFx(patch: Partial<{ [K in keyof PictureEffects]: PictureEffects[K] | undefined }>) {
    const merged: Record<string, unknown> = { ...fx };
    for (const [k, v] of Object.entries(patch)) {
      if (v === undefined) delete merged[k];
      else merged[k] = v;
    }
    onUpdateStyle({
      effects: Object.keys(merged).length > 0 ? (merged as PictureEffects) : null,
    });
  }

  function updateBorder(patch: Partial<DrawingBorderStyle>) {
    const next: DrawingBorderStyle = {
      colorRgb: patch.colorRgb ?? picture.border?.colorRgb ?? '4EA1FF',
      width: patch.width ?? picture.border?.width ?? 1.5,
      dash: patch.dash ?? picture.border?.dash ?? 'solid',
    };
    onUpdateStyle({ border: next });
  }

  function updateCropEdge(edge: keyof PictureCrop, pctRaw: number) {
    if (!Number.isFinite(pctRaw)) return;
    const val = Math.max(0, Math.min(90, pctRaw)) / 100;
    const next: PictureCrop = {
      top: edge === 'top' ? Math.min(val, 0.95 - crop.bottom) : crop.top,
      right: edge === 'right' ? Math.min(val, 0.95 - crop.left) : crop.right,
      bottom: edge === 'bottom' ? Math.min(val, 0.95 - crop.top) : crop.bottom,
      left: edge === 'left' ? Math.min(val, 0.95 - crop.right) : crop.left,
    };
    const isEmpty = next.top < 0.002 && next.right < 0.002 && next.bottom < 0.002 && next.left < 0.002;
    onUpdateStyle({ crop: isEmpty ? null : next });
  }

  function updateSize(axis: 'width' | 'height', valueRaw: number) {
    if (!Number.isFinite(valueRaw)) return;
    const clamped = Math.max(24, Math.min(4096, Math.round(valueRaw)));
    if (axis === 'width') {
      if (lockAspect) {
        onUpdatePlacement({
          width: clamped,
          height: Math.max(24, Math.min(4096, Math.round(clamped / ratio))),
        });
      } else {
        onUpdatePlacement({ width: clamped });
      }
    } else if (lockAspect) {
      onUpdatePlacement({
        width: Math.max(24, Math.min(4096, Math.round(clamped * ratio))),
        height: clamped,
      });
    } else {
      onUpdatePlacement({ height: clamped });
    }
  }

  function commitAltName() {
    const trimmed = nameDraft.trim();
    if (!trimmed) {
      setNameDraft(picture.name);
      return;
    }
    if (trimmed !== picture.name) {
      onUpdateStyle({ name: trimmed });
    }
  }

  function commitAltDesc() {
    if (altDraft !== (picture.altText ?? '')) {
      onUpdateStyle({ altText: altDraft || null });
    }
  }

  const isSectionOpen = (section: FormatPictureSection, defaultOpen = false) =>
    initialSection ? (initialSection === section || defaultOpen) : defaultOpen;

  const hasBorder = picture.border !== undefined;
  const borderHex = `#${picture.border?.colorRgb ?? '4EA1FF'}`;
  const borderWidth = picture.border?.width ?? 1.5;
  const borderDash = picture.border?.dash ?? 'solid';

  const glowPresetKey = fx.glow ? `${fx.glow.colorRgb}-${fx.glow.size}` : 'none';

  return (
    <aside
      className="format-chart-pane"
      style={{ width }}
      aria-label="Format Picture"
    >
      <div className="format-chart-header">
        <div className="format-chart-title-row">
          <h2>Format Picture</h2>
          <button
            type="button"
            className="icon-button"
            aria-label="Close Format Picture"
            title="Close"
            onClick={onClose}
          >
            ×
          </button>
        </div>
        <div className="format-chart-icon-tabs" role="tablist" aria-label="Format Picture categories">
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
              <CategoryIcon category={item.id} />
            </button>
          ))}
        </div>
      </div>

      <div className="format-chart-body">
        {category === 'fillLine' && (
          <details className="format-chart-section" open>
            <summary>Line</summary>
            <div className="format-chart-group">
              <label className="format-chart-radio">
                <input
                  type="radio"
                  name="pic-pane-line-mode"
                  checked={!hasBorder}
                  onChange={() => onUpdateStyle({ border: null })}
                />
                <span>No line</span>
              </label>
              <label className="format-chart-radio">
                <input
                  type="radio"
                  name="pic-pane-line-mode"
                  checked={hasBorder}
                  onChange={() => updateBorder({})}
                />
                <span>Solid line</span>
              </label>
              {hasBorder && (
                <>
                  <label className="format-chart-field-row">
                    <span>Color</span>
                    <input
                      type="color"
                      aria-label="Border Color"
                      value={borderHex}
                      onChange={e => updateBorder({ colorRgb: e.currentTarget.value.slice(1).toUpperCase() })}
                    />
                  </label>
                  <label className="format-chart-field-row">
                    <span>Width (pt)</span>
                    <input
                      type="number"
                      aria-label="Border Width"
                      min={0.25}
                      max={12}
                      step={0.25}
                      value={borderWidth}
                      onChange={e => {
                        const v = Number(e.currentTarget.value);
                        if (Number.isFinite(v) && v >= 0.25 && v <= 12) updateBorder({ width: v });
                      }}
                    />
                  </label>
                  <div className="format-chart-field-row">
                    <span>Dash type</span>
                    <DashTypePicker
                      ariaLabel="Border Dash Type"
                      value={borderDash}
                      onChange={dash => updateBorder({ dash })}
                    />
                  </div>
                </>
              )}
            </div>
          </details>
        )}

        {category === 'effects' && (
          <>
            <details className="format-chart-section" open={isSectionOpen('shadow', true)}>
              <summary>Shadow</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Presets</span>
                  <select
                    aria-label="Shadow Presets"
                    value={fx.shadow ?? 'none'}
                    onChange={e => updateFx({ shadow: e.currentTarget.value === 'none' ? undefined : e.currentTarget.value })}
                  >
                    {shadowPresets.map(p => (
                      <option key={p.id} value={p.id}>{p.label}</option>
                    ))}
                  </select>
                </label>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('reflection', false)}>
              <summary>Reflection</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Presets</span>
                  <select
                    aria-label="Reflection Presets"
                    value={fx.reflection ?? 'none'}
                    onChange={e => updateFx({ reflection: e.currentTarget.value === 'none' ? undefined : e.currentTarget.value })}
                  >
                    {reflectionPresets.map(p => (
                      <option key={p.id} value={p.id}>{p.label}</option>
                    ))}
                  </select>
                </label>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('glow', true)}>
              <summary>Glow</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Presets</span>
                  <select
                    aria-label="Glow Presets"
                    value={glowSizes.some(s => glowColors.some(c => `${c.rgb}-${s}` === glowPresetKey)) ? glowPresetKey : 'none'}
                    onChange={e => {
                      const val = e.currentTarget.value;
                      if (val === 'none') updateFx({ glow: undefined });
                      else {
                        const [colorRgb, sizeStr] = val.split('-');
                        if (colorRgb && sizeStr) updateFx({ glow: { colorRgb, size: Number(sizeStr) } });
                      }
                    }}
                  >
                    <option value="none">No Glow</option>
                    {glowSizes.flatMap(size =>
                      glowColors.map(color => (
                        <option key={`${color.rgb}-${size}`} value={`${color.rgb}-${size}`}>
                          {`${color.name}, ${size} pt`}
                        </option>
                      )),
                    )}
                  </select>
                </label>
                <label className="format-chart-field-row">
                  <span>Color</span>
                  <input
                    type="color"
                    aria-label="Glow Color"
                    value={`#${fx.glow?.colorRgb ?? '4EA1FF'}`}
                    onChange={e => updateFx({
                      glow: {
                        colorRgb: e.currentTarget.value.slice(1).toUpperCase(),
                        size: fx.glow?.size ?? 8,
                      },
                    })}
                  />
                </label>
                <div className="format-picture-slider-row">
                  <span>Size</span>
                  <input
                    type="range"
                    aria-label="Glow Size Slider"
                    min={0}
                    max={36}
                    step={1}
                    value={fx.glow?.size ?? 0}
                    onChange={e => {
                      const size = Number(e.currentTarget.value);
                      updateFx({
                        glow: size <= 0 ? undefined : { colorRgb: fx.glow?.colorRgb ?? '4EA1FF', size },
                      });
                    }}
                  />
                  <input
                    type="number"
                    aria-label="Glow Size"
                    min={0}
                    max={36}
                    step={1}
                    value={fx.glow?.size ?? 0}
                    onChange={e => {
                      const size = Number(e.currentTarget.value);
                      if (Number.isFinite(size)) {
                        updateFx({
                          glow: size <= 0 ? undefined : { colorRgb: fx.glow?.colorRgb ?? '4EA1FF', size: Math.min(36, size) },
                        });
                      }
                    }}
                  />
                </div>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('softEdges', false)}>
              <summary>Soft Edges</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Presets</span>
                  <select
                    aria-label="Soft Edges Presets"
                    value={String(fx.softEdges ?? 0)}
                    onChange={e => {
                      const pt = Number(e.currentTarget.value);
                      updateFx({ softEdges: pt <= 0 ? undefined : pt });
                    }}
                  >
                    {softEdgeSizes.map(s => (
                      <option key={s.pt} value={String(s.pt)}>{s.label}</option>
                    ))}
                  </select>
                </label>
                <div className="format-picture-slider-row">
                  <span>Size</span>
                  <input
                    type="range"
                    aria-label="Soft Edges Size Slider"
                    min={0}
                    max={50}
                    step={1}
                    value={fx.softEdges ?? 0}
                    onChange={e => {
                      const pt = Number(e.currentTarget.value);
                      updateFx({ softEdges: pt <= 0 ? undefined : pt });
                    }}
                  />
                  <input
                    type="number"
                    aria-label="Soft Edges Size"
                    min={0}
                    max={50}
                    step={1}
                    value={fx.softEdges ?? 0}
                    onChange={e => {
                      const pt = Number(e.currentTarget.value);
                      if (Number.isFinite(pt)) {
                        updateFx({ softEdges: pt <= 0 ? undefined : Math.min(50, pt) });
                      }
                    }}
                  />
                </div>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('bevel', true)}>
              <summary>3-D Format</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Top bevel</span>
                  <select
                    aria-label="Top Bevel"
                    value={fx.bevel ?? 'none'}
                    onChange={e => updateFx({ bevel: e.currentTarget.value === 'none' ? undefined : e.currentTarget.value })}
                  >
                    {bevelPresets.map(p => (
                      <option key={p.id} value={p.id}>{p.label}</option>
                    ))}
                  </select>
                </label>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('rotation3d', false)}>
              <summary>3-D Rotation</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Presets</span>
                  <select
                    aria-label="3-D Rotation Presets"
                    value={fx.rotation3d ?? 'none'}
                    onChange={e => updateFx({ rotation3d: e.currentTarget.value === 'none' ? undefined : e.currentTarget.value })}
                  >
                    {rotation3dPresets.map(p => (
                      <option key={p.id} value={p.id}>{p.label}</option>
                    ))}
                  </select>
                </label>
              </div>
            </details>
          </>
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
                    aria-label="Format Picture Height"
                    min={24}
                    max={4096}
                    value={Math.round(picture.placement.height)}
                    onChange={e => updateSize('height', Number(e.currentTarget.value))}
                  />
                </label>
                <label className="format-chart-field-row">
                  <span>Width (px)</span>
                  <input
                    type="number"
                    aria-label="Format Picture Width"
                    min={24}
                    max={4096}
                    value={Math.round(picture.placement.width)}
                    onChange={e => updateSize('width', Number(e.currentTarget.value))}
                  />
                </label>
                <label className="format-chart-field-row">
                  <span>Rotation (°)</span>
                  <input
                    type="number"
                    aria-label="Format Picture Rotation"
                    min={0}
                    max={359}
                    value={Math.round(picture.placement.rotation ?? 0)}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      if (Number.isFinite(val)) {
                        onUpdatePlacement({ rotation: ((Math.round(val) % 360) + 360) % 360 });
                      }
                    }}
                  />
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={lockAspect}
                    onChange={e => onUpdateStyle({ lockAspectRatio: e.currentTarget.checked })}
                  />
                  <span>Lock aspect ratio</span>
                </label>
                <button
                  type="button"
                  className="format-chart-delete-btn"
                  onClick={() => onResetPicture(true)}
                >
                  Reset
                </button>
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
                      name="pic-pane-placement"
                      checked={(picture.placement.mode ?? 'moveAndSize') === mode}
                      onChange={() => onUpdatePlacement({ mode: mode as DrawingPlacementMode })}
                    />
                    <span>{label}</span>
                  </label>
                ))}
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('altText', false)}>
              <summary>Alt Text</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Name</span>
                  <input
                    type="text"
                    aria-label="Picture Name"
                    value={nameDraft}
                    onChange={e => setNameDraft(e.currentTarget.value)}
                    onBlur={commitAltName}
                    onKeyDown={e => { if (e.key === 'Enter') commitAltName(); }}
                  />
                </label>
                <label className="format-picture-textarea-wrap">
                  <span>Description</span>
                  <textarea
                    className="format-picture-textarea"
                    aria-label="Picture Alt Text Description"
                    rows={3}
                    value={altDraft}
                    disabled={picture.decorative === true}
                    onChange={e => setAltDraft(e.currentTarget.value)}
                    onBlur={commitAltDesc}
                  />
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={picture.decorative === true}
                    onChange={e => onUpdateStyle({ decorative: e.currentTarget.checked })}
                  />
                  <span>Mark as decorative</span>
                </label>
              </div>
            </details>
          </>
        )}

        {category === 'picture' && (
          <>
            <details className="format-chart-section" open={isSectionOpen('corrections', true)}>
              <summary>Picture Corrections</summary>
              <div className="format-chart-group">
                <div className="format-picture-slider-row">
                  <span>Sharpness</span>
                  <input
                    type="range"
                    aria-label="Sharpness Slider"
                    min={-50}
                    max={50}
                    step={5}
                    value={adj.sharpness ?? 0}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      updateAdj({ sharpness: val === 0 ? undefined : val });
                    }}
                  />
                  <input
                    type="number"
                    aria-label="Sharpness"
                    min={-50}
                    max={50}
                    step={5}
                    value={adj.sharpness ?? 0}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      if (Number.isFinite(val)) updateAdj({ sharpness: val === 0 ? undefined : Math.max(-50, Math.min(50, val)) });
                    }}
                  />
                </div>
                <div className="format-picture-slider-row">
                  <span>Brightness</span>
                  <input
                    type="range"
                    aria-label="Brightness Slider"
                    min={-100}
                    max={100}
                    step={5}
                    value={adj.brightness ?? 0}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      updateAdj({ brightness: val === 0 ? undefined : val });
                    }}
                  />
                  <input
                    type="number"
                    aria-label="Brightness"
                    min={-100}
                    max={100}
                    step={5}
                    value={adj.brightness ?? 0}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      if (Number.isFinite(val)) updateAdj({ brightness: val === 0 ? undefined : Math.max(-100, Math.min(100, val)) });
                    }}
                  />
                </div>
                <div className="format-picture-slider-row">
                  <span>Contrast</span>
                  <input
                    type="range"
                    aria-label="Contrast Slider"
                    min={-100}
                    max={100}
                    step={5}
                    value={adj.contrast ?? 0}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      updateAdj({ contrast: val === 0 ? undefined : val });
                    }}
                  />
                  <input
                    type="number"
                    aria-label="Contrast"
                    min={-100}
                    max={100}
                    step={5}
                    value={adj.contrast ?? 0}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      if (Number.isFinite(val)) updateAdj({ contrast: val === 0 ? undefined : Math.max(-100, Math.min(100, val)) });
                    }}
                  />
                </div>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('color', false)}>
              <summary>Picture Color</summary>
              <div className="format-chart-group">
                <div className="format-picture-slider-row">
                  <span>Saturation</span>
                  <input
                    type="range"
                    aria-label="Saturation Slider"
                    min={0}
                    max={400}
                    step={10}
                    value={adj.saturation ?? 100}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      updateAdj({ saturation: val === 100 ? undefined : val });
                    }}
                  />
                  <input
                    type="number"
                    aria-label="Saturation"
                    min={0}
                    max={400}
                    step={10}
                    value={adj.saturation ?? 100}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      if (Number.isFinite(val)) updateAdj({ saturation: val === 100 ? undefined : Math.max(0, Math.min(400, val)) });
                    }}
                  />
                </div>
                <div className="format-picture-slider-row">
                  <span>Temp (K)</span>
                  <input
                    type="range"
                    aria-label="Temperature Slider"
                    min={4700}
                    max={11200}
                    step={100}
                    value={adj.temperature ?? 6500}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      updateAdj({ temperature: val === 6500 ? undefined : val });
                    }}
                  />
                  <input
                    type="number"
                    aria-label="Temperature"
                    min={1500}
                    max={15000}
                    step={100}
                    value={adj.temperature ?? 6500}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      if (Number.isFinite(val)) updateAdj({ temperature: val === 6500 ? undefined : Math.max(1500, Math.min(15000, val)) });
                    }}
                  />
                </div>
                <label className="format-chart-field-row">
                  <span>Recolor</span>
                  <select
                    aria-label="Recolor"
                    value={adj.recolor ?? 'none'}
                    onChange={e => updateAdj({ recolor: e.currentTarget.value === 'none' ? undefined : e.currentTarget.value })}
                  >
                    {recolorPresets.map(p => (
                      <option key={p.id} value={p.id}>{p.label}</option>
                    ))}
                  </select>
                </label>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('artistic', false)}>
              <summary>Artistic Effects</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Effect</span>
                  <select
                    aria-label="Artistic Effect"
                    value={adj.artisticEffect ?? 'none'}
                    onChange={e => updateAdj({ artisticEffect: e.currentTarget.value === 'none' ? undefined : e.currentTarget.value })}
                  >
                    {artisticEffectPresets.map(p => (
                      <option key={p.id} value={p.id}>{p.label}</option>
                    ))}
                  </select>
                </label>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('transparency', false)}>
              <summary>Picture Transparency</summary>
              <div className="format-chart-group">
                <div className="format-picture-slider-row">
                  <span>Transparency</span>
                  <input
                    type="range"
                    aria-label="Transparency Slider"
                    min={0}
                    max={95}
                    step={5}
                    value={transparencyPct}
                    onChange={e => {
                      const pct = Number(e.currentTarget.value);
                      const nextOpacity = Math.max(0.05, Math.min(1, Math.round((1 - pct / 100) * 100) / 100));
                      onUpdateStyle({ opacity: nextOpacity });
                    }}
                  />
                  <input
                    type="number"
                    aria-label="Transparency Percentage"
                    min={0}
                    max={95}
                    step={5}
                    value={transparencyPct}
                    onChange={e => {
                      const pct = Number(e.currentTarget.value);
                      if (Number.isFinite(pct)) {
                        const clamped = Math.max(0, Math.min(95, pct));
                        const nextOpacity = Math.max(0.05, Math.min(1, Math.round((1 - clamped / 100) * 100) / 100));
                        onUpdateStyle({ opacity: nextOpacity });
                      }
                    }}
                  />
                </div>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('crop', false)}>
              <summary>Crop</summary>
              <div className="format-chart-group">
                {(['top', 'right', 'bottom', 'left'] as const).map(edge => (
                  <label key={edge} className="format-chart-field-row">
                    <span>{`${edge[0]!.toUpperCase()}${edge.slice(1)} (%)`}</span>
                    <input
                      type="number"
                      aria-label={`Crop ${edge}`}
                      min={0}
                      max={90}
                      step={1}
                      value={Math.round(crop[edge] * 100)}
                      onChange={e => updateCropEdge(edge, Number(e.currentTarget.value))}
                    />
                  </label>
                ))}
              </div>
            </details>
          </>
        )}
      </div>
    </aside>
  );
}
