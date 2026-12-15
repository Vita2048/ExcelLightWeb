import { useEffect, useRef, useState } from 'react';
import {
  flipStrokeAboutCenter,
  inkLimits,
  inkSelectionBounds,
  rotateStrokeAboutCenter,
  scaleInkPoints,
  type InkBounds,
  type InkEffect,
  type InkStroke,
  type InkTool,
} from '../../core/ink';
import type { InkStrokePatch } from '../../application/ink-commands';
import type { DocumentId } from '../../core/workbook';
import { DashTypePicker } from '../charts/FormatChartPane';
import { drawEffectOptions, drawInkPaletteColors } from './draw-presets';

export type FormatInkCategory = 'inkLine' | 'sizeProps';
export type FormatInkSection = 'style' | 'size' | 'properties' | 'altText';

const categories: readonly {
  readonly id: FormatInkCategory;
  readonly label: string;
}[] = [
  { id: 'inkLine', label: 'Ink & Line' },
  { id: 'sizeProps', label: 'Size & Properties' },
];

function InkCategoryIcon({ category }: { readonly category: FormatInkCategory }) {
  if (category === 'inkLine') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
        <path d="M3 12.5 C5.5 7, 9 11.5, 13 4.5" fill="none" stroke="currentColor" strokeWidth="1.7" strokeLinecap="round" />
        <circle cx="13" cy="4.5" r="1.4" fill="currentColor" />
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

export function FormatInkPane({
  width,
  strokes,
  initialCategory,
  initialSection,
  requestSeq,
  onUpdateStrokes,
  onClose,
}: {
  readonly width: number;
  readonly strokes: readonly InkStroke[];
  readonly initialCategory: FormatInkCategory;
  readonly initialSection?: FormatInkSection | undefined;
  readonly requestSeq?: number | undefined;
  readonly onUpdateStrokes: (
    updates: readonly { readonly id: DocumentId; readonly patch: InkStrokePatch }[],
    label?: string,
  ) => void;
  readonly onClose: () => void;
}) {
  const primary = strokes[0]!;
  const [category, setCategory] = useState<FormatInkCategory>(initialCategory);
  const [nameDraft, setNameDraft] = useState(primary.name ?? '');
  const [altDraft, setAltDraft] = useState(primary.altText ?? '');
  const [transparencyDraft, setTransparencyDraft] = useState<number | undefined>(undefined);
  const [colorDraft, setColorDraft] = useState<string | undefined>(undefined);
  const [rotationDraft, setRotationDraft] = useState<string | undefined>(undefined);
  const transparencyDraftRef = useRef<number | undefined>(undefined);
  const colorDraftRef = useRef<string | undefined>(undefined);
  const transparencyInputRef = useRef<HTMLInputElement>(null);
  const colorInputRef = useRef<HTMLInputElement>(null);
  const altDescRef = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    setCategory(initialCategory);
  }, [initialCategory, initialSection, requestSeq, primary.id]);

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
  }, [initialSection, requestSeq, primary.id]);

  useEffect(() => {
    setNameDraft(primary.name ?? '');
    setAltDraft(primary.altText ?? '');
    setTransparencyDraft(undefined);
    transparencyDraftRef.current = undefined;
    setColorDraft(undefined);
    colorDraftRef.current = undefined;
    setRotationDraft(undefined);
  }, [primary.id, primary.name, primary.altText, primary.opacity, primary.colorRgb, primary.rotation]);

  const bounds = inkSelectionBounds(strokes) ?? { x: 0, y: 0, width: 24, height: 24 };
  const lockAspect = primary.lockAspectRatio === true;
  const ratio = bounds.width / Math.max(1, bounds.height);

  function patchAll(patch: InkStrokePatch, label = 'Format Ink') {
    onUpdateStrokes(
      strokes.map(s => ({ id: s.id, patch })),
      label,
    );
  }

  function resizeTo(axis: 'width' | 'height', valueRaw: number) {
    if (!Number.isFinite(valueRaw)) return;
    const clamped = Math.max(12, Math.min(4096, Math.round(valueRaw)));
    let nextW = bounds.width;
    let nextH = bounds.height;
    if (axis === 'width') {
      nextW = clamped;
      if (lockAspect) nextH = Math.max(12, Math.min(4096, Math.round(clamped / ratio)));
    } else {
      nextH = clamped;
      if (lockAspect) nextW = Math.max(12, Math.min(4096, Math.round(clamped * ratio)));
    }
    const target: InkBounds = { x: bounds.x, y: bounds.y, width: nextW, height: nextH };
    onUpdateStrokes(
      strokes.map(s => ({
        id: s.id,
        patch: { points: scaleInkPoints(s.points, bounds, target, 4) },
      })),
      'Resize Ink',
    );
  }

  function rotateBy(deg: number) {
    const cx = bounds.x + bounds.width / 2;
    const cy = bounds.y + bounds.height / 2;
    onUpdateStrokes(
      strokes.map(s => ({
        id: s.id,
        patch: rotateStrokeAboutCenter(s, cx, cy, deg),
      })),
      'Rotate Ink',
    );
  }

  function flipAxis(axis: 'horizontal' | 'vertical') {
    const cx = bounds.x + bounds.width / 2;
    const cy = bounds.y + bounds.height / 2;
    onUpdateStrokes(
      strokes.map(s => ({
        id: s.id,
        patch: flipStrokeAboutCenter(s, cx, cy, axis),
      })),
      'Flip Ink',
    );
  }

  function previewInkOpacity(opacity: number) {
    for (const s of strokes) {
      document.querySelectorAll(`[data-ink-id="${s.id}"]`).forEach(el => {
        (el as HTMLElement).style.opacity = String(opacity);
      });
    }
  }

  function previewInkColor(hex: string) {
    for (const s of strokes) {
      document.querySelectorAll(`[data-ink-id="${s.id}"]`).forEach(el => {
        el.querySelectorAll('path[stroke]:not([stroke="transparent"]), path[data-ink-chisel], circle[fill]').forEach(node => {
          if (node.tagName === 'circle' || node.hasAttribute('data-ink-chisel')) node.setAttribute('fill', hex);
          else node.setAttribute('stroke', hex);
        });
      });
    }
  }

  function commitTransparencyDraft(pctRaw?: number) {
    const pct = pctRaw ?? transparencyDraftRef.current;
    if (pct === undefined || !Number.isFinite(pct)) return;
    transparencyDraftRef.current = undefined;
    setTransparencyDraft(undefined);
    const opacity = Math.round(Math.max(inkLimits.minOpacity, Math.min(1, 1 - pct / 100)) * 100) / 100;
    if (Math.abs(opacity - primary.opacity) > 0.001) {
      patchAll({ opacity });
    }
  }

  function commitColorDraft(hexRaw?: string) {
    const hex = hexRaw ?? colorDraftRef.current;
    if (!hex) return;
    colorDraftRef.current = undefined;
    setColorDraft(undefined);
    const rgb = hex.slice(1).toUpperCase();
    if (rgb !== primary.colorRgb || (primary.effect && primary.effect !== 'solid')) {
      patchAll({ colorRgb: rgb, effect: 'solid' });
    }
  }

  const commitTransparencyRef = useRef(commitTransparencyDraft);
  commitTransparencyRef.current = commitTransparencyDraft;
  const commitColorRef = useRef(commitColorDraft);
  commitColorRef.current = commitColorDraft;

  useEffect(() => {
    const rangeEl = transparencyInputRef.current;
    const colorEl = colorInputRef.current;
    const onRangeChange = () => {
      if (rangeEl) commitTransparencyRef.current(Number(rangeEl.value));
    };
    const onColorChange = () => {
      if (colorEl) commitColorRef.current(colorEl.value);
    };
    rangeEl?.addEventListener('change', onRangeChange);
    colorEl?.addEventListener('change', onColorChange);
    return () => {
      rangeEl?.removeEventListener('change', onRangeChange);
      colorEl?.removeEventListener('change', onColorChange);
    };
  }, [category]);

  function commitName() {
    const trimmed = nameDraft.trim();
    if (!trimmed) {
      setNameDraft(primary.name ?? '');
      return;
    }
    if (trimmed !== (primary.name ?? '')) {
      onUpdateStrokes([{ id: primary.id, patch: { name: trimmed } }], 'Rename Ink');
    }
  }

  function commitAltDesc() {
    if (altDraft !== (primary.altText ?? '')) {
      patchAll({ altText: altDraft || null }, 'Update Ink Alt Text');
    }
  }

  const isSectionOpen = (section: FormatInkSection, defaultOpen = false) =>
    initialSection ? initialSection === section || defaultOpen : defaultOpen;

  const transparencyPct = Math.round((1 - primary.opacity) * 100);

  return (
    <aside
      className="format-chart-pane"
      style={{ width }}
      aria-label="Format Ink"
    >
      <div className="format-chart-header">
        <div className="format-chart-title-row">
          <h2>Format Ink</h2>
          <button
            type="button"
            className="icon-button"
            aria-label="Close Format Ink"
            title="Close"
            onClick={onClose}
          >
            ×
          </button>
        </div>
        <div className="format-chart-icon-tabs" role="tablist" aria-label="Format Ink categories">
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
              <InkCategoryIcon category={item.id} />
            </button>
          ))}
        </div>
      </div>

      <div className="format-chart-body">
        {category === 'inkLine' && (
          <>
            <details className="format-chart-section" open={isSectionOpen('style', true)}>
              <summary>Ink Style</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Tool</span>
                  <select
                    aria-label="Ink Tool"
                    value={primary.tool}
                    onChange={e => patchAll({ tool: e.currentTarget.value as InkTool })}
                  >
                    <option value="pen">Pen</option>
                    <option value="pencil">Pencil</option>
                    <option value="highlighter">Highlighter</option>
                  </select>
                </label>

                <label className="format-chart-field-row">
                  <span>Effect</span>
                  <select
                    aria-label="Ink Effect"
                    value={primary.effect ?? 'solid'}
                    onChange={e => patchAll({ effect: e.currentTarget.value as InkEffect })}
                  >
                    {drawEffectOptions.map(eff => (
                      <option key={eff.id} value={eff.id}>{eff.label}</option>
                    ))}
                  </select>
                </label>

                <label className="format-chart-field-row">
                  <span>Color</span>
                  <input
                    ref={colorInputRef}
                    type="color"
                    aria-label="Ink Pane Color"
                    value={colorDraft ?? `#${primary.colorRgb}`}
                    onChange={e => {
                      const hex = e.currentTarget.value;
                      colorDraftRef.current = hex;
                      setColorDraft(hex);
                      previewInkColor(hex);
                    }}
                    onBlur={() => commitColorDraft()}
                  />
                </label>

                <div className="draw-pen-color-grid" role="group" aria-label="Ink color presets">
                  {drawInkPaletteColors.map(swatch => (
                    <button
                      key={swatch.hex}
                      type="button"
                      className={'draw-pen-color-swatch' + (primary.colorRgb === swatch.hex && (!primary.effect || primary.effect === 'solid') ? ' active' : '')}
                      aria-label={swatch.label}
                      title={swatch.label}
                      style={{ backgroundColor: `#${swatch.hex}` }}
                      onClick={() => patchAll({ colorRgb: swatch.hex, effect: 'solid' })}
                    />
                  ))}
                </div>

                <label className="format-chart-field-row">
                  <span>Width (px)</span>
                  <input
                    type="number"
                    aria-label="Ink Pane Width"
                    min={inkLimits.minWidth}
                    max={inkLimits.maxWidth}
                    step={0.5}
                    value={primary.width}
                    onChange={e => {
                      const val = Number(e.currentTarget.value);
                      if (Number.isFinite(val)) {
                        patchAll({
                          width: Math.max(inkLimits.minWidth, Math.min(inkLimits.maxWidth, val)),
                        });
                      }
                    }}
                  />
                </label>

                <label className="format-chart-field-row">
                  <span>Transparency ({transparencyDraft ?? transparencyPct}%)</span>
                  <input
                    ref={transparencyInputRef}
                    type="range"
                    aria-label="Ink Pane Transparency"
                    min={0}
                    max={95}
                    value={transparencyDraft ?? transparencyPct}
                    onChange={e => {
                      const pct = Number(e.currentTarget.value);
                      if (Number.isFinite(pct)) {
                        transparencyDraftRef.current = pct;
                        setTransparencyDraft(pct);
                        const opacity = Math.max(inkLimits.minOpacity, Math.min(1, 1 - pct / 100));
                        previewInkOpacity(Math.round(opacity * 100) / 100);
                      }
                    }}
                    onPointerUp={() => commitTransparencyDraft()}
                    onKeyUp={() => commitTransparencyDraft()}
                    onBlur={() => commitTransparencyDraft()}
                  />
                </label>

                <div className="format-chart-field-row">
                  <span>Dash type</span>
                  <DashTypePicker
                    ariaLabel="Ink Pane Dash Type"
                    value={primary.dash ?? 'solid'}
                    onChange={dash => patchAll({ dash })}
                  />
                </div>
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
                    aria-label="Format Ink Height"
                    min={12}
                    max={4096}
                    value={Math.round(bounds.height)}
                    onChange={e => resizeTo('height', Number(e.currentTarget.value))}
                  />
                </label>
                <label className="format-chart-field-row">
                  <span>Width (px)</span>
                  <input
                    type="number"
                    aria-label="Format Ink Width"
                    min={12}
                    max={4096}
                    value={Math.round(bounds.width)}
                    onChange={e => resizeTo('width', Number(e.currentTarget.value))}
                  />
                </label>
                <label className="format-chart-field-row">
                  <span>Rotation (°)</span>
                  <input
                    type="number"
                    aria-label="Format Ink Rotation"
                    min={0}
                    max={359}
                    value={rotationDraft ?? String(Math.round(primary.rotation ?? 0))}
                    onChange={e => {
                      const raw = e.currentTarget.value;
                      setRotationDraft(raw);
                      const v = Number(raw);
                      if (Number.isFinite(v) && raw.trim() !== '') {
                        patchAll({ rotation: ((Math.round(v) % 360) + 360) % 360 });
                      }
                    }}
                    onBlur={() => setRotationDraft(undefined)}
                  />
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={lockAspect}
                    onChange={e => patchAll({ lockAspectRatio: e.currentTarget.checked || null })}
                  />
                  <span>Lock aspect ratio</span>
                </label>
                <div className="format-ink-transform-row">
                  <button type="button" className="selection-pane-btn" onClick={() => rotateBy(90)}>
                    Rotate Right 90°
                  </button>
                  <button type="button" className="selection-pane-btn" onClick={() => rotateBy(-90)}>
                    Rotate Left 90°
                  </button>
                  <button type="button" className="selection-pane-btn" onClick={() => flipAxis('horizontal')}>
                    Flip Horizontal
                  </button>
                  <button type="button" className="selection-pane-btn" onClick={() => flipAxis('vertical')}>
                    Flip Vertical
                  </button>
                </div>
              </div>
            </details>

            <details className="format-chart-section" open={isSectionOpen('properties', true)}>
              <summary>Properties</summary>
              <div className="format-chart-group">
                <label className="format-chart-field-row">
                  <span>Name</span>
                  <input
                    type="text"
                    aria-label="Ink Name"
                    value={nameDraft}
                    onChange={e => setNameDraft(e.currentTarget.value)}
                    onBlur={commitName}
                    onKeyDown={e => { if (e.key === 'Enter') commitName(); }}
                  />
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={primary.hidden === true}
                    onChange={e => patchAll({ hidden: e.currentTarget.checked || null })}
                  />
                  <span>Hide ink</span>
                </label>
              </div>
            </details>

            <details
              key={initialSection === 'altText' ? `altText-${requestSeq ?? 0}` : 'altText'}
              className="format-chart-section"
              open={isSectionOpen('altText', false)}
            >
              <summary>Alt Text</summary>
              <div className="format-chart-group">
                <label className="format-picture-textarea-wrap">
                  <span>Description</span>
                  <textarea
                    ref={altDescRef}
                    rows={3}
                    aria-label="Ink Alt Description"
                    value={altDraft}
                    disabled={primary.decorative === true}
                    onChange={e => setAltDraft(e.currentTarget.value)}
                    onBlur={commitAltDesc}
                  />
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={primary.decorative === true}
                    onChange={e => patchAll({ decorative: e.currentTarget.checked || null })}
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
