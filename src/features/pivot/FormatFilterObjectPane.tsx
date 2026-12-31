import { useEffect, useRef, useState } from 'react';
import type { SlicerDocument } from '../../core/slicer';
import type { TimelineDocument } from '../../core/timeline';
import type { SlicerPatch } from '../../application/slicer-commands';
import type { TimelinePatch } from '../../application/timeline-commands';

export type FormatFilterObjectSection = 'size' | 'properties' | 'altText';

export interface FormatFilterObjectPaneProps {
  readonly width: number;
  readonly kind: 'slicer' | 'timeline';
  readonly slicer?: SlicerDocument | undefined;
  readonly timeline?: TimelineDocument | undefined;
  readonly initialSection: FormatFilterObjectSection;
  readonly requestSeq?: number | undefined;
  readonly onUpdateSlicer?: ((patch: SlicerPatch) => void) | undefined;
  readonly onUpdateTimeline?: ((patch: TimelinePatch) => void) | undefined;
  readonly onClose: () => void;
}

export function FormatFilterObjectPane({
  width,
  kind,
  slicer,
  timeline,
  initialSection,
  requestSeq,
  onUpdateSlicer,
  onUpdateTimeline,
  onClose,
}: FormatFilterObjectPaneProps) {
  const target = kind === 'slicer' ? slicer : timeline;
  const isSlicer = kind === 'slicer';
  const [captionDraft, setCaptionDraft] = useState(target?.caption ?? '');
  const [altDraft, setAltDraft] = useState(target?.altText ?? '');
  const altDescRef = useRef<HTMLTextAreaElement>(null);

  useEffect(() => {
    setCaptionDraft(target?.caption ?? '');
    setAltDraft(target?.altText ?? '');
  }, [target?.id, target?.caption, target?.altText]);

  useEffect(() => {
    if (initialSection === 'altText') {
      requestAnimationFrame(() => altDescRef.current?.focus());
    }
  }, [initialSection, requestSeq, target?.id]);

  if (!target) return null;

  const minWidth = isSlicer ? 120 : 220;
  const minHeight = isSlicer ? 110 : 96;

  const commitCaption = () => {
    if (captionDraft === target.caption) return;
    if (isSlicer) onUpdateSlicer?.({ caption: captionDraft });
    else onUpdateTimeline?.({ caption: captionDraft });
  };

  const commitAltText = () => {
    if (altDraft === (target.altText ?? '')) return;
    if (isSlicer) onUpdateSlicer?.({ altText: altDraft });
    else onUpdateTimeline?.({ altText: altDraft });
  };

  const updateSize = (field: 'width' | 'height', value: number) => {
    if (!Number.isFinite(value)) return;
    const clamped = field === 'width' ? Math.max(minWidth, Math.min(4096, Math.round(value))) : Math.max(minHeight, Math.min(4096, Math.round(value)));
    const nextAnchor = { ...target.anchor, [field]: clamped };
    if (isSlicer) onUpdateSlicer?.({ anchor: nextAnchor });
    else onUpdateTimeline?.({ anchor: nextAnchor });
  };

  const isSectionOpen = (section: FormatFilterObjectSection, defaultOpen: boolean) =>
    initialSection === section ? true : defaultOpen;

  return (
    <aside
      className="pivot-pane chart-format-pane format-shape-pane"
      style={{ width }}
      aria-label={isSlicer ? 'Format Slicer' : 'Format Timeline'}
    >
      <div className="pivot-pane-header">
        <div className="chart-format-header-title">
          <strong>{isSlicer ? 'Format Slicer' : 'Format Timeline'}</strong>
          <span className="chart-format-header-sub">{target.name}</span>
        </div>
        <button
          type="button"
          className="pivot-pane-close"
          aria-label={isSlicer ? 'Close Format Slicer pane' : 'Close Format Timeline pane'}
          onClick={onClose}
        >
          ×
        </button>
      </div>

      <div className="chart-format-body">
        <details
          key={initialSection === 'size' ? `size-${requestSeq ?? 0}` : 'size'}
          className="format-chart-section"
          open={isSectionOpen('size', true)}
        >
          <summary>Size</summary>
          <div className="format-chart-group">
            <label className="format-chart-field-row">
              <span>Height (px)</span>
              <input
                type="number"
                aria-label={isSlicer ? 'Format Slicer Height' : 'Format Timeline Height'}
                min={minHeight}
                max={4096}
                value={Math.round(target.anchor.height)}
                onChange={e => updateSize('height', Number(e.currentTarget.value))}
              />
            </label>
            <label className="format-chart-field-row">
              <span>Width (px)</span>
              <input
                type="number"
                aria-label={isSlicer ? 'Format Slicer Width' : 'Format Timeline Width'}
                min={minWidth}
                max={4096}
                value={Math.round(target.anchor.width)}
                onChange={e => updateSize('width', Number(e.currentTarget.value))}
              />
            </label>
          </div>
        </details>

        <details
          key={initialSection === 'properties' ? `properties-${requestSeq ?? 0}` : 'properties'}
          className="format-chart-section"
          open={isSectionOpen('properties', true)}
        >
          <summary>Properties</summary>
          <div className="format-chart-group">
            <label className="format-chart-field-row">
              <span>Caption</span>
              <input
                type="text"
                aria-label={isSlicer ? 'Slicer Caption' : 'Timeline Caption'}
                value={captionDraft}
                maxLength={255}
                onChange={e => setCaptionDraft(e.currentTarget.value)}
                onBlur={commitCaption}
                onKeyDown={e => { if (e.key === 'Enter') commitCaption(); }}
              />
            </label>
            {isSlicer && slicer && (
              <>
                <label className="format-chart-field-row">
                  <span>Columns</span>
                  <input
                    type="number"
                    min={1}
                    max={8}
                    value={slicer.columns}
                    onChange={e => {
                      const n = Number(e.currentTarget.value);
                      if (Number.isFinite(n)) onUpdateSlicer?.({ columns: Math.max(1, Math.min(8, Math.round(n))) });
                    }}
                  />
                </label>
                <label className="format-chart-field-row">
                  <span>Button Height</span>
                  <input
                    type="number"
                    min={16}
                    max={120}
                    value={slicer.buttonHeight ?? 26}
                    onChange={e => {
                      const n = Number(e.currentTarget.value);
                      if (Number.isFinite(n) && n >= 16) onUpdateSlicer?.({ buttonHeight: Math.min(120, Math.round(n)) });
                    }}
                  />
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={slicer.showHeader !== false}
                    onChange={e => onUpdateSlicer?.({ showHeader: e.currentTarget.checked })}
                  />
                  <span>Display header</span>
                </label>
              </>
            )}
            {!isSlicer && timeline && (
              <>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={timeline.showHeader !== false}
                    onChange={e => onUpdateTimeline?.({ showHeader: e.currentTarget.checked })}
                  />
                  <span>Display header</span>
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={timeline.showSelectionLabel !== false}
                    onChange={e => onUpdateTimeline?.({ showSelectionLabel: e.currentTarget.checked })}
                  />
                  <span>Display selection label</span>
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={timeline.showScrollbar !== false}
                    onChange={e => onUpdateTimeline?.({ showScrollbar: e.currentTarget.checked })}
                  />
                  <span>Display scrollbar</span>
                </label>
                <label className="format-chart-check">
                  <input
                    type="checkbox"
                    checked={timeline.showTimeLevel !== false}
                    onChange={e => onUpdateTimeline?.({ showTimeLevel: e.currentTarget.checked })}
                  />
                  <span>Display time level</span>
                </label>
              </>
            )}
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
                aria-label={isSlicer ? 'Slicer Alt Description' : 'Timeline Alt Description'}
                value={altDraft}
                onChange={e => setAltDraft(e.currentTarget.value)}
                onBlur={commitAltText}
              />
            </label>
          </div>
        </details>
      </div>
    </aside>
  );
}
