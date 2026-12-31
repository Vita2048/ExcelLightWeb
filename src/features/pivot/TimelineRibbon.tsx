import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  timelineStyles,
  type CustomTimelineStyle,
  type CustomTimelineStyleId,
  type TimelineDocument,
  type TimelineStyleId,
  type TimelineStyleSpec,
} from '../../core/timeline';
import { CustomTimelineStylePreview } from './NewTimelineStyleDialog';
import { DrawingArrangeGroup, PagerChevronIcon, type DrawingAlignAction, type DrawingRotateAction } from '../drawings/DrawingRibbonShared';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import type { TimelinePatch, TimelineReorderAction } from '../../application/timeline-commands';

export interface TimelineRibbonProps {
  readonly timeline: TimelineDocument;
  readonly customTimelineStyles?: readonly CustomTimelineStyle[] | undefined;
  readonly defaultTimelineStyle?: TimelineStyleId | undefined;
  readonly selectionPaneOpen?: boolean;
  readonly selectedCount?: number;
  readonly canGroup?: boolean;
  readonly canRegroup?: boolean;
  readonly canUngroup?: boolean;
  readonly snapToGrid?: boolean;
  readonly snapToShape?: boolean;
  readonly showGridlines?: boolean;
  readonly onUpdate: (patch: TimelinePatch) => void;
  readonly onOpenConnections: () => void;
  readonly onOpenNewTimelineStyle?: (() => void) | undefined;
  readonly onModifyCustomTimelineStyle?: ((style: CustomTimelineStyle) => void) | undefined;
  readonly onDuplicateTimelineStyle?: ((styleId: TimelineStyleId) => void) | undefined;
  readonly onDeleteCustomTimelineStyle?: ((styleId: CustomTimelineStyleId) => void) | undefined;
  readonly onSetDefaultTimelineStyle?: ((styleId: TimelineStyleId) => void) | undefined;
  readonly onReorder: (action: TimelineReorderAction) => void;
  readonly onAlign?: ((alignment: DrawingAlignAction) => void) | undefined;
  readonly onGroup?: (() => void) | undefined;
  readonly onRegroup?: (() => void) | undefined;
  readonly onUngroup?: (() => void) | undefined;
  readonly onRotate?: ((action: DrawingRotateAction) => void) | undefined;
  readonly onToggleSnapToGrid?: (() => void) | undefined;
  readonly onToggleSnapToShape?: (() => void) | undefined;
  readonly onToggleGridlines?: (() => void) | undefined;
  readonly onToggleSelectionPane?: () => void;
  readonly onDelete: () => void;
  readonly onFocusGrid?: () => void;
}

const lightStyles = timelineStyles.filter(s => s.category === 'Light');
const darkStyles = timelineStyles.filter(s => s.category === 'Dark');

function TimelineStyleSwatch({ spec }: { readonly spec: TimelineStyleSpec }) {
  return (
    <svg viewBox="0 0 56 32" width={50} height={29} aria-hidden="true" className="table-style-svg">
      <rect x="0.5" y="0.5" width="55" height="31" fill={spec.cardBg} stroke={spec.cardBorder} strokeWidth="1" />
      {spec.headerBg !== 'transparent' && (
        <rect x="1" y="1" width="54" height="7" fill={spec.headerBg} />
      )}
      <line x1="4" y1="4.5" x2="17" y2="4.5" stroke={spec.headerText} strokeWidth="1.4" strokeLinecap="round" />
      <line x1="4" y1="11" x2="15" y2="11" stroke={spec.selectionLabelText} strokeWidth="1.2" strokeLinecap="round" />
      <line x1="39" y1="11" x2="51" y2="11" stroke={spec.timeLevelText} strokeWidth="1.1" strokeLinecap="round" />
      <line x1="4" y1="15" x2="10" y2="15" stroke={spec.periodLabel1Text} strokeWidth="0.9" />
      <line x1="17" y1="15" x2="23" y2="15" stroke={spec.periodLabel1Text} strokeWidth="0.9" />
      <rect x="3" y="18" width="12" height="5.5" fill={spec.unselectedBlockBg} />
      <rect x="16" y="18" width="22" height="5.5" fill={spec.selectedBlockBg} stroke={spec.selectedBlockBorder} strokeWidth="0.6" />
      <rect x="39" y="18" width="14" height="5.5" fill={spec.unselectedBlockBg} />
      <line x1="3" y1="27.5" x2="53" y2="27.5" stroke={spec.unselectedSpaceBg} strokeWidth="1.6" />
      <rect x="14" y="26.5" width="18" height="2" rx="1" fill={spec.scrollbarThumbBg} />
    </svg>
  );
}

export function TimelineRibbon({
  timeline,
  customTimelineStyles,
  defaultTimelineStyle,
  selectionPaneOpen = false,
  selectedCount = 1,
  canGroup = false,
  canRegroup = false,
  canUngroup = false,
  snapToGrid = false,
  snapToShape = false,
  showGridlines = true,
  onUpdate,
  onOpenConnections,
  onOpenNewTimelineStyle,
  onModifyCustomTimelineStyle,
  onDuplicateTimelineStyle,
  onDeleteCustomTimelineStyle,
  onSetDefaultTimelineStyle,
  onReorder,
  onAlign,
  onGroup,
  onRegroup,
  onUngroup,
  onRotate,
  onToggleSnapToGrid,
  onToggleSnapToShape,
  onToggleGridlines,
  onToggleSelectionPane,
  onFocusGrid,
}: TimelineRibbonProps) {
  const captionId = useId();
  const heightId = useId();
  const widthId = useId();
  const moreStylesId = useId();

  const [captionDraft, setCaptionDraft] = useState(timeline.caption);
  const [stylePage, setStylePage] = useState(0);
  const [moreStylesOpen, setMoreStylesOpen] = useState(false);
  const [styleMenu, setStyleMenu] = useState<{ styleId: TimelineStyleId; x: number; y: number } | undefined>(undefined);

  const styleBoxRef = useRef<HTMLDivElement>(null);
  const moreStylesBtnRef = useRef<HTMLButtonElement>(null);
  const moreMenuRef = useRef<HTMLDivElement>(null);
  const styleMenuRef = useRef<HTMLDivElement>(null);

  const stylesPerPage = 6;
  const totalStylePages = Math.max(1, Math.ceil(timelineStyles.length / stylesPerPage));
  const visibleStyles = timelineStyles.slice(stylePage * stylesPerPage, stylePage * stylesPerPage + stylesPerPage);

  useEffect(() => {
    setCaptionDraft(timeline.caption);
  }, [timeline.id, timeline.caption]);

  useLayoutEffect(() => {
    if (!moreStylesOpen || !styleBoxRef.current || !moreMenuRef.current) return;
    positionRibbonPopup(styleBoxRef.current, moreMenuRef.current);
  }, [moreStylesOpen]);

  useEffect(() => {
    if (!moreStylesOpen && !styleMenu) return;
    const onPointerDown = (e: PointerEvent) => {
      if (styleMenuRef.current?.contains(e.target as Node)) return;
      if (moreMenuRef.current?.contains(e.target as Node)) return;
      if (moreStylesBtnRef.current?.contains(e.target as Node)) return;
      setStyleMenu(undefined);
      setMoreStylesOpen(false);
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (styleMenu) {
          setStyleMenu(undefined);
        } else {
          setMoreStylesOpen(false);
          moreStylesBtnRef.current?.focus();
        }
      }
    };
    window.addEventListener('pointerdown', onPointerDown, true);
    window.addEventListener('keydown', onKeyDown, true);
    return () => {
      window.removeEventListener('pointerdown', onPointerDown, true);
      window.removeEventListener('keydown', onKeyDown, true);
    };
  }, [moreStylesOpen, styleMenu]);

  const commitCaption = () => {
    if (captionDraft !== timeline.caption) {
      onUpdate({ caption: captionDraft });
    }
  };

  const renderStyleButton = (spec: TimelineStyleSpec, role: 'option' | 'menuitemradio') => {
    const active = timeline.style === spec.id;
    return (
      <button
        key={spec.id}
        type="button"
        role={role}
        aria-selected={role === 'option' ? active : undefined}
        aria-checked={role === 'menuitemradio' ? active : undefined}
        title={spec.label}
        aria-label={`${spec.label} (${spec.id})`}
        className={`table-style-preview-btn${active ? ' selected' : ''}`}
        onClick={() => {
          setMoreStylesOpen(false);
          onUpdate({ style: spec.id as TimelineStyleId });
          onFocusGrid?.();
        }}
        onContextMenu={e => {
          e.preventDefault();
          e.stopPropagation();
          setStyleMenu({ styleId: spec.id as TimelineStyleId, x: e.clientX, y: e.clientY });
        }}
      >
        <TimelineStyleSwatch spec={spec} />
      </button>
    );
  };

  const noop = () => {};

  return (
    <>
      <fieldset>
        <legend>Timeline</legend>
        <div className="pivot-properties-content" style={{ display: 'grid', gap: '3px' }}>
          <label className="pivot-name-label" htmlFor={captionId}>
            <span>Timeline Caption:</span>
            <input
              id={captionId}
              type="text"
              className="pivot-name-input"
              value={captionDraft}
              onChange={e => setCaptionDraft(e.currentTarget.value)}
              onBlur={commitCaption}
              onKeyDown={e => {
                if (e.key === 'Enter') { commitCaption(); e.currentTarget.blur(); }
                else if (e.key === 'Escape') { setCaptionDraft(timeline.caption); e.currentTarget.blur(); }
              }}
            />
          </label>
        </div>
        <button type="button" className="ribbon-command ribbon-large" onClick={onOpenConnections}>
          <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <rect x="3" y="4" width="8" height="10" stroke="currentColor" strokeWidth="1.4" />
            <rect x="12" y="10" width="9" height="10" stroke="#5aa9e6" strokeWidth="1.4" />
            <path d="M12 6h4v2" stroke="#5aa9e6" strokeWidth="1.4" strokeLinecap="round" strokeLinejoin="round" />
          </svg>
          <span>Report<br />Connections</span>
        </button>
      </fieldset>

      <fieldset className="table-styles-group">
        <legend>Timeline Styles</legend>
        <div ref={styleBoxRef} className="shape-format-styles-box">
          <div className="shape-styles-gallery table-styles-gallery" role="listbox" aria-label="Timeline Styles">
            {visibleStyles.map(spec => renderStyleButton(spec, 'option'))}
          </div>
          <div className="shape-format-gallery-pager" aria-label="Timeline Styles navigation">
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Previous timeline styles"
              disabled={stylePage <= 0}
              onClick={() => setStylePage(p => Math.max(0, p - 1))}
            >
              <PagerChevronIcon kind="up" />
            </button>
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Next timeline styles"
              disabled={stylePage >= totalStylePages - 1}
              onClick={() => setStylePage(p => Math.min(totalStylePages - 1, p + 1))}
            >
              <PagerChevronIcon kind="down" />
            </button>
            <button
              ref={moreStylesBtnRef}
              type="button"
              className="shape-format-pager-btn"
              aria-label="More Timeline Styles"
              aria-haspopup="menu"
              aria-expanded={moreStylesOpen}
              aria-controls={moreStylesOpen ? moreStylesId : undefined}
              onClick={() => setMoreStylesOpen(open => !open)}
            >
              <PagerChevronIcon kind="more" />
            </button>
          </div>
        </div>
      </fieldset>

      <DrawingArrangeGroup
        selectedCount={selectedCount}
        snapToGrid={snapToGrid}
        snapToShape={snapToShape}
        showGridlines={showGridlines}
        canGroup={canGroup}
        canRegroup={canRegroup}
        canUngroup={canUngroup}
        canRotate={false}
        selectionPaneOpen={selectionPaneOpen}
        onToggleSelectionPane={onToggleSelectionPane ?? noop}
        onReorder={onReorder}
        onAlign={onAlign ?? noop}
        onToggleSnapToGrid={onToggleSnapToGrid ?? noop}
        onToggleSnapToShape={onToggleSnapToShape ?? noop}
        onToggleGridlines={onToggleGridlines ?? noop}
        onGroup={onGroup ?? noop}
        onRegroup={onRegroup ?? noop}
        onUngroup={onUngroup ?? noop}
        onRotate={onRotate ?? noop}
      />

      <fieldset>
        <legend>Size</legend>
        <div className="pivot-properties-content" style={{ display: 'grid', gap: '4px' }}>
          <label className="pivot-name-label slicer-metric-label" htmlFor={heightId}>
            <span>Height:</span>
            <input
              id={heightId}
              type="number"
              min={96}
              className="pivot-name-input"
              style={{ width: '58px' }}
              value={Math.round(timeline.anchor.height)}
              onChange={e => {
                const h = Number(e.currentTarget.value);
                if (Number.isFinite(h) && h >= 96) onUpdate({ anchor: { ...timeline.anchor, height: h } });
              }}
            />
          </label>
          <label className="pivot-name-label slicer-metric-label" htmlFor={widthId}>
            <span>Width:</span>
            <input
              id={widthId}
              type="number"
              min={220}
              className="pivot-name-input"
              style={{ width: '58px' }}
              value={Math.round(timeline.anchor.width)}
              onChange={e => {
                const w = Number(e.currentTarget.value);
                if (Number.isFinite(w) && w >= 220) onUpdate({ anchor: { ...timeline.anchor, width: w } });
              }}
            />
          </label>
        </div>
      </fieldset>

      <fieldset>
        <legend>Show</legend>
        <div className="timeline-show-grid">
          <label className="timeline-show-check">
            <input
              type="checkbox"
              checked={timeline.showHeader !== false}
              onChange={e => {
                onUpdate({ showHeader: e.currentTarget.checked });
                onFocusGrid?.();
              }}
            />
            <span>Header</span>
          </label>
          <label className="timeline-show-check">
            <input
              type="checkbox"
              checked={timeline.showScrollbar !== false}
              onChange={e => {
                onUpdate({ showScrollbar: e.currentTarget.checked });
                onFocusGrid?.();
              }}
            />
            <span>Scrollbar</span>
          </label>
          <label className="timeline-show-check">
            <input
              type="checkbox"
              checked={timeline.showSelectionLabel !== false}
              onChange={e => {
                onUpdate({ showSelectionLabel: e.currentTarget.checked });
                onFocusGrid?.();
              }}
            />
            <span>Selection Label</span>
          </label>
          <label className="timeline-show-check">
            <input
              type="checkbox"
              checked={timeline.showTimeLevel !== false}
              onChange={e => {
                onUpdate({ showTimeLevel: e.currentTarget.checked });
                onFocusGrid?.();
              }}
            />
            <span>Time Level</span>
          </label>
        </div>
      </fieldset>

      {moreStylesOpen && createPortal(
        <div
          id={moreStylesId}
          ref={moreMenuRef}
          role="menu"
          aria-label="Timeline Styles gallery"
          className="ribbon-flyout table-styles-flyout"
          style={{ position: 'fixed', left: 0, top: 0 }}
        >
          {customTimelineStyles && customTimelineStyles.length > 0 && (
            <>
              <div className="table-styles-section-title">Custom</div>
              <div className="table-styles-grid">
                {customTimelineStyles.map(cs => {
                  const selected = timeline.style === cs.id;
                  return (
                    <button
                      key={cs.id}
                      type="button"
                      role="menuitemradio"
                      aria-checked={selected}
                      className={`table-style-preview-btn${selected ? ' selected' : ''}`}
                      aria-label={`${cs.name} (${cs.id})`}
                      title={cs.name}
                      onClick={() => {
                        setMoreStylesOpen(false);
                        onUpdate({ style: cs.id });
                        onFocusGrid?.();
                      }}
                      onContextMenu={e => {
                        e.preventDefault();
                        e.stopPropagation();
                        setStyleMenu({ styleId: cs.id, x: e.clientX, y: e.clientY });
                      }}
                    >
                      <CustomTimelineStylePreview elements={cs.elements} width={50} height={29} />
                    </button>
                  );
                })}
              </div>
            </>
          )}
          <div className="table-styles-section-title">Light</div>
          <div className="table-styles-grid">
            {lightStyles.map(spec => renderStyleButton(spec, 'menuitemradio'))}
          </div>
          <div className="table-styles-section-title">Dark</div>
          <div className="table-styles-grid">
            {darkStyles.map(spec => renderStyleButton(spec, 'menuitemradio'))}
          </div>
          {onOpenNewTimelineStyle && (
            <>
              <div className="table-styles-flyout-divider" role="separator" />
              <button
                type="button"
                role="menuitem"
                className="table-styles-new-btn"
                onClick={() => {
                  setMoreStylesOpen(false);
                  onOpenNewTimelineStyle();
                }}
              >
                <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                  <rect x="1" y="2.5" width="14" height="10" rx="1" stroke="currentColor" strokeWidth="1.2" />
                  <rect x="3" y="6.5" width="4" height="3.5" fill="var(--accent)" />
                  <rect x="8.5" y="6.5" width="4" height="3.5" fill="currentColor" fillOpacity="0.35" />
                </svg>
                <span>New Timeline Style...</span>
              </button>
            </>
          )}
        </div>,
        document.body,
      )}
      {styleMenu && createPortal(
        <div
          ref={styleMenuRef}
          role="menu"
          aria-label="Timeline Style options"
          className="ribbon-flyout table-style-context-menu"
          style={{ position: 'fixed', left: styleMenu.x, top: styleMenu.y }}
        >
          <button
            type="button"
            role="menuitem"
            className="table-style-context-item"
            onClick={() => {
              const target = styleMenu.styleId;
              setStyleMenu(undefined);
              setMoreStylesOpen(false);
              onUpdate({ style: target });
              onFocusGrid?.();
            }}
          >
            Apply
          </button>
          <div className="table-style-context-divider" role="separator" />
          {(() => {
            const custom = customTimelineStyles?.find(cs => cs.id === styleMenu.styleId);
            const isDefault = defaultTimelineStyle === styleMenu.styleId;
            return (
              <>
                <button
                  type="button"
                  role="menuitem"
                  disabled={!custom}
                  className="table-style-context-item"
                  onClick={() => {
                    if (!custom) return;
                    setStyleMenu(undefined);
                    setMoreStylesOpen(false);
                    onModifyCustomTimelineStyle?.(custom);
                  }}
                >
                  Modify...
                </button>
                <button
                  type="button"
                  role="menuitem"
                  className="table-style-context-item"
                  onClick={() => {
                    const target = styleMenu.styleId;
                    setStyleMenu(undefined);
                    setMoreStylesOpen(false);
                    onDuplicateTimelineStyle?.(target);
                  }}
                >
                  Duplicate...
                </button>
                <button
                  type="button"
                  role="menuitem"
                  disabled={!custom}
                  className="table-style-context-item"
                  onClick={() => {
                    if (!custom) return;
                    setStyleMenu(undefined);
                    setMoreStylesOpen(false);
                    onDeleteCustomTimelineStyle?.(custom.id);
                    onFocusGrid?.();
                  }}
                >
                  Delete
                </button>
                <div className="table-style-context-divider" role="separator" />
                <button
                  type="button"
                  role="menuitem"
                  disabled={isDefault}
                  className="table-style-context-item"
                  onClick={() => {
                    const target = styleMenu.styleId;
                    setStyleMenu(undefined);
                    setMoreStylesOpen(false);
                    onSetDefaultTimelineStyle?.(target);
                    onFocusGrid?.();
                  }}
                >
                  {isDefault ? 'Default Timeline Style' : 'Set as Default'}
                </button>
              </>
            );
          })()}
        </div>,
        document.body,
      )}
    </>
  );
}
