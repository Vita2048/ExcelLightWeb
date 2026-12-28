import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  slicerStyles,
  type CustomSlicerStyle,
  type CustomSlicerStyleId,
  type SlicerDocument,
  type SlicerStyleId,
  type SlicerStyleSpec,
} from '../../core/slicer';
import { CustomSlicerStylePreview } from './NewSlicerStyleDialog';
import { PagerChevronIcon, SelectionPaneIcon } from '../drawings/DrawingRibbonShared';
import {
  BringForwardIcon,
  BringToFrontIcon,
  SendBackwardIcon,
  SendToBackIcon,
} from '../charts/chart-ribbon-icons';
import { RibbonLargeSplitButton } from '../shell/RibbonControls';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import type { SlicerPatch, SlicerReorderAction } from '../../application/slicer-commands';

export interface SlicerRibbonProps {
  readonly slicer: SlicerDocument;
  readonly customSlicerStyles?: readonly CustomSlicerStyle[] | undefined;
  readonly defaultSlicerStyle?: SlicerStyleId | undefined;
  readonly selectionPaneOpen?: boolean;
  readonly onUpdate: (patch: SlicerPatch) => void;
  readonly onOpenSettings: () => void;
  readonly onOpenConnections: () => void;
  readonly onOpenNewSlicerStyle?: (() => void) | undefined;
  readonly onModifyCustomSlicerStyle?: ((style: CustomSlicerStyle) => void) | undefined;
  readonly onDuplicateSlicerStyle?: ((styleId: SlicerStyleId) => void) | undefined;
  readonly onDeleteCustomSlicerStyle?: ((styleId: CustomSlicerStyleId) => void) | undefined;
  readonly onSetDefaultSlicerStyle?: ((styleId: SlicerStyleId) => void) | undefined;
  readonly onReorder: (action: SlicerReorderAction) => void;
  readonly onToggleSelectionPane?: () => void;
  readonly onDelete: () => void;
  readonly onFocusGrid?: () => void;
}

const lightStyles = slicerStyles.filter(s => s.category === 'Light');
const darkStyles = slicerStyles.filter(s => s.category === 'Dark');

function SlicerStyleSwatch({ spec }: { readonly spec: SlicerStyleSpec }) {
  return (
    <svg viewBox="0 0 46 32" width={42} height={29} aria-hidden="true" className="table-style-svg">
      <rect x="0.5" y="0.5" width="45" height="31" fill={spec.cardBg} stroke={spec.selectedBorder} strokeWidth="1" />
      <rect x="1" y="1" width="44" height="6" fill={spec.headerBg} />
      <line x1="4" y1="4" x2="18" y2="4" stroke="#ffffff" strokeWidth="1.2" strokeOpacity="0.9" />
      <rect x="3" y="9" width="40" height="6" rx="1" fill={spec.selectedBg} stroke={spec.selectedBorder} strokeWidth="0.7" />
      <line x1="6" y1="12" x2="22" y2="12" stroke={spec.selectedText} strokeWidth="1" strokeOpacity="0.9" />
      <rect x="3" y="17" width="40" height="6" rx="1" fill={spec.unselectedBg} stroke="#555" strokeWidth="0.5" />
      <line x1="6" y1="20" x2="20" y2="20" stroke="#c8c8c8" strokeWidth="0.9" strokeOpacity="0.75" />
      <rect x="3" y="25" width="40" height="5" rx="1" fill={spec.unselectedBg} stroke="#555" strokeWidth="0.5" />
      <line x1="6" y1="27.5" x2="16" y2="27.5" stroke="#c8c8c8" strokeWidth="0.9" strokeOpacity="0.75" />
    </svg>
  );
}

export function SlicerRibbon({
  slicer,
  customSlicerStyles,
  defaultSlicerStyle,
  selectionPaneOpen,
  onUpdate,
  onOpenSettings,
  onOpenConnections,
  onOpenNewSlicerStyle,
  onModifyCustomSlicerStyle,
  onDuplicateSlicerStyle,
  onDeleteCustomSlicerStyle,
  onSetDefaultSlicerStyle,
  onReorder,
  onToggleSelectionPane,
  onFocusGrid,
}: SlicerRibbonProps) {
  const captionId = useId();
  const colsId = useId();
  const btnHeightId = useId();
  const btnWidthId = useId();
  const heightId = useId();
  const widthId = useId();
  const moreStylesId = useId();

  const [captionDraft, setCaptionDraft] = useState(slicer.caption);
  const [stylePage, setStylePage] = useState(0);
  const [moreStylesOpen, setMoreStylesOpen] = useState(false);
  const [styleMenu, setStyleMenu] = useState<{ styleId: SlicerStyleId; x: number; y: number } | undefined>(undefined);

  const styleBoxRef = useRef<HTMLDivElement>(null);
  const moreStylesBtnRef = useRef<HTMLButtonElement>(null);
  const moreMenuRef = useRef<HTMLDivElement>(null);
  const styleMenuRef = useRef<HTMLDivElement>(null);

  const stylesPerPage = 6;
  const totalStylePages = Math.max(1, Math.ceil(slicerStyles.length / stylesPerPage));
  const visibleStyles = slicerStyles.slice(stylePage * stylesPerPage, stylePage * stylesPerPage + stylesPerPage);

  useEffect(() => {
    setCaptionDraft(slicer.caption);
  }, [slicer.id, slicer.caption]);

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
    if (captionDraft !== slicer.caption) {
      onUpdate({ caption: captionDraft });
    }
  };

  const renderStyleButton = (spec: SlicerStyleSpec, role: 'option' | 'menuitemradio') => {
    const active = slicer.style === spec.id;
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
          onUpdate({ style: spec.id as SlicerStyleId });
          onFocusGrid?.();
        }}
        onContextMenu={e => {
          e.preventDefault();
          e.stopPropagation();
          setStyleMenu({ styleId: spec.id as SlicerStyleId, x: e.clientX, y: e.clientY });
        }}
      >
        <SlicerStyleSwatch spec={spec} />
      </button>
    );
  };

  const approxBtnWidth = Math.max(40, Math.round((slicer.anchor.width - 18) / Math.max(1, slicer.columns)));
  const currentBtnHeight = slicer.buttonHeight ?? 26;

  return (
    <>
      <fieldset>
        <legend>Slicer</legend>
        <div className="pivot-properties-content" style={{ display: 'grid', gap: '3px' }}>
          <label className="pivot-name-label" htmlFor={captionId}>
            <span>Slicer Caption:</span>
            <input
              id={captionId}
              type="text"
              className="pivot-name-input"
              value={captionDraft}
              onChange={e => setCaptionDraft(e.currentTarget.value)}
              onBlur={commitCaption}
              onKeyDown={e => {
                if (e.key === 'Enter') { commitCaption(); e.currentTarget.blur(); }
                else if (e.key === 'Escape') { setCaptionDraft(slicer.caption); e.currentTarget.blur(); }
              }}
            />
          </label>
          <button type="button" className="ribbon-command" style={{ justifyContent: 'flex-start' }} onClick={onOpenSettings}>
            <svg width="14" height="14" viewBox="0 0 16 16" fill="none" aria-hidden="true">
              <rect x="2" y="2" width="12" height="12" rx="1.5" stroke="currentColor" strokeWidth="1.2" />
              <path d="M5 6h6M5 9h4M5 12h5" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" />
            </svg>
            <span>Slicer Settings</span>
          </button>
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
        <legend>Slicer Styles</legend>
        <div ref={styleBoxRef} className="shape-format-styles-box">
          <div className="shape-styles-gallery table-styles-gallery" role="listbox" aria-label="Slicer Styles">
            {visibleStyles.map(spec => renderStyleButton(spec, 'option'))}
          </div>
          <div className="shape-format-gallery-pager" aria-label="Slicer Styles navigation">
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Previous slicer styles"
              disabled={stylePage <= 0}
              onClick={() => setStylePage(p => Math.max(0, p - 1))}
            >
              <PagerChevronIcon kind="up" />
            </button>
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Next slicer styles"
              disabled={stylePage >= totalStylePages - 1}
              onClick={() => setStylePage(p => Math.min(totalStylePages - 1, p + 1))}
            >
              <PagerChevronIcon kind="down" />
            </button>
            <button
              ref={moreStylesBtnRef}
              type="button"
              className="shape-format-pager-btn"
              aria-label="More Slicer Styles"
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

      <fieldset>
        <legend>Arrange</legend>
        <RibbonLargeSplitButton
          primaryLabel="Bring Forward"
          primaryTitle="Bring Forward"
          iconNode={<BringForwardIcon size={28} />}
          onPrimaryClick={() => onReorder('bringForward')}
          menuLabel="Bring Forward options"
          captionLines={['Bring', 'Forward']}
          preserveFocus
          items={[
            { label: 'Bring Forward', iconNode: <BringForwardIcon size={20} />, select: () => onReorder('bringForward') },
            { label: 'Bring to Front', iconNode: <BringToFrontIcon size={20} />, select: () => onReorder('bringToFront') },
          ]}
        />
        <RibbonLargeSplitButton
          primaryLabel="Send Backward"
          primaryTitle="Send Backward"
          iconNode={<SendBackwardIcon size={28} />}
          onPrimaryClick={() => onReorder('sendBackward')}
          menuLabel="Send Backward options"
          captionLines={['Send', 'Backward']}
          preserveFocus
          items={[
            { label: 'Send Backward', iconNode: <SendBackwardIcon size={20} />, select: () => onReorder('sendBackward') },
            { label: 'Send to Back', iconNode: <SendToBackIcon size={20} />, select: () => onReorder('sendToBack') },
          ]}
        />
        {onToggleSelectionPane && (
          <button
            type="button"
            className={'ribbon-command ribbon-large' + (selectionPaneOpen ? ' active' : '')}
            aria-pressed={Boolean(selectionPaneOpen)}
            onClick={onToggleSelectionPane}
          >
            <SelectionPaneIcon />
            <span>Selection<br />Pane</span>
          </button>
        )}
      </fieldset>

      <fieldset>
        <legend>Buttons</legend>
        <div className="pivot-properties-content" style={{ display: 'grid', gap: '2px' }}>
          <label className="pivot-name-label slicer-metric-label" htmlFor={colsId}>
            <span>Columns:</span>
            <input
              id={colsId}
              type="number"
              min={1}
              max={8}
              className="pivot-name-input"
              style={{ width: '50px' }}
              value={slicer.columns}
              onChange={e => {
                const n = Number(e.currentTarget.value);
                if (Number.isFinite(n)) onUpdate({ columns: Math.max(1, Math.min(8, Math.round(n))) });
              }}
            />
          </label>
          <label className="pivot-name-label slicer-metric-label" htmlFor={btnHeightId}>
            <span>Height:</span>
            <input
              id={btnHeightId}
              type="number"
              min={16}
              max={120}
              className="pivot-name-input"
              style={{ width: '50px' }}
              value={currentBtnHeight}
              onChange={e => {
                const n = Number(e.currentTarget.value);
                if (Number.isFinite(n) && n >= 16) onUpdate({ buttonHeight: Math.min(120, Math.round(n)) });
              }}
            />
          </label>
          <label className="pivot-name-label slicer-metric-label" htmlFor={btnWidthId}>
            <span>Width:</span>
            <input
              id={btnWidthId}
              type="number"
              min={40}
              className="pivot-name-input"
              style={{ width: '50px' }}
              value={approxBtnWidth}
              onChange={e => {
                const n = Number(e.currentTarget.value);
                if (Number.isFinite(n) && n >= 40) {
                  onUpdate({ anchor: { ...slicer.anchor, width: Math.max(120, Math.round(n * Math.max(1, slicer.columns) + 18)) } });
                }
              }}
            />
          </label>
        </div>
      </fieldset>

      <fieldset>
        <legend>Size</legend>
        <div className="pivot-properties-content" style={{ display: 'grid', gap: '4px' }}>
          <label className="pivot-name-label slicer-metric-label" htmlFor={heightId}>
            <span>Height:</span>
            <input
              id={heightId}
              type="number"
              min={110}
              className="pivot-name-input"
              style={{ width: '58px' }}
              value={Math.round(slicer.anchor.height)}
              onChange={e => {
                const h = Number(e.currentTarget.value);
                if (Number.isFinite(h) && h >= 110) onUpdate({ anchor: { ...slicer.anchor, height: h } });
              }}
            />
          </label>
          <label className="pivot-name-label slicer-metric-label" htmlFor={widthId}>
            <span>Width:</span>
            <input
              id={widthId}
              type="number"
              min={120}
              className="pivot-name-input"
              style={{ width: '58px' }}
              value={Math.round(slicer.anchor.width)}
              onChange={e => {
                const w = Number(e.currentTarget.value);
                if (Number.isFinite(w) && w >= 120) onUpdate({ anchor: { ...slicer.anchor, width: w } });
              }}
            />
          </label>
        </div>
      </fieldset>

      {moreStylesOpen && createPortal(
        <div
          id={moreStylesId}
          ref={moreMenuRef}
          role="menu"
          aria-label="Slicer Styles gallery"
          className="ribbon-flyout table-styles-flyout"
          style={{ position: 'fixed', left: 0, top: 0 }}
        >
          {customSlicerStyles && customSlicerStyles.length > 0 && (
            <>
              <div className="table-styles-section-title">Custom</div>
              <div className="table-styles-grid">
                {customSlicerStyles.map(cs => {
                  const selected = slicer.style === cs.id;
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
                      <CustomSlicerStylePreview elements={cs.elements} width={42} height={29} />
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
          {onOpenNewSlicerStyle && (
            <>
              <div className="table-styles-flyout-divider" role="separator" />
              <button
                type="button"
                role="menuitem"
                className="table-styles-new-btn"
                onClick={() => {
                  setMoreStylesOpen(false);
                  onOpenNewSlicerStyle();
                }}
              >
                <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
                  <rect x="1.5" y="1.5" width="10" height="11" rx="1" stroke="currentColor" strokeWidth="1.2" />
                  <path d="M1.5 4.5h10M4 7h5M4 9.5h4" stroke="currentColor" strokeWidth="1" strokeLinecap="round" />
                  <path d="M9.5 9.5h5.5l-2.2 2.4v2.6l-1.1-.7v-1.9L9.5 9.5z" fill="var(--accent)" stroke="currentColor" strokeWidth="0.7" strokeLinejoin="round" />
                </svg>
                <span>New Slicer Style...</span>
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
          aria-label="Slicer Style options"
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
            const custom = customSlicerStyles?.find(cs => cs.id === styleMenu.styleId);
            const isDefault = defaultSlicerStyle === styleMenu.styleId;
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
                    onModifyCustomSlicerStyle?.(custom);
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
                    onDuplicateSlicerStyle?.(target);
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
                    onDeleteCustomSlicerStyle?.(custom.id);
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
                    onSetDefaultSlicerStyle?.(target);
                    onFocusGrid?.();
                  }}
                >
                  {isDefault ? 'Default Slicer Style' : 'Set as Default'}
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
