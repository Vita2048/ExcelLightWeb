import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import type { PivotTableDocument } from '../../core/pivot';
import {
  excelPivotStyles,
  resolvePivotStylePalette,
  type CustomPivotStyle,
  type CustomPivotStyleId,
  type ExcelPivotStyleId,
  type PivotStyleId,
  type PivotStyleSpec,
} from '../../core/pivot-style';
import {
  isValidTableStyle,
  type CustomTableStyle,
  type CustomTableStyleId,
  type TableStyleId,
} from '../../core/table-style';
import type { WorkbookTheme } from '../../core/theme';
import { PagerChevronIcon } from '../drawings/DrawingRibbonShared';
import { positionRibbonPopup, RibbonFlyout } from '../shell/RibbonFlyout';
import { CustomTableStylePreview } from '../tables/NewTableStyleDialog';
import { NewTableStyleIcon } from '../tables/TableDesignRibbon';
import { CustomPivotStylePreview } from './NewPivotStyleDialog';

export interface PivotDesignRibbonProps {
  readonly pivot: PivotTableDocument;
  readonly theme?: WorkbookTheme | undefined;
  readonly customTableStyles?: readonly CustomTableStyle[] | undefined;
  readonly customPivotStyles?: readonly CustomPivotStyle[] | undefined;
  readonly defaultTableStyle?: TableStyleId | undefined;
  readonly defaultPivotStyle?: PivotStyleId | undefined;
  readonly onUpdateLayout: (patch: Partial<Omit<PivotTableDocument, 'id' | 'extent'>>) => void;
  readonly onOpenNewPivotStyle?: (() => void) | undefined;
  readonly onModifyCustomStyle?: ((style: CustomTableStyle) => void) | undefined;
  readonly onModifyCustomPivotStyle?: ((style: CustomPivotStyle) => void) | undefined;
  readonly onDuplicateTableStyle?: ((styleId: TableStyleId) => void) | undefined;
  readonly onDuplicatePivotStyle?: ((styleId: PivotStyleId) => void) | undefined;
  readonly onDeleteCustomStyle?: ((styleId: CustomTableStyleId) => void) | undefined;
  readonly onDeleteCustomPivotStyle?: ((styleId: CustomPivotStyleId) => void) | undefined;
  readonly onSetDefaultTableStyle?: ((styleId: TableStyleId) => void) | undefined;
  readonly onSetDefaultPivotStyle?: ((styleId: PivotStyleId) => void) | undefined;
  readonly onFocusGrid?: (() => void) | undefined;
}

function toFallbackTableStyleId(styleId: PivotStyleId): TableStyleId {
  if (isValidTableStyle(styleId)) return styleId;
  const match = /^PivotStyle(Light|Medium|Dark)(\d+)$/u.exec(styleId);
  if (match) {
    const candidate = `TableStyle${match[1]}${match[2]}`;
    if (isValidTableStyle(candidate)) return candidate;
  }
  return 'TableStyleMedium2';
}

function matchesPivotStyle(pivotStyle: PivotStyleId, excelId: ExcelPivotStyleId): boolean {
  if (pivotStyle === excelId) return true;
  const tbl = /^TableStyle(Light|Medium|Dark)(\d+)$/u.exec(pivotStyle);
  if (tbl && `PivotStyle${tbl[1]}${tbl[2]}` === excelId) return true;
  return false;
}

function PivotStyleSwatch({
  styleId,
  theme,
}: {
  readonly styleId: PivotStyleId;
  readonly theme?: WorkbookTheme | undefined;
}) {
  const p = resolvePivotStylePalette(styleId, theme);
  const borderColor = p.accentBorder ? `#${p.accentBorder}` : '#6b7280';
  const hdrBg = p.headerFill ? `#${p.headerFill}` : '#ffffff';
  const hdrLine = `#${p.headerText ?? '172B4D'}`;
  const subBg = p.subtotalFill ? `#${p.subtotalFill}` : (p.bandFill ? `#${p.bandFill}` : '#ffffff');
  const subLine = `#${p.subtotalText ?? '172B4D'}`;
  const bandBg = p.bandFill ? `#${p.bandFill}` : '#ffffff';
  const plainBg = p.plainFill ? `#${p.plainFill}` : '#ffffff';
  const bodyLine = `#${p.bodyText ?? '172B4D'}`;
  const totBg = p.totalFill ? `#${p.totalFill}` : hdrBg;
  const totLine = `#${p.totalText ?? p.headerText ?? '172B4D'}`;
  const gridStroke = p.dividerColor ? `#${p.dividerColor}` : borderColor;

  return (
    <svg viewBox="0 0 46 32" width={42} height={29} aria-hidden="true" className="table-style-svg">
      <rect x="0.5" y="0.5" width="45" height="31" fill="#ffffff" stroke={borderColor} strokeWidth="1" />
      <rect x="1" y="1" width="44" height="6" fill={hdrBg} />
      <g stroke={hdrLine} strokeWidth="1" strokeOpacity="0.85">
        <line x1="3" y1="4" x2="8" y2="4" />
        <line x1="12" y1="4" x2="17" y2="4" />
        <line x1="21" y1="4" x2="26" y2="4" />
        <line x1="30" y1="4" x2="35" y2="4" />
        <line x1="39" y1="4" x2="43" y2="4" />
      </g>
      <rect x="1" y="7" width="44" height="6" fill={subBg} />
      <g stroke={subLine} strokeWidth="0.9" strokeOpacity="0.75">
        <line x1="3" y1="10" x2="8" y2="10" />
        <line x1="12" y1="10" x2="17" y2="10" />
        <line x1="21" y1="10" x2="26" y2="10" />
        <line x1="30" y1="10" x2="35" y2="10" />
        <line x1="39" y1="10" x2="43" y2="10" />
      </g>
      {[0, 1].map(rowIdx => {
        const y = 13 + rowIdx * 6;
        const fill = rowIdx % 2 === 0 ? bandBg : plainBg;
        return (
          <g key={rowIdx}>
            <rect x="1" y={y} width="44" height="6" fill={fill} />
            <g stroke={bodyLine} strokeWidth="0.9" strokeOpacity="0.65">
              <line x1="3" y1={y + 3} x2="8" y2={y + 3} />
              <line x1="12" y1={y + 3} x2="17" y2={y + 3} />
              <line x1="21" y1={y + 3} x2="26" y2={y + 3} />
              <line x1="30" y1={y + 3} x2="35" y2={y + 3} />
              <line x1="39" y1={y + 3} x2="43" y2={y + 3} />
            </g>
            {(p.hasInnerGrid || p.hasHorizontalLines) && (
              <line x1="1" y1={y} x2="45" y2={y} stroke={gridStroke} strokeWidth="0.6" strokeOpacity="0.65" />
            )}
          </g>
        );
      })}
      {p.hasInnerGrid && (
        <g stroke={gridStroke} strokeWidth="0.6" strokeOpacity="0.65">
          {[10, 19, 28, 37].map(x => (
            <line key={x} x1={x} y1={7} x2={x} y2={25} />
          ))}
        </g>
      )}
      <rect x="1" y="25" width="44" height="6" fill={totBg} />
      <g stroke={totLine} strokeWidth="1" strokeOpacity="0.85">
        <line x1="3" y1="28" x2="8" y2="28" />
        <line x1="12" y1="28" x2="17" y2="28" />
        <line x1="21" y1="28" x2="26" y2="28" />
        <line x1="30" y1="28" x2="35" y2="28" />
        <line x1="39" y1="28" x2="43" y2="28" />
      </g>
    </svg>
  );
}

const lightStyles = excelPivotStyles.filter(s => s.category === 'Light');
const mediumStyles = excelPivotStyles.filter(s => s.category === 'Medium');
const darkStyles = excelPivotStyles.filter(s => s.category === 'Dark');

export function PivotDesignRibbon({
  pivot,
  theme,
  customTableStyles,
  customPivotStyles,
  defaultTableStyle,
  defaultPivotStyle,
  onUpdateLayout,
  onOpenNewPivotStyle,
  onModifyCustomStyle,
  onModifyCustomPivotStyle,
  onDuplicateTableStyle,
  onDuplicatePivotStyle,
  onDeleteCustomStyle,
  onDeleteCustomPivotStyle,
  onSetDefaultTableStyle,
  onSetDefaultPivotStyle,
  onFocusGrid,
}: PivotDesignRibbonProps) {
  const { styleOptions, grandTotals } = pivot;
  const stylesPerPage = 7;
  const totalStylePages = Math.max(1, Math.ceil(excelPivotStyles.length / stylesPerPage));
  const [stylePage, setStylePage] = useState(0);
  const [moreStylesOpen, setMoreStylesOpen] = useState(false);
  const [contextMenu, setContextMenu] = useState<{
    readonly styleId: PivotStyleId;
    readonly x: number;
    readonly y: number;
  } | undefined>(undefined);
  const styleBoxRef = useRef<HTMLDivElement>(null);
  const moreStylesBtnRef = useRef<HTMLButtonElement>(null);
  const moreMenuRef = useRef<HTMLDivElement>(null);
  const contextMenuRef = useRef<HTMLDivElement>(null);
  const moreStylesId = useId();
  const visiblePivotStyles = excelPivotStyles.slice(
    stylePage * stylesPerPage,
    stylePage * stylesPerPage + stylesPerPage,
  );

  useLayoutEffect(() => {
    if (!moreStylesOpen || !styleBoxRef.current || !moreMenuRef.current) return;
    positionRibbonPopup(styleBoxRef.current, moreMenuRef.current);
  }, [moreStylesOpen]);

  useEffect(() => {
    if (!moreStylesOpen && !contextMenu) return;
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as Node;
      if (contextMenuRef.current?.contains(target)) return;
      if (contextMenu) setContextMenu(undefined);
      if (moreMenuRef.current?.contains(target) || moreStylesBtnRef.current?.contains(target)) return;
      if (moreStylesOpen) setMoreStylesOpen(false);
    };
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        if (contextMenu) {
          setContextMenu(undefined);
          return;
        }
        setMoreStylesOpen(false);
        moreStylesBtnRef.current?.focus();
      }
    };
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [moreStylesOpen, contextMenu]);

  function openStyleContextMenu(event: React.MouseEvent, styleId: PivotStyleId) {
    event.preventDefault();
    event.stopPropagation();
    setContextMenu({
      styleId,
      x: Math.min(event.clientX, window.innerWidth - 220),
      y: Math.min(event.clientY, window.innerHeight - 220),
    });
  }

  function renderStyleButton(spec: PivotStyleSpec, role: 'option' | 'menuitemradio' = 'option') {
    const selected = matchesPivotStyle(pivot.style, spec.id);
    return (
      <button
        key={spec.id}
        type="button"
        role={role}
        {...(role === 'option' ? { 'aria-selected': selected } : { 'aria-checked': selected })}
        aria-label={spec.label}
        title={spec.label}
        className={'table-style-preview-btn' + (selected ? ' selected' : '')}
        onClick={() => {
          setMoreStylesOpen(false);
          onUpdateLayout({ style: spec.id });
        }}
        onContextMenu={event => openStyleContextMenu(event, spec.id)}
      >
        <PivotStyleSwatch styleId={spec.id} theme={theme} />
      </button>
    );
  }

  return <>
    <fieldset>
      <legend>Layout</legend>
      <RibbonFlyout
        label="Subtotals"
        icon="Subtotals"
        large
        items={[
          {
            label: 'Do Not Show Subtotals',
            checked: pivot.subtotals === 'off',
            select: () => onUpdateLayout({ subtotals: 'off' }),
          },
          {
            label: 'Show all Subtotals at Bottom of Group',
            checked: pivot.subtotals === 'bottom',
            select: () => onUpdateLayout({ subtotals: 'bottom' }),
          },
          {
            label: 'Show all Subtotals at Top of Group',
            checked: pivot.subtotals === 'top',
            select: () => onUpdateLayout({ subtotals: 'top' }),
          },
        ]}
      />
      <RibbonFlyout
        label="Grand Totals"
        icon="Grand Totals"
        large
        items={[
          {
            label: 'Off for Rows and Columns',
            checked: !grandTotals.rows && !grandTotals.columns,
            select: () => onUpdateLayout({ grandTotals: { rows: false, columns: false } }),
          },
          {
            label: 'On for Rows and Columns',
            checked: grandTotals.rows && grandTotals.columns,
            select: () => onUpdateLayout({ grandTotals: { rows: true, columns: true } }),
          },
          {
            label: 'On for Rows Only',
            checked: grandTotals.rows && !grandTotals.columns,
            select: () => onUpdateLayout({ grandTotals: { rows: true, columns: false } }),
          },
          {
            label: 'On for Columns Only',
            checked: !grandTotals.rows && grandTotals.columns,
            select: () => onUpdateLayout({ grandTotals: { rows: false, columns: true } }),
          },
        ]}
      />
      <RibbonFlyout
        label="Report Layout"
        icon="Report Layout"
        large
        items={[
          {
            label: 'Show in Compact Form',
            checked: pivot.reportLayout === 'compact',
            select: () => onUpdateLayout({ reportLayout: 'compact' }),
          },
          {
            label: 'Show in Outline Form',
            checked: pivot.reportLayout === 'outline',
            select: () => onUpdateLayout({ reportLayout: 'outline' }),
          },
          {
            label: 'Show in Tabular Form',
            checked: pivot.reportLayout === 'tabular',
            select: () => onUpdateLayout({ reportLayout: 'tabular' }),
          },
          {
            label: 'Repeat All Item Labels',
            divider: true,
            checked: Boolean(pivot.repeatLabels),
            select: () => onUpdateLayout({ repeatLabels: true }),
          },
          {
            label: 'Do Not Repeat Item Labels',
            checked: !pivot.repeatLabels,
            select: () => onUpdateLayout({ repeatLabels: false }),
          },
        ]}
      />
      <RibbonFlyout
        label="Blank Rows"
        icon="Blank Rows"
        large
        items={[
          {
            label: 'Insert Blank Line after Each Item',
            checked: Boolean(pivot.blankRows),
            select: () => onUpdateLayout({ blankRows: true }),
          },
          {
            label: 'Remove Blank Line after Each Item',
            checked: !pivot.blankRows,
            select: () => onUpdateLayout({ blankRows: false }),
          },
        ]}
      />
    </fieldset>

    <fieldset>
      <legend>PivotTable Style Options</legend>
      <div className="pivot-style-options-grid">
        <label>
          <input
            type="checkbox"
            checked={styleOptions.rowHeaders}
            onChange={event => onUpdateLayout({ styleOptions: { ...styleOptions, rowHeaders: event.currentTarget.checked } })}
          />
          Row Headers
        </label>
        <label>
          <input
            type="checkbox"
            checked={styleOptions.columnHeaders}
            onChange={event => onUpdateLayout({ styleOptions: { ...styleOptions, columnHeaders: event.currentTarget.checked } })}
          />
          Column Headers
        </label>
        <label>
          <input
            type="checkbox"
            checked={styleOptions.bandedRows}
            onChange={event => onUpdateLayout({ styleOptions: { ...styleOptions, bandedRows: event.currentTarget.checked } })}
          />
          Banded Rows
        </label>
        <label>
          <input
            type="checkbox"
            checked={styleOptions.bandedColumns}
            onChange={event => onUpdateLayout({ styleOptions: { ...styleOptions, bandedColumns: event.currentTarget.checked } })}
          />
          Banded Columns
        </label>
      </div>
    </fieldset>

    <fieldset className="table-styles-group">
      <legend>PivotTable Styles</legend>
      <div ref={styleBoxRef} className="shape-format-styles-box">
        <div className="shape-styles-gallery table-styles-gallery" role="listbox" aria-label="PivotTable Styles">
          {visiblePivotStyles.map(spec => renderStyleButton(spec, 'option'))}
        </div>
        <div className="shape-format-gallery-pager" aria-label="PivotTable Styles navigation">
          <button
            type="button"
            className="shape-format-pager-btn"
            aria-label="Previous PivotTable styles"
            disabled={stylePage <= 0}
            onClick={() => setStylePage(p => Math.max(0, p - 1))}
          >
            <PagerChevronIcon kind="up" />
          </button>
          <button
            type="button"
            className="shape-format-pager-btn"
            aria-label="Next PivotTable styles"
            disabled={stylePage >= totalStylePages - 1}
            onClick={() => setStylePage(p => Math.min(totalStylePages - 1, p + 1))}
          >
            <PagerChevronIcon kind="down" />
          </button>
          <button
            ref={moreStylesBtnRef}
            type="button"
            className="shape-format-pager-btn"
            aria-label="More PivotTable Styles"
            aria-haspopup="menu"
            aria-expanded={moreStylesOpen}
            aria-controls={moreStylesOpen ? moreStylesId : undefined}
            onClick={() => setMoreStylesOpen(prev => !prev)}
          >
            <PagerChevronIcon kind="more" />
          </button>
        </div>
      </div>
      {moreStylesOpen && createPortal(
        <div
          ref={moreMenuRef}
          id={moreStylesId}
          role="menu"
          aria-label="More PivotTable Styles"
          className="ribbon-flyout table-styles-flyout"
        >
          {((customPivotStyles && customPivotStyles.length > 0) || (customTableStyles && customTableStyles.length > 0)) && (
            <>
              <div className="table-styles-section-title">Custom</div>
              <div className="table-styles-grid">
                {(customPivotStyles ?? []).map(ps => {
                  const selected = pivot.style === ps.id;
                  return (
                    <button
                      key={ps.id}
                      type="button"
                      role="menuitemradio"
                      aria-checked={selected}
                      className={`table-style-preview-btn${selected ? ' selected' : ''}`}
                      aria-label={`${ps.name} (${ps.id})`}
                      title={ps.name}
                      onClick={() => {
                        setMoreStylesOpen(false);
                        onUpdateLayout({ style: ps.id });
                      }}
                      onContextMenu={event => openStyleContextMenu(event, ps.id)}
                    >
                      <CustomPivotStylePreview elements={ps.elements} width={42} height={29} />
                    </button>
                  );
                })}
                {(customTableStyles ?? []).map(cs => {
                  const selected = pivot.style === cs.id;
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
                        onUpdateLayout({ style: cs.id });
                      }}
                      onContextMenu={event => openStyleContextMenu(event, cs.id)}
                    >
                      <CustomTableStylePreview elements={cs.elements} width={42} height={29} />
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
          <div className="table-styles-section-title">Medium</div>
          <div className="table-styles-grid">
            {mediumStyles.map(spec => renderStyleButton(spec, 'menuitemradio'))}
          </div>
          <div className="table-styles-section-title">Dark</div>
          <div className="table-styles-grid">
            {darkStyles.map(spec => renderStyleButton(spec, 'menuitemradio'))}
          </div>
          <div className="table-styles-flyout-footer">
            <button
              type="button"
              role="menuitem"
              className="table-style-footer-btn"
              onClick={() => {
                setMoreStylesOpen(false);
                onOpenNewPivotStyle?.();
              }}
            >
              <NewTableStyleIcon />
              <span>New PivotTable Style...</span>
            </button>
            <button
              type="button"
              role="menuitem"
              className="table-style-footer-btn"
              onClick={() => {
                setMoreStylesOpen(false);
                onUpdateLayout({ style: 'None' });
                onFocusGrid?.();
              }}
            >
              <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true">
                <rect x="2" y="2" width="12" height="12" rx="1" fill="none" stroke="currentColor" strokeWidth="1.2" />
                <path d="M4.5 11.5 L11.5 4.5" stroke="#F472B6" strokeWidth="1.4" strokeLinecap="round" />
              </svg>
              <span>Clear</span>
            </button>
          </div>
        </div>,
        document.body,
      )}
      {contextMenu && createPortal(
        <div
          ref={contextMenuRef}
          role="menu"
          aria-label="PivotTable Style options"
          className="ribbon-flyout table-style-context-menu"
          style={{ position: 'fixed', left: contextMenu.x, top: contextMenu.y }}
        >
          <button
            type="button"
            role="menuitem"
            className="table-style-context-item"
            onClick={() => {
              const target = contextMenu.styleId;
              setContextMenu(undefined);
              setMoreStylesOpen(false);
              onUpdateLayout({ style: target });
              onFocusGrid?.();
            }}
          >
            Apply and Clear Formatting
          </button>
          <button
            type="button"
            role="menuitem"
            className="table-style-context-item"
            onClick={() => {
              const target = contextMenu.styleId;
              setContextMenu(undefined);
              setMoreStylesOpen(false);
              onUpdateLayout({ style: target });
              onFocusGrid?.();
            }}
          >
            Apply (and Maintain Formatting)
          </button>
          <div className="table-style-context-divider" role="separator" />
          {(() => {
            const customPivot = customPivotStyles?.find(s => s.id === contextMenu.styleId);
            const custom = customTableStyles?.find(s => s.id === contextMenu.styleId);
            const isCustom = Boolean(customPivot || custom);
            const isDefault = defaultPivotStyle === contextMenu.styleId || defaultTableStyle === contextMenu.styleId;
            return (
              <>
                <button
                  type="button"
                  role="menuitem"
                  disabled={!isCustom}
                  className="table-style-context-item"
                  onClick={() => {
                    if (customPivot) {
                      setContextMenu(undefined);
                      setMoreStylesOpen(false);
                      onModifyCustomPivotStyle?.(customPivot);
                      return;
                    }
                    if (!custom) return;
                    setContextMenu(undefined);
                    setMoreStylesOpen(false);
                    onModifyCustomStyle?.(custom);
                  }}
                >
                  Modify...
                </button>
                <button
                  type="button"
                  role="menuitem"
                  className="table-style-context-item"
                  onClick={() => {
                    const target = contextMenu.styleId;
                    setContextMenu(undefined);
                    setMoreStylesOpen(false);
                    if (onDuplicatePivotStyle) onDuplicatePivotStyle(target);
                    else onDuplicateTableStyle?.(toFallbackTableStyleId(target));
                  }}
                >
                  Duplicate...
                </button>
                <button
                  type="button"
                  role="menuitem"
                  disabled={!isCustom}
                  className="table-style-context-item"
                  onClick={() => {
                    if (customPivot) {
                      setContextMenu(undefined);
                      setMoreStylesOpen(false);
                      onDeleteCustomPivotStyle?.(customPivot.id);
                      onFocusGrid?.();
                      return;
                    }
                    if (!custom) return;
                    setContextMenu(undefined);
                    setMoreStylesOpen(false);
                    onDeleteCustomStyle?.(custom.id);
                    onFocusGrid?.();
                  }}
                >
                  Delete
                </button>
                <div className="table-style-context-divider" role="separator" />
                <button
                  type="button"
                  role="menuitem"
                  className="table-style-context-item"
                  onClick={() => {
                    const target = contextMenu.styleId;
                    setContextMenu(undefined);
                    setMoreStylesOpen(false);
                    if (onSetDefaultPivotStyle) onSetDefaultPivotStyle(target);
                    else onSetDefaultTableStyle?.(toFallbackTableStyleId(target));
                    onFocusGrid?.();
                  }}
                >
                  <span>Set As Default</span>
                  {isDefault && <span className="table-style-context-check" aria-hidden="true">✓</span>}
                </button>
              </>
            );
          })()}
        </div>,
        document.body,
      )}
    </fieldset>
  </>;
}
