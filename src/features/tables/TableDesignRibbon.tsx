import { useEffect, useId, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react';
import { createPortal } from 'react-dom';
import {
  excelTableStyles,
  resolveTableStylePalette,
  type CustomTableStyle,
  type CustomTableStyleId,
  type TableStyleId,
  type TableStyleSpec,
} from '../../core/table-style';
import type { WorkbookTheme } from '../../core/theme';
import type { TableDesign, WorkbookName } from '../../core/workbook';
import { tableDesign } from '../../core/workbook-names';
import { PagerChevronIcon } from '../drawings/DrawingRibbonShared';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import { CustomTableStylePreview } from './NewTableStyleDialog';

interface TableDesignRibbonProps {
  readonly table: WorkbookName;
  readonly theme?: WorkbookTheme | undefined;
  readonly customTableStyles?: readonly CustomTableStyle[] | undefined;
  readonly defaultTableStyle?: TableStyleId | undefined;
  readonly onRename: (name: string) => void;
  readonly onResize: () => void;
  readonly onChangeDesign: (patch: Partial<TableDesign>) => void;
  readonly onApplyAndClearStyle?: ((style: TableStyleId) => void) | undefined;
  readonly onOpenNewTableStyle?: (() => void) | undefined;
  readonly onModifyCustomStyle?: ((style: CustomTableStyle) => void) | undefined;
  readonly onDuplicateTableStyle?: ((styleId: TableStyleId) => void) | undefined;
  readonly onDeleteCustomStyle?: ((styleId: CustomTableStyleId) => void) | undefined;
  readonly onSetDefaultTableStyle?: ((styleId: TableStyleId) => void) | undefined;
  readonly onFocusGrid?: (() => void) | undefined;
}

const inlinePageSize = 7;

function legacyMatchesExcel(designStyle: TableStyleId, excelId: TableStyleId): boolean {
  if (designStyle === excelId) return true;
  if (designStyle === 'Neutral' && excelId === 'TableStyleMedium1') return true;
  if (designStyle === 'Blue' && excelId === 'TableStyleMedium2') return true;
  if (designStyle === 'Orange' && excelId === 'TableStyleMedium3') return true;
  if (designStyle === 'Purple' && excelId === 'TableStyleMedium6') return true;
  if (designStyle === 'Green' && excelId === 'TableStyleMedium7') return true;
  return false;
}

export function NewTableStyleIcon() {
  return (
    <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true">
      <rect x="3" y="4" width="11" height="10" fill="#1E3A5F" stroke="#60A5FA" strokeWidth="1" />
      <rect x="3" y="4" width="11" height="3" fill="#2563EB" />
      <line x1="3" y1="10.5" x2="14" y2="10.5" stroke="#93C5FD" strokeWidth="0.8" />
      <line x1="8.5" y1="7" x2="8.5" y2="14" stroke="#93C5FD" strokeWidth="0.8" />
      <circle cx="4.5" cy="4.5" r="3.6" fill="#16A34A" stroke="#DCFCE7" strokeWidth="0.7" />
      <line x1="4.5" y1="2.6" x2="4.5" y2="6.4" stroke="#FFFFFF" strokeWidth="1.2" />
      <line x1="2.6" y1="4.5" x2="6.4" y2="4.5" stroke="#FFFFFF" strokeWidth="1.2" />
    </svg>
  );
}

function ClearTableStyleIcon() {
  return (
    <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true">
      <rect x="2" y="2" width="11" height="10" fill="#2A2D32" stroke="#9AA0A6" strokeWidth="1" />
      <rect x="2" y="2" width="11" height="2.8" fill="#4B5563" />
      <line x1="2" y1="8.3" x2="13" y2="8.3" stroke="#6B7280" strokeWidth="0.8" />
      <line x1="7.5" y1="4.8" x2="7.5" y2="12" stroke="#6B7280" strokeWidth="0.8" />
      <path d="M8.5 11.5 L12.2 7.8 L14.7 10.3 L11 14 L8.5 14 Z" fill="#D946EF" stroke="#F5D0FE" strokeWidth="0.7" />
      <line x1="10.2" y1="9.8" x2="12.7" y2="12.3" stroke="#FFFFFF" strokeWidth="0.8" />
    </svg>
  );
}

export function TableStyleSwatch({
  styleId,
  theme,
  customStyles,
  large = false,
}: {
  readonly styleId: TableStyleId;
  readonly theme?: WorkbookTheme | undefined;
  readonly customStyles?: readonly CustomTableStyle[] | undefined;
  readonly large?: boolean;
}) {
  const p = resolveTableStylePalette(styleId, theme, customStyles);
  const borderColor = p.borderRgb ? `#${p.borderRgb}` : '#6b7280';
  const hdrBg = p.headerFill ? `#${p.headerFill}` : '#ffffff';
  const hdrLine = `#${p.headerText}`;
  const bandBg = p.bandFill ? `#${p.bandFill}` : '#ffffff';
  const plainBg = p.plainFill ? `#${p.plainFill}` : '#ffffff';
  const bodyLine = `#${p.bodyText}`;
  const gridStroke = p.dividerColor ? `#${p.dividerColor}` : borderColor;
  const sideBg = p.frameSideColumns && p.strongFill ? `#${p.strongFill}` : undefined;
  const sideLine = p.frameSideColumns ? `#${p.strongText}` : bodyLine;
  const width = large ? 96 : 42;
  const height = large ? 68 : 29;

  return (
    <svg viewBox="0 0 46 32" width={width} height={height} aria-hidden="true" className="table-style-svg">
      <rect x="0.5" y="0.5" width="45" height="31" fill="#ffffff" stroke={borderColor} strokeWidth="1" />
      <rect x="1" y="1" width="44" height="6" fill={hdrBg} />
      <g stroke={hdrLine} strokeWidth="1" strokeOpacity="0.85">
        <line x1="3" y1="4" x2="8" y2="4" />
        <line x1="12" y1="4" x2="17" y2="4" />
        <line x1="21" y1="4" x2="26" y2="4" />
        <line x1="30" y1="4" x2="35" y2="4" />
        <line x1="39" y1="4" x2="43" y2="4" />
      </g>
      {[0, 1, 2, 3].map(rowIdx => {
        const y = 7 + rowIdx * 6;
        const fill = rowIdx % 2 === 0 ? bandBg : plainBg;
        return (
          <g key={rowIdx}>
            <rect x="1" y={y} width="44" height="6" fill={fill} />
            {sideBg && (
              <>
                <rect x="1" y={y} width="9" height="6" fill={sideBg} />
                <rect x="37" y={y} width="8" height="6" fill={sideBg} />
              </>
            )}
            <g stroke={bodyLine} strokeWidth="0.9" strokeOpacity="0.65">
              <line x1="3" y1={y + 3} x2="8" y2={y + 3} stroke={sideBg ? sideLine : bodyLine} />
              <line x1="12" y1={y + 3} x2="17" y2={y + 3} />
              <line x1="21" y1={y + 3} x2="26" y2={y + 3} />
              <line x1="30" y1={y + 3} x2="35" y2={y + 3} />
              <line x1="39" y1={y + 3} x2="43" y2={y + 3} stroke={sideBg ? sideLine : bodyLine} />
            </g>
            {(p.hasInnerGrid || p.hasHorizontalLines) && (
              <line x1="1" y1={y} x2="45" y2={y} stroke={gridStroke} strokeWidth="0.6" strokeOpacity="0.65" />
            )}
          </g>
        );
      })}
      {p.hasInnerGrid && (
        <g stroke={gridStroke} strokeWidth="0.6" strokeOpacity="0.55">
          <line x1="10" y1="7" x2="10" y2="31" />
          <line x1="19" y1="7" x2="19" y2="31" />
          <line x1="28" y1="7" x2="28" y2="31" />
          <line x1="37" y1="7" x2="37" y2="31" />
        </g>
      )}
      {p.dividerColor && (
        <g stroke={gridStroke} strokeWidth="0.6" strokeOpacity="0.65">
          <line x1="10" y1="1" x2="10" y2="7" />
          <line x1="19" y1="1" x2="19" y2="7" />
          <line x1="28" y1="1" x2="28" y2="7" />
          <line x1="37" y1="1" x2="37" y2="7" />
        </g>
      )}
      {p.hasHeaderTopBottom && (
        <line x1="1" y1="7" x2="45" y2="7" stroke={borderColor} strokeWidth="1" />
      )}
    </svg>
  );
}

export function TableDesignRibbon({
  table,
  theme,
  customTableStyles,
  defaultTableStyle,
  onRename,
  onResize,
  onChangeDesign,
  onApplyAndClearStyle,
  onOpenNewTableStyle,
  onModifyCustomStyle,
  onDuplicateTableStyle,
  onDeleteCustomStyle,
  onSetDefaultTableStyle,
  onFocusGrid,
}: TableDesignRibbonProps) {
  const [nameDraft, setNameDraft] = useState(table.name);
  const editing = useRef(false);
  const design = tableDesign(table);

  const inlineStyles = useMemo(() => {
    const startIdx = excelTableStyles.findIndex(s => s.id === 'TableStyleMedium1');
    const ordered = startIdx >= 0
      ? [...excelTableStyles.slice(startIdx), ...excelTableStyles.slice(0, startIdx)]
      : [...excelTableStyles];
    return ordered;
  }, []);

  const totalPages = Math.max(1, Math.ceil(inlineStyles.length / inlinePageSize));
  const [page, setPage] = useState(0);
  const [moreOpen, setMoreOpen] = useState(false);
  const [contextMenu, setContextMenu] = useState<{
    readonly styleId: TableStyleId;
    readonly x: number;
    readonly y: number;
  } | undefined>(undefined);
  const menuId = useId();
  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const ctxMenuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!editing.current) setNameDraft(table.name);
  }, [table.name]);

  useLayoutEffect(() => {
    if (!contextMenu) return;
    function onPointerDown(event: PointerEvent) {
      if (event.target instanceof Node && ctxMenuRef.current?.contains(event.target)) return;
      setContextMenu(undefined);
    }
    function onKeyDown(event: globalThis.KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        setContextMenu(undefined);
      }
    }
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [contextMenu]);

  useLayoutEffect(() => {
    if (!moreOpen) return;
    const button = triggerRef.current;
    const panel = menuRef.current;
    if (!button || !panel) return;
    const position = () => positionRibbonPopup(button, panel);
    position();
    function onPointerDown(event: PointerEvent) {
      if (
        event.target instanceof Node &&
        (panel!.contains(event.target) || button!.contains(event.target) || ctxMenuRef.current?.contains(event.target))
      ) {
        return;
      }
      setMoreOpen(false);
    }
    function onKeyDown(event: globalThis.KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        setMoreOpen(false);
        button!.focus();
      }
    }
    window.addEventListener('resize', position);
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [moreOpen]);

  function commitRename() {
    editing.current = false;
    const trimmed = nameDraft.trim();
    if (trimmed && trimmed !== table.name) {
      onRename(trimmed);
    } else {
      setNameDraft(table.name);
    }
  }

  function handleKeyDown(event: KeyboardEvent<HTMLInputElement>) {
    if (event.key === 'Enter') {
      event.preventDefault();
      commitRename();
    } else if (event.key === 'Escape') {
      event.preventDefault();
      editing.current = false;
      setNameDraft(table.name);
    }
  }

  function applyStyle(style: TableStyleId) {
    setMoreOpen(false);
    onChangeDesign({ style });
    onFocusGrid?.();
  }

  const visibleSlice = inlineStyles.slice(page * inlinePageSize, page * inlinePageSize + inlinePageSize);
  const lightStyles = useMemo(() => excelTableStyles.filter(s => s.category === 'Light'), []);
  const mediumStyles = useMemo(() => excelTableStyles.filter(s => s.category === 'Medium'), []);
  const darkStyles = useMemo(() => excelTableStyles.filter(s => s.category === 'Dark'), []);

  function openStyleContextMenu(event: React.MouseEvent<HTMLButtonElement>, styleId: TableStyleId) {
    event.preventDefault();
    event.stopPropagation();
    const x = Math.min(event.clientX, Math.max(8, window.innerWidth - 240));
    const y = Math.min(event.clientY, Math.max(8, window.innerHeight - 230));
    setContextMenu({ styleId, x, y });
  }

  function renderStyleButton(spec: TableStyleSpec, role?: 'menuitemradio') {
    const selected = legacyMatchesExcel(design.style, spec.id);
    return (
      <button
        key={spec.id}
        type="button"
        role={role}
        aria-checked={role ? selected : undefined}
        className={`table-style-preview-btn${selected ? ' selected' : ''}`}
        aria-label={`${spec.label} (${spec.id})`}
        title={spec.label}
        onClick={() => applyStyle(spec.id)}
        onContextMenu={event => openStyleContextMenu(event, spec.id)}
      >
        <TableStyleSwatch styleId={spec.id} theme={theme} customStyles={customTableStyles} />
      </button>
    );
  }

  return (
    <>
      <fieldset className="table-properties-group">
        <legend>Properties</legend>
        <div className="table-properties-content">
          <label className="table-name-row">
            <span>Table Name:</span>
            <input
              type="text"
              className="table-name-input"
              value={nameDraft}
              maxLength={255}
              aria-label="Table Name"
              onFocus={() => { editing.current = true; }}
              onChange={e => setNameDraft(e.target.value)}
              onKeyDown={handleKeyDown}
              onBlur={commitRename}
            />
          </label>
          <button
            type="button"
            className="ribbon-command table-resize-btn"
            onClick={onResize}
          >
            Resize Table
          </button>
        </div>
      </fieldset>

      <fieldset className="table-options-group">
        <legend>Table Style Options</legend>
        <div className="table-options-grid">
          <label>
            <input
              type="checkbox"
              aria-label="Header Row"
              checked={design.headerRow}
              onChange={e => onChangeDesign({ headerRow: e.target.checked })}
            />
            Header Row
          </label>
          <label>
            <input
              type="checkbox"
              aria-label="First Column"
              checked={design.firstColumn}
              onChange={e => onChangeDesign({ firstColumn: e.target.checked })}
            />
            First Column
          </label>
          <label>
            <input
              type="checkbox"
              aria-label="Filter Button"
              disabled={!design.headerRow}
              checked={design.filterButton && design.headerRow}
              onChange={e => onChangeDesign({ filterButton: e.target.checked })}
            />
            Filter Button
          </label>
          <label>
            <input
              type="checkbox"
              aria-label="Total Row"
              checked={design.totalRow}
              onChange={e => onChangeDesign({ totalRow: e.target.checked })}
            />
            Total Row
          </label>
          <label>
            <input
              type="checkbox"
              aria-label="Last Column"
              checked={design.lastColumn}
              onChange={e => onChangeDesign({ lastColumn: e.target.checked })}
            />
            Last Column
          </label>
          <span />
          <label>
            <input
              type="checkbox"
              aria-label="Banded Rows"
              checked={design.bandedRows}
              onChange={e => onChangeDesign({ bandedRows: e.target.checked })}
            />
            Banded Rows
          </label>
          <label>
            <input
              type="checkbox"
              aria-label="Banded Columns"
              checked={design.bandedColumns}
              onChange={e => onChangeDesign({ bandedColumns: e.target.checked })}
            />
            Banded Columns
          </label>
        </div>
      </fieldset>

      <fieldset>
        <legend>Table Styles</legend>
        <div className="shape-format-styles-box">
          <div className="shape-styles-gallery table-styles-gallery" role="listbox" aria-label="Table Styles">
            {visibleSlice.map(spec => renderStyleButton(spec))}
          </div>
          <div className="shape-format-gallery-pager" aria-label="Table Styles navigation">
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Previous table styles"
              disabled={page <= 0}
              onClick={() => setPage(p => Math.max(0, p - 1))}
            >
              <PagerChevronIcon kind="up" />
            </button>
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Next table styles"
              disabled={page >= totalPages - 1}
              onClick={() => setPage(p => Math.min(totalPages - 1, p + 1))}
            >
              <PagerChevronIcon kind="down" />
            </button>
            <button
              ref={triggerRef}
              type="button"
              className="shape-format-pager-btn"
              aria-label="More Table Styles"
              aria-haspopup="menu"
              aria-expanded={moreOpen}
              aria-controls={moreOpen ? menuId : undefined}
              onClick={() => setMoreOpen(prev => !prev)}
            >
              <PagerChevronIcon kind="more" />
            </button>
          </div>
        </div>
        {moreOpen && createPortal(
          <div
            ref={menuRef}
            id={menuId}
            role="menu"
            aria-label="Table Styles"
            className="ribbon-flyout table-styles-flyout"
          >
            {customTableStyles && customTableStyles.length > 0 && (
              <>
                <div className="table-styles-section-title">Custom</div>
                <div className="table-styles-grid">
                  {customTableStyles.map(cs => {
                    const selected = design.style === cs.id;
                    return (
                      <button
                        key={cs.id}
                        type="button"
                        role="menuitemradio"
                        aria-checked={selected}
                        className={`table-style-preview-btn${selected ? ' selected' : ''}`}
                        aria-label={`${cs.name} (${cs.id})`}
                        title={cs.name}
                        onClick={() => applyStyle(cs.id)}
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
                  setMoreOpen(false);
                  onOpenNewTableStyle?.();
                }}
              >
                <NewTableStyleIcon />
                <span>New Table Style...</span>
              </button>
              <button
                type="button"
                role="menuitemradio"
                aria-checked={design.style === 'None'}
                className="table-style-footer-btn"
                onClick={() => applyStyle('None')}
              >
                <ClearTableStyleIcon />
                <span>Clear</span>
              </button>
            </div>
          </div>,
          document.body,
        )}
        {contextMenu && createPortal(
          <div
            ref={ctxMenuRef}
            role="menu"
            aria-label="Table Style Actions"
            className="table-style-context-menu"
            style={{ left: `${contextMenu.x}px`, top: `${contextMenu.y}px` }}
            onPointerDown={event => event.stopPropagation()}
          >
            <button
              type="button"
              role="menuitem"
              className="table-style-context-item"
              onClick={() => {
                const target = contextMenu.styleId;
                setContextMenu(undefined);
                setMoreOpen(false);
                if (onApplyAndClearStyle) onApplyAndClearStyle(target);
                else onChangeDesign({ style: target });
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
                applyStyle(target);
              }}
            >
              Apply (and Maintain Formatting)
            </button>
            <div className="table-style-context-divider" role="separator" />
            {(() => {
              const custom = customTableStyles?.find(s => s.id === contextMenu.styleId);
              const isCustom = Boolean(custom);
              const isDefault = defaultTableStyle === contextMenu.styleId;
              return (
                <>
                  <button
                    type="button"
                    role="menuitem"
                    disabled={!isCustom}
                    className="table-style-context-item"
                    onClick={() => {
                      if (!custom) return;
                      setContextMenu(undefined);
                      setMoreOpen(false);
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
                      setMoreOpen(false);
                      onDuplicateTableStyle?.(target);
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
                      if (!custom) return;
                      setContextMenu(undefined);
                      setMoreOpen(false);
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
                      setMoreOpen(false);
                      onSetDefaultTableStyle?.(target);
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
    </>
  );
}
