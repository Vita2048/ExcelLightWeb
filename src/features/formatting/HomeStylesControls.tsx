import { useId, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  cellStyleCategories,
  customCellStyleToPreset,
  getBuiltInCellStyles,
  type CellStylePreset,
  type CustomCellStyle,
} from '../../core/cell-styles';
import {
  excelTableStyles,
  type CustomTableStyle,
  type CustomTableStyleId,
  type TableStyleId,
  type TableStyleSpec,
} from '../../core/table-style';
import type { WorkbookTheme } from '../../core/theme';
import { cellFillCssBackground } from '../../grid/cell-appearance';
import { PagerChevronIcon } from '../drawings/DrawingRibbonShared';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import { CustomTableStylePreview } from '../tables/NewTableStyleDialog';
import { NewTableStyleIcon, TableStyleSwatch } from '../tables/TableDesignRibbon';

export interface HomeStylesControlsProps {
  readonly theme?: WorkbookTheme | undefined;
  readonly customTableStyles?: readonly CustomTableStyle[] | undefined;
  readonly customCellStyles?: readonly CustomCellStyle[] | undefined;
  readonly defaultTableStyle?: TableStyleId | undefined;
  readonly disabled?: boolean | undefined;
  readonly onFormatAsTable?: ((style: TableStyleId) => void) | undefined;
  readonly onApplyAndClearStyle?: ((style: TableStyleId) => void) | undefined;
  readonly onOpenNewTableStyle?: (() => void) | undefined;
  readonly onOpenNewPivotStyle?: (() => void) | undefined;
  readonly onOpenNewCellStyle?: (() => void) | undefined;
  readonly onModifyCustomStyle?: ((style: CustomTableStyle) => void) | undefined;
  readonly onDuplicateTableStyle?: ((styleId: TableStyleId) => void) | undefined;
  readonly onDeleteCustomStyle?: ((styleId: CustomTableStyleId) => void) | undefined;
  readonly onSetDefaultTableStyle?: ((styleId: TableStyleId) => void) | undefined;
  readonly onApplyCellStyle?: ((preset: CellStylePreset) => void) | undefined;
  readonly onModifyCellStyle?: ((preset: CellStylePreset) => void) | undefined;
  readonly onDuplicateCellStyle?: ((preset: CellStylePreset) => void) | undefined;
  readonly onDeleteCustomCellStyle?: ((styleId: string) => void) | undefined;
  readonly onFocusGrid?: (() => void) | undefined;
}

const inlineOrderIds = ['normal', 'bad', 'good', 'neutral', 'calculation', 'explanatory'] as const;
const inlinePageSize = 6;

function NewCellStyleIcon() {
  return (
    <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true">
      <rect x="2" y="3" width="12" height="10" rx="1" fill="#1E3A5F" stroke="#60A5FA" strokeWidth="1" />
      <rect x="4" y="5" width="8" height="6" fill="#2563EB" fillOpacity="0.6" stroke="#93C5FD" strokeWidth="0.8" />
    </svg>
  );
}

function FormatAsTableIcon() {
  return (
    <svg viewBox="0 0 24 24" width={30} height={30} className="ribbon-glyph" aria-hidden="true">
      <rect x="2.5" y="4.5" width="16" height="15" rx="1" fill="#1F242B" stroke="#9AA0A6" strokeWidth="1.2" />
      <rect x="3" y="5" width="15" height="4" fill="#2B5B84" />
      <line x1="3" y1="12.5" x2="18" y2="12.5" stroke="#6B7280" strokeWidth="0.9" />
      <line x1="3" y1="16" x2="18" y2="16" stroke="#6B7280" strokeWidth="0.9" />
      <line x1="8.2" y1="9" x2="8.2" y2="19" stroke="#6B7280" strokeWidth="0.9" />
      <line x1="13.2" y1="9" x2="13.2" y2="19" stroke="#6B7280" strokeWidth="0.9" />
      <path d="M13.8 14.2 L20.2 7.8 L22 9.6 L15.6 16 Z" fill="#60A5FA" stroke="#E0F2FE" strokeWidth="0.8" />
      <path d="M12.2 15.8 C13.2 14.2, 15.4 14.2, 15.8 16 C16 17.3, 14.5 18.8, 11.4 18.6 C12.4 17.8, 11.6 16.8, 12.2 15.8 Z" fill="#3B82F6" stroke="#DBEAFE" strokeWidth="0.7" />
    </svg>
  );
}

function CellStyleTile({
  preset,
  role,
  onSelect,
  onContextMenu,
}: {
  readonly preset: CellStylePreset;
  readonly role?: 'menuitem' | 'option';
  readonly onSelect: (preset: CellStylePreset) => void;
  readonly onContextMenu?: ((event: React.MouseEvent<HTMLButtonElement>, preset: CellStylePreset) => void) | undefined;
}) {
  const p = preset.preview;
  const fillBg = cellFillCssBackground(p.bg.replace(/^#/u, ''), p.fillDetails);
  return (
    <button
      type="button"
      role={role}
      className="cell-style-tile"
      title={preset.label}
      style={{
        backgroundColor: p.bg,
        ...fillBg,
        color: p.color,
        fontWeight: p.bold ? 700 : 400,
        fontStyle: p.italic ? 'italic' : 'normal',
        textDecoration: p.underline ? 'underline' : 'none',
        borderColor: p.border ?? (p.bg.toUpperCase() === '#FFFFFF' ? '#8C939E' : 'transparent'),
        borderTopColor: p.borderTop ?? p.border ?? (p.bg.toUpperCase() === '#FFFFFF' ? '#8C939E' : 'transparent'),
        borderTopWidth: p.borderTop ? 1.5 : 1,
        borderBottomColor: p.borderBottom ?? p.border ?? (p.bg.toUpperCase() === '#FFFFFF' ? '#8C939E' : 'transparent'),
        borderBottomWidth: p.borderBottom ? 2 : 1,
        ...(p.fontSize ? { fontSize: `${Math.min(p.fontSize, 13)}px` } : {}),
      }}
      onClick={() => onSelect(preset)}
      onContextMenu={onContextMenu ? event => onContextMenu(event, preset) : undefined}
    >
      <span className="cell-style-tile-label">{preset.label}</span>
    </button>
  );
}

export function HomeStylesControls({
  theme,
  customTableStyles,
  customCellStyles,
  defaultTableStyle,
  disabled,
  onFormatAsTable,
  onApplyAndClearStyle,
  onOpenNewTableStyle,
  onOpenNewPivotStyle,
  onOpenNewCellStyle,
  onModifyCustomStyle,
  onDuplicateTableStyle,
  onDeleteCustomStyle,
  onSetDefaultTableStyle,
  onApplyCellStyle,
  onModifyCellStyle,
  onDuplicateCellStyle,
  onDeleteCustomCellStyle,
  onFocusGrid,
}: HomeStylesControlsProps) {
  const tableMenuId = useId();
  const cellMenuId = useId();
  const [tableMenuOpen, setTableMenuOpen] = useState(false);
  const [cellMenuOpen, setCellMenuOpen] = useState(false);
  const [cellPage, setCellPage] = useState(0);
  const [contextMenu, setContextMenu] = useState<{
    readonly styleId: TableStyleId;
    readonly x: number;
    readonly y: number;
  } | undefined>(undefined);
  const [cellContextMenu, setCellContextMenu] = useState<{
    readonly preset: CellStylePreset;
    readonly x: number;
    readonly y: number;
  } | undefined>(undefined);

  const tableTriggerRef = useRef<HTMLButtonElement>(null);
  const tableMenuRef = useRef<HTMLDivElement>(null);
  const cellTriggerRef = useRef<HTMLButtonElement>(null);
  const cellMenuRef = useRef<HTMLDivElement>(null);
  const ctxMenuRef = useRef<HTMLDivElement>(null);
  const cellCtxMenuRef = useRef<HTMLDivElement>(null);

  const allCellStyles = useMemo(() => getBuiltInCellStyles(theme), [theme]);
  const customCellPresets = useMemo(
    () => (customCellStyles ?? []).map(customCellStyleToPreset),
    [customCellStyles],
  );
  const orderedInlineStyles = useMemo(() => {
    const pinned = inlineOrderIds
      .map(id => allCellStyles.find(s => s.id === id))
      .filter((s): s is CellStylePreset => Boolean(s));
    const rest = allCellStyles.filter(s => !inlineOrderIds.includes(s.id as typeof inlineOrderIds[number]));
    return [...customCellPresets, ...pinned, ...rest];
  }, [allCellStyles, customCellPresets]);

  const totalCellPages = Math.max(1, Math.ceil(orderedInlineStyles.length / inlinePageSize));
  const clampedCellPage = Math.min(cellPage, totalCellPages - 1);
  const visibleCellSlice = orderedInlineStyles.slice(
    clampedCellPage * inlinePageSize,
    clampedCellPage * inlinePageSize + inlinePageSize,
  );

  const lightStyles = useMemo(() => excelTableStyles.filter(s => s.category === 'Light'), []);
  const mediumStyles = useMemo(() => excelTableStyles.filter(s => s.category === 'Medium'), []);
  const darkStyles = useMemo(() => excelTableStyles.filter(s => s.category === 'Dark'), []);

  useLayoutEffect(() => {
    if (!contextMenu) return;
    function onPointerDown(event: PointerEvent) {
      if (event.target instanceof Node && ctxMenuRef.current?.contains(event.target)) return;
      setContextMenu(undefined);
    }
    function onKeyDown(event: KeyboardEvent) {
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
    if (!tableMenuOpen) return;
    const button = tableTriggerRef.current;
    const panel = tableMenuRef.current;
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
      setTableMenuOpen(false);
    }
    function onKeyDown(event: KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        setTableMenuOpen(false);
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
  }, [tableMenuOpen]);

  useLayoutEffect(() => {
    if (!cellContextMenu) return;
    function onPointerDown(event: PointerEvent) {
      if (event.target instanceof Node && cellCtxMenuRef.current?.contains(event.target)) return;
      setCellContextMenu(undefined);
    }
    function onKeyDown(event: KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        setCellContextMenu(undefined);
      }
    }
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [cellContextMenu]);

  useLayoutEffect(() => {
    if (!cellMenuOpen) return;
    const button = cellTriggerRef.current;
    const panel = cellMenuRef.current;
    if (!button || !panel) return;
    const position = () => positionRibbonPopup(button, panel);
    position();
    function onPointerDown(event: PointerEvent) {
      if (
        event.target instanceof Node &&
        (panel!.contains(event.target) || button!.contains(event.target) || cellCtxMenuRef.current?.contains(event.target))
      ) {
        return;
      }
      setCellMenuOpen(false);
    }
    function onKeyDown(event: KeyboardEvent) {
      if (event.key === 'Escape') {
        event.preventDefault();
        setCellMenuOpen(false);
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
  }, [cellMenuOpen]);

  function openStyleContextMenu(event: React.MouseEvent<HTMLButtonElement>, styleId: TableStyleId) {
    event.preventDefault();
    event.stopPropagation();
    const x = Math.min(event.clientX, Math.max(8, window.innerWidth - 240));
    const y = Math.min(event.clientY, Math.max(8, window.innerHeight - 230));
    setContextMenu({ styleId, x, y });
  }

  function openCellContextMenu(event: React.MouseEvent<HTMLButtonElement>, preset: CellStylePreset) {
    event.preventDefault();
    event.stopPropagation();
    const x = Math.min(event.clientX, Math.max(8, window.innerWidth - 200));
    const y = Math.min(event.clientY, Math.max(8, window.innerHeight - 160));
    setCellContextMenu({ preset, x, y });
  }

  function renderTableSwatch(spec: TableStyleSpec) {
    return (
      <button
        key={spec.id}
        type="button"
        role="menuitem"
        className="table-style-preview-btn"
        aria-label={`${spec.label} (${spec.id})`}
        title={spec.label}
        onClick={() => {
          setTableMenuOpen(false);
          onFormatAsTable?.(spec.id);
        }}
        onContextMenu={event => openStyleContextMenu(event, spec.id)}
      >
        <TableStyleSwatch styleId={spec.id} theme={theme} customStyles={customTableStyles} />
      </button>
    );
  }

  function handleSelectCellStyle(preset: CellStylePreset) {
    setCellMenuOpen(false);
    onApplyCellStyle?.(preset);
    onFocusGrid?.();
  }

  return (
    <>
      <button
        ref={tableTriggerRef}
        type="button"
        className="ribbon-command ribbon-large"
        aria-label="Format as Table"
        aria-haspopup="menu"
        aria-expanded={tableMenuOpen}
        aria-controls={tableMenuOpen ? tableMenuId : undefined}
        disabled={disabled}
        title="Format as Table"
        onClick={() => {
          setCellMenuOpen(false);
          setTableMenuOpen(prev => !prev);
        }}
      >
        <FormatAsTableIcon />
        <span className="cf-ribbon-caption">Format as<br />Table</span>
        <span className="ribbon-chevron" aria-hidden="true" />
      </button>
      {tableMenuOpen && createPortal(
        <div
          ref={tableMenuRef}
          id={tableMenuId}
          role="menu"
          aria-label="Format as Table"
          className="ribbon-flyout table-styles-flyout"
        >
          {customTableStyles && customTableStyles.length > 0 && (
            <>
              <div className="table-styles-section-title">Custom</div>
              <div className="table-styles-grid">
                {customTableStyles.map(cs => (
                  <button
                    key={cs.id}
                    type="button"
                    role="menuitem"
                    className="table-style-preview-btn"
                    aria-label={`${cs.name} (${cs.id})`}
                    title={cs.name}
                    onClick={() => {
                      setTableMenuOpen(false);
                      onFormatAsTable?.(cs.id);
                    }}
                    onContextMenu={event => openStyleContextMenu(event, cs.id)}
                  >
                    <CustomTableStylePreview elements={cs.elements} width={42} height={29} />
                  </button>
                ))}
              </div>
            </>
          )}
          <div className="table-styles-section-title">Light</div>
          <div className="table-styles-grid">{lightStyles.map(renderTableSwatch)}</div>
          <div className="table-styles-section-title">Medium</div>
          <div className="table-styles-grid">{mediumStyles.map(renderTableSwatch)}</div>
          <div className="table-styles-section-title">Dark</div>
          <div className="table-styles-grid">{darkStyles.map(renderTableSwatch)}</div>
          <div className="table-styles-flyout-footer">
            <button
              type="button"
              role="menuitem"
              className="table-style-footer-btn"
              onClick={() => {
                setTableMenuOpen(false);
                onOpenNewTableStyle?.();
              }}
            >
              <NewTableStyleIcon />
              <span>New Table Style...</span>
            </button>
            <button
              type="button"
              role="menuitem"
              className="table-style-footer-btn"
              onClick={() => {
                setTableMenuOpen(false);
                onOpenNewPivotStyle?.();
              }}
            >
              <NewTableStyleIcon />
              <span>New PivotTable Style...</span>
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
              setTableMenuOpen(false);
              onApplyAndClearStyle?.(target);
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
              setTableMenuOpen(false);
              onFormatAsTable?.(target);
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
                    setTableMenuOpen(false);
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
                    setTableMenuOpen(false);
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
                    setTableMenuOpen(false);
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
                    setTableMenuOpen(false);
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

      <div className="shape-format-styles-box cell-styles-box">
        <div className="cell-styles-inline-grid" role="listbox" aria-label="Cell Styles">
          {visibleCellSlice.map(preset => (
            <CellStyleTile
              key={preset.id}
              preset={preset}
              role="option"
              onSelect={handleSelectCellStyle}
              onContextMenu={openCellContextMenu}
            />
          ))}
        </div>
        <div className="shape-format-gallery-pager" aria-label="Cell Styles navigation">
          <button
            type="button"
            className="shape-format-pager-btn"
            aria-label="Previous cell styles"
            disabled={disabled || clampedCellPage <= 0}
            onClick={() => setCellPage(p => Math.max(0, p - 1))}
          >
            <PagerChevronIcon kind="up" />
          </button>
          <button
            type="button"
            className="shape-format-pager-btn"
            aria-label="Next cell styles"
            disabled={disabled || clampedCellPage >= totalCellPages - 1}
            onClick={() => setCellPage(p => Math.min(totalCellPages - 1, p + 1))}
          >
            <PagerChevronIcon kind="down" />
          </button>
          <button
            ref={cellTriggerRef}
            type="button"
            className="shape-format-pager-btn"
            aria-label="More Cell Styles"
            aria-haspopup="menu"
            aria-expanded={cellMenuOpen}
            aria-controls={cellMenuOpen ? cellMenuId : undefined}
            disabled={disabled}
            onClick={() => {
              setTableMenuOpen(false);
              setCellMenuOpen(prev => !prev);
            }}
          >
            <span className="ribbon-chevron cell-styles-more-icon" aria-hidden="true">
              <PagerChevronIcon kind="more" />
            </span>
          </button>
        </div>
      </div>

      {cellMenuOpen && createPortal(
        <div
          ref={cellMenuRef}
          id={cellMenuId}
          role="menu"
          aria-label="Cell Styles"
          className="ribbon-flyout cell-styles-flyout"
        >
          {customCellPresets.length > 0 && (
            <div>
              <div className="table-styles-section-title">Custom</div>
              <div className="cell-styles-grid">
                {customCellPresets.map(preset => (
                  <CellStyleTile
                    key={preset.id}
                    preset={preset}
                    role="menuitem"
                    onSelect={handleSelectCellStyle}
                    onContextMenu={openCellContextMenu}
                  />
                ))}
              </div>
            </div>
          )}
          {cellStyleCategories.map(category => {
            const items = allCellStyles.filter(s => s.category === category);
            if (items.length === 0) return null;
            return (
              <div key={category}>
                <div className="table-styles-section-title">{category}</div>
                <div className="cell-styles-grid">
                  {items.map(preset => (
                    <CellStyleTile
                      key={preset.id}
                      preset={preset}
                      role="menuitem"
                      onSelect={handleSelectCellStyle}
                      onContextMenu={openCellContextMenu}
                    />
                  ))}
                </div>
              </div>
            );
          })}
          <div className="table-styles-flyout-footer">
            <button
              type="button"
              role="menuitem"
              className="table-style-footer-btn"
              onClick={() => {
                setCellMenuOpen(false);
                onOpenNewCellStyle?.();
              }}
            >
              <NewCellStyleIcon />
              <span>New Cell Style...</span>
            </button>
          </div>
        </div>,
        document.body,
      )}
      {cellContextMenu && createPortal(
        <div
          ref={cellCtxMenuRef}
          role="menu"
          aria-label="Cell Style Actions"
          className="table-style-context-menu"
          style={{ left: `${cellContextMenu.x}px`, top: `${cellContextMenu.y}px` }}
          onPointerDown={event => event.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            className="table-style-context-item"
            onClick={() => {
              const target = cellContextMenu.preset;
              setCellContextMenu(undefined);
              handleSelectCellStyle(target);
            }}
          >
            Apply
          </button>
          <div className="table-style-context-divider" role="separator" />
          <button
            type="button"
            role="menuitem"
            className="table-style-context-item"
            onClick={() => {
              const target = cellContextMenu.preset;
              setCellContextMenu(undefined);
              setCellMenuOpen(false);
              onModifyCellStyle?.(target);
            }}
          >
            Modify...
          </button>
          <button
            type="button"
            role="menuitem"
            className="table-style-context-item"
            onClick={() => {
              const target = cellContextMenu.preset;
              setCellContextMenu(undefined);
              setCellMenuOpen(false);
              onDuplicateCellStyle?.(target);
            }}
          >
            Duplicate...
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={!cellContextMenu.preset.customStyle}
            className="table-style-context-item"
            onClick={() => {
              const target = cellContextMenu.preset.customStyle;
              if (!target) return;
              setCellContextMenu(undefined);
              setCellMenuOpen(false);
              onDeleteCustomCellStyle?.(target.id);
              onFocusGrid?.();
            }}
          >
            Delete
          </button>
        </div>,
        document.body,
      )}
    </>
  );
}
