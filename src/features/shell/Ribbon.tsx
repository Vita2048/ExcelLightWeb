import { memo, useCallback, useEffect, useId, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react';
import { createPortal } from 'react-dom';
import type { CircularReferenceEntry } from '../../calculation/formula-auditing';
import type { NativeFunction } from '../../calculation/formula-functions';
import type { CalculationMode } from '../../calculation/native-scheduler';
import type { EditAction } from '../editing/useWorksheetEditing';
import {
  functionsByCategory, moreLibraryCategories, topLibraryCategories,
  type FunctionLibraryCategory, type InsertFunctionFilter,
} from '../formulas/function-library';
import type { CustomTableStyle, CustomTableStyleId, TableStyleId } from '../../core/table-style';
import type { CellDocument, CellStyle, TableDesign, WorkbookName } from '../../core/workbook';
import { ordinalNameKey } from '../../core/workbook-validation';
import type { NumberFormatChange } from '../../application/number-format-command';
import { positionRibbonPopup, RibbonFlyout, RibbonGlyph } from './RibbonFlyout';
import { RibbonGroup, RibbonLargeMenuButton, RibbonLargeSplitButton } from './RibbonControls';
import { AlignmentRibbon } from '../formatting/AlignmentRibbon';
import type { AlignmentAction, MergeMode } from '../../application/alignment-commands';
import { BorderRibbon, type BorderRibbonProps } from '../formatting/BorderRibbon';
import {
  ConditionalFormattingRibbon,
  type ConditionalFormattingRibbonProps,
} from '../formatting/ConditionalFormattingRibbon';
import type { CellStylePreset, CustomCellStyle } from '../../core/cell-styles';
import { HomeStylesControls } from '../formatting/HomeStylesControls';
import { FontRibbon, type FontMixedState } from '../formatting/FontRibbon';
import type { FormatTab } from '../formatting/FormatCellsDialog';
import type { AppearancePatch } from '../../core/formats/appearance';
import { NumberRibbon } from '../formatting/NumberRibbon';
import { StructureRibbon, type StructureAction } from '../structure/StructureControls';
import type { ChartType } from '../../core/chart';
import type { SparklineType } from '../../core/sparkline';
import { InsertChartsRibbon } from '../charts/InsertChartsRibbon';
import { findShapeGalleryItem, type ShapeGalleryItem } from '../../core/shape-geometry';
import { InsertIllustrationsRibbon, type PictureInsertMode } from '../drawings/InsertIllustrationsRibbon';
import { SelectObjectsMenuItemIcon, SelectionPaneMenuItemIcon } from '../drawings/DrawingRibbonShared';
import { PictureFormatRibbon, type PictureFormatRibbonProps } from '../drawings/PictureFormatRibbon';
import { ShapeFormatRibbon, type ShapeFormatRibbonProps } from '../drawings/ShapeFormatRibbon';
import { DrawRibbon, type DrawRibbonProps } from '../draw/DrawRibbon';

function GoToMenuItemIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <path d="M2.5 8h10.5M9 4l4 4-4 4" stroke="#4EA1FF" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}
import { PageLayoutRibbon, type PageLayoutRibbonProps } from '../page-layout/PageLayoutRibbon';
import { InsertSparklinesRibbon } from '../sparklines/InsertSparklinesRibbon';
import { SparklineRibbon, type SparklineRibbonProps } from '../sparklines/SparklineRibbon';
import { HeaderFooterRibbon, type HeaderFooterRibbonProps } from '../page-layout/HeaderFooterRibbon';
import { ChartDesignRibbon, type ChartDesignRibbonProps } from '../charts/ChartDesignRibbon';
import { ChartFormatRibbon, type ChartFormatRibbonProps } from '../charts/ChartFormatRibbon';
import type { ChartDialogCategory, ComboPresetId } from '../charts/chart-catalog';
import { TableDesignRibbon } from '../tables/TableDesignRibbon';
import { PivotAnalyzeRibbon, type PivotAnalyzeRibbonProps } from '../pivot/PivotAnalyzeRibbon';
import { SlicerRibbon, type SlicerRibbonProps } from '../pivot/SlicerRibbon';
import { TimelineRibbon, type TimelineRibbonProps } from '../pivot/TimelineRibbon';
import { PivotDesignRibbon } from '../pivot/PivotDesignRibbon';
import type { PivotTableDocument } from '../../core/pivot';
import { DataSortFilterRibbon, SortFilterHomeMenu, type FilterCommands } from '../data/DataRibbon';
import { OutlineRibbon, type OutlineRibbonProps } from '../data/OutlineRibbon';
import { ReviewCommentsRibbon, type ReviewCommentsRibbonProps } from '../comments/ReviewCommentsRibbon';
import { ReviewProtectRibbon, type ReviewProtectRibbonProps } from '../protection/ReviewProtectRibbon';
import { ReviewInkRibbon, type ReviewInkRibbonProps } from '../draw/ReviewInkRibbon';
import type { SheetProtection } from '../../core/protection';

const families = ['File', 'Home', 'Insert', 'Draw', 'Page Layout', 'Formulas', 'Data', 'Review', 'View'] as const;
type Family = typeof families[number];

export interface SheetView {
  readonly headings: boolean;
  readonly gridlines: boolean;
  readonly gridlineColor?: string | undefined;
  readonly formulaBar: boolean;
  readonly showFormulas: boolean;
  readonly zoom: number;
  readonly workbookView: 'normal' | 'pageBreakPreview' | 'pageLayout';
}

interface RibbonProps {
  readonly inert?: boolean;
  readonly fileBackstageOpen: boolean;
  readonly onFileBackstage: () => void;
  readonly onFocusGrid?: () => void;
  readonly onAlign: (action: AlignmentAction) => void;
  readonly onMerge: (mode: MergeMode) => void;
  readonly merged: boolean;
  readonly view: SheetView;
  readonly onView: (patch: Partial<SheetView>) => void;
  readonly onZoomToSelection: () => void;
  readonly onZoomDialog: () => void;
  readonly frozen: boolean;
  readonly onFreeze: (mode: 'panes' | 'topRow' | 'firstColumn' | 'none') => void;
  readonly onEdit: (action: EditAction) => void;
  readonly hasRichClipboard?: boolean;
  readonly isExternalClipboard?: boolean;
  readonly canPaste?: boolean;
  readonly onPasteSpecial?: () => void;
  readonly cell?: CellDocument | undefined;
  readonly getCell?: (() => CellDocument | undefined) | undefined;
  readonly style?: CellStyle | undefined;
  readonly fontMixed?: FontMixedState | undefined;
  readonly defaultFontFamily?: string | undefined;
  readonly defaultFontSize?: number | undefined;
  readonly borders: BorderRibbonProps;
  readonly onAppearance: (patch: AppearancePatch, focus?: boolean) => void;
  readonly onStepFontSize?: ((direction: 1 | -1) => void) | undefined;
  readonly onAppearanceError: (error: string, focus: boolean) => void;
  readonly onFormatDialog: (tab: FormatTab) => void;
  readonly painter: 'single' | 'locked' | undefined;
  readonly onPainter: (locked: boolean) => void;
  readonly onNumberFormat: (change: NumberFormatChange) => void;
  readonly onStructure: (action: StructureAction) => void;
  readonly disabledStructureActions?: ReadonlySet<StructureAction>;
  readonly isChartSheet?: boolean;
  readonly selectionLocked?: boolean;
  readonly onToggleLockCell?: () => void;
  readonly activeTabColor?: string;
  readonly onTabColor?: (color?: string) => void;
  readonly onOpenTabColorPicker?: () => void;
  readonly hasHiddenSheets?: boolean;
  readonly calculationMode: CalculationMode;
  readonly onCalculationMode: (mode: CalculationMode) => void;
  readonly pythonOpen: boolean;
  readonly onPython: () => void;
  readonly onCalculate: (scope: 'sheet' | 'workbook') => void;
  readonly recentFunctions: readonly NativeFunction[];
  readonly onInsertFunction: (name: NativeFunction) => void;
  readonly onOpenInsertFunctionDialog: (category?: InsertFunctionFilter) => void;
  readonly activeTable?: WorkbookName | undefined;
  readonly onTableRename?: (name: string) => void;
  readonly onTableResize?: () => void;
  readonly onTableChangeDesign?: (patch: Partial<TableDesign>) => void;
  readonly customTableStyles?: readonly CustomTableStyle[] | undefined;
  readonly customPivotStyles?: readonly import('../../core/pivot-style').CustomPivotStyle[] | undefined;
  readonly customCellStyles?: readonly CustomCellStyle[] | undefined;
  readonly defaultTableStyle?: TableStyleId | undefined;
  readonly defaultPivotStyle?: import('../../core/pivot-style').PivotStyleId | undefined;
  readonly onApplyAndClearStyle?: ((style: TableStyleId) => void) | undefined;
  readonly onOpenNewTableStyle?: (() => void) | undefined;
  readonly onOpenNewPivotStyle?: (() => void) | undefined;
  readonly onOpenNewCellStyle?: (() => void) | undefined;
  readonly onModifyCustomStyle?: ((style: CustomTableStyle) => void) | undefined;
  readonly onModifyCustomPivotStyle?: ((style: import('../../core/pivot-style').CustomPivotStyle) => void) | undefined;
  readonly onDuplicateTableStyle?: ((styleId: TableStyleId) => void) | undefined;
  readonly onDuplicatePivotStyle?: ((styleId: import('../../core/pivot-style').PivotStyleId) => void) | undefined;
  readonly onDeleteCustomStyle?: ((styleId: CustomTableStyleId) => void) | undefined;
  readonly onDeleteCustomPivotStyle?: ((styleId: import('../../core/pivot-style').CustomPivotStyleId) => void) | undefined;
  readonly onSetDefaultTableStyle?: ((styleId: TableStyleId) => void) | undefined;
  readonly onSetDefaultPivotStyle?: ((styleId: import('../../core/pivot-style').PivotStyleId) => void) | undefined;
  readonly onFormatAsTable?: ((style: TableStyleId) => void) | undefined;
  readonly onApplyCellStyle?: ((preset: CellStylePreset) => void) | undefined;
  readonly onModifyCellStyle?: ((preset: CellStylePreset) => void) | undefined;
  readonly onDuplicateCellStyle?: ((preset: CellStylePreset) => void) | undefined;
  readonly onDeleteCustomCellStyle?: ((styleId: string) => void) | undefined;
  readonly onTableClick?: () => void;
  readonly onPivotTableClick?: () => void;
  readonly onInsertPivotChart?: () => void;
  readonly onInsertChart?: (chartType: ChartType, comboPreset?: ComboPresetId) => void;
  readonly onInsertPictureFile?: (file: File, mode: PictureInsertMode) => void;
  readonly onSelectShapeTool?: (item: ShapeGalleryItem) => void;
  readonly activeShapeToolId?: string;
  readonly onRecommendedCharts?: () => void;
  readonly onAllCharts?: (category?: ChartDialogCategory) => void;
  readonly onInsertSparkline?: (type: SparklineType) => void;
  readonly onInsertHyperlink?: () => void;
  readonly sparklineRibbon?: SparklineRibbonProps;
  readonly headerFooterRibbon?: HeaderFooterRibbonProps | undefined;
  readonly chartRibbon?: Omit<ChartDesignRibbonProps, never> & Omit<ChartFormatRibbonProps, never>;
  readonly pictureRibbon?: PictureFormatRibbonProps;
  readonly shapeRibbon?: ShapeFormatRibbonProps;
  readonly drawRibbon?: DrawRibbonProps;
  readonly pageLayout?: PageLayoutRibbonProps;
  readonly onExitDrawTab?: () => void;
  readonly selectionPaneOpen?: boolean;
  readonly onToggleSelectionPane?: () => void;
  readonly selectObjectsMode?: boolean;
  readonly onToggleSelectObjects?: () => void;
  readonly pivotRibbon?: PivotAnalyzeRibbonProps & {
    readonly onUpdateLayout: (patch: Partial<Omit<PivotTableDocument, 'id' | 'extent'>>) => void;
  };
  readonly slicerRibbon?: SlicerRibbonProps | undefined;
  readonly timelineRibbon?: TimelineRibbonProps | undefined;
  readonly definedNames?: readonly WorkbookName[];
  readonly activeSheetId?: string;
  readonly onNameManagerClick?: () => void;
  readonly onDefineNameClick?: () => void;
  readonly onApplyNamesClick?: () => void;
  readonly onUseInFormula?: (name: string) => void;
  readonly onPasteNamesClick?: () => void;
  readonly onCreateFromSelectionClick?: () => void;
  readonly filter: FilterCommands;
  readonly onSort: (ascending: boolean, dialog: boolean) => void;
  readonly onToggleFilter: () => void;
  readonly onClearFilter: () => void;
  readonly onReapplyFilter: () => void;
  readonly onFillSeries?: () => void;
  readonly onFillJustify?: () => void;
  readonly onFlashFill?: () => void;
  readonly onRemoveDuplicates?: () => void;
  readonly onTextToColumns?: () => void;
  readonly onDataTable?: () => void;
  readonly onGoalSeek?: () => void;
  readonly onScenarioManager?: () => void;
  readonly onForecastSheet?: () => void;
  readonly outline?: OutlineRibbonProps;
  readonly onFind: () => void;
  readonly onReplace: () => void;
  readonly onGoTo?: () => void;
  readonly onGoToSpecial?: () => void;
  readonly onQuickSelectSpecial?: (kind: 'formulas' | 'comments' | 'conditionalFormats' | 'constants' | 'dataValidation') => void;
  readonly conditionalFormatting?: ConditionalFormattingRibbonProps;
  readonly dataValidation?: {
    readonly circlesVisible: boolean;
    readonly onOpenDialog: () => void;
    readonly onCircleInvalid: () => void;
    readonly onClearCircles: () => void;
  };
  readonly comments?: ReviewCommentsRibbonProps;
  readonly protection?: ReviewProtectRibbonProps;
  readonly reviewInk?: ReviewInkRibbonProps;
  readonly sheetProtection?: SheetProtection | undefined;
  readonly auditing?: FormulaAuditingRibbonProps;
}

export interface FormulaAuditingRibbonProps {
  readonly hasArrows: boolean;
  readonly circularReferences: readonly CircularReferenceEntry[];
  readonly watchWindowOpen: boolean;
  readonly onTracePrecedents: () => void;
  readonly onTraceDependents: () => void;
  readonly onRemoveArrows: (scope: 'all' | 'precedents' | 'dependents') => void;
  readonly onErrorChecking: () => void;
  readonly onTraceError: () => void;
  readonly onJumpCircular: (entry: CircularReferenceEntry) => void;
  readonly onEvaluateFormula: () => void;
  readonly onToggleWatchWindow: () => void;
}

function EditMenu({ label, choices, onEdit }: {
  label: string;
  choices: readonly (readonly [string, EditAction])[];
  onEdit: (action: EditAction) => void;
}) {
  return <RibbonFlyout label={label} caption={label === 'Paste options' || label === 'AutoSum options' ? '' : label}
    {...((label === 'Fill' || label === 'Clear') && { icon: label })}
    items={choices.map(([name, action]) => ({ label: name, icon: action.kind === 'paste' ?
      action.mode === 'all' ? 'paste' : action.mode === 'values' ? 'pasteValues' : 'pasteFormulas' :
      name === 'Sum' ? 'AutoSum' : name, select: () => onEdit(action) }))} />;
}

interface PasteGalleryTile {
  readonly label: string;
  readonly icon: string;
  readonly action: EditAction;
}

const pasteGallerySections: readonly { readonly heading: string; readonly tiles: readonly PasteGalleryTile[] }[] = [
  {
    heading: 'Paste',
    tiles: [
      { label: 'Paste', icon: 'paste', action: { kind: 'paste', mode: 'all' } },
      { label: 'Paste Formulas', icon: 'pasteFormulas', action: { kind: 'paste', mode: 'formulas' } },
      { label: 'Formulas & Number Formatting', icon: 'pasteFormulasNumberFormats', action: { kind: 'paste', mode: 'formulasAndNumberFormats' } },
      { label: 'Keep Source Formatting', icon: 'pasteKeepSourceFormatting', action: { kind: 'paste', mode: 'all' } },
      { label: 'No Borders', icon: 'pasteNoBorders', action: { kind: 'paste', mode: 'allExceptBorders' } },
      { label: 'Keep Source Column Widths', icon: 'pasteColumnWidths', action: { kind: 'paste', mode: 'columnWidths' } },
      { label: 'Transpose', icon: 'pasteTranspose', action: { kind: 'paste', mode: 'all', transpose: true } },
    ],
  },
  {
    heading: 'Paste Values',
    tiles: [
      { label: 'Paste Values', icon: 'pasteValues', action: { kind: 'paste', mode: 'values' } },
      { label: 'Values & Number Formatting', icon: 'pasteValuesNumberFormats', action: { kind: 'paste', mode: 'valuesAndNumberFormats' } },
      { label: 'Values & Source Formatting', icon: 'pasteValuesSourceFormatting', action: { kind: 'paste', mode: 'valuesAndSourceFormatting' } },
    ],
  },
  {
    heading: 'Other Paste Options',
    tiles: [
      { label: 'Formatting', icon: 'pasteFormats', action: { kind: 'paste', mode: 'formats' } },
      { label: 'Paste Link', icon: 'pasteLink', action: { kind: 'paste', mode: 'link' } },
    ],
  },
];

const textPasteSections: readonly { readonly heading: string; readonly tiles: readonly PasteGalleryTile[] }[] = [
  {
    heading: 'Paste Options',
    tiles: [
      { label: 'Paste', icon: 'paste', action: { kind: 'paste', mode: 'all' } },
      { label: 'Paste Values', icon: 'pasteValues', action: { kind: 'paste', mode: 'values' } },
    ],
  },
];

function PasteGalleryMenu({ hasRichClipboard, isExternalClipboard = false, canPaste = true, onEdit, onPasteSpecial }: {
  readonly hasRichClipboard: boolean;
  readonly isExternalClipboard?: boolean;
  readonly canPaste?: boolean;
  readonly onEdit: (action: EditAction) => void;
  readonly onPasteSpecial?: (() => void) | undefined;
}) {
  const id = useId();
  const [open, setOpen] = useState(false);
  const trigger = useRef<HTMLButtonElement>(null);
  const menu = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!canPaste && open) setOpen(false);
  }, [canPaste, open]);

  useLayoutEffect(() => {
    if (!open) return;
    const button = trigger.current!;
    const panel = menu.current!;
    const position = () => positionRibbonPopup(button, panel);
    function dismiss(event: PointerEvent | FocusEvent) {
      const target = event.target as Node;
      if (!panel.contains(target) && !button.contains(target)) setOpen(false);
    }
    function onScroll(event: Event) {
      if (event.target instanceof Node && panel.contains(event.target)) return;
      position();
    }
    position();
    panel.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true });
    window.addEventListener('resize', position);
    document.addEventListener('scroll', onScroll, true);
    document.addEventListener('pointerdown', dismiss);
    document.addEventListener('focusin', dismiss);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('scroll', onScroll, true);
      document.removeEventListener('pointerdown', dismiss);
      document.removeEventListener('focusin', dismiss);
    };
  }, [open]);

  function close() {
    setOpen(false);
    trigger.current?.focus();
  }

  function handleMenuKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (event.key === 'Escape') {
      event.preventDefault();
      close();
      return;
    }
    if (event.key === 'Tab') {
      setOpen(false);
      return;
    }
    const buttons = [...event.currentTarget.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')];
    const current = buttons.indexOf(document.activeElement as HTMLButtonElement);
    const next = event.key === 'Home' ? 0
      : event.key === 'End' ? buttons.length - 1
      : (event.key === 'ArrowRight' || event.key === 'ArrowDown') ? (current + 1) % buttons.length
      : (event.key === 'ArrowLeft' || event.key === 'ArrowUp') ? (current + buttons.length - 1) % buttons.length
      : undefined;
    if (next !== undefined) {
      event.preventDefault();
      buttons[next]?.focus();
    }
  }

  return <>
    <button
      type="button"
      ref={trigger}
      className="ribbon-command"
      aria-label="Paste options"
      aria-haspopup="menu"
      aria-expanded={open}
      aria-controls={open ? id : undefined}
      title="Paste options"
      disabled={!canPaste}
      onClick={() => setOpen(v => !v)}
      onKeyDown={event => {
        if (event.key === 'ArrowDown') { event.preventDefault(); setOpen(true); }
        if (event.key === 'Escape' && open) { event.preventDefault(); close(); }
      }}
    >
      <span className="ribbon-chevron" aria-hidden="true" />
    </button>
    {open && createPortal(
      <div
        ref={menu}
        id={id}
        role="menu"
        aria-label="Paste options"
        className="ribbon-flyout paste-gallery"
        onKeyDown={handleMenuKeyDown}
      >
        {(hasRichClipboard ? pasteGallerySections : textPasteSections).map((section, sectionIdx) => (
          <div
            key={section.heading}
            role="none"
            className={sectionIdx > 0 ? 'paste-gallery-section ribbon-flyout-divider' : 'paste-gallery-section'}
          >
            <div className="ribbon-flyout-heading paste-gallery-heading" aria-hidden="true">{section.heading}</div>
            <div className="paste-gallery-grid" role="none">
              {section.tiles.map(tile => {
                const tileDisabled = isExternalClipboard && tile.action.kind === 'paste' && tile.action.mode === 'link';
                return (
                <button
                  key={tile.label}
                  type="button"
                  role="menuitem"
                  className="paste-gallery-tile"
                  title={tileDisabled ? 'Paste Link requires an in-workbook copy' : tile.label}
                  aria-label={tile.label}
                  disabled={tileDisabled}
                  onClick={() => {
                    close();
                    onEdit(tile.action);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true">
                    <RibbonGlyph name={tile.icon} size={26} />
                  </span>
                  <span className="sr-only ribbon-flyout-label">{tile.label}</span>
                </button>
                );
              })}
            </div>
          </div>
        ))}
        <div className="ribbon-flyout-divider paste-gallery-footer" role="none">
          <button
            type="button"
            role="menuitem"
            className="paste-gallery-special"
            onClick={() => {
              close();
              onPasteSpecial?.();
            }}
          >
            <span className="ribbon-flyout-label">Paste Special...</span>
          </button>
        </div>
      </div>,
      document.body,
    )}
  </>;
}

function AutoSum({ onEdit }: { onEdit: RibbonProps['onEdit'] }) {
  return <div className="ribbon-split">
    <button className="ribbon-command" type="button" onClick={() => onEdit({ kind: 'autosum', aggregate: 'SUM' })}><RibbonGlyph name="AutoSum" />AutoSum</button>
    <EditMenu label="AutoSum options" onEdit={onEdit} choices={[
      ['Sum', { kind: 'autosum', aggregate: 'SUM' }], ['Average', { kind: 'autosum', aggregate: 'AVERAGE' }],
      ['Count Numbers', { kind: 'autosum', aggregate: 'COUNT' }], ['Max', { kind: 'autosum', aggregate: 'MAX' }],
      ['Min', { kind: 'autosum', aggregate: 'MIN' }],
    ]} />
  </div>;
}

export const Ribbon = memo(function Ribbon({ inert, fileBackstageOpen, onFileBackstage, onFocusGrid, isChartSheet = false, onAlign, onMerge, merged, view, onView, onZoomToSelection, onZoomDialog, frozen, onFreeze, onEdit, hasRichClipboard = false, isExternalClipboard = false, canPaste = true, onPasteSpecial, onStructure, calculationMode,
  onCalculationMode, onCalculate, pythonOpen, onPython, recentFunctions, onInsertFunction, onOpenInsertFunctionDialog, cell, getCell, style = cell?.style, fontMixed, defaultFontFamily, defaultFontSize, onNumberFormat, onAppearance, onStepFontSize, onAppearanceError, onFormatDialog, painter, onPainter, borders, conditionalFormatting,
  selectionLocked, onToggleLockCell, activeTabColor, onTabColor, onOpenTabColorPicker, hasHiddenSheets,
  activeTable, onTableRename, onTableResize, onTableChangeDesign, customTableStyles, customPivotStyles, customCellStyles, defaultTableStyle, defaultPivotStyle, onApplyAndClearStyle, onOpenNewTableStyle, onOpenNewPivotStyle, onOpenNewCellStyle, onModifyCustomStyle, onModifyCustomPivotStyle, onDuplicateTableStyle, onDuplicatePivotStyle, onDeleteCustomStyle, onDeleteCustomPivotStyle, onSetDefaultTableStyle, onSetDefaultPivotStyle, onFormatAsTable, onApplyCellStyle, onModifyCellStyle, onDuplicateCellStyle, onDeleteCustomCellStyle, onTableClick, onPivotTableClick, onInsertPivotChart, onInsertChart, onInsertPictureFile, onSelectShapeTool, activeShapeToolId, onRecommendedCharts, onAllCharts, onInsertSparkline, onInsertHyperlink, sparklineRibbon, headerFooterRibbon, chartRibbon, pictureRibbon, shapeRibbon, drawRibbon, pageLayout, onExitDrawTab, selectionPaneOpen, onToggleSelectionPane, selectObjectsMode, onToggleSelectObjects, pivotRibbon, slicerRibbon, timelineRibbon,
  definedNames, activeSheetId, onNameManagerClick, onDefineNameClick, onApplyNamesClick, onUseInFormula, onPasteNamesClick, onCreateFromSelectionClick,
  filter, onSort, onToggleFilter, onClearFilter, onReapplyFilter, onFillSeries, onFillJustify, onFlashFill, onRemoveDuplicates, onTextToColumns, onDataTable, onGoalSeek, onScenarioManager, onForecastSheet, outline, onFind, onReplace, onGoTo, onGoToSpecial, onQuickSelectSpecial, dataValidation, comments, protection, reviewInk, sheetProtection, auditing }: RibbonProps) {
  const [active, setActive] = useState<string>('Home');
  const [trackedTableId, setTrackedTableId] = useState<string | undefined>(undefined);
  const [knownTables, setKnownTables] = useState<ReadonlySet<string>>(() => new Set());
  const [trackedPivotId, setTrackedPivotId] = useState<string | undefined>(undefined);
  const [knownPivots, setKnownPivots] = useState<ReadonlySet<string>>(() => new Set());
  const [trackedChartId, setTrackedChartId] = useState<string | undefined>(undefined);
  const [knownCharts, setKnownCharts] = useState<ReadonlySet<string>>(() => new Set());
  const [trackedSparklineId, setTrackedSparklineId] = useState<string | undefined>(undefined);
  const [trackedHeaderFooter, setTrackedHeaderFooter] = useState(false);
  const [knownSparklines, setKnownSparklines] = useState<ReadonlySet<string>>(() => new Set());
  const [trackedPictureId, setTrackedPictureId] = useState<string | undefined>(undefined);
  const [knownPictures, setKnownPictures] = useState<ReadonlySet<string>>(() => new Set());
  const [trackedShapeId, setTrackedShapeId] = useState<string | undefined>(undefined);
  const [knownShapes, setKnownShapes] = useState<ReadonlySet<string>>(() => new Set());
  const [trackedSlicerId, setTrackedSlicerId] = useState<string | undefined>(undefined);
  const [trackedTimelineId, setTrackedTimelineId] = useState<string | undefined>(undefined);
  const lastNonContextualTab = useRef<string>('Home');
  const tableTabWasActive = useRef<Map<string, boolean>>(new Map());
  const pivotTabWasActive = useRef<Map<string, 'PivotTable Analyze' | 'Design' | undefined>>(new Map());
  const chartTabWasActive = useRef<Map<string, 'Chart Design' | 'Format' | undefined>>(new Map());
  const sparklineTabWasActive = useRef<Map<string, boolean>>(new Map());
  const pictureTabWasActive = useRef<Map<string, boolean>>(new Map());
  const shapeTabWasActive = useRef<Map<string, boolean>>(new Map());
  const id = useId();
  const tabs = useRef(new Map<string, HTMLButtonElement>());
  const onFontDialog = useCallback(() => onFormatDialog('Font'), [onFormatDialog]);
  const onAlignmentDialog = useCallback(() => onFormatDialog('Alignment'), [onFormatDialog]);
  const borderRibbonNode = useMemo(() => <BorderRibbon {...borders} />, [borders]);
  const isSheetProtected = Boolean(sheetProtection?.enabled);
  const canFormatCells = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.formatCells));
  const canFormatColumns = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.formatColumns));
  const canFormatRows = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.formatRows));
  const canInsertColumns = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.insertColumns));
  const canInsertRows = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.insertRows));
  const canDeleteColumns = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.deleteColumns));
  const canDeleteRows = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.deleteRows));
  const canInsertHyperlinks = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.insertHyperlinks));
  const canSort = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.sort));
  const canAutoFilter = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.autoFilter));
  const canPivot = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.pivotTables));
  const canObjects = !isChartSheet && (!isSheetProtected || Boolean(sheetProtection?.objects));
  const workbookProtected = Boolean(protection?.workbookProtected);
  const disabledStructureActions = useMemo(() => {
    const set = new Set<StructureAction>();
    if (isSheetProtected || isChartSheet) {
      set.add('insert-cells');
      set.add('delete-cells');
    }
    if (!canInsertRows) set.add('insert-row');
    if (!canInsertColumns) set.add('insert-column');
    if (!canDeleteRows) set.add('delete-row');
    if (!canDeleteColumns) set.add('delete-column');
    if (!canFormatRows) {
      set.add('size-row');
      set.add('fit-row');
      set.add('hide-row');
      set.add('show-row');
    }
    if (!canFormatColumns) {
      set.add('size-column');
      set.add('fit-column');
      set.add('hide-column');
      set.add('show-column');
    }
    if (!canFormatCells) set.add('format-cells');
    if (workbookProtected) {
      set.add('insert-sheet');
      set.add('delete-sheet');
      set.add('rename-sheet');
      set.add('place-sheet');
      set.add('hide-sheet');
      set.add('unhide-sheet');
    }
    return set;
  }, [isChartSheet, isSheetProtected, canInsertRows, canInsertColumns, canDeleteRows, canDeleteColumns, canFormatRows, canFormatColumns, canFormatCells, workbookProtected]);
  const sortedDefinedNames = useMemo(() => {
    const byKey = new Map<string, WorkbookName>();
    for (const entry of definedNames ?? []) {
      if (entry.isTable) continue;
      if (entry.scopeSheetId !== undefined && entry.scopeSheetId !== activeSheetId) continue;
      const key = ordinalNameKey(entry.name);
      const existing = byKey.get(key);
      if (!existing || entry.scopeSheetId !== undefined) byKey.set(key, entry);
    }
    return [...byKey.values()].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
  }, [definedNames, activeSheetId]);
  const hasFloatingContext = Boolean(chartRibbon || pictureRibbon || shapeRibbon || slicerRibbon || timelineRibbon);
  const effectiveActiveTable = hasFloatingContext ? undefined : activeTable;
  const effectivePivotRibbon = hasFloatingContext ? undefined : pivotRibbon;
  const effectiveSparklineRibbon = hasFloatingContext ? undefined : sparklineRibbon;
  const currentId = effectiveActiveTable?.id;
  const currentPivotId = effectivePivotRibbon?.pivot.id;
  const currentChartId = chartRibbon?.chart.id;
  const currentSparklineId = effectiveSparklineRibbon?.group.id;
  const currentHeaderFooter = headerFooterRibbon !== undefined;
  const currentPictureId = pictureRibbon?.picture.id;
  const currentShapeId = shapeRibbon?.primaryId ?? shapeRibbon?.primaryDrawing?.id ?? shapeRibbon?.activeInk?.id;
  // Switch contextual tabs during render so the panel never paints one frame hidden and shifts the grid.
  let nextActive = active;
  if (currentId !== trackedTableId) {
    const priorId = trackedTableId;
    if (priorId !== undefined) tableTabWasActive.current.set(priorId, active === 'Table Design');
    if (currentId !== undefined) {
      const isNew = !knownTables.has(currentId);
      if (isNew) {
        const nextKnown = new Set(knownTables);
        nextKnown.add(currentId);
        setKnownTables(nextKnown);
      }
      if (isNew || tableTabWasActive.current.get(currentId)) nextActive = 'Table Design';
    } else if (active === 'Table Design') {
      nextActive = lastNonContextualTab.current;
    }
    setTrackedTableId(currentId);
  }
  if (currentPivotId !== trackedPivotId) {
    const priorPivotId = trackedPivotId;
    if (priorPivotId !== undefined) {
      pivotTabWasActive.current.set(
        priorPivotId,
        active === 'PivotTable Analyze' || active === 'Design' ? active : undefined,
      );
    }
    if (currentPivotId !== undefined) {
      const isNew = !knownPivots.has(currentPivotId);
      if (isNew) {
        const nextKnown = new Set(knownPivots);
        nextKnown.add(currentPivotId);
        setKnownPivots(nextKnown);
      }
      const remembered = pivotTabWasActive.current.get(currentPivotId);
      if (isNew) nextActive = 'PivotTable Analyze';
      else if (remembered) nextActive = remembered;
    } else if (active === 'PivotTable Analyze' || active === 'Design') {
      nextActive = lastNonContextualTab.current;
    }
    setTrackedPivotId(currentPivotId);
  }
  if (currentChartId !== trackedChartId) {
    const priorChartId = trackedChartId;
    if (priorChartId !== undefined) {
      chartTabWasActive.current.set(
        priorChartId,
        active === 'Chart Design' || active === 'Format' ? active : undefined,
      );
    }
    if (currentChartId !== undefined) {
      const isNew = !knownCharts.has(currentChartId);
      if (isNew) {
        const nextKnown = new Set(knownCharts);
        nextKnown.add(currentChartId);
        setKnownCharts(nextKnown);
      }
      const remembered = chartTabWasActive.current.get(currentChartId);
      if (isNew) nextActive = 'Chart Design';
      else if (remembered) nextActive = remembered;
    } else if (active === 'Chart Design' || active === 'Format') {
      nextActive = lastNonContextualTab.current;
    }
    setTrackedChartId(currentChartId);
  }
  if (currentSparklineId !== trackedSparklineId) {
    const priorSparklineId = trackedSparklineId;
    if (priorSparklineId !== undefined) {
      sparklineTabWasActive.current.set(priorSparklineId, active === 'Sparkline');
    }
    if (currentSparklineId !== undefined) {
      const isNew = !knownSparklines.has(currentSparklineId);
      if (isNew) {
        const nextKnown = new Set(knownSparklines);
        nextKnown.add(currentSparklineId);
        setKnownSparklines(nextKnown);
      }
      if (isNew || sparklineTabWasActive.current.get(currentSparklineId)) nextActive = 'Sparkline';
    } else if (active === 'Sparkline') {
      nextActive = lastNonContextualTab.current;
    }
    setTrackedSparklineId(currentSparklineId);
  }
  if (currentHeaderFooter !== trackedHeaderFooter) {
    if (currentHeaderFooter) {
      nextActive = 'Header & Footer';
    } else if (active === 'Header & Footer') {
      nextActive = lastNonContextualTab.current;
    }
    setTrackedHeaderFooter(currentHeaderFooter);
  }
  if (currentPictureId !== trackedPictureId) {
    const priorPictureId = trackedPictureId;
    if (priorPictureId !== undefined) {
      pictureTabWasActive.current.set(priorPictureId, active === 'Picture Format');
    }
    if (currentPictureId !== undefined) {
      const isNew = !knownPictures.has(currentPictureId);
      if (isNew) {
        const nextKnown = new Set(knownPictures);
        nextKnown.add(currentPictureId);
        setKnownPictures(nextKnown);
      }
      if (isNew || pictureTabWasActive.current.get(currentPictureId)) nextActive = 'Picture Format';
    } else if (active === 'Picture Format') {
      nextActive = lastNonContextualTab.current;
    }
    setTrackedPictureId(currentPictureId);
  }
  if (currentShapeId !== trackedShapeId) {
    const priorShapeId = trackedShapeId;
    if (priorShapeId !== undefined) {
      shapeTabWasActive.current.set(priorShapeId, active === 'Shape Format');
    }
    if (currentShapeId !== undefined) {
      const isNew = !knownShapes.has(currentShapeId);
      if (isNew) {
        const nextKnown = new Set(knownShapes);
        nextKnown.add(currentShapeId);
        setKnownShapes(nextKnown);
      }
      if (isNew || shapeTabWasActive.current.get(currentShapeId)) nextActive = 'Shape Format';
    } else if (active === 'Shape Format') {
      nextActive = lastNonContextualTab.current;
    }
    setTrackedShapeId(currentShapeId);
  }
  const currentSlicerId = slicerRibbon?.slicer.id;
  if (currentSlicerId !== trackedSlicerId) {
    if (currentSlicerId !== undefined) {
      nextActive = 'Slicer';
    } else if (active === 'Slicer') {
      nextActive = lastNonContextualTab.current;
    }
    setTrackedSlicerId(currentSlicerId);
  }
  const currentTimelineId = timelineRibbon?.timeline.id;
  if (currentTimelineId !== trackedTimelineId) {
    if (currentTimelineId !== undefined) {
      nextActive = 'Timeline';
    } else if (active === 'Timeline') {
      nextActive = lastNonContextualTab.current;
    }
    setTrackedTimelineId(currentTimelineId);
  }
  if (nextActive !== active) setActive(nextActive);

  const tabList: readonly string[] = [
    ...families,
    ...(effectiveActiveTable ? ['Table Design'] : []),
    ...(effectivePivotRibbon ? ['PivotTable Analyze', 'Design'] : []),
    ...(slicerRibbon ? ['Slicer'] : []),
    ...(timelineRibbon ? ['Timeline'] : []),
    ...(chartRibbon ? ['Chart Design', 'Format'] : []),
    ...(pictureRibbon ? ['Picture Format'] : []),
    ...(shapeRibbon ? ['Shape Format'] : []),
    ...(effectiveSparklineRibbon ? ['Sparkline'] : []),
    ...(headerFooterRibbon ? ['Header & Footer'] : []),
  ];

  useEffect(() => {
    if (!fileBackstageOpen && active === 'File') setActive('Home');
  }, [active, fileBackstageOpen]);

  function selectTab(name: string) {
    if (name === 'File') {
      setActive('File');
      onFileBackstage();
      return;
    }
    if (
      name !== 'Table Design' &&
      name !== 'PivotTable Analyze' &&
      name !== 'Design' &&
      name !== 'Slicer' &&
      name !== 'Timeline' &&
      name !== 'Chart Design' &&
      name !== 'Format' &&
      name !== 'Picture Format' &&
      name !== 'Shape Format' &&
      name !== 'Sparkline' &&
      name !== 'Header & Footer'
    ) {
      lastNonContextualTab.current = name;
    }
    if (activeTable) {
      tableTabWasActive.current.set(activeTable.id, name === 'Table Design');
    }
    if (pivotRibbon) {
      pivotTabWasActive.current.set(
        pivotRibbon.pivot.id,
        name === 'PivotTable Analyze' || name === 'Design' ? name : undefined,
      );
    }
    if (chartRibbon) {
      chartTabWasActive.current.set(
        chartRibbon.chart.id,
        name === 'Chart Design' || name === 'Format' ? name : undefined,
      );
    }
    if (pictureRibbon) {
      pictureTabWasActive.current.set(pictureRibbon.picture.id, name === 'Picture Format');
    }
    if (shapeRibbon) {
      const shapeKey = shapeRibbon.primaryId ?? shapeRibbon.primaryDrawing?.id ?? shapeRibbon.activeInk?.id;
      if (shapeKey) shapeTabWasActive.current.set(shapeKey, name === 'Shape Format');
    }
    if (sparklineRibbon) {
      sparklineTabWasActive.current.set(sparklineRibbon.group.id, name === 'Sparkline');
    }
    if (name !== 'Draw' && name !== 'Shape Format') {
      onExitDrawTab?.();
    }
    setActive(name);
  }

  function keyDown(event: KeyboardEvent<HTMLButtonElement>, index: number) {
    let next: string;
    switch (event.key) {
      case 'ArrowLeft': next = tabList[(index + tabList.length - 1) % tabList.length]!; break;
      case 'ArrowRight': next = tabList[(index + 1) % tabList.length]!; break;
      case 'Home': next = tabList[0]!; break;
      case 'End': next = tabList[tabList.length - 1]!; break;
      default: return;
    }
    event.preventDefault();
    selectTab(next);
    tabs.current.get(next)?.focus();
  }

  return (
    <div className="ribbon" inert={inert}>
      <div role="tablist" aria-label="Ribbon" className="ribbon-tabs">
        {tabList.map((name, index) => {
          const slug = name.replace(/[^A-Za-z0-9_-]/g, '-');
          return (
            <button type="button" key={name} role="tab" id={id + '-tab-' + slug}
              className={
                name === 'Table Design' ||
                name === 'PivotTable Analyze' ||
                name === 'Design' ||
                name === 'Slicer' ||
                name === 'Timeline' ||
                name === 'Chart Design' ||
                name === 'Format' ||
                name === 'Picture Format' ||
                name === 'Shape Format' ||
                name === 'Sparkline' ||
                name === 'Header & Footer'
                  ? 'ribbon-tab-contextual'
                  : undefined
              }
              aria-selected={active === name} aria-controls={id + '-panel-' + slug} tabIndex={active === name ? 0 : -1}
              ref={node => { if (node) tabs.current.set(name, node); else tabs.current.delete(name); }}
              onMouseDown={event => { if (name !== 'File') event.preventDefault(); }}
              onClick={event => {
                selectTab(name);
                if (name !== 'File' && event.detail > 0) {
                  const activeEl = document.activeElement;
                  if (!(activeEl instanceof HTMLElement && activeEl.matches('input, textarea, select, [contenteditable]'))) {
                    onFocusGrid?.();
                  }
                }
              }}
              onKeyDown={event => keyDown(event, index)}>{name}</button>
          );
        })}
      </div>
      {tabList.map(name => {
        const slug = name.replace(/[^A-Za-z0-9_-]/g, '-');
        return (
          <div
            key={name}
            className="ribbon-panel"
            role="tabpanel"
            hidden={active !== name}
            id={id + '-panel-' + slug}
            aria-labelledby={id + '-tab-' + slug}
            onMouseDown={event => {
              const target = event.target as HTMLElement | null;
              if (!target || target.closest('input, textarea, select, [contenteditable]')) return;
              if (target.closest('button:not([aria-haspopup])')) {
                event.preventDefault();
              }
            }}
            onClick={event => {
              if (event.detail <= 0) return;
              const target = event.target as HTMLElement | null;
              if (!target || target.closest('input, textarea, select, [contenteditable]')) return;
              if (target.closest('button:not([aria-haspopup])')) {
                requestAnimationFrame(() => {
                  if (document.querySelector('dialog[open], .ribbon-flyout')) return;
                  const activeEl = document.activeElement;
                  if (
                    activeEl === null ||
                    activeEl === document.body ||
                    activeEl === document.documentElement ||
                    activeEl.closest('.ribbon')
                  ) {
                    if (!(activeEl instanceof HTMLElement && activeEl.matches('input, textarea, select, [contenteditable]'))) {
                      onFocusGrid?.();
                    }
                  }
                });
              }
            }}
          >
          {name === 'Table Design' && activeTable ? (
            <TableDesignRibbon
              table={activeTable}
              theme={pageLayout?.themes?.theme}
              customTableStyles={customTableStyles}
              defaultTableStyle={defaultTableStyle}
              onRename={onTableRename ?? (() => {})}
              onResize={onTableResize ?? (() => {})}
              onChangeDesign={onTableChangeDesign ?? (() => {})}
              onApplyAndClearStyle={onApplyAndClearStyle}
              onOpenNewTableStyle={onOpenNewTableStyle}
              onModifyCustomStyle={onModifyCustomStyle}
              onDuplicateTableStyle={onDuplicateTableStyle}
              onDeleteCustomStyle={onDeleteCustomStyle}
              onSetDefaultTableStyle={onSetDefaultTableStyle}
              onFocusGrid={onFocusGrid}
            />
          ) : name === 'PivotTable Analyze' && pivotRibbon ? (
            <PivotAnalyzeRibbon
              pivot={pivotRibbon.pivot}
              activeField={pivotRibbon.activeField}
              fieldListOpen={pivotRibbon.fieldListOpen}
              onRename={pivotRibbon.onRename}
              onOpenOptions={pivotRibbon.onOpenOptions}
              onOpenFieldSettings={pivotRibbon.onOpenFieldSettings}
              onExpandField={pivotRibbon.onExpandField}
              onCollapseField={pivotRibbon.onCollapseField}
              onRefresh={pivotRibbon.onRefresh}
              onRefreshAll={pivotRibbon.onRefreshAll}
              onOpenChangeSource={pivotRibbon.onOpenChangeSource}
              onClear={pivotRibbon.onClear}
              onSelectEntire={pivotRibbon.onSelectEntire}
              onOpenMove={pivotRibbon.onOpenMove}
              onOpenCalculatedField={pivotRibbon.onOpenCalculatedField}
              onInsertSlicer={pivotRibbon.onInsertSlicer}
              onInsertTimeline={pivotRibbon.onInsertTimeline}
              onOpenFilterConnections={pivotRibbon.onOpenFilterConnections}
              onInsertPivotChart={pivotRibbon.onInsertPivotChart}
              onToggleFieldList={pivotRibbon.onToggleFieldList}
              onToggleButtons={pivotRibbon.onToggleButtons}
              onToggleFieldHeaders={pivotRibbon.onToggleFieldHeaders}
            />
          ) : name === 'Design' && pivotRibbon ? (
            <PivotDesignRibbon
              pivot={pivotRibbon.pivot}
              theme={pageLayout?.themes?.theme}
              customTableStyles={customTableStyles}
              customPivotStyles={customPivotStyles}
              defaultTableStyle={defaultTableStyle}
              defaultPivotStyle={defaultPivotStyle}
              onUpdateLayout={pivotRibbon.onUpdateLayout}
              onOpenNewPivotStyle={onOpenNewPivotStyle}
              onModifyCustomStyle={onModifyCustomStyle}
              onModifyCustomPivotStyle={onModifyCustomPivotStyle}
              onDuplicateTableStyle={onDuplicateTableStyle}
              onDuplicatePivotStyle={onDuplicatePivotStyle}
              onDeleteCustomStyle={onDeleteCustomStyle}
              onDeleteCustomPivotStyle={onDeleteCustomPivotStyle}
              onSetDefaultTableStyle={onSetDefaultTableStyle}
              onSetDefaultPivotStyle={onSetDefaultPivotStyle}
              onFocusGrid={onFocusGrid}
            />
          ) : name === 'Chart Design' && chartRibbon ? (
            <ChartDesignRibbon
              chart={chartRibbon.chart}
              data={chartRibbon.data}
              theme={chartRibbon.theme}
              onUpdateChart={chartRibbon.onUpdateChart}
              onSwitchRowColumn={chartRibbon.onSwitchRowColumn}
              onOpenSelectData={chartRibbon.onOpenSelectData}
              onOpenChangeChartType={chartRibbon.onOpenChangeChartType}
              onOpenMoveChart={chartRibbon.onOpenMoveChart}
              onOpenFormatPane={chartRibbon.onOpenFormatPane}
            />
          ) : name === 'Format' && chartRibbon ? (
            <ChartFormatRibbon
              chart={chartRibbon.chart}
              data={chartRibbon.data}
              selectedElement={chartRibbon.selectedElement}
              onSelectElement={chartRibbon.onSelectElement}
              onUpdateChart={chartRibbon.onUpdateChart}
              onMoveResizeChart={chartRibbon.onMoveResizeChart}
              onReorderChart={chartRibbon.onReorderChart}
              onOpenFormatPane={chartRibbon.onOpenFormatPane}
              onResetToStyle={chartRibbon.onResetToStyle}
              isChartSheet={isChartSheet}
            />
          ) : name === 'Picture Format' && pictureRibbon ? (
            <PictureFormatRibbon {...pictureRibbon} />
          ) : name === 'Shape Format' && shapeRibbon ? (
            <ShapeFormatRibbon {...shapeRibbon} />
          ) : name === 'Draw' && drawRibbon ? (
            <DrawRibbon {...drawRibbon} disabled={!canObjects} />
          ) : name === 'Slicer' && slicerRibbon ? (
            <SlicerRibbon {...slicerRibbon} />
          ) : name === 'Timeline' && timelineRibbon ? (
            <TimelineRibbon {...timelineRibbon} />
          ) : name === 'Sparkline' && sparklineRibbon ? (
            <SparklineRibbon {...sparklineRibbon} />
          ) : name === 'Header & Footer' && headerFooterRibbon ? (
            <HeaderFooterRibbon {...headerFooterRibbon} />
          ) : name === 'Insert' ? (
            <>
              <fieldset>
                <legend>Tables</legend>
                <RibbonFlyout
                  label="PivotTable"
                  icon="PivotTable"
                  large
                  disabled={!canPivot}
                  items={[{ label: 'From Table/Range', icon: 'Table', select: onPivotTableClick ?? (() => {}) }]}
                />
                <button type="button" className="ribbon-command ribbon-large" disabled={isSheetProtected || isChartSheet} onClick={onTableClick}>
                  <RibbonGlyph name="Table" size={32} />Table
                </button>
              </fieldset>
              <InsertIllustrationsRibbon
                onSelectPictureFile={onInsertPictureFile ?? (() => {})}
                {...(onSelectShapeTool && { onSelectShapeTool })}
                {...(activeShapeToolId !== undefined && { activeShapeToolId })}
                {...(onFocusGrid && { onFocusGrid })}
                disabled={!canObjects}
              />
              <InsertChartsRibbon
                onRecommendedCharts={onRecommendedCharts ?? (() => {})}
                onAllCharts={onAllCharts ?? (() => {})}
                onInsertChart={onInsertChart ?? (() => {})}
                onInsertPivotChart={onInsertPivotChart ?? (() => {})}
                disabled={!canObjects}
              />
              <InsertSparklinesRibbon
                onInsertSparkline={onInsertSparkline ?? (() => {})}
                disabled={!canObjects}
              />
              <fieldset>
                <legend>Links</legend>
                <button type="button" className="ribbon-command ribbon-large" disabled={!canInsertHyperlinks} onClick={onInsertHyperlink}>
                  <RibbonGlyph name="Link" size={30} />Link
                </button>
              </fieldset>
              <fieldset>
                <legend>Text</legend>
                <button
                  type="button"
                  className="ribbon-command ribbon-large"
                  aria-label="Text Box"
                  aria-pressed={activeShapeToolId === 'textBox'}
                  disabled={!canObjects}
                  onClick={() => {
                    const item = findShapeGalleryItem('textBox');
                    if (item) onSelectShapeTool?.(item);
                  }}
                >
                  <svg className="ribbon-glyph" width={30} height={30} viewBox="0 0 24 24" aria-hidden="true">
                    <rect x="4" y="4" width="16" height="16" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.2" />
                    <rect x="2.5" y="2.5" width="3.2" height="3.2" fill="#2f85f5" />
                    <rect x="18.3" y="2.5" width="3.2" height="3.2" fill="#2f85f5" />
                    <rect x="2.5" y="18.3" width="3.2" height="3.2" fill="#2f85f5" />
                    <rect x="18.3" y="18.3" width="3.2" height="3.2" fill="#2f85f5" />
                    <text x="12" y="16" textAnchor="middle" fontSize="11.5" fontWeight="600" fill="#f0f0f0" fontFamily="Segoe UI, sans-serif">A</text>
                  </svg>
                  Text<br />Box
                </button>
              </fieldset>
            </>
          ) : name === 'View' ? <>
            <fieldset className="workbook-views-ribbon" disabled={isChartSheet}>
              <legend>Workbook Views</legend>
              <button
                type="button"
                className="ribbon-command ribbon-large workbook-view-button"
                aria-pressed={view.workbookView === 'normal'}
                onClick={() => { onView({ workbookView: 'normal' }); onFocusGrid?.(); }}
              >
                <RibbonGlyph name="Normal" size={30} />
                <span>Normal</span>
              </button>
              <button
                type="button"
                className="ribbon-command ribbon-large workbook-view-button"
                aria-pressed={view.workbookView === 'pageBreakPreview'}
                onClick={() => { onView({ workbookView: 'pageBreakPreview' }); onFocusGrid?.(); }}
              >
                <RibbonGlyph name="Page Break Preview" size={30} />
                <span>Page Break<br />Preview</span>
              </button>
              <button
                type="button"
                className="ribbon-command ribbon-large workbook-view-button"
                aria-pressed={view.workbookView === 'pageLayout'}
                onClick={() => { onView({ workbookView: 'pageLayout' }); onFocusGrid?.(); }}
              >
                <RibbonGlyph name="Page Layout" size={30} />
                <span>Page<br />Layout</span>
              </button>
            </fieldset>
            <fieldset>
              <legend>Show</legend><div className="ribbon-stack view-checks">
              <label><input type="checkbox" checked={view.formulaBar}
                onChange={event => onView({ formulaBar: event.currentTarget.checked })} /> Formula Bar</label>
              <label><input type="checkbox" checked={view.gridlines} disabled={isChartSheet}
                onChange={event => onView({ gridlines: event.currentTarget.checked })} /> Gridlines</label>
              <label><input type="checkbox" checked={view.headings} disabled={isChartSheet}
                onChange={event => onView({ headings: event.currentTarget.checked })} /> Headings</label>
              <label><input type="checkbox" checked={view.showFormulas} disabled={isChartSheet}
                onChange={event => onView({ showFormulas: event.currentTarget.checked })} /> Show Formulas</label>
              </div>
            </fieldset>
            <fieldset>
              <legend>Zoom</legend>
              <button type="button" className="ribbon-command ribbon-large" onClick={onZoomDialog}><RibbonGlyph name="Zoom" size={30} />Zoom...</button>
              <button type="button" className="ribbon-command ribbon-large" onClick={() => onView({ zoom: 100 })}><RibbonGlyph name="100%" size={30} />100%</button>
              <button type="button" className="ribbon-command ribbon-large" disabled={isChartSheet} onClick={onZoomToSelection}><RibbonGlyph name="Zoom to Selection" size={30} />Zoom to Selection</button>
            </fieldset>
            <fieldset disabled={isChartSheet}>
              <legend>Window</legend>
              <RibbonFlyout label="Freeze Panes" captionLines={['Freeze', 'Panes']} icon="Freeze Panes" large items={[
                frozen ? { label: 'Unfreeze Panes', icon: 'Freeze Panes', select: () => onFreeze('none') } :
                  { label: 'Freeze Panes', icon: 'Freeze Panes', select: () => onFreeze('panes') },
                { label: 'Freeze Top Row', icon: 'Freeze Panes', select: () => onFreeze('topRow') },
                { label: 'Freeze First Column', icon: 'Freeze Panes', select: () => onFreeze('firstColumn') },
              ]} />
            </fieldset>
          </> : name === 'Home' ? <>
            <fieldset className="clipboard-ribbon">
              <legend>Clipboard</legend>
              <div className="ribbon-stack">
                <button type="button" className="ribbon-command ribbon-large" disabled={!canPaste || isChartSheet} onClick={() => onEdit({ kind: 'paste', mode: 'all' })}>
                  <RibbonGlyph name="paste" size={28} />Paste
                </button>
                <PasteGalleryMenu hasRichClipboard={hasRichClipboard} isExternalClipboard={isExternalClipboard} canPaste={canPaste && !isChartSheet} onEdit={onEdit} onPasteSpecial={onPasteSpecial} />
              </div>
              <div className="ribbon-stack">
                <button type="button" className="ribbon-command" disabled={isChartSheet} onClick={() => onEdit({ kind: 'cut' })}><RibbonGlyph name="cut" />Cut</button>
                <button type="button" className="ribbon-command" disabled={isChartSheet && !chartRibbon} onClick={() => onEdit({ kind: 'copy' })}><RibbonGlyph name="copy" />Copy</button>
                <div className="ribbon-split">
                  <button type="button" className="ribbon-command" title="Double-click to keep painting" aria-pressed={painter !== undefined}
                    disabled={!canFormatCells}
                    onClick={event => onPainter(event.detail > 1)}><RibbonGlyph name="painter" />Format Painter</button>
                  <button type="button" aria-label="Lock Format Painter" title="Lock Format Painter" aria-pressed={painter === 'locked'}
                    disabled={!canFormatCells}
                    onClick={() => onPainter(true)}><RibbonGlyph name="lock" size={12} /></button>
                </div>
              </div>
            </fieldset>
            <FontRibbon style={style} mixed={fontMixed} defaultFontFamily={defaultFontFamily} defaultFontSize={defaultFontSize} onApply={onAppearance} onStepFontSize={onStepFontSize} onInvalid={onAppearanceError} borders={borderRibbonNode}
              onDialog={onFontDialog} disabled={!canFormatCells} />
            <AlignmentRibbon style={style} merged={merged} onAlign={onAlign} onMerge={onMerge} onDialog={onAlignmentDialog} disabled={!canFormatCells} />
            <NumberRibbon cell={cell} getCell={getCell} style={style} onFormat={onNumberFormat} onDialog={() => onStructure('format-cells')} disabled={!canFormatCells} />
            {conditionalFormatting && (
              <ConditionalFormattingRibbon {...conditionalFormatting} disabled={!canFormatCells}>
                <HomeStylesControls
                  theme={pageLayout?.themes?.theme}
                  customTableStyles={customTableStyles}
                  customCellStyles={customCellStyles}
                  defaultTableStyle={defaultTableStyle}
                  disabled={!canFormatCells}
                  onFormatAsTable={onFormatAsTable}
                  onApplyAndClearStyle={onApplyAndClearStyle}
                  onOpenNewTableStyle={onOpenNewTableStyle}
                  onOpenNewPivotStyle={onOpenNewPivotStyle}
                  onOpenNewCellStyle={onOpenNewCellStyle}
                  onModifyCustomStyle={onModifyCustomStyle}
                  onDuplicateTableStyle={onDuplicateTableStyle}
                  onDeleteCustomStyle={onDeleteCustomStyle}
                  onSetDefaultTableStyle={onSetDefaultTableStyle}
                  onApplyCellStyle={onApplyCellStyle}
                  onModifyCellStyle={onModifyCellStyle}
                  onDuplicateCellStyle={onDuplicateCellStyle}
                  onDeleteCustomCellStyle={onDeleteCustomCellStyle}
                  onFocusGrid={onFocusGrid}
                />
              </ConditionalFormattingRibbon>
            )}
            <StructureRibbon
              onAction={onStructure}
              disabledActions={disabledStructureActions}
              sheetProtected={isSheetProtected}
              workbookProtected={Boolean(protection?.workbookProtected)}
              onProtectSheet={() => protection?.onProtectSheet()}
              selectionLocked={selectionLocked ?? true}
              onToggleLockCell={onToggleLockCell}
              {...(activeTabColor !== undefined && { tabColor: activeTabColor })}
              onTabColor={onTabColor}
              onOpenTabColorPicker={onOpenTabColorPicker}
              hasHiddenSheets={hasHiddenSheets ?? false}
            />
            <fieldset disabled={isChartSheet}>
              <legend>Editing</legend><div className="ribbon-stack">
              <AutoSum onEdit={onEdit} />
              <RibbonFlyout label="Fill" caption="Fill" icon="Fill" items={[
                { label: 'Down', icon: 'Down', select: () => onEdit({ kind: 'fill', direction: 'down' }) },
                { label: 'Right', icon: 'Right', select: () => onEdit({ kind: 'fill', direction: 'right' }) },
                { label: 'Up', icon: 'Up', select: () => onEdit({ kind: 'fill', direction: 'up' }) },
                { label: 'Left', icon: 'Left', select: () => onEdit({ kind: 'fill', direction: 'left' }) },
                { label: 'Series...', divider: true, select: () => onFillSeries?.() },
                { label: 'Justify', select: () => onFillJustify?.() },
                { label: 'Flash Fill', icon: 'Flash Fill', select: () => onFlashFill?.() },
              ]} />
              <EditMenu label="Clear" onEdit={onEdit} choices={[
                ['Clear All', { kind: 'clear', mode: 'all' }], ['Clear Formats', { kind: 'clear', mode: 'formats' }],
                ['Clear Contents', { kind: 'clear', mode: 'contents' }], ['Clear Comments', { kind: 'clear', mode: 'comments' }],
                ['Clear Hyperlinks', { kind: 'clear', mode: 'hyperlinks' }],
              ]} />
              </div>
              <SortFilterHomeMenu filter={filter} onSort={onSort} onToggleFilter={onToggleFilter}
                onClearFilter={onClearFilter} onReapplyFilter={onReapplyFilter}
                sortDisabled={!canSort} filterToggleDisabled={isSheetProtected} filterUseDisabled={!canAutoFilter} />
              <RibbonFlyout label="Find & Select" captionLines={['Find &', 'Select']} icon="Find & Select" large items={[
                { label: 'Find...', icon: 'Find...', select: onFind },
                { label: 'Replace...', icon: 'Replace...', select: onReplace },
                { label: 'Go To...', iconNode: <GoToMenuItemIcon />, select: () => onGoTo?.() },
                { label: 'Go To Special...', select: () => onGoToSpecial?.() },
                { label: 'Formulas', divider: true, select: () => onQuickSelectSpecial?.('formulas') },
                { label: 'Comments', select: () => onQuickSelectSpecial?.('comments') },
                { label: 'Conditional Formatting', select: () => onQuickSelectSpecial?.('conditionalFormats') },
                { label: 'Constants', select: () => onQuickSelectSpecial?.('constants') },
                { label: 'Data Validation', select: () => onQuickSelectSpecial?.('dataValidation') },
                { label: 'Select Objects', divider: true, iconNode: <SelectObjectsMenuItemIcon />, checked: Boolean(selectObjectsMode), disabled: !canObjects, select: () => onToggleSelectObjects?.() },
                { label: 'Selection Pane...', iconNode: <SelectionPaneMenuItemIcon />, checked: Boolean(selectionPaneOpen), select: () => onToggleSelectionPane?.() },
              ]} />
            </fieldset>
          </> : name === 'Page Layout' && pageLayout ? <>
            <PageLayoutRibbon {...pageLayout} isChartSheet={isChartSheet} />
          </> : name === 'Formulas' ? <>
            <fieldset disabled={isChartSheet}>
              <legend>Function Library</legend>
              <button type="button" className="ribbon-command ribbon-large" onClick={() => onOpenInsertFunctionDialog('Most Recently Used')}>
                <RibbonGlyph name="Insert Function" size={30} />
                Insert<br />Function
              </button>
              <AutoSum onEdit={onEdit} />
              <RibbonFlyout
                label="Recently Used"
                captionLines={['Recently', 'Used']}
                icon="Recently Used"
                large
                items={[
                  ...recentFunctions.map(fn => ({ label: fn, select: () => onInsertFunction(fn) })),
                  { label: 'Insert Function...', icon: 'Insert Function', divider: true, select: () => onOpenInsertFunctionDialog('Most Recently Used') },
                ]}
              />
              {topLibraryCategories.map(category => (
                <RibbonFlyout
                  key={category}
                  label={category}
                  {...(category === 'Date & Time' ? { captionLines: ['Date &', 'Time'] as const } :
                    category === 'Lookup & Reference' ? { captionLines: ['Lookup &', 'Reference'] as const } :
                    category === 'Math & Trig' ? { captionLines: ['Math &', 'Trig'] as const } :
                    { caption: category })}
                  icon={category === 'Text' ? 'function:Text' : category}
                  large
                  items={[
                    ...functionsByCategory[category].map(fn => ({ label: fn, select: () => onInsertFunction(fn) })),
                    { label: 'Insert Function...', icon: 'Insert Function', divider: true, select: () => onOpenInsertFunctionDialog(category) },
                  ]}
                />
              ))}
              <RibbonFlyout
                label="More Functions"
                captionLines={['More', 'Functions']}
                icon="More Functions"
                large
                items={moreLibraryCategories.map((category: FunctionLibraryCategory) => ({
                  label: category,
                  icon: category,
                  children: [
                    ...functionsByCategory[category].map(fn => ({ label: fn, select: () => onInsertFunction(fn) })),
                    { label: 'Insert Function...', icon: 'Insert Function', divider: true, select: () => onOpenInsertFunctionDialog(category) },
                  ],
                }))}
              />
            </fieldset>
            <fieldset>
              <legend>Defined Names</legend>
              <button type="button" className="ribbon-command ribbon-large" onClick={onNameManagerClick}>
                <RibbonGlyph name="Name Manager" size={32} />Name<br />Manager
              </button>
              <div className="ribbon-stack">
                <RibbonFlyout
                  label="Define Name"
                  icon="Define Name"
                  disabled={isChartSheet}
                  items={[
                    { label: 'Define Name...', icon: 'Define Name', select: onDefineNameClick ?? (() => {}) },
                    { label: 'Apply Names...', disabled: sortedDefinedNames.length === 0, select: onApplyNamesClick ?? (() => {}) },
                  ]}
                />
                <RibbonFlyout
                  label="Use in Formula"
                  icon="Use in Formula"
                  disabled={isChartSheet || sortedDefinedNames.length === 0}
                  preserveFocus
                  items={[
                    ...sortedDefinedNames.map(entry => ({
                      label: entry.name,
                      select: () => onUseInFormula?.(entry.name),
                    })),
                    { label: 'Paste Names...', divider: true, select: onPasteNamesClick ?? (() => {}) },
                  ]}
                />
                <button
                  type="button"
                  className="ribbon-command"
                  disabled={isChartSheet}
                  title="Create from Selection (Ctrl+Shift+F3)"
                  onClick={onCreateFromSelectionClick}
                >
                  <RibbonGlyph name="Create from Selection" />Create from Selection
                </button>
              </div>
            </fieldset>
            <fieldset disabled={isChartSheet}>
              <legend>Formula Auditing</legend>
              <div className="ribbon-stack formula-auditing-stack">
                <button type="button" className="ribbon-command" onClick={auditing?.onTracePrecedents}>
                  <RibbonGlyph name="Trace Precedents" />Trace Precedents
                </button>
                <button type="button" className="ribbon-command" onClick={auditing?.onTraceDependents}>
                  <RibbonGlyph name="Trace Dependents" />Trace Dependents
                </button>
                <div className="ribbon-split">
                  <button
                    type="button"
                    className="ribbon-command"
                    onClick={() => auditing?.onRemoveArrows('all')}
                  >
                    <RibbonGlyph name="Remove Arrows" />Remove Arrows
                  </button>
                  <RibbonFlyout
                    label="Remove Arrows options"
                    caption=""
                    preserveFocus
                    items={[
                      { label: 'Remove Arrows', icon: 'Remove Arrows', select: () => { auditing?.onRemoveArrows('all'); onFocusGrid?.(); } },
                      { label: 'Remove Precedent Arrows', icon: 'Remove Precedent Arrows', divider: true, disabled: !auditing?.hasArrows, select: () => { auditing?.onRemoveArrows('precedents'); onFocusGrid?.(); } },
                      { label: 'Remove Dependent Arrows', icon: 'Remove Dependent Arrows', disabled: !auditing?.hasArrows, select: () => { auditing?.onRemoveArrows('dependents'); onFocusGrid?.(); } },
                    ]}
                  />
                </div>
              </div>
              <div className="ribbon-stack formula-auditing-stack">
                <button
                  type="button"
                  className="ribbon-command"
                  aria-pressed={view.showFormulas}
                  onClick={() => onView({ showFormulas: !view.showFormulas })}
                >
                  <RibbonGlyph name="Show Formulas" />Show Formulas
                </button>
                <div className="ribbon-split">
                  <button
                    type="button"
                    className="ribbon-command"
                    onClick={auditing?.onErrorChecking}
                  >
                    <RibbonGlyph name="Error Checking" />Error Checking
                  </button>
                  <RibbonFlyout
                    label="Error Checking options"
                    caption=""
                    items={[
                      { label: 'Error Checking...', icon: 'Error Checking', select: () => auditing?.onErrorChecking() },
                      { label: 'Trace Error', icon: 'Trace Error', select: () => { auditing?.onTraceError(); onFocusGrid?.(); } },
                      {
                        label: 'Circular References',
                        icon: 'Circular References',
                        disabled: !auditing?.circularReferences.length,
                        children: (auditing?.circularReferences ?? []).map(entry => ({
                          label: entry.address,
                          select: () => { auditing?.onJumpCircular(entry); onFocusGrid?.(); },
                        })),
                      },
                    ]}
                  />
                </div>
                <button type="button" className="ribbon-command" onClick={auditing?.onEvaluateFormula}>
                  <RibbonGlyph name="Evaluate Formula" />Evaluate Formula
                </button>
              </div>
              <button
                type="button"
                className="ribbon-command ribbon-large"
                aria-pressed={auditing?.watchWindowOpen ?? false}
                onClick={auditing?.onToggleWatchWindow}
              >
                <RibbonGlyph name="Watch Window" size={30} />
                Watch<br />Window
              </button>
            </fieldset>
            <fieldset>
              <legend>Calculation</legend>
              <RibbonFlyout label="Calculation Options" captionLines={['Calculation', 'Options']} icon="Calculation Options" large items={(['automatic', 'automaticNoTable', 'manual'] as const).map(mode => ({
                label: mode === 'manual' ? 'Manual' : mode === 'automaticNoTable' ? 'Automatic Except for Data Tables' : 'Automatic',
                checked: calculationMode === mode,
                select: () => onCalculationMode(mode),
              }))} />
              <div className="ribbon-stack">
                <button type="button" className="ribbon-command" onClick={() => onCalculate('workbook')}><RibbonGlyph name="Calculate Now" />Calculate Now</button>
                <button type="button" className="ribbon-command" disabled={isChartSheet} onClick={() => onCalculate('sheet')}><RibbonGlyph name="Calculate Sheet" />Calculate Sheet</button>
              </div>
            </fieldset>
            <fieldset disabled={isChartSheet}>
              <legend>Python</legend>
              <button type="button" className="ribbon-command ribbon-large" aria-label="Show or hide Python workspace"
                aria-pressed={pythonOpen} onClick={onPython}><RibbonGlyph name="Python" size={32} />Python</button>
            </fieldset>
          </> : name === 'Data' ? <>
            <DataSortFilterRibbon filter={filter} onSort={onSort} onToggleFilter={onToggleFilter}
              onClearFilter={onClearFilter} onReapplyFilter={onReapplyFilter}
              sortDisabled={!canSort} filterToggleDisabled={isSheetProtected || isChartSheet} filterUseDisabled={!canAutoFilter} />
            <fieldset disabled={isSheetProtected || isChartSheet}>
              <legend>Data Tools</legend>
              <button type="button" className="ribbon-command ribbon-large" onClick={onTextToColumns}>
                <RibbonGlyph name="Text to Columns" size={32} />Text to<br />Columns
              </button>
              <button type="button" className="ribbon-command ribbon-large" title="Flash Fill (Ctrl+E)" onClick={onFlashFill}>
                <RibbonGlyph name="Flash Fill" size={32} />Flash<br />Fill
              </button>
              <button type="button" className="ribbon-command ribbon-large" onClick={onRemoveDuplicates}>
                <RibbonGlyph name="Remove Duplicates" size={32} />Remove<br />Duplicates
              </button>
              <RibbonLargeSplitButton
                primaryLabel="Data Validation"
                icon="Data Validation"
                iconSize={28}
                onPrimaryClick={() => dataValidation?.onOpenDialog()}
                menuLabel="Data Validation options"
                captionLines={['Data', 'Validation']}
                items={[
                  { label: 'Data Validation...', icon: 'Data Validation', select: () => dataValidation?.onOpenDialog() },
                  { label: 'Circle Invalid Data', icon: 'Circle Invalid Data', select: () => dataValidation?.onCircleInvalid() },
                  { label: 'Clear Validation Circles', icon: 'Clear Validation Circles', select: () => dataValidation?.onClearCircles() },
                ]}
              />
            </fieldset>
            <RibbonGroup title="Forecast" disabled={isChartSheet}>
              <RibbonLargeMenuButton
                label="What-If Analysis"
                icon="What-If Analysis"
                iconSize={28}
                captionLines={['What-If', 'Analysis']}
                items={[
                  { label: 'Scenario Manager...', icon: 'Scenario Manager', select: () => onScenarioManager?.() },
                  { label: 'Goal Seek...', icon: 'Goal Seek', disabled: isSheetProtected, select: () => onGoalSeek?.() },
                  { label: 'Data Table...', icon: 'Data Table', disabled: isSheetProtected, select: () => onDataTable?.() },
                ]}
              />
              <button
                type="button"
                className="ribbon-command ribbon-large"
                title="Create Forecast Worksheet"
                disabled={isChartSheet}
                onClick={onForecastSheet}
              >
                <RibbonGlyph name="Forecast Sheet" size={28} />Forecast<br />Sheet
              </button>
            </RibbonGroup>
            {outline && <OutlineRibbon {...outline} onFocusGrid={onFocusGrid} disabled={isSheetProtected || isChartSheet} />}
          </> : name === 'Review' ? <>
            {comments && <ReviewCommentsRibbon {...comments} disabled={isChartSheet} />}
            {protection && <ReviewProtectRibbon {...protection} allowEditRangesDisabled={isChartSheet} />}
            {reviewInk && <ReviewInkRibbon {...reviewInk} disabled={isChartSheet} />}
          </> : null}
          </div>
        );
      })}
    </div>
  );
});
