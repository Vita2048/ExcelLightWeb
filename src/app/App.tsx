import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type ClipboardEvent, type FormEvent, type KeyboardEvent, type MouseEvent, type PointerEvent as ReactPointerEvent } from 'react';
import { createPortal } from 'react-dom';
import type { EditRange, PasteSpecialOptions } from '../application/editing-commands';
import { applyNumberFormat, type NumberFormatChange } from '../application/number-format-command';
import { changeAlignment, mergeState, proposeMerge, type AlignmentAction, type AlignmentPatch, type MergeMode } from '../application/alignment-commands';
import type { BorderDraft } from '../core/formats/borders';
import { MergeConfirmation } from '../features/formatting/MergeConfirmation';
import { applyBorderPreset, applyBorderStroke, inspectBorders, mergeAt, type BorderEditorState } from '../application/border-commands';
import { borderModes, borderPen, cellBorders, setBorder, withBorders, type BorderAction, type BorderMode, type BorderPreset, type BorderStyle } from '../core/formats/borders';
import type { DrawGesture } from '../grid/border-geometry';
import {
  addConditionalFormatRule,
  clearConditionalFormatRules,
  parseAppliesToRanges,
  replaceWorkbookConditionalFormatRules,
  type ConditionalFormatRuleInput,
} from '../application/conditional-format-commands';
import { normalizeDxfStyle, type ConditionalFormatRule } from '../core/conditional-format';
import {
  CUSTOM_FORMAT_PRESET_ID,
  computeQuickThresholdDefaults,
  type QuickConditionalFormatKind,
} from '../features/formatting/conditional-format-presets';
import { type ConditionalFormattingRibbonProps } from '../features/formatting/ConditionalFormattingRibbon';
import { EditRuleDialog, type EditRuleInitialPreset } from '../features/formatting/EditRuleDialog';
import { ManageRulesDialog } from '../features/formatting/ManageRulesDialog';
import {
  createInitialQuickDraft,
  QuickConditionalFormatDialog,
  type QuickConditionalFormatDraft,
} from '../features/formatting/QuickConditionalFormatDialog';
import { FormatCellsDialog, type FormatTab } from '../features/formatting/FormatCellsDialog';
import { activeFormatBrush, captureFormatBrush, formatStyles, paintStyles, type FormatBrush } from '../application/style-commands';
import { stepFontSizeValue, underlinePatch, updateAppearance, type AppearancePatch } from '../core/formats/appearance';
import { changeDimensions, changeSheet, editAxis, setDefaultColumnWidth, setSheetTabColor, unhideSheets } from '../application/structure-commands';
import { ColorPickerDialog } from '../features/formatting/ColorControl';
import type { FilterComparisonOp, FilterCondition } from '../core/workbook';
import {
  clearSortState, columnColors, columnValues, currentRegion, extractCustomListFromRange, filterRange, filteredRows, flashFill, headerLabel,
  inspectTextToColumnsDestination, localeTextOrder, looksLikeHeader, parseTextToColumnsDestination, rangeLabel,
  recordSummary, removeDuplicates, resolveTextToColumnsSource, setFilter, sortData, sortDataMulti, sortKeyFor,
  textToColumns, type FilterValue, type TextToColumnsDestination, type TextToColumnsSource,
} from '../application/data-commands';
import type { TextToColumnsOptions } from '../core/text-to-columns';
import {
  emptySearchHistory, findMatches, matchLabel, rememberSearch, replaceMatches, searchResultRows,
  type SearchHistory, type SearchLook, type SearchMatch, type SearchOptions,
} from '../application/search-commands';
import { freezeFromCaret, setFreeze } from '../application/view-commands';
import { FindReplaceDialog, type SearchOutcome } from '../features/search/FindReplaceDialog';
import { ZoomDialog } from '../features/view/ZoomDialog';
import { columnIndex, columnLetters, parseFormula, quoteSheet } from '../core/formula-references';
import type { RowMask } from '../core/row-mask';
import {
  CustomAutoFilterDialog, FilterDropdown, Top10AutoFilterDialog, type FilterColorOptions,
} from '../features/data/FilterDropdown';
import {
  RemoveDuplicatesDialog, RemoveDuplicatesResultDialog, RemoveDuplicatesWarningDialog,
} from '../features/data/RemoveDuplicatesDialog';
import { TextToColumnsDialog } from '../features/data/TextToColumnsDialog';
import { DataTableDialog } from '../features/data/DataTableDialog';
import { GoalSeekDialog } from '../features/data/GoalSeekDialog';
import { GoalSeekStatusDialog } from '../features/data/GoalSeekStatusDialog';
import { ScenarioManagerDialog } from '../features/data/ScenarioManagerDialog';
import { ScenarioEditDialog, ScenarioValuesDialog } from '../features/data/ScenarioEditDialogs';
import {
  MergeScenariosDialog, ScenarioSummaryDialog, type MergeSourceBook,
} from '../features/data/ScenarioSummaryDialog';
import { ForecastSheetDialog } from '../features/data/ForecastSheetDialog';
import { createForecastSheet } from '../application/forecast-commands';
import {
  detectForecastSelection, planForecastSheet,
  type ForecastAggregationCode, type ForecastChartKind, type ForecastMissingFill,
  type ForecastSheetOptions, type ForecastSheetPlan,
} from '../calculation/forecast-sheet';
import { parseDateText } from '../calculation/formula-dates';
import { excelDateParts } from '../core/date-serial-probe';
import {
  addScenario, applyGoalSeek, createDataTable, createScenarioSummary, deleteScenario, editScenario,
  inferScenarioResultCells, mergeScenarios, showScenario, validateGoalSeekInputs,
} from '../application/what-if-commands';
import {
  expandChangingCells, formatChangingCellsRef, parseChangingCellsRef, parseResultCellsRef, parseUnboundedRangeRef,
  type ScenarioCellValue, type SheetScenario,
} from '../core/what-if';
import { createGoalSeekSession, stepGoalSeek, type GoalSeekSession } from '../calculation/goal-seek';
import { PageSetupDialog } from '../features/page-layout/PageSetupDialog';
import {
  PageLayoutView,
  type HeaderFooterEditState,
  type HeaderFooterInsertRequest,
  type PageLayoutViewHandle,
} from '../features/page-layout/PageLayoutView';
import type { HeaderFooterRibbonProps } from '../features/page-layout/HeaderFooterRibbon';
import type { PageLayoutRibbonProps, PageSetupDialogTab } from '../features/page-layout/PageLayoutRibbon';
import {
  computeSheetPagination,
  resolvePageSetup,
  type HeaderFooterSection,
  type PageHeaderFooter,
  type SheetPageSetup,
} from '../core/page-setup';
import {
  clearPrintArea, insertPageBreak, movePageBreak, parseRepeatColumns, parseRepeatRows, removePageBreak, resetAllPageBreaks,
  setPageMargins, setPageOrientation, setPageScaleMode, setPageSetup,
  setPageSheetOptions, setPaperSize, setPrintArea,
} from '../application/page-setup-commands';
import { computeDraggedPrintArea, type PageBreakHandle } from '../grid/page-break-preview';
import { RibbonGlyph } from '../features/shell/RibbonFlyout';
import { GroupAxisDialog, OutlineSettingsDialog, SubtotalDialog } from '../features/data/OutlineDialogs';
import { CustomListsDialog } from '../features/data/CustomListsDialog';
import {
  SortDialog, SortOptionsDialog, SortWarningDialog, SubtotalSortWarningDialog,
  type SortDraft, type SortExtent,
} from '../features/data/SortDialog';
import { effectiveOutlineSettings, type OutlineGroup } from '../core/outline';
import {
  applySubtotals, autoOutline, clearOutline, collapseOutlineToLevel, detectSubtotalRange, groupAxis,
  inspectSubtotalsInRange, removeSubtotals, removeSubtotalsAndSort, setOutlineSettings,
  showHideDetailAtSelection, sortCollapsedSubtotalGroups, toggleOutlineGroup, ungroupAxis,
  type SubtotalRequest,
} from '../application/outline-commands';
import { unlockedRangesForSheet, type WorkbookSnapshot } from '../application/workbook-protocol';
import { loadNativePackage, saveNativePackage } from '../persistence/native';
import {
  defaultRecentWorkbooksLimit, defaultWorkspacePreferences, LocalWorkspaceError, LocalWorkspaceStore, WorkspaceConflictError, WorkspaceLease,
  type LocalWorkspacePreferences, type LocalWorkspaceRecord, type RecoveryRecord, type WorkspaceFileHandle,
} from '../persistence/local';
import { downloadCsvFile, downloadNativePackage, downloadXlsxFile, fileVersion, hasCsvSavePicker, hasNativeSavePicker, hasXlsxSavePicker,
  pickCsvSaveFile, pickNativeOpenFile, pickNativeSaveFile, pickXlsxSaveFile, sameFileEntry, writeNativeFile,
  type OpenedNativeFile } from '../persistence/local';
import { importXlsx, inspectXlsxExport, writeXlsx, type ExchangeIssue } from '../persistence/xlsx';
import {
  buildWorkbookFromCsv, csvLimits, serializeSheetToCsv,
  type CsvExportOptions, type CsvImportOptions,
} from '../persistence/csv';
import { CsvExportDialog } from '../features/files/CsvExportDialog';
import { CsvImportDialog } from '../features/files/CsvImportDialog';
import { FileBackstage, type FileAction } from '../features/files/FileBackstage';
import { FileMessageDialog, OptionsDialog, RecoveryDialog, RemoveWorkspaceDialog, SaveAsDialog, UnsavedChangesDialog,
  XlsxReportDialog, type OptionsApplyPayload, type OptionsCategory, type ReplacementChoice, type ReportChoice, type SheetDisplayOptionDraft } from '../features/files/FileDialogs';
import {
  applyNames, applyTableStyleAndClearFormatting, changeTableDesign, createCustomTableStyle, createNamesFromSelection, createTable, defineName, deleteCustomTableStyle, deleteNames, deleteTableSelection, setDefaultTableStyle,
  nextTableName, parseNameExtent, pasteNameList, refersTo, renameTable, resizeTable, selectionHasHeaders,
  setTotalFunction, type ApplyNamesOptions,
} from '../application/table-commands';
import {
  changePivotSource, clearPivotTable, createPivotTableWithSheet, deleteCustomPivotStyle, deletePivotSelection, drillDownPivotCell,
  expandCollapsePivotField, findPivotAt, materializePivotDocument, movePivotTableWithSheet, parsePivotRangeReference, parsePivotTargetCell,
  refreshAllPivotTables, refreshPivotTable, renamePivotTable, saveCustomPivotStyle, setDefaultPivotStyle, togglePivotCollapse, updatePivotLayout,
} from '../application/pivot-commands';
import { clonePivotStyleToCustom, type CustomPivotStyle, type CustomPivotStyleId, type PivotStyleId } from '../core/pivot-style';
import { NewPivotStyleDialog } from '../features/pivot/NewPivotStyleDialog';
import { resolveGoToSpecial, type GoToSpecialKind, type GoToSpecialOptions } from '../application/go-to-special';
import { GoToDialog, type GoToTargetItem } from '../features/search/GoToDialog';
import { GoToSpecialDialog } from '../features/search/GoToSpecialDialog';
import { computePivotOverlays, extractPivotRecords, resolveActivePivotField, resolvePivotCellSortContext, type PivotCellSortContext } from '../calculation/pivot-engine';
import { CreatePivotTableDialog, type PivotPlacement } from '../features/pivot/CreatePivotTableDialog';
import { FieldSettingsDialog, type FieldSettingsRequest } from '../features/pivot/FieldSettingsDialog';
import { CalculatedFieldDialog, ChangePivotSourceDialog, MovePivotTableDialog, PivotAxisFilterDialog, PivotGroupDialog, PivotOptionsDialog, SortByValueDialog } from '../features/pivot/PivotDialogs';
import { InsertSlicersDialog, ReportConnectionsDialog, SlicerSettingsDialog } from '../features/pivot/SlicerDialogs';
import { NewSlicerStyleDialog } from '../features/pivot/NewSlicerStyleDialog';
import {
  FilterConnectionsDialog,
  InsertTimelinesDialog,
  TimelineReportConnectionsDialog,
} from '../features/pivot/TimelineDialogs';
import {
  FormatFilterObjectPane,
  type FormatFilterObjectSection,
} from '../features/pivot/FormatFilterObjectPane';
import { NewTimelineStyleDialog } from '../features/pivot/NewTimelineStyleDialog';
import {
  deleteCustomTimelineStyle,
  deleteTimeline,
  insertTimelines,
  reorderTimeline,
  saveCustomTimelineStyle,
  setDefaultTimelineStyle,
  setPivotFilterConnections,
  setTimelineRange,
  updateTimeline,
} from '../application/timeline-commands';
import {
  resolveTimelineStyle,
  type CustomTimelineStyle,
  type CustomTimelineStyleId,
  type TimelineAnchor,
  type TimelineStyleId,
} from '../core/timeline';
import { detectPivotDateFields } from '../calculation/pivot-engine';
import {
  deleteCustomSlicerStyle,
  deleteSlicer,
  insertSlicers,
  reorderSlicer,
  saveCustomSlicerStyle,
  setDefaultSlicerStyle,
  setSlicerSelection,
  updateSlicer,
} from '../application/slicer-commands';
import { resolveSlicerStyle, type CustomSlicerStyle, type CustomSlicerStyleId, type SlicerStyleId } from '../core/slicer';
import { PivotFilterDropdown } from '../features/pivot/PivotFilterDropdown';
import { PivotContextMenu } from '../features/pivot/PivotContextMenu';
import { PivotTableFieldsPane } from '../features/pivot/PivotTableFieldsPane';
import type { PivotAxisField, PivotTableDocument, PivotValueField } from '../core/pivot';
import {
  setWorkbookTheme,
  setWorkbookThemeColors,
  setWorkbookThemeEffects,
  setWorkbookThemeFonts,
} from '../application/theme-commands';
import type { ThemesRibbonGroupProps } from '../features/page-layout/ThemesRibbonGroup';
import type { ChartDocument, ChartPlacement, ChartType } from '../core/chart';
import { extentContainsPoint, findSparklineAt, type SparklineEmptyCellMode, type SparklineGroup, type SparklineType } from '../core/sparkline';
import {
  clearSparklines,
  createSparklineGroup,
  editSingleSparklineData,
  editSparklineGroupData,
  groupSparklines,
  pairSparklineDataAndLocations,
  ungroupSparklines,
  updateSparklineGroup,
  type SparklineGroupPatch,
} from '../application/sparkline-commands';
import { CreateSparklinesDialog } from '../features/sparklines/CreateSparklinesDialog';
import {
  clearDataValidation,
  commitValidatedCellEdit,
  setDataValidation,
  updateDataValidationRule,
  type DataValidationRuleInput,
} from '../application/data-validation-commands';
import {
  findCommentAt,
  hasCommentInExtents,
  nextCommentInSheet,
} from '../core/comment';
import {
  deleteComments,
  moveResizeComment,
  resolveCommentAnchor,
  setAllCommentsVisibility,
  setCellComment,
  setCommentVisibility,
  type CommentGeometry,
} from '../application/comment-commands';
import type { EditingCommentState } from '../features/comments/CommentOverlay';
import { presentFormula } from '../features/formulas/formula-presentation';
import type { ReviewCommentsRibbonProps } from '../features/comments/ReviewCommentsRibbon';
import type { ReviewProtectRibbonProps } from '../features/protection/ReviewProtectRibbon';
import { AllowEditRangesDialog, formatProtectedRangeSqref, type AllowEditRangeOp } from '../features/protection/AllowEditRangesDialog';
import { ProtectSheetDialog } from '../features/protection/ProtectSheetDialog';
import { ProtectWorkbookDialog } from '../features/protection/ProtectWorkbookDialog';
import { UnlockRangePasswordDialog } from '../features/protection/UnlockRangePasswordDialog';
import {
  addProtectedRange,
  deleteProtectedRange,
  protectSheet,
  protectWorkbook,
  querySelectionProtection,
  unprotectSheet,
  unprotectWorkbook,
  updateProtectedRange,
} from '../application/protection-commands';
import { cseExtentOf, findCseAnchorAt, isMultiCellCseAnchor } from '../core/cse-arrays';
import {
  assertSheetUnlockedForEdit,
  canSelectCell,
  findFirstSelectableCell,
  hasSheetPermission,
  isCellFormulaHidden,
  isSheetProtected,
  isWorkbookStructureProtected,
  PROTECTED_SHEET_MESSAGE,
  ProtectionError,
  type ProtectedRange,
} from '../core/protection';
import {
  findHyperlinkAt,
  parseInternalLocation,
  resolveHyperlinkAnchor,
  type CellHyperlink,
} from '../core/hyperlink';
import {
  removeHyperlinks,
  setHyperlink,
  setHyperlinksRange,
} from '../application/hyperlink-commands';
import {
  HyperlinkDialog,
  OpenHyperlinkDialog,
  type HyperlinkDialogResult,
} from '../features/editing/HyperlinkDialog';
import {
  dataValidationSettingsEqual,
  findDataValidationAt,
  operatorRequiresSecondFormula,
  ruleRequiresOperator,
} from '../core/data-validation';
import {
  createInitialDataValidationDraft,
  DataValidationDialog,
  type DataValidationDraft,
} from '../features/validation/DataValidationDialog';
import { ValidationErrorDialog } from '../features/validation/ValidationErrorDialog';
import {
  EditSparklineDataDialog,
  HiddenEmptyCellsDialog,
  SparklineCustomAxisDialog,
  SparklineDateAxisDialog,
} from '../features/sparklines/SparklineDialogs';
import type { SparklineRibbonProps } from '../features/sparklines/SparklineRibbon';
import {
  createChart,
  moveChartToNewChartSheet,
  moveChartToSheet,
  moveResizeChart,
  updateChart,
  type ChartReorderAction,
  type ChartUpdatePatch,
} from '../application/chart-commands';
import type { ConnectorObject, ConnectorPoint, DrawingObject, DrawingPlacement, MediaAsset, PictureObject, ShapeObject } from '../core/drawing';
import type { ShapeGalleryItem, ShapePreset } from '../core/shape-geometry';
import {
  compressPictures,
  convertShapePreset,
  deleteDrawing,
  duplicateDrawing,
  insertConnector,
  insertPicture,
  insertShape,
  reorderDrawing,
  replacePictureMedia,
  resetPicture,
  setAllDrawingsHidden,
  setPictureInCell,
  setShapePictureFill,
  stepShapesFontSize,
  updateConnector,
  updateDrawingMeta,
  updateDrawingPlacement,
  updatePictureStyle,
  updateShapeStyle,
  updateShapesStyle,
  updateShapesTextStyle,
  updateShapeText,
  type CompressPictureUpdate,
  type ConnectorPatch,
  setDefaultShapeStyle,
  type DrawingMetaPatch,
  type DrawingReorderAction,
  type DrawingTextStylePatch,
  type PictureStylePatch,
  type ShapeStylePatch,
} from '../application/drawing-commands';
import {
  canRotateFloatingSelection,
  deleteFloatingObjects,
  expandFloatingGroupRefs,
  groupFloatingObjects,
  pasteFloatingObjects,
  reorderFloatingObjects,
  ungroupFloatingObjects,
  updateFloatingPlacements,
  type FloatingClipboardPayload,
  type FloatingObjectRef,
} from '../application/floating-commands';
import type { PictureInsertMode } from '../features/drawings/InsertIllustrationsRibbon';
import {
  applyStyleToTextRange,
  getEffectiveStyleAtRange,
  stepFontSizeInTextRange,
} from '../core/shape-text-runs';
import { readPictureFile } from '../features/drawings/picture-file';
import { compressPictureAsset } from '../features/drawings/picture-compress';
import { CompressPicturesDialog, type CompressPicturesSubmit } from '../features/drawings/CompressPicturesDialog';
import {
  FormatPicturePane,
  type FormatPictureCategory,
  type FormatPictureSection,
} from '../features/drawings/FormatPicturePane';
import {
  FormatShapePane,
  type FormatShapeCategory,
  type FormatShapeSection,
} from '../features/drawings/FormatShapePane';
import type { DrawingAlignAction, DrawingRotateAction, PictureFormatRibbonProps } from '../features/drawings/PictureFormatRibbon';
import type { ShapeFormatRibbonProps } from '../features/drawings/ShapeFormatRibbon';
import { SelectionPane } from '../features/drawings/SelectionPane';
import {
  flipStrokeAboutCenter,
  inkSelectionBounds,
  inkStrokeBounds,
  rotateStrokeAboutCenter,
  scaleInkPoints,
  type InkBounds,
  type InkPoint,
  type InkStroke,
} from '../core/ink';
import {
  addInkStroke,
  clearSheetInk,
  clearWorkbookInk,
  duplicateInkStrokes,
  eraseInkStrokes,
  reorderInkStrokes,
  updateInkStrokes,
  type InkReorderAction,
  type InkStrokePatch,
} from '../application/ink-commands';
import { defaultDrawPenSlots, type DrawPenSlot, type DrawToolMode } from '../features/draw/draw-presets';
import type { DrawRibbonProps } from '../features/draw/DrawRibbon';
import type { ReviewInkRibbonProps } from '../features/draw/ReviewInkRibbon';
import {
  FormatInkPane,
  type FormatInkCategory,
  type FormatInkSection,
} from '../features/draw/FormatInkPane';
import { formatAbsoluteAreaRef, inferChartSeriesFromSource, resolveChartData, resolveFormulaExtent, transposeChartSeries } from '../charts/chart-data';
import { chartRangeHighlights } from '../charts/chart-highlights';
import { buildComboPresetOverrides, InsertChartDialog, type ComboSeriesOverride } from '../features/charts/InsertChartDialog';
import { MoveChartDialog, SelectDataDialog, type MoveChartTarget, type SelectDataPickTarget } from '../features/charts/ChartDialogs';
import { ChartSheetView, type ChartSheetViewHandle } from '../features/charts/ChartSheetView';
import {
  FormatChartPane,
  type FormatChartPaneSection,
  type FormatChartPaneTab,
} from '../features/charts/FormatChartPane';
import { resetChartToStyle, type ChartSelectedElement } from '../features/charts/chart-chrome';
import type { ComboPresetId, CoreChartCategoryTab } from '../features/charts/chart-catalog';
import {
  extentContains, findWorkbookName, inferCreateFromSelectionDefaults, isValidWorkbookIdentifier, lastColumn, lastRow, nameRefersTo, normalizeAnchorArrayFormula,
  ownsTableFilter, parseDefinedNameFormula, parseRefersToAreas, planCreateNamesFromSelection, resolveWorkbookNameAreas, tableDesign, tableInputExtent, tablesOnSheet, visibleDefinedNames,
  type CreateFromSelectionOptions, type CreateNameCandidate,
} from '../core/workbook-names';
import { type DefinitionDraft, NameDefinitionDialog, NameManagerDialog, RangePickerWidget } from '../features/tables/TableDialogs';
import { builtInStyleToCustomElements, type CustomTableStyle, type CustomTableStyleId, type TableStyleId } from '../core/table-style';
import { cellStylePresetToCustomStyle, customCellStyleToPreset, type CellStylePreset, type CustomCellStyle } from '../core/cell-styles';
import { applyCellStylePreset, createCustomCellStyle, deleteCustomCellStyle } from '../application/style-commands';
import { NewCellStyleDialog } from '../features/formatting/NewCellStyleDialog';
import { NewTableStyleDialog } from '../features/tables/NewTableStyleDialog';
import { ApplyNamesDialog, CreateFromSelectionDialog, PasteNameDialog } from '../features/tables/DefinedNameDialogs';
import type { FigurePlacement, PythonFigure, TableDesign, WorkbookName } from '../core/workbook';
import { putFigurePlacement, removeFigurePlacement } from '../application/figure-commands';
import { OfflineStatus } from '../offline/OfflineStatus';
import { WorkbookSession, type SetCellsCommand, type StructureCommand, type WorkbookCommand } from '../application/workbook-session';
import type { Axis } from '../core/axis-edit';
import type { NativeFunction } from '../calculation/formula-functions';
import { NativeScheduler, type CalculationMode, type CalculationStatus } from '../calculation/native-scheduler';
import { defaultWorkbookFontFamily, defaultWorkbookFontSize, defaultWorkbookSheetCount, documentLimits, findCell, findReferencedCell, isChartSheet, newWorkbook, ownDto, resolvedCellStyle, worksheetViewport, type CellBorder, type CellExtent, type CellReference, type CellStyle, type Coordinate, type DocumentId, type NewWorkbookOptions, type SheetDocument, type WorkbookDocument } from '../core/workbook';
import { ordinalNameKey, requireDocument } from '../core/workbook-validation';
import {
  findCircularReferences,
  formatAuditAreaLabel,
  formatAuditCellAddress,
  removeArrows,
  traceDependentsStep,
  traceCircularReferenceArrows,
  traceErrorArrows,
  tracePrecedentsStep,
  type AuditArea,
  type AuditArrow,
  type CircularReferenceEntry,
  type CrossSheetLink,
  type WatchEntry,
} from '../calculation/formula-auditing';
import { ErrorCheckingDialog } from '../features/formulas/ErrorCheckingDialog';
import { EvaluateFormulaDialog } from '../features/formulas/EvaluateFormulaDialog';
import { AddWatchDialog, AuditJumpDialog, CircularReferenceDialog } from '../features/formulas/FormulaAuditingDialogs';
import { WatchWindowPane } from '../features/formulas/WatchWindowPane';
import { Ribbon, type FormulaAuditingRibbonProps, type SheetView } from '../features/shell/Ribbon';
import { CellEditor, type CellEditorProps } from '../features/editing/CellEditor';
import { restoreEditorSelectionOffsets } from '../features/shared/contenteditable-selection';
import { cellRunStyleKeys } from '../core/rich-text';
import { PasteTextDialog } from '../features/editing/PasteTextDialog';
import { PasteSpecialDialog } from '../features/editing/PasteSpecialDialog';
import { FillSeriesDialog } from '../features/editing/FillSeriesDialog';
import {
  autoFillRange,
  fillJustify,
  fillSeries,
  inferSeriesDefaults,
  previewAutoFillLastValue,
  type AutoFillDirection,
  type FillSeriesOptions,
} from '../application/fill-commands';
import { inferFormulaNumberFormat } from '../core/formats/formula-auto-format';
import { setActiveDateSystem, setNumberSeparatorOverride, type NumberSeparators } from '../core/formats/cell-format';
import { localeArgumentSeparator } from '../features/formulas/formula-presentation';
import { InsertFunctionDialog } from '../features/formulas/InsertFunctionDialog';
import { FunctionArgumentsDialog } from '../features/formulas/FunctionArgumentsDialog';
import { formulaHighlightPalette, formulaReferenceHighlights, type FormulaReferenceHighlight } from '../features/formulas/formula-highlights';
import { formatArgumentReference, initialFunctionArguments, recordRecentFunction, sanitizeRecentFunctions, type InsertFunctionFilter } from '../features/formulas/function-library';
import { FormulaCorrectionDialog } from '../features/editing/FormulaCorrectionDialog';
import { useWorksheetEditing, type AfterEditKey, type EditAction, type EditSurface, type FormulaCorrectionPrompt, type ValidationViolationHandlers } from '../features/editing/useWorksheetEditing';
import { Worksheet, type HorizontalScrollMetrics, type WorksheetHandle } from '../grid/Worksheet';
import { HorizontalScrollbar, type HorizontalScrollbarHandle } from '../features/shell/HorizontalScrollbar';
import type { WorksheetFigure } from '../grid/Worksheet';
import { PythonPanel } from '../features/python/PythonPanel';
import { pythonAnchorAt, type PythonAnchorTarget } from '../features/python/python-editor-model';
import { usePythonEditor } from '../features/python/usePythonEditor';
import { usePythonExecution } from '../features/python/usePythonExecution';
import { PythonTrustDialog } from '../features/python/PythonTrustDialog';
import { pythonInsertCommand, pythonResultText } from '../python/python-results';
import { buildPythonInputs } from '../python/python-inputs';
import { figureCacheKey, figureCanvasForPlacement } from '../python/figure-rendering';
import { StructureDialog, StructureMenu, type DialogAction, type StructureAction, type StructureInput, type StructureSubmenuAction } from '../features/structure/StructureControls';
import { fitDimensions } from '../grid/autofit';
import { address, clamp, columnName, gridMetrics } from '../grid/grid-geometry';
import {
  includes, mergeSelection, parseAddress, presentCell, primaryArea, selectionAddress, selectionAreas, selectionStatistics, singleSelection, type Area, type GridSelection,
} from '../grid/grid-selection';

const defaultSelection = singleSelection();
const defaultView: SheetView = { zoom: 100, headings: true, gridlines: true, formulaBar: true, showFormulas: false, workbookView: 'normal' };
const emptyFormulaHighlights: readonly FormulaReferenceHighlight[] = [];
const statisticsFormat = new Intl.NumberFormat('en-US', { maximumSignificantDigits: 10, useGrouping: false });
const makeId = () => crypto.randomUUID();
const supportSlaTemplateUrl = new URL('../../docs/showcase/Support-SLA.exlt', import.meta.url).href;
const salesDashboardTemplateUrl = new URL('../../docs/showcase/SalesDashboard.exlt', import.meta.url).href;
const heliosGridTemplateUrl = new URL('../../docs/showcase/HeliosGrid.exlt', import.meta.url).href;
async function acquireRecoveryLease(lease: WorkspaceLease, workbookId: string): Promise<boolean> {
  // A reload can race the previous page's asynchronous pagehide lease release.
  // Give that transaction time to commit while still refusing a workbook held by another tab.
  for (let attempt = 0; attempt < 10; attempt++) {
    if (await lease.switchTo(workbookId)) return true;
    await new Promise(resolve => window.setTimeout(resolve, 100));
  }
  return false;
}
interface StructureTarget {
  readonly id: string;
  readonly ranges: readonly EditRange[];
  readonly header?: number;
}
const sheetMenuActions: readonly StructureAction[] = ['insert-sheet', 'delete-sheet', 'rename-sheet', 'place-sheet', 'hide-sheet', 'unhide-sheet'];
const dialogActions: ReadonlySet<StructureAction> = new Set(['insert-cells', 'delete-cells', 'delete-sheet', 'place-sheet', 'unhide-sheet', 'size-row', 'size-column', 'default-width']);

interface ActiveFileContext {
  readonly name: string;
  readonly source: 'untitled' | 'native' | 'xlsx' | 'csv' | 'recovery';
  /** Imported XLSX provenance survives a native Save As for this session, so Export stays XLSX. */
  readonly importedXlsx?: boolean;
  /** Prompt for a browser-local workbook name on the first Save after importing an .xlsx file. */
  readonly needsSaveName?: boolean;
  readonly sourceFileName?: string;
  readonly fileHandle?: WorkspaceFileHandle;
  /** Imported XLSX file identity only; XLSX Export refuses to write over this file. */
  readonly sourceFileHandle?: WorkspaceFileHandle;
  readonly fileSize?: number;
  readonly fileLastModified?: number;
}

interface PendingFigureResize {
  readonly ownerId: string;
  readonly requested: FigurePlacement;
  readonly original: FigurePlacement;
  readonly target: PythonAnchorTarget;
  readonly baseRevision: number;
  readonly runningObserved: boolean;
}

function lowerBound(indexes: readonly number[], target: number): number {
  let low = 0;
  let high = indexes.length;
  while (low < high) {
    const middle = (low + high) >>> 1;
    if (indexes[middle]! < target) low = middle + 1;
    else high = middle;
  }
  return low;
}

function hiddenIndexes(dimensions: WorkbookDocument['sheets'][number]['rows']): readonly number[] {
  return dimensions.filter(dimension => dimension.hidden).map(dimension => dimension.index)
    .sort((left, right) => left - right);
}

function visibleIndex(index: number, manual: readonly number[], limit: number,
  filtered?: RowMask): number {
  const manualHas = (row: number) => {
    const at = lowerBound(manual, row);
    return at < manual.length && manual[at] === row;
  };
  const skipManual = (row: number, direction: 1 | -1) => {
    if (!manualHas(row)) return row;
    let at = lowerBound(manual, row);
    if (direction > 0) {
      let end = manual[at]!;
      while (at + 1 < manual.length && manual[at + 1] === end + 1) end = manual[++at]!;
      return end + 1;
    }
    let start = manual[at]!;
    while (at > 0 && manual[at - 1] === start - 1) start = manual[--at]!;
    return start - 1;
  };
  if (!manualHas(index) && !filtered?.has(index)) return index;
  const seek = (start: number, direction: 1 | -1, bound: number) => {
    let cursor = start;
    const guardLimit = manual.length + (filtered?.exceptions ?? 0) + 2;
    for (let guard = 0; guard < guardLimit; guard++) {
      if (direction > 0 ? cursor > bound : cursor < bound) return undefined;
      const opened = filtered ? direction > 0 ? filtered.rowAtOrAfter(cursor) : filtered.rowAtOrBefore(cursor) : cursor;
      if (direction > 0 ? opened > bound : opened < bound) return undefined;
      const landed = skipManual(opened, direction);
      if (landed === opened) return opened;
      if (direction > 0 ? landed <= cursor : landed >= cursor) return undefined;
      cursor = landed;
    }
    return undefined;
  };
  return seek(index + 1, 1, limit) ?? seek(index - 1, -1, 1) ?? index;
}

type NameBoxResult = { readonly ok: true } | { readonly ok: false; readonly message: string };

function nameBoxMatchForSelection(
  document: WorkbookDocument,
  sheetId: DocumentId,
  selection: GridSelection,
): string | undefined {
  const selected = selectionAreas(selection).map(a => ({
    row: a.top,
    column: a.left,
    rows: a.bottom - a.top + 1,
    columns: a.right - a.left + 1,
  }));
  for (const entry of visibleDefinedNames(document, sheetId)) {
    const resolved = resolveWorkbookNameAreas(document, entry.name, sheetId);
    if (!resolved || resolved.sheetId !== sheetId || resolved.areas.length !== selected.length) continue;
    const allMatch = resolved.areas.every((area, index) => {
      const target = selected[index]!;
      return area.row === target.row && area.column === target.column &&
        area.rows === target.rows && area.columns === target.columns;
    });
    if (allMatch) return entry.name;
  }
  return undefined;
}

function navigableNameBoxEntries(document: WorkbookDocument, sheetId: DocumentId): readonly string[] {
  const visibleSheetIds = new Set(document.sheets.filter(s => !s.hidden).map(s => s.id));
  const items: string[] = [];
  const seen = new Set<string>();
  for (const entry of visibleDefinedNames(document, sheetId)) {
    const resolved = resolveWorkbookNameAreas(document, entry.name, sheetId);
    if (!resolved || !visibleSheetIds.has(resolved.sheetId)) continue;
    const key = ordinalNameKey(entry.name);
    if (seen.has(key)) continue;
    seen.add(key);
    items.push(entry.name);
  }
  for (const entry of document.names) {
    if (!entry.isTable || entry.area.invalid || !visibleSheetIds.has(entry.area.sheetId)) continue;
    const key = ordinalNameKey(entry.name);
    if (seen.has(key)) continue;
    seen.add(key);
    items.push(entry.name);
  }
  return items.sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }));
}

function NameBox({ selection, matchedName, names, disabled, onSubmit, onSelectName, onError, cancel }: {
  selection: GridSelection;
  matchedName?: string | undefined;
  names: readonly string[];
  disabled?: boolean;
  onSubmit: (value: string) => NameBoxResult;
  onSelectName: (name: string) => NameBoxResult;
  onError: (message: string) => void;
  cancel: () => void;
}) {
  const [draft, setDraft] = useState<string>();
  const [open, setOpen] = useState(false);
  const [activeIndex, setActiveIndex] = useState(-1);
  const containerRef = useRef<HTMLDivElement>(null);
  const inputRef = useRef<HTMLInputElement>(null);
  const selected = matchedName ?? selectionAddress(selection);

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (event: PointerEvent) => {
      if (containerRef.current && !containerRef.current.contains(event.target as Node)) {
        setOpen(false);
      }
    };
    window.addEventListener('pointerdown', onPointerDown);
    return () => window.removeEventListener('pointerdown', onPointerDown);
  }, [open]);

  function selectFromMenu(name: string) {
    setOpen(false);
    setActiveIndex(-1);
    setDraft(undefined);
    const result = onSelectName(name);
    if (!result.ok) {
      onError(result.message);
    }
    cancel();
  }

  function submit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const raw = inputRef.current?.value ?? '';
    setDraft(undefined);
    setOpen(false);
    setActiveIndex(-1);
    const result = onSubmit(raw);
    if (!result.ok) {
      onError(result.message);
      cancel();
    }
  }

  return (
    <div ref={containerRef} className="name-box-combo">
      <form className="name-box-form" onSubmit={submit}>
        <input ref={inputRef} className="name-box" name="address" aria-label="Name box" disabled={disabled}
          title="Go to a cell address or name the selection"
          value={draft ?? selected}
          onFocus={event => event.currentTarget.select()}
          onChange={event => {
            setDraft(event.currentTarget.value);
            if (open) setOpen(false);
          }}
          onBlur={() => setDraft(undefined)}
          onKeyDown={event => {
            if (event.key === 'Escape') {
              setOpen(false);
              setActiveIndex(-1);
              setDraft(undefined);
              cancel();
            } else if (event.key === 'ArrowDown' && open && names.length > 0) {
              event.preventDefault();
              setActiveIndex(current => (current + 1) % names.length);
            } else if (event.key === 'ArrowUp' && open && names.length > 0) {
              event.preventDefault();
              setActiveIndex(current => (current <= 0 ? names.length - 1 : current - 1));
            } else if (event.key === 'Enter' && open && activeIndex >= 0 && activeIndex < names.length) {
              event.preventDefault();
              selectFromMenu(names[activeIndex]!);
            }
          }} />
      </form>
      <button type="button" className="name-box-toggle" aria-label="Show defined names"
        aria-haspopup="listbox" aria-expanded={open} tabIndex={-1} disabled={disabled}
        onMouseDown={event => event.preventDefault()}
        onClick={() => {
          setOpen(current => {
            const next = !current;
            setActiveIndex(next && names.length > 0 ? Math.max(0, names.indexOf(selected)) : -1);
            return next;
          });
        }}>
        <svg width="10" height="10" viewBox="0 0 10 10" fill="none" stroke="currentColor" strokeWidth="1.4"
          strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
          <path d="m2.25 3.75 2.75 2.75 2.75-2.75" />
        </svg>
      </button>
      {open && (
        <ul className="name-box-menu" role="listbox" aria-label="Defined names">
          {names.length === 0 ? (
            <li className="name-box-empty" aria-disabled="true">No defined names</li>
          ) : names.map((name, index) => (
            <li key={name} role="option" aria-selected={name === selected}
              className={'name-box-option' + (index === activeIndex ? ' is-active' : '')}
              onMouseDown={event => event.preventDefault()}
              onMouseEnter={() => setActiveIndex(index)}
              onClick={() => selectFromMenu(name)}>
              {name}
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}

type Icon = 'save' | 'undo' | 'redo' | 'previous' | 'next';
const iconPath: Record<Icon, string> = {
  save: 'M3 2.5h11.5L18 6v11.5H2V2.5h1Z M5 2.5v5h9v-5 M5 17.5v-6h10v6',
  undo: 'm6 5-4 4 4 4 M2 9h11a4 4 0 0 1 0 8H9',
  redo: 'm14 5 4 4-4 4 M18 9H7a4 4 0 0 0 0 8h4',
  previous: 'm12 5-5 5 5 5',
  next: 'm8 5 5 5-5 5',
};
function ShellIcon({ icon }: { icon: Icon }) {
  return <svg width="17" height="17" viewBox="0 0 20 20" fill="none" stroke="currentColor" strokeWidth="1.5"
    strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d={iconPath[icon]} /></svg>;
}

const richFontKeys = new Set<string>(cellRunStyleKeys);

export function App({ initialWorkbook }: { initialWorkbook?: WorkbookDocument }) {
  const [session] = useState(() => new WorkbookSession(initialWorkbook ?? newWorkbook(makeId), { makeId }));
  const [snapshot, setSnapshot] = useState(() => session.capture());
  const [localStore] = useState(() => new LocalWorkspaceStore());
  const [preferences, setPreferences] = useState<LocalWorkspacePreferences>(defaultWorkspacePreferences);
  const [preferencesReady, setPreferencesReady] = useState(false);
  const [activeFile, setActiveFile] = useState<ActiveFileContext>({ name: 'Book1', source: 'untitled' });
  const [recentWorkbooks, setRecentWorkbooks] = useState<readonly LocalWorkspaceRecord[]>([]);
  const [backstageOpen, setBackstageOpen] = useState(false);
  const [fileBusy, setFileBusy] = useState(false);
  const fileBusyRef = useRef(false);
  const [openProgress, setOpenProgress] = useState<{
    readonly fileName: string;
    readonly stage: string;
    readonly percent: number;
    readonly visible: boolean;
  } | null>(null);
  const openProgressTimerRef = useRef<number>(0);
  const beginOpenProgress = (fileName: string, stage: string, percent: number) => {
    window.clearTimeout(openProgressTimerRef.current);
    setOpenProgress({ fileName, stage, percent, visible: false });
    openProgressTimerRef.current = window.setTimeout(() => {
      setOpenProgress(cur => cur && cur.fileName === fileName ? { ...cur, visible: true } : cur);
    }, 200);
  };
  const updateOpenProgress = (stage: string, percent: number) => {
    setOpenProgress(cur => cur ? { ...cur, stage, percent } : cur);
  };
  const hideOpenProgressTemporarily = () => {
    window.clearTimeout(openProgressTimerRef.current);
    setOpenProgress(cur => cur ? { ...cur, visible: false } : cur);
  };
  const endOpenProgress = () => {
    window.clearTimeout(openProgressTimerRef.current);
    setOpenProgress(null);
  };
  const recoveryEpoch = useRef(0);
  const lastInteractionAt = useRef(0);
  const pointerActiveRef = useRef(false);
  const [fileStatus, setFileStatus] = useState('');
  const [recoveryStatus, setRecoveryStatus] = useState('');
  const [storageError, setStorageError] = useState('');
  const [pendingRecovery, setPendingRecovery] = useState<RecoveryRecord>();
  const [workspaceConflict, setWorkspaceConflict] = useState('');
  const [replacementPrompt, setReplacementPrompt] = useState(false);
  const replacementResolver = useRef<((choice: ReplacementChoice) => void) | undefined>(undefined);
  const [optionsOpen, setOptionsOpen] = useState(false);
  const [optionsInitialCategory, setOptionsInitialCategory] = useState<OptionsCategory>('general');
  const [customListsModalOpen, setCustomListsModalOpen] = useState(false);
  const [customListsImportRange, setCustomListsImportRange] = useState('');
  const optionsResolver = useRef<((options: OptionsApplyPayload | null) => void) | undefined>(undefined);
  const [saveAsOpen, setSaveAsOpen] = useState(false);
  const [saveNamePurpose, setSaveNamePurpose] = useState<'browser-save' | 'local-save-as'>('local-save-as');
  const saveAsResolver = useRef<((name: string | null) => void) | undefined>(undefined);
  const [workspaceToRemove, setWorkspaceToRemove] = useState<LocalWorkspaceRecord>();
  const [fileMessage, setFileMessage] = useState<{ title: string; message: string }>();
  const [xlsxReport, setXlsxReport] = useState<{ title: string; issues: readonly ExchangeIssue[] }>();
  const [csvImportRequest, setCsvImportRequest] = useState<{ fileName: string; bytes: Uint8Array }>();
  const [csvExportRequest, setCsvExportRequest] = useState<{ sheet: SheetDocument; sheetCount: number; workbookName: string }>();
  const [selectedChartIds, setSelectedChartIds] = useState<readonly DocumentId[]>([]);
  const [selectedChartElement, setSelectedChartElement] = useState<ChartSelectedElement>({ kind: 'chartArea' });
  const [selectedDrawingIds, setSelectedDrawingIds] = useState<readonly DocumentId[]>([]);
  const [lastUngroupedRefs, setLastUngroupedRefs] = useState<readonly FloatingObjectRef[]>([]);
  const [drawingCropMode, setDrawingCropMode] = useState(false);
  const [editPointsDrawingId, setEditPointsDrawingId] = useState<DocumentId | undefined>(undefined);
  const [shapeTextSelection, setShapeTextSelection] = useState<{
    readonly drawingId: DocumentId;
    readonly text: string;
    readonly start: number;
    readonly end: number;
  } | undefined>(undefined);
  const [pendingDrawTool, setPendingDrawTool] = useState<ShapeGalleryItem | undefined>(undefined);
  const [selectObjectsMode, setSelectObjectsMode] = useState(false);
  const [selectionPaneOpen, setSelectionPaneOpen] = useState(false);
  const [autoEditDrawingId, setAutoEditDrawingId] = useState<DocumentId | undefined>(undefined);
  const [drawingSnapToGrid, setDrawingSnapToGrid] = useState(false);
  const [drawingSnapToShape, setDrawingSnapToShape] = useState(false);
  const paneRequestSeqRef = useRef(0);
  const [compressDialogDrawingId, setCompressDialogDrawingId] = useState<DocumentId | undefined>(undefined);
  const [formatPicturePane, setFormatPicturePane] = useState<{
    readonly category: FormatPictureCategory;
    readonly section?: FormatPictureSection;
    readonly seq?: number;
  } | undefined>(undefined);
  const [formatShapePane, setFormatShapePane] = useState<{
    readonly category: FormatShapeCategory;
    readonly section?: FormatShapeSection;
    readonly seq?: number;
  } | undefined>(undefined);
  const [drawTool, setDrawTool] = useState<DrawToolMode>('select');
  const [inkHidden, setInkHidden] = useState(false);
  const [penSlots, setPenSlots] = useState<readonly DrawPenSlot[]>(defaultDrawPenSlots);
  const [activePenSlotId, setActivePenSlotId] = useState<string>('pen-primary');
  const [selectedInkIds, setSelectedInkIds] = useState<readonly DocumentId[]>([]);
  const [formatInkPane, setFormatInkPane] = useState<{
    readonly category: FormatInkCategory;
    readonly section?: FormatInkSection;
    readonly seq?: number;
  } | undefined>(undefined);
  const [drawingHyperlinkId, setDrawingHyperlinkId] = useState<DocumentId | undefined>(undefined);
  const [floatingClipboard, setFloatingClipboard] = useState<
    ({ readonly mode: 'copy' | 'cut' } & FloatingClipboardPayload) | undefined
  >(undefined);
  const [formatChartPaneOpen, setFormatChartPaneOpen] = useState(false);
  const [formatChartPaneNav, setFormatChartPaneNav] = useState<{
    readonly tab?: FormatChartPaneTab;
    readonly section?: FormatChartPaneSection;
    readonly seq?: number;
  } | undefined>(undefined);
  const [formatChartPaneWidth, setFormatChartPaneWidth] = useState(300);
  const formatChartResize = useRef<{ readonly id: number; readonly startX: number; readonly startWidth: number } | undefined>(undefined);
  const [selectDataModal, setSelectDataModal] = useState<{
    readonly chartId: DocumentId;
    readonly pickedRange?: { readonly target: SelectDataPickTarget; readonly range: string };
  } | undefined>(undefined);
  const [changeTypeChartId, setChangeTypeChartId] = useState<DocumentId | undefined>(undefined);
  const [moveChartId, setMoveChartId] = useState<DocumentId | undefined>(undefined);
  const [insertChartDraft, setInsertChartDraft] = useState<{
    readonly tab: 'recommended' | 'all';
    readonly category?: CoreChartCategoryTab;
    readonly sourceFormula: string;
  } | undefined>(undefined);
  const xlsxReportResolver = useRef<((choice: ReportChoice) => void) | undefined>(undefined);
  const csvImportResolver = useRef<((options: CsvImportOptions | null) => void) | undefined>(undefined);
  const csvExportResolver = useRef<((options: CsvExportOptions | null) => void) | undefined>(undefined);
  const workspaceLease = useRef<WorkspaceLease | undefined>(undefined);
  const workspaceConflictRef = useRef<(id: string) => void>(() => {});
  workspaceConflictRef.current = id => {
    setWorkspaceConflict(id);
    setFileStatus('This workbook is open in another tab. Editing is paused to protect its local copy.');
  };
  if (!workspaceLease.current) workspaceLease.current = new WorkspaceLease(localStore, id => workspaceConflictRef.current(id));
  const [calculation, setCalculation] = useState<CalculationStatus>(() => ({ mode: 'automatic', pending: false,
    calculating: new Set(), stale: new Set() }));
  const scheduler = useRef<NativeScheduler>(null);
  const [locale] = useState(() => navigator.language);
  const systemSeparators = useMemo<NumberSeparators>(() => {
    try {
      const parts = new Intl.NumberFormat(undefined).formatToParts(1234.5);
      const rawDecimal = parts.find(p => p.type === 'decimal')?.value ?? '.';
      const rawGroup = parts.find(p => p.type === 'group')?.value ?? ',';
      return {
        decimal: rawDecimal,
        group: rawGroup === '\u00a0' || rawGroup === '\u202f' ? ' ' : rawGroup,
      };
    } catch {
      return { decimal: '.', group: ',' };
    }
  }, []);
  const customSeparators = useMemo<NumberSeparators | undefined>(() => {
    if (preferences.useSystemSeparators !== false) return undefined;
    const dec = preferences.decimalSeparator ?? systemSeparators.decimal;
    const grp = preferences.thousandsSeparator ?? systemSeparators.group;
    return dec ? { decimal: dec, group: grp } : undefined;
  }, [preferences.useSystemSeparators, preferences.decimalSeparator, preferences.thousandsSeparator, systemSeparators]);
  const editingSeparators = useMemo<NumberSeparators>(
    () => customSeparators ?? systemSeparators,
    [customSeparators, systemSeparators],
  );
  setNumberSeparatorOverride(customSeparators);
  setActiveDateSystem(snapshot.document.dateSystem);
  const numberSeparatorsKey = customSeparators ? `${customSeparators.decimal}|${customSeparators.group}` : '';
  const separator = useMemo<',' | ';'>(
    () => (customSeparators ? (customSeparators.decimal === ',' ? ';' : ',') : localeArgumentSeparator(locale)),
    [customSeparators, locale],
  );
  useEffect(() => {
    if (!preferencesReady) return;
    const native = new NativeScheduler(session, (snapshot, status) => {
      setSnapshot(snapshot);
      setCalculation(status);
    }, locale);
    scheduler.current = native;
    native.setMode(preferences.nativeCalculation);
    if (session.active.sheets.some(sheet => sheet.cells.some(cell => cell.content.kind === 'formula'))) native.changed(false);
    return () => { native.dispose(); scheduler.current = null; };
  }, [session, locale, preferencesReady]);
  const sheets = snapshot.document.sheets;
  const [activeSheetId, setActiveSheetId] = useState(() => sheets[0]!.id);
  const [selections, setSelections] = useState<ReadonlyMap<DocumentId, GridSelection>>(() => new Map());
  const [view, setView] = useState(defaultView);
  const worksheet = useRef<WorksheetHandle>(null);
  const chartSheetViewRef = useRef<ChartSheetViewHandle>(null);
  const root = useRef<HTMLDivElement>(null);
  const requestedFocus = useRef(false);
  const pageLayoutRef = useRef<PageLayoutViewHandle>(null);
  const isPageLayoutRef = useRef(view.workbookView === 'pageLayout');
  isPageLayoutRef.current = view.workbookView === 'pageLayout';
  const activeIsChartSheetRef = useRef(false);
  const hScrollbarRef = useRef<HorizontalScrollbarHandle | null>(null);
  const worksheetHScrollMetricsRef = useRef<HorizontalScrollMetrics | null>(null);
  const pageLayoutHScrollMetricsRef = useRef<HorizontalScrollMetrics | null>(null);
  const chartSheetHScrollMetricsRef = useRef<HorizontalScrollMetrics | null>(null);
  const handleHorizontalScrollChange = useCallback((metrics: HorizontalScrollMetrics) => {
    worksheetHScrollMetricsRef.current = metrics;
    if (!isPageLayoutRef.current && !activeIsChartSheetRef.current) {
      hScrollbarRef.current?.updateMetrics(metrics);
    }
  }, []);
  const handlePageLayoutHorizontalScrollChange = useCallback((metrics: HorizontalScrollMetrics) => {
    pageLayoutHScrollMetricsRef.current = metrics;
    if (isPageLayoutRef.current && !activeIsChartSheetRef.current) {
      hScrollbarRef.current?.updateMetrics(metrics);
    }
  }, []);
  const handleChartSheetHorizontalScrollChange = useCallback((metrics: HorizontalScrollMetrics) => {
    chartSheetHScrollMetricsRef.current = metrics;
    if (activeIsChartSheetRef.current) {
      hScrollbarRef.current?.updateMetrics(metrics);
    }
  }, []);
  const attachHScrollbarRef = useCallback((instance: HorizontalScrollbarHandle | null) => {
    hScrollbarRef.current = instance;
    const activeMetrics = activeIsChartSheetRef.current
      ? chartSheetHScrollMetricsRef.current
      : isPageLayoutRef.current
        ? pageLayoutHScrollMetricsRef.current
        : worksheetHScrollMetricsRef.current;
    if (instance && activeMetrics) {
      instance.updateMetrics(activeMetrics);
    }
  }, []);
  useLayoutEffect(() => {
    if (activeIsChartSheetRef.current) {
      if (chartSheetHScrollMetricsRef.current) {
        hScrollbarRef.current?.updateMetrics(chartSheetHScrollMetricsRef.current);
      }
    } else if (view.workbookView === 'pageLayout') {
      if (pageLayoutHScrollMetricsRef.current) {
        hScrollbarRef.current?.updateMetrics(pageLayoutHScrollMetricsRef.current);
      }
    } else {
      pageLayoutHScrollMetricsRef.current = null;
      if (worksheetHScrollMetricsRef.current) {
        hScrollbarRef.current?.updateMetrics(worksheetHScrollMetricsRef.current);
      }
    }
  }, [view.workbookView]);
  const [tabPaneRatio, setTabPaneRatio] = useState<number | null>(null);
  const [sheetTabsOverflow, setSheetTabsOverflow] = useState(false);
  const [splitterMenu, setSplitterMenu] = useState<{ readonly x: number; readonly y: number } | null>(null);
  const sheetStripRef = useRef<HTMLElement>(null);
  const sheetTabsRef = useRef<HTMLDivElement>(null);
  const sheetSplitterDragRef = useRef<{ readonly pointerId: number } | null>(null);
  useEffect(() => {
    if (!splitterMenu) return;
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        setSplitterMenu(null);
      }
    };
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as HTMLElement | null;
      if (target?.closest('.sheet-splitter-menu')) return;
      setSplitterMenu(null);
    };
    window.addEventListener('keydown', onKey);
    window.addEventListener('pointerdown', onPointerDown);
    return () => {
      window.removeEventListener('keydown', onKey);
      window.removeEventListener('pointerdown', onPointerDown);
    };
  }, [splitterMenu]);
  const [menu, setMenu] = useState<{ x: number; y: number; target: StructureTarget; actions: readonly StructureAction[] }>();
  const [pasteSpecialDialog, setPasteSpecialDialog] = useState<{ readonly ranges: readonly EditRange[] }>();
  const [pasteSpecialError, setPasteSpecialError] = useState('');
  const [tabColorPickerSheetId, setTabColorPickerSheetId] = useState<DocumentId>();
  const [fillSeriesDialog, setFillSeriesDialog] = useState<{
    readonly range: EditRange;
    readonly initial: FillSeriesOptions;
    readonly dateFormat?: string;
  }>();
  const [fillSeriesError, setFillSeriesError] = useState('');
  const [mergeConfirmation, setMergeConfirmation] = useState<{ confirm: () => void }>();
  const [formatDraft, setFormatDraft] = useState<{
    basis: WorkbookSnapshot; ranges: readonly EditRange[]; cell: CellReference; tab: FormatTab;
    richEdit?: boolean; styleOverride?: CellStyle;
  }>();
  const [lineStyle, setLineStyle] = useState<BorderStyle>('thin');
  const [lineColor, setLineColor] = useState<string>();
  const [borderAction, rememberBorder] = useState<BorderAction>('bottom');
  const [tool, setBorderTool] = useState<{ mode: BorderMode; sessionId: string; sheetId: string }>();
  const [brush, setBrush] = useState<(FormatBrush & { readonly locked: boolean })>();
  const painter = activeFormatBrush(snapshot, brush);
  const sheetDragRef = useRef<{ sheetId: string; pointerId: number; startX: number; active: boolean; targetIndex: number } | undefined>(undefined);
  const suppressSheetClickRef = useRef(false);
  const [sheetDrag, setSheetDrag] = useState<{ readonly draggingId: string; readonly dropIndex: number }>();
  const [structure, setStructure] = useState<{ action: DialogAction; target: StructureTarget; basis: WorkbookSnapshot }>();
  const [rename, setRename] = useState<{ id: string; basis: WorkbookSnapshot }>();
  const [sortDialog, setSortDialog] = useState<{ basis: WorkbookSnapshot; range: SortExtent; draft: SortDraft }>();
  const [sortOptions, setSortOptions] = useState<{ basis: WorkbookSnapshot; range: SortExtent; draft: SortDraft }>();
  const [sortWarning, setSortWarning] = useState<{
    selection: SortExtent; region: SortExtent; resume: (expand: boolean | null) => void;
  }>();
  const [subtotalSortWarning, setSubtotalSortWarning] = useState<{
    basis: WorkbookSnapshot; range: SortExtent; draft: SortDraft;
  }>();
  const [removeDuplicatesDialog, setRemoveDuplicatesDialog] = useState<{
    basis: WorkbookSnapshot; range: SortExtent; hasHeaders: boolean;
  }>();
  const [removeDuplicatesWarning, setRemoveDuplicatesWarning] = useState<{
    selection: SortExtent; region: SortExtent; resume: (expand: boolean | null) => void;
  }>();
  const [removeDuplicatesResult, setRemoveDuplicatesResult] = useState<{
    removedCount: number; uniqueCount: number;
  }>();
  const [textToColumnsDialog, setTextToColumnsDialog] = useState<{
    basis: WorkbookSnapshot;
    source: TextToColumnsSource;
    destinationText: string;
  }>();
  const [dataTableDialog, setDataTableDialog] = useState<{
    basis: WorkbookSnapshot;
    range: EditRange;
    rowInputText: string;
    columnInputText: string;
    error: string;
  }>();
  const [goalSeekDialog, setGoalSeekDialog] = useState<{
    basis: WorkbookSnapshot;
    sheetId: string;
    setCellText: string;
    toValueText: string;
    changingCellText: string;
    error: string;
  }>();
  const [goalSeekStatus, setGoalSeekStatus] = useState<{
    basis: WorkbookSnapshot;
    setCellAddress: string;
    setCellNumberFormat?: string;
    changingCell: CellReference;
    session: GoalSeekSession;
    paused: boolean;
  }>();
  const [scenarioManagerOpen, setScenarioManagerOpen] = useState(false);
  const [scenarioManagerSelectedId, setScenarioManagerSelectedId] = useState<string | undefined>();
  const [scenarioManagerError, setScenarioManagerError] = useState('');
  const [scenarioEditDraft, setScenarioEditDraft] = useState<{
    mode: 'add' | 'edit';
    scenarioId?: string;
    name: string;
    changingCellsText: string;
    comment: string;
    locked: boolean;
    hidden: boolean;
    existingValues?: readonly ScenarioCellValue[];
    error: string;
  }>();
  const [scenarioValuesDraft, setScenarioValuesDraft] = useState<{
    mode: 'add' | 'edit';
    scenarioId?: string;
    name: string;
    changingCells: readonly CellExtent[];
    comment: string;
    locked: boolean;
    hidden: boolean;
    values: readonly ScenarioCellValue[];
    error: string;
  }>();
  const [mergeScenariosOpen, setMergeScenariosOpen] = useState(false);
  const [mergeScenariosError, setMergeScenariosError] = useState('');
  const [externalScenarioBooks, setExternalScenarioBooks] = useState<readonly MergeSourceBook[]>([]);
  const [scenarioSummaryDraft, setScenarioSummaryDraft] = useState<{
    resultCellsText: string;
    error: string;
  }>();
  const [forecastSheetDraft, setForecastSheetDraft] = useState<{
    chartKind: ForecastChartKind;
    timelineRangeText: string;
    valuesRangeText: string;
    forecastStartText: string;
    forecastEndText: string;
    confidenceInterval: boolean;
    confidencePercent: string;
    seasonalityMode: 'auto' | 'manual';
    seasonalityValue: string;
    includeStats: boolean;
    fillMissing: ForecastMissingFill;
    aggregation: ForecastAggregationCode;
    error: string;
  }>();
  const calculationModeRef = useRef<CalculationMode>('automatic');
  const [groupAxisDialog, setGroupAxisDialog] = useState<'group' | 'ungroup'>();
  const [outlineSettingsDialog, setOutlineSettingsDialog] = useState(false);
  const [backstageInitialPage, setBackstageInitialPage] = useState<'home' | 'print'>('home');
  const [headerFooterEdit, setHeaderFooterEdit] = useState<HeaderFooterEditState | undefined>(undefined);
  const [headerFooterInsertRequest, setHeaderFooterInsertRequest] = useState<HeaderFooterInsertRequest | undefined>(undefined);
  const headerFooterInsertSeq = useRef(0);
  const sheetWorkbookViewsRef = useRef<Map<DocumentId, 'normal' | 'pageBreakPreview' | 'pageLayout'>>(new Map());
  const sheetZoomScalesRef = useRef<Map<DocumentId, number>>(new Map());
  const sheetDisplayRef = useRef<Map<DocumentId, Partial<{ headings: boolean; gridlines: boolean; showFormulas: boolean; gridlineColor: string | null }>>>(new Map());
  function resolveSheetDisplay(targetSheet: SheetDocument | undefined): SheetDisplayOptionDraft {
    const override = targetSheet ? sheetDisplayRef.current.get(targetSheet.id) : undefined;
    const setup = targetSheet?.pageSetup;
    return {
      headings: override?.headings ?? (setup?.showRowColHeaders !== false),
      gridlines: override?.gridlines ?? (setup?.showGridlines !== false),
      showFormulas: override?.showFormulas ?? (setup?.showFormulas === true),
      gridlineColor: override && 'gridlineColor' in override
        ? (override.gridlineColor ?? undefined)
        : setup?.gridlineColor,
    };
  }
  function recordSheetDisplayPatch(sheetId: DocumentId, patch: Partial<SheetView>) {
    if (
      patch.headings === undefined &&
      patch.gridlines === undefined &&
      patch.showFormulas === undefined &&
      !('gridlineColor' in patch)
    ) {
      return;
    }
    const prev = sheetDisplayRef.current.get(sheetId) ?? {};
    sheetDisplayRef.current.set(sheetId, {
      ...prev,
      ...(patch.headings !== undefined ? { headings: patch.headings } : {}),
      ...(patch.gridlines !== undefined ? { gridlines: patch.gridlines } : {}),
      ...(patch.showFormulas !== undefined ? { showFormulas: patch.showFormulas } : {}),
      ...('gridlineColor' in patch ? { gridlineColor: patch.gridlineColor ?? null } : {}),
    });
  }
  calculationModeRef.current = preferences.nativeCalculation;
  function documentWithViewOverrides(doc: WorkbookDocument): WorkbookDocument {
    const activeCalcMode = calculationModeRef.current;
    const withCalcMode: WorkbookDocument = { ...doc, calculationMode: activeCalcMode };
    if (sheetZoomScalesRef.current.size === 0 && sheetWorkbookViewsRef.current.size === 0 && sheetDisplayRef.current.size === 0) {
      return withCalcMode;
    }
    return {
      ...withCalcMode,
      sheets: doc.sheets.map(s => {
        const overrideMode = sheetWorkbookViewsRef.current.get(s.id);
        const overrideZoom = sheetZoomScalesRef.current.get(s.id);
        const overrideDisplay = sheetDisplayRef.current.get(s.id);
        if (overrideMode === undefined && overrideZoom === undefined && overrideDisplay === undefined) return s;
        const base = s.pageSetup ?? {};
        const nextSetup = {
          ...base,
          ...(overrideMode !== undefined ? { viewMode: overrideMode } : {}),
          ...(overrideZoom !== undefined ? { zoomScale: overrideZoom } : {}),
          ...(overrideDisplay?.headings !== undefined ? { showRowColHeaders: overrideDisplay.headings ? undefined : false } : {}),
          ...(overrideDisplay?.gridlines !== undefined ? { showGridlines: overrideDisplay.gridlines ? undefined : false } : {}),
          ...(overrideDisplay?.showFormulas !== undefined ? { showFormulas: overrideDisplay.showFormulas ? true : undefined } : {}),
          ...(overrideDisplay && 'gridlineColor' in overrideDisplay
            ? { gridlineColor: overrideDisplay.gridlineColor ?? undefined }
            : {}),
        };
        const cleaned = Object.fromEntries(
          Object.entries(nextSetup).filter(([, value]) => value !== undefined),
        ) as SheetPageSetup;
        if (Object.keys(cleaned).length === 0) {
          const { pageSetup: _removed, ...rest } = s;
          return rest;
        }
        return { ...s, pageSetup: cleaned };
      }),
    };
  }
  useEffect(() => {
    setHeaderFooterEdit(undefined);
  }, [view.workbookView, activeSheetId]);
  useEffect(() => {
    const active = snapshot.document.sheets.find(item => item.id === activeSheetId);
    const targetMode = sheetWorkbookViewsRef.current.get(activeSheetId) ?? active?.pageSetup?.viewMode ?? 'normal';
    const targetZoom = sheetZoomScalesRef.current.get(activeSheetId) ?? active?.pageSetup?.zoomScale ?? 100;
    const targetDisplay = resolveSheetDisplay(active);
    setView(current => (
      current.workbookView === targetMode &&
      current.zoom === targetZoom &&
      current.headings === targetDisplay.headings &&
      current.gridlines === targetDisplay.gridlines &&
      current.showFormulas === targetDisplay.showFormulas &&
      current.gridlineColor === targetDisplay.gridlineColor
        ? current
        : {
            ...current,
            workbookView: targetMode,
            zoom: targetZoom,
            headings: targetDisplay.headings,
            gridlines: targetDisplay.gridlines,
            showFormulas: targetDisplay.showFormulas,
            gridlineColor: targetDisplay.gridlineColor,
          }
    ));
  }, [activeSheetId]);
  const [pageSetupDialog, setPageSetupDialog] = useState<{
    tab: PageSetupDialogTab;
    printAreaDraft?: string;
    repeatRowsDraft?: string;
    repeatColsDraft?: string;
  }>();
  const [protectSheetDialog, setProtectSheetDialog] = useState<'protect' | 'unprotect'>();
  const [protectWorkbookDialog, setProtectWorkbookDialog] = useState<'protect' | 'unprotect'>();
  const [allowEditRangesOpen, setAllowEditRangesOpen] = useState(false);
  const [pickedAllowRangeRef, setPickedAllowRangeRef] = useState<string | undefined>();
  const [unlockRangeDialog, setUnlockRangeDialog] = useState<{
    readonly sheetId: string;
    readonly range: ProtectedRange;
    readonly resume: () => void;
  } | undefined>();
  const [subtotalDialog, setSubtotalDialog] = useState<{ basis: WorkbookSnapshot; range: CellExtent }>();
  const [filterMenu, setFilterMenu] = useState<{
    basis: WorkbookSnapshot; column: number; header: string; textColumn: boolean; values: readonly FilterValue[];
    colors: FilterColorOptions; selected: readonly string[]; activeCondition?: FilterCondition;
    hasColumnFilter: boolean; anchor: { x: number; y: number };
  }>();
  const [customFilterDialog, setCustomFilterDialog] = useState<{
    basis: WorkbookSnapshot; column: number; header: string; textColumn: boolean;
    initialCondition?: Extract<FilterCondition, { readonly kind: 'custom' }>;
    initialFirstOp: FilterComparisonOp; initialSecondOp?: FilterComparisonOp;
  }>();
  const [top10FilterDialog, setTop10FilterDialog] = useState<{
    basis: WorkbookSnapshot; column: number; header: string;
    initialCondition?: Extract<FilterCondition, { readonly kind: 'top10' }>;
  }>();
  const [searchDialog, setSearchDialog] = useState<{ replace: boolean; sheetId: string }>();
  const [searchHistory, setSearchHistory] = useState<SearchHistory>(emptySearchHistory);
  const [searchLook, setSearchLook] = useState<SearchLook>('values');
  const [zoomDialog, setZoomDialog] = useState(false);
  const [insertFunctionDialog, setInsertFunctionDialog] = useState<{ category: InsertFunctionFilter }>();
  const [functionArgsDialog, setFunctionArgsDialog] = useState<{
    readonly name: NativeFunction;
    readonly target: CellReference;
    readonly values: readonly string[];
    readonly activeIndex: number;
  }>();
  const recentFunctions = useMemo(
    () => sanitizeRecentFunctions(preferences.recentFunctions),
    [preferences.recentFunctions],
  );
  const textOrder = useMemo(() => localeTextOrder(locale), [locale]);
  const usedNumberCodes = useMemo(() => [...new Set(formatDraft?.basis.document.sheets.flatMap(item => [
    ...item.cells.flatMap(cell => cell.style?.numberFormat ?? []),
    ...item.rows.flatMap(dim => dim.style?.numberFormat ?? []),
    ...item.columns.flatMap(dim => dim.style?.numberFormat ?? []),
  ]))], [formatDraft]);
  const renaming = useRef(false);
  const sheet = sheets.find(candidate => candidate.id === activeSheetId && !candidate.hidden) ?? sheets.find(candidate => !candidate.hidden) ?? sheets[0]!;
  const visibleSheets = sheets.filter(candidate => !candidate.hidden);
  const hiddenSheetCount = sheets.length - visibleSheets.length;
  const activeSheetIdRef = useRef<DocumentId>(sheet.id);
  useEffect(() => { activeSheetIdRef.current = sheet.id; }, [sheet.id]);
  useEffect(() => {
    const el = sheetTabsRef.current;
    if (!el) return;
    const measure = () => setSheetTabsOverflow(el.scrollWidth > el.clientWidth + 1);
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(el);
    if (el.parentElement) observer.observe(el.parentElement);
    if (sheetStripRef.current) observer.observe(sheetStripRef.current);
    return () => observer.disconnect();
  }, [visibleSheets.length, tabPaneRatio]);
  useEffect(() => {
    const el = sheetTabsRef.current;
    if (!el) return;
    const activeTab = el.querySelector<HTMLElement>('[aria-current="true"]');
    if (!activeTab) return;
    const leftEdge = activeTab.offsetLeft;
    const rightEdge = leftEdge + activeTab.offsetWidth;
    if (leftEdge < el.scrollLeft) el.scrollLeft = leftEdge;
    else if (rightEdge > el.scrollLeft + el.clientWidth) el.scrollLeft = rightEdge - el.clientWidth;
  }, [sheet.id, tabPaneRatio, visibleSheets.length]);
  const sheetIndex = visibleSheets.indexOf(sheet);
  const borderTool = tool?.sessionId === snapshot.sessionId && tool.sheetId === sheet.id ? tool : undefined;
  const borderEditor = useMemo(() => formatDraft?.ranges.length === 1 ?
    inspectBorders(formatDraft.basis, formatDraft.ranges[0]!) : undefined, [formatDraft]);
  const selected = selections.get(sheet.id) ?? defaultSelection;
  const sheetFiltered = useMemo(() => filteredRows(sheet), [sheet]);
  const hiddenRowIndexes = useMemo(() => hiddenIndexes(sheet.rows), [sheet.rows]);
  const hiddenColumnIndexes = useMemo(() => hiddenIndexes(sheet.columns), [sheet.columns]);
  const selection = useMemo(() => {
    const row = visibleIndex(selected.anchor.row, hiddenRowIndexes, worksheetViewport.rows, sheetFiltered);
    const column = visibleIndex(selected.anchor.column, hiddenColumnIndexes, worksheetViewport.columns);
    return mergeSelection(sheet, row === selected.anchor.row && column === selected.anchor.column ? selected : singleSelection({ row, column }));
  }, [selected, sheet, hiddenRowIndexes, hiddenColumnIndexes, sheetFiltered]);
  const stats = useMemo(() => selectionStatistics(sheet, selectionAreas(selection), sheetFiltered), [sheet, selection, sheetFiltered]);
  const activeTarget = { sheetId: sheet.id, ...selection.anchor };
  const pythonExecution = usePythonExecution(session, locale,
    snapshot => setSnapshot(snapshot), paused => scheduler.current?.setSuspended(paused));
  const python = usePythonEditor({ session, changed: compound => workbookChanged(compound) });
  const [pythonOpen, setPythonOpen] = useState(false);
  const [pythonTrustPrompt, setPythonTrustPrompt] = useState<{ target: PythonAnchorTarget; all?: boolean }>();
  const [pendingFigureOwner, setPendingFigureOwner] = useState<string>();
  const [figureStatus, setFigureStatus] = useState<{ readonly ownerId: string; readonly message: string }>();
  const [pendingFigureResize, setPendingFigureResize] = useState<PendingFigureResize>();
  const trustedPythonSession = useRef<string | undefined>(undefined);
  const [pythonHiddenFor, setPythonHiddenFor] = useState<string>();
  const [pythonWidth, setPythonWidth] = useState(380);
  const [pythonPick, setPythonPick] = useState<{ readonly sheetId: string; readonly area: Area }>();
  const pythonResize = useRef<{ readonly id: number; readonly startX: number; readonly startWidth: number } | undefined>(undefined);
  const pythonTarget = useMemo(() => pythonAnchorAt(snapshot, sheet.id, selection.anchor),
    [snapshot, sheet.id, selection.anchor.row, selection.anchor.column]);
  const pythonTargetKey = pythonTarget ? pythonTarget.sheetId + ':' + pythonTarget.cellId : undefined;
  const pythonPanelTarget = python.context ? pythonAnchorAt(snapshot, python.context.sheetId, python.context) : undefined;
  const pythonPanelCell = pythonPanelTarget && snapshot.document.sheets.find(item => item.id === pythonPanelTarget.sheetId)?.cells
    .find(cell => cell.id === pythonPanelTarget.cellId);
  const pythonBlock = pythonPanelCell?.content.kind === 'python' ? pythonPanelCell.content.block : undefined;
  const worksheetFigures = useMemo<readonly WorksheetFigure[]>(() => snapshot.document.sheets.flatMap(sourceSheet =>
    sourceSheet.cells.flatMap(cell => {
      if (cell.content.kind !== 'python' || !cell.content.block?.lastFigure) return [];
      const block = cell.content.block;
      return (block.placements ?? []).filter(placement => placement.sheetId === sheet.id).map(placement => ({
        ownerId: block.id, figure: block.lastFigure!, placement, label: `Figure from ${sourceSheet.name}!${address(cell)}`,
      }));
    })), [snapshot.document.sheets, sheet.id]);
  const pendingFigure = useMemo(() => {
    if (!pendingFigureOwner) return undefined;
    for (const sourceSheet of snapshot.document.sheets) for (const cell of sourceSheet.cells) {
      if (cell.content.kind === 'python' && cell.content.block?.id === pendingFigureOwner && cell.content.block.lastFigure) {
        return { ownerId: pendingFigureOwner, figure: cell.content.block.lastFigure };
      }
    }
    return undefined;
  }, [snapshot.document, pendingFigureOwner]);
  useEffect(() => {
    if (pendingFigureOwner && !pendingFigure) setPendingFigureOwner(undefined);
  }, [pendingFigureOwner, pendingFigure]);
  const panelFigureStatus = pythonBlock && figureStatus?.ownerId === pythonBlock.id ? figureStatus.message : undefined;
  const pythonInputFresh = useMemo(() => {
    if (!pythonPanelTarget || !pythonPanelCell || pythonPanelCell.content.kind !== 'python' || !pythonBlock?.hasResult ||
        !pythonBlock.inputFingerprint || pythonBlock.status !== 'succeeded') return false;
    try {
      return buildPythonInputs(snapshot, { sheetId: pythonPanelTarget.sheetId, row: pythonPanelTarget.row,
        column: pythonPanelTarget.column, blockId: pythonPanelTarget.blockId, source: pythonPanelCell.content.source },
      calculation.stale).fingerprint === pythonBlock.inputFingerprint;
    } catch { return false; }
  }, [snapshot, pythonPanelTarget?.sheetId, pythonPanelTarget?.cellId, pythonPanelTarget?.blockId,
    pythonBlock, pythonPanelCell, calculation.stale]);
  const pythonExecutionState = pythonExecution.state;
  const calculatingCells = useMemo(() => new Set([
    ...calculation.calculating,
    ...(pythonExecutionState?.running ? pythonExecutionState.calculatingCellIds ?? [] : []),
    ...(pythonExecutionState?.running && pythonExecutionState.currentCellId ? [pythonExecutionState.currentCellId] : []),
  ]), [calculation.calculating, pythonExecutionState?.running, pythonExecutionState?.calculatingCellIds,
    pythonExecutionState?.currentCellId]);
  const pythonResultExecution = pythonPanelTarget && pythonExecutionState?.key === pythonPanelTarget.sheetId + ':' + pythonPanelTarget.cellId
    ? pythonExecutionState : undefined;
  useEffect(() => {
    if (pythonTargetKey && pythonTargetKey === pythonHiddenFor) return;
    if (pythonHiddenFor) setPythonHiddenFor(undefined);
    // A cross-sheet xl pick keeps the original anchor even though another sheet is active.
    if (python.context && python.wantsReference() && python.context.sheetId !== sheet.id) return;
    python.sync(pythonTarget);
    if (pythonTarget) setPythonOpen(true);
  }, [pythonTarget, pythonTargetKey, pythonHiddenFor, python.sync, python.context, python.wantsReference]);
  const focusGrid = () => {
    if (chartSheetViewRef.current) chartSheetViewRef.current.focus();
    else worksheet.current?.focus();
  };
  useEffect(() => {
    if (!backstageOpen && (document.activeElement === document.body || document.activeElement === document.documentElement)) {
      if (chartSheetViewRef.current) chartSheetViewRef.current.focus();
      else worksheet.current?.focus();
    }
  }, []);
  const scheduleFocusGrid = () => {
    const origin = document.activeElement;
    requestAnimationFrame(() => {
      const current = document.activeElement;
      if (current && current !== origin && current !== document.body && current !== document.documentElement) return;
      if (chartSheetViewRef.current) chartSheetViewRef.current.focus();
      else worksheet.current?.focus();
    });
  };
  const [formulaCorrection, setFormulaCorrection] = useState<FormulaCorrectionPrompt | null>(null);
  const editing = useWorksheetEditing(session, (compound, history) => workbookChanged(compound, history), separator, locale, makeId, focusGrid, (surface, reset) => {
    const el = root.current?.querySelector<HTMLElement>('[data-cell-editor="' + surface + '"]');
    if (!el) return;
    if (reset && document.activeElement === el) el.blur();
    el.focus({ preventScroll: true });
    if (!reset) return;
    if (el instanceof HTMLTextAreaElement) el.setSelectionRange(el.value.length, el.value.length);
    else restoreEditorSelectionOffsets(el, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER);
  }, handlers => setValidationViolation(handlers), (sheetId, range, resume) => {
    setUnlockRangeDialog({ sheetId, range, resume });
  }, preferences.autoDecimalEnabled ? (preferences.autoDecimalPlaces ?? 2) : undefined, editingSeparators, preferences.useSystemSeparators !== false, prompt => setFormulaCorrection(prompt));

  const tables = useMemo(() => tablesOnSheet(snapshot.document, sheet.id), [snapshot.document, sheet.id]);
  const activeTable = useMemo(() => tables.find(t => extentContains(t.area, selection.anchor)), [tables, selection.anchor]);
  const [definitionDraft, setDefinitionDraft] = useState<DefinitionDraft | undefined>();
  const [tableStyleDialog, setTableStyleDialog] = useState<{
    readonly mode: 'new' | 'modify' | 'duplicate';
    readonly initialStyle?: CustomTableStyle;
  } | undefined>(undefined);
  const [pivotStyleDialog, setPivotStyleDialog] = useState<{
    readonly mode: 'new' | 'modify' | 'duplicate';
    readonly initialStyle?: CustomPivotStyle;
  } | undefined>(undefined);
  const [goToDialogOpen, setGoToDialogOpen] = useState(false);
  const [goToSpecialDialogOpen, setGoToSpecialDialogOpen] = useState(false);
  const [goToHistory, setGoToHistory] = useState<readonly string[]>([]);
  const pendingTableStyleRef = useRef<TableStyleId | undefined>(undefined);
  const [cellStyleDialog, setCellStyleDialog] = useState<{
    readonly mode: 'new' | 'modify' | 'duplicate';
    readonly initialStyle?: CustomCellStyle;
  } | undefined>(undefined);
  const [nameManagerOpen, setNameManagerOpen] = useState(false);
  const [pickedManagerExtent, setPickedManagerExtent] = useState<string | undefined>();
  const [namePreviewRefersTo, setNamePreviewRefersTo] = useState<string | undefined>();
  const [applyNamesOpen, setApplyNamesOpen] = useState(false);
  const [createFromSelectionOpen, setCreateFromSelectionOpen] = useState<CreateFromSelectionOptions | undefined>();
  const [pasteNameState, setPasteNameState] = useState<{
    readonly editingFormula: boolean;
    readonly selection?: { readonly start: number; readonly end: number };
  } | undefined>();
  const [quickCfDraft, setQuickCfDraft] = useState<QuickConditionalFormatDraft | undefined>();
  const [cfCustomFormatState, setCfCustomFormatState] = useState<{
    readonly style: CellStyle | undefined;
    readonly onApplied: (dxf: CellStyle) => void;
  } | undefined>();
  const [manageCfOpen, setManageCfOpen] = useState(false);
  const [editCfRuleState, setEditCfRuleState] = useState<{
    readonly mode: 'new' | 'edit';
    readonly sheetId: DocumentId;
    readonly areas: readonly CellExtent[];
    readonly initialRule?: ConditionalFormatRule;
    readonly initialPreset?: EditRuleInitialPreset;
    readonly onDone: (input: ConditionalFormatRuleInput) => void;
  } | undefined>();
  const [previewCfInput, setPreviewCfInput] = useState<ConditionalFormatRuleInput | undefined>();
  const [rangePicker, setRangePicker] = useState<{
    initial: string;
    multiArea?: boolean;
    axisMode?: 'rows' | 'columns';
    onDone: (result: string | null) => void;
  }>();
  const [createPivotDraft, setCreatePivotDraft] = useState<{
    readonly sourceText: string;
    readonly placement: PivotPlacement;
    readonly locationText: string;
    readonly createPivotChartAfter?: boolean;
  }>();
  const [createSparklineDraft, setCreateSparklineDraft] = useState<{
    readonly type: SparklineType;
    readonly dataText: string;
    readonly locationText: string;
  }>();
  const [validationCircleSheets, setValidationCircleSheets] = useState<ReadonlySet<string>>(() => new Set());
  const [editingComment, setEditingComment] = useState<EditingCommentState | undefined>(undefined);
  const [previewedComment, setPreviewedComment] = useState<{ readonly sheetId: DocumentId; readonly row: number; readonly column: number } | undefined>(undefined);
  const [showAllComments, setShowAllComments] = useState(false);
  const [auditArrows, setAuditArrows] = useState<readonly AuditArrow[]>([]);
  const [watchWindowOpen, setWatchWindowOpen] = useState(false);
  const [watchEntries, setWatchEntries] = useState<readonly WatchEntry[]>([]);
  const [evaluateFormulaTarget, setEvaluateFormulaTarget] = useState<CellReference>();
  const [errorCheckingOpen, setErrorCheckingOpen] = useState(false);
  const [circularWarningOpen, setCircularWarningOpen] = useState(false);
  const prevCircularKeysRef = useRef<ReadonlySet<string>>(new Set());
  const prevCircularWorkbookIdRef = useRef<string>(snapshot.document.id);
  const [addWatchOpen, setAddWatchOpen] = useState(false);
  const [auditJumpTargets, setAuditJumpTargets] = useState<readonly CrossSheetLink[]>();
  const [ignoredErrors, setIgnoredErrors] = useState<ReadonlyMap<string, string>>(() => new Map());
  const circularReferences = useMemo(
    () => findCircularReferences(snapshot.document),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [snapshot.document.sheets, snapshot.document.names],
  );
  const circularStatus = useMemo(() => {
    if (circularReferences.length === 0) return '';
    const onSheet = circularReferences.find(c => c.target.sheetId === sheet.id);
    const first = onSheet ?? circularReferences[0]!;
    const label = onSheet ? formatAuditCellAddress(first.target) : first.address;
    return `Circular References: ${label}`;
  }, [circularReferences, sheet.id]);
  useEffect(() => {
    const currentKeys = new Set(circularReferences.map(c => `${c.target.sheetId}:${c.target.row}:${c.target.column}`));
    if (prevCircularWorkbookIdRef.current !== snapshot.document.id) {
      prevCircularWorkbookIdRef.current = snapshot.document.id;
      prevCircularKeysRef.current = currentKeys;
      setCircularWarningOpen(false);
      return;
    }
    let added = false;
    for (const key of currentKeys) {
      if (!prevCircularKeysRef.current.has(key)) {
        added = true;
        break;
      }
    }
    prevCircularKeysRef.current = currentKeys;
    if (added) {
      setCircularWarningOpen(true);
    } else {
      setAuditArrows(current => {
        if (!current.some(arrow => arrow.id.startsWith('circular:'))) return current;
        const preserved = current.filter(arrow => !arrow.id.startsWith('circular:'));
        if (currentKeys.size === 0) return preserved;
        const nextCircular = traceCircularReferenceArrows(snapshot.document);
        const seen = new Set(preserved.map(arrow => arrow.id));
        return [...preserved, ...nextCircular.filter(arrow => !seen.has(arrow.id))];
      });
    }
  }, [circularReferences, snapshot.document]);
  const [hyperlinkDialog, setHyperlinkDialog] = useState<{
    readonly sheetId: DocumentId;
    readonly anchor: Coordinate;
    readonly extents: readonly CellExtent[];
    readonly existingLink?: CellHyperlink;
    readonly initialDisplayText: string;
    readonly displayTextDisabled: boolean;
  } | undefined>(undefined);
  const [openHyperlinkTarget, setOpenHyperlinkTarget] = useState<string | undefined>(undefined);
  const [validationDialogDraft, setValidationDialogDraft] = useState<{
    readonly sheetId: DocumentId;
    readonly areas: readonly CellExtent[];
    readonly draft: DataValidationDraft;
  }>();
  const [validationViolation, setValidationViolation] = useState<ValidationViolationHandlers>();
  const [editSparklineDraft, setEditSparklineDraft] = useState<{
    readonly mode: 'group' | 'single';
    readonly groupId: DocumentId;
    readonly location: Coordinate;
    readonly dataText: string;
    readonly locationText: string;
  }>();
  const [hiddenEmptySparklineGroupId, setHiddenEmptySparklineGroupId] = useState<DocumentId>();
  const [dateAxisSparklineDraft, setDateAxisSparklineDraft] = useState<{
    readonly groupId: DocumentId;
    readonly dateText: string;
  }>();
  const [customAxisSparklineDraft, setCustomAxisSparklineDraft] = useState<{
    readonly groupId: DocumentId;
    readonly bound: 'min' | 'max';
    readonly initialValue: number | undefined;
  }>();
  const [pivotFieldListOpen, setPivotFieldListOpen] = useState(true);
  const [pivotPaneWidth, setPivotPaneWidth] = useState(310);
  const pivotResize = useRef<{ readonly id: number; readonly startX: number; readonly startWidth: number } | undefined>(undefined);
  const [fieldSettingsModal, setFieldSettingsModal] = useState<{
    readonly pivotId: DocumentId;
    readonly request: FieldSettingsRequest;
  }>();
  const [sortByValueModal, setSortByValueModal] = useState<{
    readonly pivotId: DocumentId;
    readonly context: PivotCellSortContext;
  }>();
  const [pivotAxisFilterModal, setPivotAxisFilterModal] = useState<{
    readonly pivotId: DocumentId;
    readonly area: 'rows' | 'columns';
    readonly fieldName: string;
    readonly mode: 'topN' | 'value' | 'label';
  }>();
  const [pivotGroupModal, setPivotGroupModal] = useState<{
    readonly pivotId: DocumentId;
    readonly area: 'rows' | 'columns';
    readonly fieldName: string;
  }>();
  const [pivotOptionsOpen, setPivotOptionsOpen] = useState(false);
  const [calculatedFieldDialogOpen, setCalculatedFieldDialogOpen] = useState(false);
  const [insertSlicersOpen, setInsertSlicersOpen] = useState(false);
  const [selectedSlicerId, setSelectedSlicerId] = useState<DocumentId | undefined>(undefined);
  const [selectedSlicerIds, setSelectedSlicerIds] = useState<readonly DocumentId[]>([]);
  const [reportConnectionsSlicerId, setReportConnectionsSlicerId] = useState<DocumentId | undefined>(undefined);
  const [slicerSettingsId, setSlicerSettingsId] = useState<DocumentId | undefined>(undefined);
  const [slicerStyleModal, setSlicerStyleModal] = useState<{
    readonly mode: 'new' | 'modify' | 'duplicate';
    readonly initialStyle?: CustomSlicerStyle;
  } | undefined>(undefined);
  const [insertTimelinesOpen, setInsertTimelinesOpen] = useState(false);
  const [selectedTimelineId, setSelectedTimelineId] = useState<DocumentId | undefined>(undefined);
  const [selectedTimelineIds, setSelectedTimelineIds] = useState<readonly DocumentId[]>([]);
  const [reportConnectionsTimelineId, setReportConnectionsTimelineId] = useState<DocumentId | undefined>(undefined);
  const [filterConnectionsPivotId, setFilterConnectionsPivotId] = useState<DocumentId | undefined>(undefined);
  const [timelineStyleModal, setTimelineStyleModal] = useState<{
    readonly mode: 'new' | 'modify' | 'duplicate';
    readonly initialStyle?: CustomTimelineStyle;
  } | undefined>(undefined);
  const [formatFilterObjectPane, setFormatFilterObjectPane] = useState<{
    readonly kind: 'slicer' | 'timeline';
    readonly id: DocumentId;
    readonly section: FormatFilterObjectSection;
    readonly seq: number;
  } | undefined>(undefined);
  const openFilterObjectPane = (kind: 'slicer' | 'timeline', id: DocumentId, section: FormatFilterObjectSection) => {
    setFormatChartPaneOpen(false);
    setFormatPicturePane(undefined);
    setFormatShapePane(undefined);
    setFormatInkPane(undefined);
    setSelectionPaneOpen(false);
    setPivotFieldListOpen(false);
    setFormatFilterObjectPane(cur => ({
      kind,
      id,
      section,
      seq: (cur?.seq ?? 0) + 1,
    }));
  };
  const [pivotContextMenu, setPivotContextMenu] = useState<{
    readonly x: number;
    readonly y: number;
    readonly pivotId: DocumentId;
    readonly coord: Coordinate;
  }>();
  const [changePivotSourceDraft, setChangePivotSourceDraft] = useState<{
    readonly pivotId: DocumentId;
    readonly sourceText: string;
  }>();
  const [movePivotDraft, setMovePivotDraft] = useState<{
    readonly pivotId: DocumentId;
    readonly placement: PivotPlacement;
    readonly locationText: string;
  }>();
  const [pivotFilterMenu, setPivotFilterMenu] = useState<{
    readonly pivotId: DocumentId;
    readonly kind: 'reportFilter' | 'rowLabel' | 'colLabel';
    readonly fieldNames: readonly string[];
    readonly anchor: { readonly x: number; readonly y: number };
  }>();
  const activePivot = useMemo(
    () => findPivotAt(snapshot.document, { sheetId: sheet.id, row: selection.anchor.row, column: selection.anchor.column }),
    [snapshot.document, sheet.id, selection.anchor.row, selection.anchor.column],
  );
  const activeSparkline = useMemo(
    () => findSparklineAt(sheet, selection.anchor) ?? findSparklineInExtents(sheet.sparklineGroups, selectedCellExtents(selection)),
    [sheet, selection],
  );
  const activePivotField = useMemo(
    () => activePivot
      ? resolveActivePivotField(snapshot.document, activePivot, { sheetId: sheet.id, row: selection.anchor.row, column: selection.anchor.column })
      : undefined,
    [activePivot, snapshot.document, sheet.id, selection.anchor.row, selection.anchor.column],
  );
  const pivotOverlays = useMemo(
    () => computePivotOverlays(snapshot.document, sheet.id),
    [snapshot.document, sheet.id],
  );
  const pivotOpen = Boolean(activePivot && pivotFieldListOpen);
  const settingsPivot = fieldSettingsModal
    ? snapshot.document.pivots?.find(item => item.id === fieldSettingsModal.pivotId)
    : undefined;
  const optionsPivot = pivotOptionsOpen ? activePivot : undefined;
  const menuPivot = pivotFilterMenu
    ? snapshot.document.pivots?.find(item => item.id === pivotFilterMenu.pivotId)
    : undefined;
  useEffect(() => {
    if (activePivot?.id) setPivotFieldListOpen(true);
    else setPivotOptionsOpen(false);
  }, [activePivot?.id]);

  useEffect(() => {
    let live = true;
    const lease = workspaceLease.current!;
    void (async () => {
      try {
        const loadedPreferences = await localStore.loadPreferences();
        const [recent, recoveries] = await Promise.all([
          localStore.listRecent(loadedPreferences.recentWorkbooksLimit ?? defaultRecentWorkbooksLimit),
          localStore.listRecoveries(),
        ]);
        if (!live) return;
        setPreferences(loadedPreferences);
        setView(current => ({
          ...loadedPreferences.view,
          zoom: sheetZoomScalesRef.current.has(activeSheetIdRef.current) ? current.zoom : loadedPreferences.view.zoom,
          workbookView: sheetWorkbookViewsRef.current.has(activeSheetIdRef.current) ? current.workbookView : 'normal',
        }));
        setSearchHistory(loadedPreferences.searchHistory);
        setSearchLook(loadedPreferences.searchLook);
        setRecentWorkbooks(recent);
        const blankId = session.active.id;
        if (!await lease.switchTo(blankId)) {
          setWorkspaceConflict(blankId);
          return;
        }
        const recovery = initialWorkbook ? undefined : recoveries[0];
        const hasNewWorkbookDefaults = Boolean(
          (loadedPreferences.defaultFontFamily && loadedPreferences.defaultFontFamily !== defaultWorkbookFontFamily) ||
          (loadedPreferences.defaultFontSize !== undefined && loadedPreferences.defaultFontSize !== defaultWorkbookFontSize) ||
          (loadedPreferences.defaultSheetView && loadedPreferences.defaultSheetView !== 'normal') ||
          (loadedPreferences.defaultSheetCount !== undefined && loadedPreferences.defaultSheetCount !== defaultWorkbookSheetCount),
        );
        if (!initialWorkbook && !recovery && session.capture().authoredRevision === 0 && hasNewWorkbookDefaults) {
          const freshDoc = {
            ...newWorkbook(makeId, newWorkbookOptionsFromPreferences(loadedPreferences)),
            id: blankId,
          };
          const basis = session.capture();
          if (session.tryAdopt(basis, freshDoc, true)) {
            resetWorkbookUi(freshDoc);
          }
          const initialSheet = freshDoc.sheets.find(item => !item.hidden) ?? freshDoc.sheets[0];
          const initialViewMode = initialSheet?.pageSetup?.viewMode ?? 'normal';
          setView(current => (
            sheetWorkbookViewsRef.current.has(activeSheetIdRef.current) || current.workbookView === initialViewMode
              ? current
              : { ...current, workbookView: initialViewMode }
          ));
        }
        if (recovery) {
          if (!await acquireRecoveryLease(lease, recovery.workbookId)) {
            setFileMessage({ title: 'Recovery already open', message: 'This workbook is open in another tab. That tab owns the recovery copy; your current workbook was kept.' });
            return;
          }
          const saved = await localStore.getWorkspace(recovery.workbookId);
          if (saved && saved.updatedAt >= recovery.savedAt) {
            await localStore.clearRecovery(recovery.workbookId, lease.owner);
            await lease.switchTo(blankId);
          } else if (live) {
            setPendingRecovery(recovery);
          }
        }
      } catch (error) {
        if (live) {
          const message = error instanceof Error ? error.message : String(error);
          setStorageError(message);
          setFileStatus('Browser-local storage is unavailable. Use Export to download a backup.');
        }
      } finally {
        if (live) setPreferencesReady(true);
      }
    })();
    return () => {
      live = false;
      void lease.release().catch(() => {});
    };
  }, [initialWorkbook, localStore, session]);

  useEffect(() => {
    if (!preferencesReady) return;
    const timer = window.setTimeout(() => {
      void localStore.savePreferences(preferences).then(() => setStorageError(current =>
        current.startsWith('Local settings could not be saved.') ? '' : current)).catch(error => {
        const message = error instanceof Error ? error.message : String(error);
        setStorageError('Local settings could not be saved. Changes apply for this session. ' + message);
      });
    }, 250);
    return () => window.clearTimeout(timer);
  }, [localStore, preferences, preferencesReady]);

  useEffect(() => {
    if (preferencesReady) pythonExecution.setAutomatic(preferences.pythonCalculation === 'automatic');
  }, [preferencesReady, preferences.pythonCalculation, pythonExecution.setAutomatic]);

  useEffect(() => {
    if (!preferencesReady || preferences.view === view) return;
    setPreferences(current => current.view === view ? current : { ...current, view });
  }, [preferences.view, preferencesReady, view]);

  useEffect(() => {
    if (!preferencesReady || preferences.searchHistory.find === searchHistory.find &&
        preferences.searchHistory.replace === searchHistory.replace) return;
    setPreferences(current => current.searchHistory.find === searchHistory.find &&
      current.searchHistory.replace === searchHistory.replace ? current : { ...current, searchHistory });
  }, [preferences.searchHistory.find, preferences.searchHistory.replace, preferencesReady, searchHistory]);

  useEffect(() => {
    if (!preferencesReady || preferences.searchLook === searchLook) return;
    setPreferences(current => current.searchLook === searchLook ? current : { ...current, searchLook });
  }, [preferences.searchLook, preferencesReady, searchLook]);

  useEffect(() => {
    const beforeUnload = (event: globalThis.BeforeUnloadEvent) => {
      if (!session.isDirty) return;
      event.preventDefault();
      event.returnValue = '';
    };
    const suspend = () => { void workspaceLease.current?.suspend().catch(() => {}); };
    const resume = () => { void workspaceLease.current?.resume().catch(() => {}); };
    window.addEventListener('beforeunload', beforeUnload);
    window.addEventListener('pagehide', suspend);
    window.addEventListener('pageshow', resume);
    return () => {
      window.removeEventListener('beforeunload', beforeUnload);
      window.removeEventListener('pagehide', suspend);
      window.removeEventListener('pageshow', resume);
    };
  }, [session, snapshot]);

  useEffect(() => {
    lastInteractionAt.current = performance.now();
  }, [selection, editing.draft]);

  useEffect(() => {
    const markActivity = () => {
      lastInteractionAt.current = performance.now();
    };
    const onPointerDown = () => {
      pointerActiveRef.current = true;
      lastInteractionAt.current = performance.now();
    };
    const onPointerUp = () => {
      pointerActiveRef.current = false;
      lastInteractionAt.current = performance.now();
    };
    const opts: AddEventListenerOptions = { passive: true, capture: true };
    window.addEventListener('pointerdown', onPointerDown, opts);
    window.addEventListener('pointerup', onPointerUp, opts);
    window.addEventListener('pointercancel', onPointerUp, opts);
    window.addEventListener('keydown', markActivity, opts);
    window.addEventListener('wheel', markActivity, opts);
    return () => {
      window.removeEventListener('pointerdown', onPointerDown, true);
      window.removeEventListener('pointerup', onPointerUp, true);
      window.removeEventListener('pointercancel', onPointerUp, true);
      window.removeEventListener('keydown', markActivity, true);
      window.removeEventListener('wheel', markActivity, true);
    };
  }, []);

  useEffect(() => {
    if (!preferencesReady || !session.isDirty || workspaceConflict || pendingRecovery ||
        workspaceLease.current?.activeId !== snapshot.document.id) return;
    const captured = snapshot;
    const epoch = ++recoveryEpoch.current;
    const scheduledAt = performance.now();
    let live = true;
    let timer = 0;
    let started = false;
    const writeNow = () => {
      if (started || !live) return;
      started = true;
      window.clearTimeout(timer);
      void (async () => {
        try {
          const packageBlob = await saveNativePackage(captured.document, { verify: false });
          if (!live || epoch !== recoveryEpoch.current || !session.isCurrent(captured) || !session.isDirty) return;
          await localStore.writeRecovery({
            id: 'recovery:' + captured.document.id,
            workbookId: captured.document.id,
            name: activeFile.name,
            package: packageBlob,
            savedAt: Date.now(),
            revision: captured.authoredRevision,
          }, workspaceLease.current!.owner);
          if (live && epoch === recoveryEpoch.current) setRecoveryStatus('Local recovery copy updated.');
        } catch (error) {
          if (!live || epoch !== recoveryEpoch.current) return;
          const message = error instanceof Error ? error.message : String(error);
          setStorageError('Local recovery is unavailable. Export a backup to keep a portable copy. ' + message);
        }
      })();
    };
    const runRecovery = () => {
      if (!live || started) return;
      if (pointerActiveRef.current) {
        timer = window.setTimeout(runRecovery, 250);
        return;
      }
      const now = performance.now();
      const idleFor = now - lastInteractionAt.current;
      const waited = now - scheduledAt;
      if (idleFor < 400 && waited < 5000) {
        timer = window.setTimeout(runRecovery, Math.max(100, Math.min(400 - idleFor, 5000 - waited)));
        return;
      }
      writeNow();
    };
    const flushOnHide = () => {
      if (document.visibilityState === 'hidden') writeNow();
    };
    timer = window.setTimeout(runRecovery, 400);
    window.addEventListener('pagehide', writeNow);
    document.addEventListener('visibilitychange', flushOnHide);
    return () => {
      live = false;
      window.clearTimeout(timer);
      window.removeEventListener('pagehide', writeNow);
      document.removeEventListener('visibilitychange', flushOnHide);
    };
  }, [activeFile.name, localStore, pendingRecovery, preferencesReady, session, snapshot, workspaceConflict]);

  function askReplacement(): Promise<ReplacementChoice> {
    return new Promise(resolve => {
      replacementResolver.current = resolve;
      setReplacementPrompt(true);
    });
  }

  function chooseReplacement(choice: ReplacementChoice) {
    const resolve = replacementResolver.current;
    replacementResolver.current = undefined;
    setReplacementPrompt(false);
    resolve?.(choice);
  }

  function askSaveAsName(purpose: 'browser-save' | 'local-save-as' = 'local-save-as'): Promise<string | null> {
    return new Promise(resolve => {
      saveAsResolver.current = resolve;
      setSaveNamePurpose(purpose);
      setSaveAsOpen(true);
    });
  }

  function finishSaveAsName(name: string | null) {
    const resolve = saveAsResolver.current;
    saveAsResolver.current = undefined;
    setSaveAsOpen(false);
    resolve?.(name);
  }

  function newWorkbookOptionsFromPreferences(prefs: LocalWorkspacePreferences): NewWorkbookOptions {
    return {
      defaultFontFamily: prefs.defaultFontFamily ?? defaultWorkbookFontFamily,
      defaultFontSize: prefs.defaultFontSize ?? defaultWorkbookFontSize,
      defaultSheetView: prefs.defaultSheetView ?? 'normal',
      sheetCount: prefs.defaultSheetCount ?? defaultWorkbookSheetCount,
    };
  }

  function askOptions(initialCategory: OptionsCategory = 'general'): Promise<OptionsApplyPayload | null> {
    return new Promise(resolve => {
      optionsResolver.current = resolve;
      setOptionsInitialCategory(initialCategory);
      setOptionsOpen(true);
    });
  }

  function applyOptionsPayload(options: OptionsApplyPayload) {
    scheduler.current?.setMode(options.nativeCalculation);
    calculationModeRef.current = options.nativeCalculation;
    pythonExecution.setAutomatic(options.pythonCalculation === 'automatic');
    const prevRecentLimit = preferences.recentWorkbooksLimit ?? defaultRecentWorkbooksLimit;
    const {
      showFormulaBar: nextFormulaBar,
      sheetDisplayOptions: nextSheetDisplays,
      ...prefOptions
    } = options;
    for (const [sheetId, display] of Object.entries(nextSheetDisplays)) {
      recordSheetDisplayPatch(sheetId, {
        headings: display.headings,
        gridlines: display.gridlines,
        showFormulas: display.showFormulas,
        gridlineColor: display.gridlineColor,
      });
    }
    const activeDisplay = nextSheetDisplays[activeSheetIdRef.current];
    setView(current => ({
      ...current,
      formulaBar: nextFormulaBar,
      ...(activeDisplay ? {
        headings: activeDisplay.headings,
        gridlines: activeDisplay.gridlines,
        showFormulas: activeDisplay.showFormulas,
        gridlineColor: activeDisplay.gridlineColor,
      } : {}),
    }));
    setPreferences(current => ({
      ...current,
      ...prefOptions,
      view: {
        ...current.view,
        formulaBar: nextFormulaBar,
      },
    }));
    if (options.recentWorkbooksLimit !== prevRecentLimit) {
      void refreshRecent(options.recentWorkbooksLimit);
    }
    setFileStatus('Preferences saved.');
  }

  function finishOptions(options: OptionsApplyPayload | null) {
    const resolve = optionsResolver.current;
    optionsResolver.current = undefined;
    setCustomListsModalOpen(false);
    setOptionsOpen(false);
    resolve?.(options);
  }

  function workbookChanged(compound: boolean, history = false) {
    if (history) pythonExecution.historyRestored();
    else if (pythonExecution.changed(compound)) scheduler.current?.setSuspended(true);
    scheduler.current?.changed(compound);
  }

  function askXlsxReport(title: string, issues: readonly ExchangeIssue[]): Promise<ReportChoice> {
    return new Promise(resolve => {
      xlsxReportResolver.current = resolve;
      setXlsxReport({ title, issues });
    });
  }

  function finishXlsxReport(choice: ReportChoice) {
    const resolve = xlsxReportResolver.current;
    xlsxReportResolver.current = undefined;
    setXlsxReport(undefined);
    resolve?.(choice);
  }
  function askCsvImport(fileName: string, bytes: Uint8Array): Promise<CsvImportOptions | null> {
    return new Promise(resolve => {
      csvImportResolver.current = resolve;
      setCsvImportRequest({ fileName, bytes });
    });
  }
  function finishCsvImport(options: CsvImportOptions | null) {
    const resolve = csvImportResolver.current;
    csvImportResolver.current = undefined;
    setCsvImportRequest(undefined);
    resolve?.(options);
  }
  function askCsvExport(sheet: SheetDocument, sheetCount: number, workbookName: string): Promise<CsvExportOptions | null> {
    return new Promise(resolve => {
      csvExportResolver.current = resolve;
      setCsvExportRequest({ sheet, sheetCount, workbookName });
    });
  }
  function finishCsvExport(options: CsvExportOptions | null) {
    const resolve = csvExportResolver.current;
    csvExportResolver.current = undefined;
    setCsvExportRequest(undefined);
    resolve?.(options);
  }

  async function refreshRecent(limit = preferences.recentWorkbooksLimit ?? defaultRecentWorkbooksLimit) {
    try { setRecentWorkbooks(await localStore.listRecent(limit)); }
    catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      setStorageError('Recent workbooks could not be loaded. ' + message);
    }
  }

  async function clearRecoveryFor(workbookId: string) {
    const recoveries = await localStore.listRecoveries();
    if (recoveries.some(item => item.workbookId === workbookId)) {
      await localStore.clearRecovery(workbookId, workspaceLease.current!.owner);
    }
    setRecoveryStatus('');
  }

  function resetWorkbookUi(document: WorkbookDocument) {
    setSnapshot(session.capture());
    setRecoveryStatus('');
    activeSheetIdRef.current = (document.sheets.find(item => !item.hidden) ?? document.sheets[0]!).id;
    setActiveSheetId(activeSheetIdRef.current);
    sheetWorkbookViewsRef.current.clear();
    sheetZoomScalesRef.current.clear();
    sheetDisplayRef.current.clear();
    const initialSheet = document.sheets.find(item => item.id === activeSheetIdRef.current);
    const initialViewMode = initialSheet?.pageSetup?.viewMode ?? 'normal';
    const initialZoom = initialSheet?.pageSetup?.zoomScale ?? 100;
    const initialDisplay = resolveSheetDisplay(initialSheet);
    setView(current => (
      current.workbookView === initialViewMode &&
      current.zoom === initialZoom &&
      current.headings === initialDisplay.headings &&
      current.gridlines === initialDisplay.gridlines &&
      current.showFormulas === initialDisplay.showFormulas &&
      current.gridlineColor === initialDisplay.gridlineColor
        ? current
        : {
            ...current,
            workbookView: initialViewMode,
            zoom: initialZoom,
            headings: initialDisplay.headings,
            gridlines: initialDisplay.gridlines,
            showFormulas: initialDisplay.showFormulas,
            gridlineColor: initialDisplay.gridlineColor,
          }
    ));
    setSelections(new Map());
    setMenu(undefined);
    setPivotContextMenu(undefined);
    setBorderTool(undefined);
    setBrush(undefined);
    setValidationCircleSheets(new Set());
    setValidationDialogDraft(undefined);
    setValidationViolation(undefined);
    setSelectedChartIds([]);
    setSelectedDrawingIds([]);
    setSelectedSlicerId(undefined);
    setSelectedSlicerIds([]);
    setSelectedTimelineId(undefined);
    setSelectedTimelineIds([]);
    setLastUngroupedRefs([]);
    setDrawingCropMode(false);
    setPendingDrawTool(undefined);
    setSelectObjectsMode(false);
    setSelectionPaneOpen(false);
    setAutoEditDrawingId(undefined);
    setCompressDialogDrawingId(undefined);
    setFormatPicturePane(undefined);
    setFormatShapePane(undefined);
    setFormatInkPane(undefined);
    setFormatChartPaneOpen(false);
    setFormatChartPaneNav(undefined);
    setSelectedInkIds([]);
    setDrawTool('select');
    setInkHidden(false);
    setFloatingClipboard(undefined);
    setAuditArrows([]);
    setWatchEntries([]);
    setEvaluateFormulaTarget(undefined);
    setErrorCheckingOpen(false);
    setCircularWarningOpen(false);
    setAddWatchOpen(false);
    setAuditJumpTargets(undefined);
    setIgnoredErrors(new Map());
    editing.selectionChanged();
    editing.clearCut();
    editing.clearStatus();
    scheduler.current?.changed(true);
    requestedFocus.current = true;
    requestAnimationFrame(() => {
      const focused = globalThis.document.activeElement;
      if (!(focused instanceof HTMLElement && focused.dataset.cellEditor)) {
        worksheet.current?.focus();
      }
    });
  }

  async function verifyActiveWorkspace(workbookId: string) {
    const lease = workspaceLease.current!;
    if (lease.activeId !== workbookId || lease.isLost || !await localStore.renewLease(workbookId, lease.owner)) {
      setWorkspaceConflict(workbookId);
      throw new WorkspaceConflictError(workbookId);
    }
  }

  async function saveCurrent(): Promise<boolean> {
    recoveryEpoch.current++;
    const captured = session.capture();
    await verifyActiveWorkspace(captured.document.id);
    const packageBlob = await saveNativePackage(documentWithViewOverrides(captured.document));
    const now = Date.now();
    const handle = activeFile.source === 'native' ? activeFile.fileHandle : undefined;
    let fileWasWritten = false;
    let fileWriteWarning = '';
    let nextContext = activeFile;
    if (handle) {
      try {
        await verifyActiveWorkspace(captured.document.id);
        const version = await writeNativeFile(handle, packageBlob,
          activeFile.fileSize === undefined || activeFile.fileLastModified === undefined ? undefined : {
            size: activeFile.fileSize, lastModified: activeFile.fileLastModified,
          });
        fileWasWritten = true;
        nextContext = { ...activeFile, fileSize: version.size, fileLastModified: version.lastModified };
      } catch (error) {
        fileWriteWarning = error instanceof Error ? error.message : String(error);
      }
    }

    let localWasWritten = false;
    try {
      const record: LocalWorkspaceRecord = {
        id: captured.document.id,
        name: activeFile.name,
        package: packageBlob,
        createdAt: now,
        updatedAt: now,
        lastUsedAt: now,
        source: activeFile.source === 'xlsx' ? 'xlsx' : 'native',
        ...(activeFile.sourceFileName && { sourceFileName: activeFile.sourceFileName }),
        ...(handle && { fileHandle: handle }),
        ...(nextContext.fileSize !== undefined && { fileSize: nextContext.fileSize }),
        ...(nextContext.fileLastModified !== undefined && { fileLastModified: nextContext.fileLastModified }),
      };
      await localStore.saveWorkspace(record, workspaceLease.current!.owner);
      localWasWritten = true;
      await refreshRecent();
    } catch (error) {
      if (error instanceof WorkspaceConflictError) throw error;
      const message = error instanceof Error ? error.message : String(error);
      setStorageError('The local workspace could not be updated. ' + message);
    }

    if (!fileWasWritten && !localWasWritten) {
      throw new LocalWorkspaceError(storageError || 'The workbook could not be saved to this browser. Use Export to download a backup.');
    }
    if (!session.markSaved(captured)) {
      throw new LocalWorkspaceError('The save completed for an earlier workbook snapshot. The active workbook was not marked saved.');
    }
    setActiveFile(nextContext);
    if (!session.isDirty) {
      try { await localStore.clearRecovery(captured.document.id, workspaceLease.current!.owner); }
      catch (error) {
        if (!(error instanceof WorkspaceConflictError)) {
          setStorageError('The recovery copy could not be cleared yet. ' + (error instanceof Error ? error.message : String(error)));
        } else throw error;
      }
    if (!session.isDirty) setRecoveryStatus('');
    }
    const dirty = session.isDirty;
    setFileStatus(fileWriteWarning ?
      (localWasWritten ? 'Saved to this browser. The linked file was not changed: ' : fileWasWritten ? 'Saved to the linked file. Local storage was unavailable: ' : '') + fileWriteWarning :
      dirty ? 'Saved snapshot; newer edits remain modified.' : fileWasWritten ? 'Saved ' + handle!.name : 'Saved to this browser.');
    setBackstageOpen(false);
    return true;
  }

  async function saveAsToHandle(handle: WorkspaceFileHandle): Promise<boolean> {
    recoveryEpoch.current++;
    const captured = session.capture();
    await verifyActiveWorkspace(captured.document.id);
    const packageBlob = await saveNativePackage(documentWithViewOverrides(captured.document));
    const version = await writeNativeFile(handle, packageBlob);
    const name = handle.name.replace(/\.exlt$/iu, '') || handle.name;
    const context: ActiveFileContext = {
      name, source: 'native', fileHandle: handle, fileSize: version.size, fileLastModified: version.lastModified,
      ...(activeFile.importedXlsx && { importedXlsx: true }),
      ...(activeFile.sourceFileHandle && { sourceFileHandle: activeFile.sourceFileHandle }),
      sourceFileName: handle.name,
    };
    let localWarning = '';
    try {
      await localStore.saveWorkspace({
        id: captured.document.id, name, package: packageBlob, createdAt: Date.now(), updatedAt: Date.now(),
        lastUsedAt: Date.now(), source: 'native', sourceFileName: handle.name, fileHandle: handle,
        fileSize: version.size, fileLastModified: version.lastModified,
      }, workspaceLease.current!.owner);
      await refreshRecent();
    } catch (error) {
      if (error instanceof WorkspaceConflictError) throw error;
      localWarning = error instanceof Error ? error.message : String(error);
      setStorageError('The file was saved, but its local Recent entry could not be updated. ' + localWarning);
    }
    if (!session.markSaved(captured)) throw new LocalWorkspaceError('The file was saved, but the active workbook changed.');
    setActiveFile(context);
    if (!session.isDirty) {
      try { await localStore.clearRecovery(captured.document.id, workspaceLease.current!.owner); setRecoveryStatus(''); }
      catch { /* The file save is already confirmed. */ }
    }
    setFileStatus(localWarning ? 'Saved ' + handle.name + '. Local storage could not be updated.' : 'Saved ' + handle.name + '.');
    setBackstageOpen(false);
    return true;
  }

  async function saveAsLocally(name: string): Promise<boolean> {
    recoveryEpoch.current++;
    const captured = session.capture();
    const packageBlob = await saveNativePackage(documentWithViewOverrides(captured.document));
    const now = Date.now();
    const context: ActiveFileContext = { name, source: activeFile.source === 'xlsx' ? 'xlsx' : activeFile.source === 'csv' ? 'csv' : 'native',
      ...(activeFile.importedXlsx && { importedXlsx: true }),
      ...(activeFile.sourceFileHandle && { sourceFileHandle: activeFile.sourceFileHandle }),
      ...(activeFile.sourceFileName && { sourceFileName: activeFile.sourceFileName }) };
    await localStore.saveWorkspace({
      id: captured.document.id, name, package: packageBlob, createdAt: now, updatedAt: now,
      lastUsedAt: now, source: context.source === 'xlsx' ? 'xlsx' : context.source === 'csv' ? 'csv' : 'native',
      ...(context.sourceFileName && { sourceFileName: context.sourceFileName }),
    }, workspaceLease.current!.owner);
    if (!session.markSaved(captured)) throw new LocalWorkspaceError('The save completed for an earlier workbook snapshot.');
    setActiveFile(context);
    await refreshRecent();
    if (!session.isDirty) {
      try { await localStore.clearRecovery(captured.document.id, workspaceLease.current!.owner); setRecoveryStatus(''); }
      catch { /* The local snapshot remains saved. */ }
    }
    setFileStatus('Saved to this browser as ' + name + '.');
    setBackstageOpen(false);
    return true;
  }

  async function saveCurrentWithName(): Promise<boolean> {
    if (activeFile.source !== 'untitled' && !activeFile.needsSaveName) return saveCurrent();
    const name = await askSaveAsName('browser-save');
    return name === null ? false : saveAsLocally(name);
  }

  async function confirmReplacement(): Promise<boolean> {
    if (!session.isDirty) return true;
    const choice = await askReplacement();
    if (choice === 'cancel') {
      setFileStatus('Operation cancelled.');
      return false;
    }
    if (choice === 'save') return saveCurrentWithName();
    recoveryEpoch.current++;
    try { await clearRecoveryFor(session.active.id); }
    catch (error) {
      setFileMessage({ title: 'Recovery copy could not be removed', message: error instanceof Error ? error.message : String(error) });
      return false;
    }
    return true;
  }

  async function adoptOpened(document: WorkbookDocument, record: LocalWorkspaceRecord, saved = true,
    sourceFileHandle?: WorkspaceFileHandle) {
    endOpenProgress();
    const basis = session.capture();
    if (!await confirmReplacement()) return;
    const lease = workspaceLease.current!;
    if (!await lease.switchTo(document.id)) throw new WorkspaceConflictError(document.id);
    if (!session.tryAdopt(basis, document, saved)) {
      await lease.switchTo(basis.document.id);
      throw new LocalWorkspaceError('Workbook changed while opening. Your current workbook was kept; try Open again.');
    }
    pythonExecution.adopted();
    const adoptedCalcMode: CalculationMode = document.calculationMode ?? 'automatic';
    calculationModeRef.current = adoptedCalcMode;
    scheduler.current?.setMode(adoptedCalcMode);
    setPreferences(current => (current.nativeCalculation === adoptedCalcMode ? current : { ...current, nativeCalculation: adoptedCalcMode }));
    const active: ActiveFileContext = {
      name: record.name, source: saved ? (record.source === 'xlsx' ? 'xlsx' : record.source === 'csv' ? 'csv' : 'native') : 'recovery',
      ...(record.source === 'xlsx' && saved ? { importedXlsx: true, needsSaveName: true } : {}),
      ...(record.source === 'csv' && saved ? { needsSaveName: true } : {}),
      ...(record.fileHandle && { fileHandle: record.fileHandle }),
      ...(sourceFileHandle && { sourceFileHandle }),
      ...(record.fileSize !== undefined && { fileSize: record.fileSize }),
      ...(record.fileLastModified !== undefined && { fileLastModified: record.fileLastModified }),
      ...(record.sourceFileName && { sourceFileName: record.sourceFileName }),
    };
    setActiveFile(active);
    resetWorkbookUi(document);
    setBackstageOpen(false);
    try {
      if (saved) await localStore.saveWorkspace(record, lease.owner);
      await refreshRecent();
      setStorageError('');
    } catch (error) {
      if (error instanceof WorkspaceConflictError) throw error;
      setStorageError('The workbook opened, but its local Recent entry could not be updated. ' + (error instanceof Error ? error.message : String(error)));
    }
    setFileStatus((saved ? 'Opened ' : 'Recovered ') + record.name + '.');
  }

  async function openExternalWorkbook() {
    const chosen = await pickNativeOpenFile();
    if (!chosen) { setFileStatus('Open cancelled.'); return; }
    const fileName = chosen.file.name.toLowerCase();
    if (fileName.endsWith('.xlsx')) return openXlsxWorkbook(chosen);
    if (fileName.endsWith('.csv') || fileName.endsWith('.tsv')) return openCsvWorkbook(chosen);
    if (!fileName.endsWith('.exlt')) {
      throw new LocalWorkspaceError('Open an .exlt, .xlsx, .csv, or .tsv file.');
    }
    setFileStatus('Opening ' + chosen.file.name + '…');
    beginOpenProgress(chosen.file.name, 'Loading workbook package…', 25);
    let document: WorkbookDocument;
    try {
      document = await loadNativePackage(chosen.file);
      updateOpenProgress('Finalizing workbook…', 90);
    } finally {
      endOpenProgress();
    }
    for (const pivot of document.pivots ?? []) {
      if (pivot.refreshOnOpen) {
        const latest = (document.pivots ?? []).find(p => p.id === pivot.id) ?? pivot;
        try {
          document = materializePivotDocument(document, latest, makeId, {
            preserveColumnWidths: true,
            ...(preferences.customSortLists?.length && { customSortLists: preferences.customSortLists }),
          });
        } catch {
          // Keep existing workbook cells if refreshOnOpen fails on open.
        }
      }
    }
    const version = fileVersion(chosen.file);
    const record: LocalWorkspaceRecord = {
      id: document.id,
      name: chosen.file.name.replace(/\.exlt$/iu, '') || chosen.file.name,
      package: chosen.file,
      createdAt: Date.now(), updatedAt: Date.now(), lastUsedAt: Date.now(), source: 'native',
      sourceFileName: chosen.file.name,
      ...(chosen.handle && { fileHandle: chosen.handle }),
      fileSize: version.size, fileLastModified: version.lastModified,
    };
    await adoptOpened(document, record);
  }

  async function openXlsxWorkbook(chosen: OpenedNativeFile) {
    setFileStatus('Opening ' + chosen.file.name + '…');
    beginOpenProgress(chosen.file.name, 'Reading workbook archive…', 5);
    try {
      const { document: rawDoc, report } = await importXlsx(chosen.file, {
        onProgress: (stage, percent) => updateOpenProgress(stage, percent),
      });
      let document = rawDoc;
      for (const pivot of document.pivots ?? []) {
        if (pivot.refreshOnOpen) {
          const latest = (document.pivots ?? []).find(p => p.id === pivot.id) ?? pivot;
          try {
            document = materializePivotDocument(document, latest, makeId, {
              preserveColumnWidths: true,
              ...(preferences.customSortLists?.length && { customSortLists: preferences.customSortLists }),
            });
          } catch {
            // Keep imported cells if refreshOnOpen fails on open.
          }
        }
      }
      if (report.issues.length > 0) {
        hideOpenProgressTemporarily();
        const choice = await askXlsxReport('XLSX import report', report.issues);
        if (choice === 'cancel') {
          setFileStatus('XLSX import cancelled. Your current workbook was kept.');
          return;
        }
        beginOpenProgress(chosen.file.name, 'Saving local workspace copy…', 92);
      } else {
        updateOpenProgress('Saving local workspace copy…', 92);
      }
      const version = fileVersion(chosen.file);
      const name = chosen.file.name.replace(/\.xlsx$/iu, '') || chosen.file.name;
      document = ownDto(document);
      const packageBlob = await saveNativePackage(document, { verify: false });
      updateOpenProgress('Opening worksheet…', 100);
      const record: LocalWorkspaceRecord = {
        id: document.id, name, package: packageBlob, createdAt: Date.now(), updatedAt: Date.now(),
        lastUsedAt: Date.now(), source: 'xlsx', sourceFileName: chosen.file.name,
        fileSize: version.size, fileLastModified: version.lastModified,
      };
      endOpenProgress();
      await adoptOpened(document, record, true, chosen.handle);
      setFileStatus('Opened ' + chosen.file.name + '. This workbook is stored in this browser; Export writes a separate .xlsx copy.');
    } finally {
      endOpenProgress();
    }
  }

  async function openCsvWorkbook(chosen: OpenedNativeFile) {
    if (chosen.file.size > csvLimits.maxBytes) {
      throw new LocalWorkspaceError(`CSV file exceeds the maximum allowed size of ${csvLimits.maxBytes / (1024 * 1024)} MiB.`);
    }
    const bytes = new Uint8Array(await chosen.file.arrayBuffer());
    const options = await askCsvImport(chosen.file.name, bytes);
    if (!options) {
      setFileStatus('CSV import cancelled. Your current workbook was kept.');
      return;
    }
    setFileStatus('Importing ' + chosen.file.name + '…');
    const result = buildWorkbookFromCsv(bytes, chosen.file.name, options, makeId);
    const version = fileVersion(chosen.file);
    const name = chosen.file.name.replace(/\.(?:csv|tsv)$/iu, '') || chosen.file.name;
    const ownedDocument = ownDto(result.document);
    const packageBlob = await saveNativePackage(ownedDocument, { verify: false });
    const now = Date.now();
    const record: LocalWorkspaceRecord = {
      id: ownedDocument.id,
      name,
      package: packageBlob,
      createdAt: now,
      updatedAt: now,
      lastUsedAt: now,
      source: 'csv',
      sourceFileName: chosen.file.name,
      fileSize: version.size,
      fileLastModified: version.lastModified,
    };
    await adoptOpened(ownedDocument, record, true);
    setFileStatus(`Imported ${chosen.file.name} (${result.rowCount} rows × ${result.columnCount} columns).`);
    scheduleFocusGrid();
  }

  async function openRecentWorkbook(record: LocalWorkspaceRecord) {
    const latest = await localStore.getWorkspace(record.id);
    if (!latest) throw new LocalWorkspaceError('This Recent workbook is no longer available in this browser.');
    const document = await loadNativePackage(latest.package);
    if (document.id !== latest.id) throw new LocalWorkspaceError('The stored Recent workbook identity is invalid.');
    await adoptOpened(document, { ...latest, lastUsedAt: Date.now() });
  }

  async function createBlankWorkbook(keepBackstage = false) {
    const oldId = session.active.id;
    if (!await confirmReplacement()) return;
    const document = newWorkbook(makeId, newWorkbookOptionsFromPreferences(preferences));
    const lease = workspaceLease.current!;
    if (!await lease.switchTo(document.id)) throw new WorkspaceConflictError(document.id);
    const basis = session.capture();
    if (!session.tryAdopt(basis, document, true)) {
      await lease.switchTo(oldId);
      throw new LocalWorkspaceError('Workbook changed while creating a new workbook. Try New again.');
    }
    pythonExecution.adopted();
    const adoptedCalcMode: CalculationMode = document.calculationMode ?? 'automatic';
    calculationModeRef.current = adoptedCalcMode;
    scheduler.current?.setMode(adoptedCalcMode);
    setPreferences(current => (current.nativeCalculation === adoptedCalcMode ? current : { ...current, nativeCalculation: adoptedCalcMode }));
    setActiveFile({ name: 'Book1', source: 'untitled' });
    resetWorkbookUi(document);
    if (keepBackstage) setBackstageOpen(true); else setBackstageOpen(false);
    setFileStatus(keepBackstage ? 'Workbook closed.' : 'New blank workbook.');
  }

  async function createExampleWorkbook(templateUrl: string, title: string) {
    const response = await fetch(templateUrl);
    if (!response.ok) throw new LocalWorkspaceError(`The ${title} template could not be loaded.`);
    const template = await loadNativePackage(await response.blob());
    const document = { ...template, id: makeId() };
    const previousId = session.active.id;
    if (!await confirmReplacement()) return;
    const lease = workspaceLease.current!;
    if (!await lease.switchTo(document.id)) throw new WorkspaceConflictError(document.id);
    const basis = session.capture();
    if (!session.tryAdopt(basis, document, false)) {
      await lease.switchTo(previousId);
      throw new LocalWorkspaceError('Workbook changed while creating this template copy. Your current workbook was kept; try again.');
    }
    pythonExecution.adopted();
    const adoptedCalcMode: CalculationMode = document.calculationMode ?? 'automatic';
    calculationModeRef.current = adoptedCalcMode;
    scheduler.current?.setMode(adoptedCalcMode);
    setPreferences(current => (current.nativeCalculation === adoptedCalcMode ? current : { ...current, nativeCalculation: adoptedCalcMode }));
    setActiveFile({ name: 'Book1', source: 'untitled' });
    resetWorkbookUi(document);
    setBackstageOpen(false);
    setFileStatus(`New workbook from ${title}.`);
  }

  async function exportExltWorkbook() {
    const captured = session.capture();
    const packageBlob = await saveNativePackage(documentWithViewOverrides(captured.document));
    const suggestedName = (activeFile.name || 'Book1') + '.exlt';
    if (hasNativeSavePicker()) {
      const handle = await pickNativeSaveFile(suggestedName);
      if (!handle) { setFileStatus('Export cancelled.'); return; }
      await writeNativeFile(handle, packageBlob);
      setFileStatus('Exported ' + handle.name + '. The local saved state is unchanged.');
    } else {
      downloadNativePackage(packageBlob, suggestedName);
      setFileStatus('Export download started. This does not change the local saved state.');
    }
    setBackstageOpen(false);
  }

  async function exportXlsxWorkbook() {
    const captured = session.capture();
    const report = inspectXlsxExport(captured.document);
    const choice = await askXlsxReport('XLSX export report', report.issues);
    if (choice === 'cancel') {
      setFileStatus('Export cancelled. Your workbook is unchanged.');
      return;
    }
    const exportDoc = documentWithViewOverrides(captured.document);
    const { blob } = await writeXlsx(exportDoc);
    const suggestedName = (activeFile.name || 'Book1') + '.xlsx';
    if (hasXlsxSavePicker()) {
      const handle = await pickXlsxSaveFile(suggestedName);
      if (!handle) { setFileStatus('Export cancelled.'); return; }
      if (activeFile.sourceFileHandle && await sameFileEntry(handle, activeFile.sourceFileHandle)) {
        throw new LocalWorkspaceError('Choose a separate XLSX export destination; the imported source cannot be overwritten.');
      }
      await writeNativeFile(handle, blob);
      setFileStatus('Exported ' + handle.name + '. The local saved state is unchanged.');
    } else {
      downloadXlsxFile(blob, suggestedName);
      setFileStatus('XLSX export download started. This does not change the local saved state.');
    }
    setBackstageOpen(false);
  }

  async function exportCsvWorkbook() {
    const captured = session.capture();
    const activeSheet = captured.document.sheets.find(item => item.id === activeSheetId) ?? captured.document.sheets[0]!;
    const workbookName = activeFile.name || 'Book1';
    const options = await askCsvExport(activeSheet, captured.document.sheets.length, workbookName);
    if (!options) {
      setFileStatus('Export cancelled. Your workbook is unchanged.');
      return;
    }
    const result = serializeSheetToCsv(activeSheet, options);
    const blobBytes = new Uint8Array(result.bytes.byteLength);
    blobBytes.set(result.bytes);
    const blob = new Blob([blobBytes], { type: result.mimeType });
    const suggestedName = `${workbookName}${result.extension}`;
    if (hasCsvSavePicker()) {
      const handle = await pickCsvSaveFile(suggestedName, result.extension);
      if (!handle) { setFileStatus('Export cancelled.'); return; }
      await writeNativeFile(handle, blob);
      setFileStatus('Exported ' + handle.name + '. The local saved state is unchanged.');
    } else {
      downloadCsvFile(blob, suggestedName, result.extension);
      setFileStatus('CSV export download started. This does not change the local saved state.');
    }
    setBackstageOpen(false);
  }

  async function runFileOperation(title: string, action: () => Promise<void>) {
    if (fileBusyRef.current) return;
    if (!preferencesReady) { setFileStatus('Local workspace is still starting. Try again in a moment.'); return; }
    if (workspaceConflict) return;
    if (root.current?.querySelector('dialog[open]')) return;
    if (!python.barrier() || !editing.commit()) return;
    fileBusyRef.current = true;
    setFileBusy(true);
    try { await action(); }
    catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      setFileMessage({ title: error instanceof WorkspaceConflictError ? 'Workbook already open' : title + ' failed', message });
      setFileStatus(title + ' failed. Your current workbook was kept.');
    } finally {
      fileBusyRef.current = false;
      setFileBusy(false);
    }
  }

  async function decideWorkspaceRemoval(record: LocalWorkspaceRecord, remove: boolean) {
    setWorkspaceToRemove(undefined);
    if (!remove) return;
    await new Promise<void>(resolve => requestAnimationFrame(() => resolve()));
    if (record.id === session.active.id) {
      setFileMessage({ title: 'Close this workbook first', message: 'Close this workbook before removing its browser-local saved copy.' });
      return;
    }
    await runFileOperation('Remove local copy', async () => {
      await localStore.removeWorkspace(record.id);
      await refreshRecent();
      setFileStatus('Removed ' + record.name + ' from this browser. Files on disk were not changed.');
    });
  }

  async function runFileAction(action: FileAction) {
    if (action === 'print') {
      if (root.current?.querySelector('dialog[open]')) return;
      if (!editing.commit()) return;
      setBackstageInitialPage('print');
      setBackstageOpen(true);
      return;
    }
    if (action === 'options') {
      if (root.current?.querySelector('dialog[open]')) return;
      const options = await askOptions('general');
      if (options) {
        applyOptionsPayload(options);
      }
      return;
    }
    await runFileOperation(action === 'saveAs' ? 'Save As' : action[0]!.toUpperCase() + action.slice(1), async () => {
      switch (action) {
        case 'new': await createBlankWorkbook(); break;
        case 'example': await createExampleWorkbook(supportSlaTemplateUrl, 'Support SLA Dashboard'); break;
        case 'exampleSales': await createExampleWorkbook(salesDashboardTemplateUrl, 'Sales Dashboard'); break;
        case 'exampleHelios': await createExampleWorkbook(heliosGridTemplateUrl, 'Helios Grid Command Center'); break;
        case 'open': await openExternalWorkbook(); break;
        case 'save':
          await saveCurrentWithName();
          break;
        case 'saveAs':
          if (hasNativeSavePicker()) {
            const handle = await pickNativeSaveFile(activeFile.name + '.exlt');
            if (!handle) { setFileStatus(''); return; }
            await saveAsToHandle(handle);
          } else {
            const name = await askSaveAsName('local-save-as');
            if (name !== null) await saveAsLocally(name);
          }
          break;
        case 'exportXlsx': await exportXlsxWorkbook(); break;
        case 'exportExlt': await exportExltWorkbook(); break;
        case 'exportCsv': await exportCsvWorkbook(); break;
        case 'close': await createBlankWorkbook(true); break;
      }
    });
  }

  async function chooseRecovery(choice: 'recover' | 'discard') {
    const recovery = pendingRecovery;
    if (!recovery) return;
    setPendingRecovery(undefined);
    if (choice === 'discard') {
      try {
        await localStore.clearRecovery(recovery.workbookId, workspaceLease.current!.owner);
        setRecoveryStatus('');
        const blank = session.active.id;
        if (!await workspaceLease.current!.switchTo(blank)) throw new WorkspaceConflictError(blank);
        setFileStatus('Recovery copy discarded.');
      } catch (error) {
        setFileMessage({ title: 'Recovery copy could not be removed', message: error instanceof Error ? error.message : String(error) });
      }
      return;
    }
    try {
      const document = await loadNativePackage(recovery.package);
      if (document.id !== recovery.workbookId) throw new LocalWorkspaceError('Recovery workbook identity is invalid.');
      const basis = session.capture();
      if (!session.tryAdopt(basis, document, false)) throw new LocalWorkspaceError('The current workbook changed during recovery.');
      pythonExecution.adopted();
    const adoptedCalcMode: CalculationMode = document.calculationMode ?? 'automatic';
    calculationModeRef.current = adoptedCalcMode;
    scheduler.current?.setMode(adoptedCalcMode);
    setPreferences(current => (current.nativeCalculation === adoptedCalcMode ? current : { ...current, nativeCalculation: adoptedCalcMode }));
      setActiveFile({ name: recovery.name, source: 'recovery' });
      resetWorkbookUi(document);
      setFileStatus('Recovered ' + recovery.name + '. Save the workbook to keep these changes.');
    } catch (error) {
      setFileMessage({ title: 'Recovery failed', message: error instanceof Error ? error.message : String(error) });
    }
  }

  function setSelection(next: GridSelection): boolean {
    if (!rangePicker && !python.barrier()) return false;
    if (!rangePicker && isSheetProtected(sheet)) {
      if (!sheet.protection!.selectLockedCells && !sheet.protection!.selectUnlockedCells) return false;
      if (!canSelectCell(sheet, next.anchor)) return false;
    }
    if (rangePicker) {
      const normalized: GridSelection = rangePicker.axisMode === 'rows'
        ? { ...next, kind: 'rows', additional: [] }
        : rangePicker.axisMode === 'columns'
          ? { ...next, kind: 'columns', additional: [] }
          : next;
      setSelections(current => new Map(current).set(sheet.id, normalized));
      const pickedAreas = selectionAreas(normalized);
      if (pickedAreas.length > 0) {
        const first = pickedAreas[0]!;
        let refText: string;
        if (rangePicker.axisMode === 'rows') {
          refText = `$${first.top}:$${first.bottom}`;
        } else if (rangePicker.axisMode === 'columns') {
          refText = `$${columnName(first.left)}:$${columnName(first.right)}`;
        } else {
          const formatArea = (selArea: Area) => refersTo(snapshot.document, {
            sheetId: sheet.id,
            row: selArea.top,
            column: selArea.left,
            rows: selArea.bottom - selArea.top + 1,
            columns: selArea.right - selArea.left + 1,
          });
          refText = rangePicker.multiArea && pickedAreas.length > 1
            ? '=' + pickedAreas.map(area => formatArea(area).replace(/^=/u, '')).join(',')
            : formatArea(first);
        }
        setRangePicker(prev => prev ? { ...prev, initial: refText } : undefined);
      }
      return true;
    }
    if (!editing.commit()) return false;
    editing.selectionChanged();
    setPreviewedComment(undefined);
    setSelectedSlicerId(undefined);
    setSelectedSlicerIds([]);
    setSelectedTimelineId(undefined);
    setSelectedTimelineIds([]);
    setSelections(current => new Map(current).set(sheet.id, next));
    return true;
  }

  function editorSelection() {
    const input = document.activeElement;
    if (input instanceof HTMLTextAreaElement && input.dataset.cellEditor && root.current?.contains(input)) {
      return { start: input.selectionStart, end: input.selectionEnd };
    }
  }

  function keepEditorOnSheetClick(event: MouseEvent<HTMLButtonElement>) {
    const caret = editorSelection();
    if (event.button === 0 && caret && editing.pickSlot(caret)) event.preventDefault();
  }

  function chooseSheet(nextSheetId: DocumentId) {
    if (python.wantsReference()) {
      setActiveSheetId(nextSheetId);
      return;
    }
    if (!python.barrier()) return;
    const caret = editorSelection();
    if (caret && editing.pickSlot(caret)) {
      if (nextSheetId !== sheet.id) {
        editing.showCrossSheetDraft(caret);
        setActiveSheetId(nextSheetId);
      }
      return;
    }
    if (!editing.commit()) return;
    if (nextSheetId === sheet.id) {
      worksheet.current?.focus();
      return;
    }
    editing.selectionChanged();
    setBorderTool(undefined);
    setSelectedChartIds([]);
    setSelectedDrawingIds([]);
    setSelectedSlicerId(undefined);
    setSelectedSlicerIds([]);
    setSelectedTimelineId(undefined);
    setSelectedTimelineIds([]);
    setSelectedInkIds([]);
    setFormatInkPane(undefined);
    setDrawTool('select');
    setDrawingCropMode(false);
    setPendingDrawTool(undefined);
    setSelectObjectsMode(false);
    setSelectionPaneOpen(false);
    requestedFocus.current = true;
    setActiveSheetId(nextSheetId);
  }

  function finishEditor(target: typeof activeTarget, key?: AfterEditKey, reverse?: boolean) {
    function finish() {
      if (key) worksheet.current?.moveAfterEdit(target, key, !!reverse);
      else worksheet.current?.goTo(target);
      focusGrid();
    }
    if (target.sheetId === sheet.id) finish();
    else {
      setActiveSheetId(target.sheetId);
      requestAnimationFrame(finish);
    }
  }

  function chooseAdjacent(direction: number) {
    const next = visibleSheets[sheetIndex + direction];
    if (next) chooseSheet(next.id);
  }

  function onView(patch: Partial<SheetView>) {
    if (!editing.commit()) return;
    if (patch.workbookView !== undefined) {
      sheetWorkbookViewsRef.current.set(activeSheetIdRef.current, patch.workbookView);
    }
    if (patch.zoom !== undefined && Number.isFinite(patch.zoom)) {
      sheetZoomScalesRef.current.set(activeSheetIdRef.current, Math.max(10, Math.min(400, Math.round(patch.zoom))));
    }
    recordSheetDisplayPatch(activeSheetIdRef.current, patch);
    setView(current => ({ ...current, ...patch }));
  }

  function stepZoom(delta: number) {
    if (!editing.commit()) return;
    setView(current => {
      const next = clamp(current.zoom + delta, 10, 400);
      sheetZoomScalesRef.current.set(activeSheetIdRef.current, next);
      return next === current.zoom ? current : { ...current, zoom: next };
    });
  }

  function setCalculationMode(mode: CalculationMode) {
    if (!editing.commit()) return;
    calculationModeRef.current = mode;
    scheduler.current?.setMode(mode);
    setPreferences(current => ({ ...current, nativeCalculation: mode }));
  }

  const invalidNameBoxMessage = 'You must enter a valid reference you want to go to, or type a valid name for the selection.';

  function clearFloatingSelectionForGoTo() {
    setSelectedChartIds([]);
    setSelectedDrawingIds([]);
    setSelectedInkIds([]);
    setFormatInkPane(undefined);
    setDrawTool('select');
    setDrawingCropMode(false);
    setPendingDrawTool(undefined);
    setSelectObjectsMode(false);
    setSelectionPaneOpen(false);
  }

  function navigateToAreas(targetSheetId: DocumentId, targetAreas: readonly CellExtent[]): boolean {
    const targetSheet = snapshot.document.sheets.find(s => s.id === targetSheetId);
    if (!targetSheet || targetSheet.hidden || targetAreas.length === 0) return false;
    const areas: Area[] = targetAreas.map(a => ({
      top: a.row,
      left: a.column,
      bottom: a.row + a.rows - 1,
      right: a.column + a.columns - 1,
    }));
    const first = areas[0]!;
    const nextSelection: GridSelection = {
      anchor: { row: first.top, column: first.left },
      end: { row: first.bottom, column: first.right },
      kind: 'cells',
      additional: areas.slice(1),
    };
    if (targetSheetId === sheet.id) {
      if (!setSelection(nextSelection)) return false;
      worksheet.current?.reveal(nextSelection.anchor, true);
      worksheet.current?.focus();
    } else {
      if (!python.barrier()) return false;
      editing.selectionChanged();
      setPreviewedComment(undefined);
      setSelections(current => new Map(current).set(targetSheetId, nextSelection));
      setActiveSheetId(targetSheetId);
      requestAnimationFrame(() => {
        worksheet.current?.reveal(nextSelection.anchor, true);
        worksheet.current?.focus();
      });
    }
    clearFloatingSelectionForGoTo();
    return true;
  }

  function goTo(value: string): NameBoxResult {
    const trimmed = value.trim();
    if (!trimmed) {
      worksheet.current?.focus();
      return { ok: true };
    }
    const point = parseAddress(trimmed);
    if (point) {
      if (!worksheet.current?.goTo(point)) {
        return { ok: false, message: `Enter a visible cell address from A1 to ${worksheetViewport.address.slice(3)}.` };
      }
      clearFloatingSelectionForGoTo();
      return { ok: true };
    }
    if (trimmed.includes(':') || trimmed.includes('!')) {
      try {
        const extent = parseNameExtent(snapshot.document, sheet.id, trimmed);
        if (!navigateToAreas(extent.sheetId, [extent])) {
          return { ok: false, message: invalidNameBoxMessage };
        }
        return { ok: true };
      } catch {
        return { ok: false, message: invalidNameBoxMessage };
      }
    }
    const resolved = resolveWorkbookNameAreas(snapshot.document, trimmed, sheet.id);
    if (resolved) {
      if (!navigateToAreas(resolved.sheetId, resolved.areas)) {
        return { ok: false, message: invalidNameBoxMessage };
      }
      return { ok: true };
    }
    if (findWorkbookName(snapshot.document, trimmed, sheet.id)) {
      return { ok: false, message: invalidNameBoxMessage };
    }
    if (!isValidWorkbookIdentifier(trimmed)) {
      return { ok: false, message: invalidNameBoxMessage };
    }
    if (snapshot.document.names.length >= documentLimits.names) {
      return { ok: false, message: `Cannot create more than ${documentLimits.names} defined names.` };
    }
    const key = ordinalNameKey(trimmed);
    if (snapshot.document.names.some(n => n.scopeSheetId === undefined && ordinalNameKey(n.name) === key)) {
      return { ok: false, message: invalidNameBoxMessage };
    }
    const selectedAreas = selectionAreas(selection);
    if (selectedAreas.length === 0) {
      return { ok: false, message: invalidNameBoxMessage };
    }
    const first = selectedAreas[0]!;
    const area: WorkbookName['area'] = {
      sheetId: sheet.id,
      row: first.top,
      column: first.left,
      rows: first.bottom - first.top + 1,
      columns: first.right - first.left + 1,
    };
    const formula = selectedAreas.length > 1
      ? '=(' + selectedAreas.map(a =>
          quoteSheet(sheet.name) + '$' + columnLetters(a.left) + '$' + a.top +
          (a.top === a.bottom && a.left === a.right ? '' : ':$' + columnLetters(a.right) + '$' + a.bottom)
        ).join(',') + ')'
      : undefined;
    try {
      const basis = session.capture();
      applyStructure(basis, defineName(basis, { id: makeId(), name: trimmed, area, isTable: false, ...(formula ? { formula } : {}) }));
      return { ok: true };
    } catch (error) {
      return { ok: false, message: error instanceof Error ? error.message : invalidNameBoxMessage };
    }
  }

  function ranges(): EditRange[] {
    return selectionAreas(selection).map(area => ({
      sheetId: sheet.id, row: area.top, column: area.left, rows: area.bottom - area.top + 1, columns: area.right - area.left + 1,
    }));
  }

  function applyStructure(basis: WorkbookSnapshot, command: StructureCommand, active?: string, preserveFocus = false, skipCalculation = false) {
    requireDocument(session.isCurrent(basis), 'The workbook changed. Open the command again.');
    const revision = session.revision;
    requireDocument(session.tryExecute(basis, command), 'The workbook changed. Open the command again.');
    editing.clearStatus();
    if (session.revision !== revision) {
      editing.selectionChanged();
      editing.clearCut();
      if (!skipCalculation) workbookChanged(true);
      else setSnapshot(session.capture());
    }
    setBorderTool(undefined);
    if (active && active !== activeSheetIdRef.current) {
      if (!painter?.locked) setBrush(undefined);
      requestedFocus.current = true;
      activeSheetIdRef.current = active;
      setActiveSheetId(active);
    } else if (!preserveFocus) {
      scheduleFocusGrid();
    }
  }

  function openCreateDialog(table: boolean) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const selArea = selectionAreas(selection)[0];
    const initialArea = selArea ? {
      sheetId: sheet.id,
      row: selArea.top,
      column: selArea.left,
      rows: selArea.bottom - selArea.top + 1,
      columns: selArea.right - selArea.left + 1,
    } : { sheetId: sheet.id, row: selection.anchor.row, column: selection.anchor.column, rows: 1, columns: 1 };

    const name = table ? nextTableName(basis.document) : '';
    const extentText = refersTo(basis.document, initialArea);
    const hasHeaders = table ? selectionHasHeaders(basis.document, initialArea) : false;
    setDefinitionDraft({
      name,
      comment: '',
      extentText,
      isTable: table,
      isEdit: false,
      hasHeaders,
    });
  }

  function openEditDialog(entry: WorkbookName, lockExtent = false) {
    if (!editing.commit()) return;
    const basis = session.capture();
    setDefinitionDraft({
      id: entry.id,
      name: entry.name,
      comment: entry.comment ?? '',
      extentText: nameRefersTo(basis.document, entry),
      ...(entry.scopeSheetId !== undefined ? { scopeSheetId: entry.scopeSheetId } : {}),
      isTable: !!entry.isTable,
      isEdit: true,
      lockExtent: lockExtent && !!entry.isTable,
    });
  }

  const marqueeAreas = useMemo<readonly Area[]>(() => {
    const previewText = rangePicker ? rangePicker.initial : namePreviewRefersTo;
    if (!previewText) return [];
    if (rangePicker?.axisMode === 'rows') {
      const span = parseRepeatRows(previewText);
      if (span && span !== 'invalid') {
        return [{ top: span.start, left: 1, bottom: span.end, right: documentLimits.columns }];
      }
      return [];
    }
    if (rangePicker?.axisMode === 'columns') {
      const span = parseRepeatColumns(previewText);
      if (span && span !== 'invalid') {
        return [{ top: 1, left: span.start, bottom: documentLimits.rows, right: span.end }];
      }
      return [];
    }
    return parseRefersToAreas(snapshot.document, previewText, sheet.id)
      .filter(item => item.sheetId === sheet.id)
      .map(item => ({
        top: item.extent.row,
        left: item.extent.column,
        bottom: item.extent.row + item.extent.rows - 1,
        right: item.extent.column + item.extent.columns - 1,
      }));
  }, [rangePicker, namePreviewRefersTo, snapshot.document, sheet.id]);

  function handleDefinitionSubmit(
    name: string,
    comment: string,
    extentText: string,
    headers: boolean,
    scopeSheetId?: string,
  ): string | undefined {
    try {
      const basis = session.capture();
      const isTable = definitionDraft?.isTable ?? false;
      const isEdit = definitionDraft?.isEdit ?? false;
      const id = definitionDraft?.id ?? makeId();
      const prior = basis.document.names.find(entry => entry.id === id);
      const keepInvalid = isEdit && prior?.area.invalid && !prior.formula && extentText.trim().replace(/^=/u, '') === '#REF!';
      let area: WorkbookName['area'];
      let formula: string | undefined;
      const resolvedScope = !isTable ? (isEdit ? prior?.scopeSheetId : scopeSheetId) : undefined;
      if (definitionDraft?.lockExtent && prior) {
        area = prior.area;
      } else if (keepInvalid && prior) {
        area = prior.area;
      } else {
        try {
          area = parseNameExtent(basis.document, sheet.id, extentText);
        } catch (extentErr) {
          if (isTable) throw extentErr;
          const rawBody = extentText.trim();
          const body = rawBody.startsWith('=') ? rawBody.slice(1).trim() : rawBody;
          if (!body) throw extentErr;
          formula = parseDefinedNameFormula(rawBody);
          area = { sheetId: resolvedScope ?? sheet.id, row: 1, column: 1, rows: 1, columns: 1, invalid: true };
        }
      }
      const entry: WorkbookName = {
        id,
        name,
        comment,
        area,
        ...(formula !== undefined ? { formula } : {}),
        isTable,
        ...(resolvedScope !== undefined ? { scopeSheetId: resolvedScope } : {}),
        ...(prior?.design && { design: prior.design }),
        ...(prior?.headerLabels && { headerLabels: prior.headerLabels }),
      };
      let command: StructureCommand;
      if (isTable) {
        if (!isEdit) {
          command = createTable(basis, entry, headers, makeId);
          const pendingStyle = pendingTableStyleRef.current;
          pendingTableStyleRef.current = undefined;
          if (pendingStyle && command.kind === 'structure') {
            const nextDoc = {
              ...command.document,
              names: command.document.names.map(n =>
                n.id === entry.id && n.design
                  ? { ...n, design: { ...n.design, style: pendingStyle } }
                  : n,
              ),
            };
            command = { ...command, document: nextDoc };
          }
        } else {
          command = resizeTable(basis, entry, makeId);
        }
      } else {
        command = defineName(basis, entry);
      }
      applyStructure(basis, command);
      setDefinitionDraft(undefined);
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function handleApplyManagerExtent(id: string, extentText: string): string | undefined {
    try {
      const basis = session.capture();
      const entry = basis.document.names.find(n => n.id === id);
      requireDocument(entry, 'Select a valid name.');
      requireDocument(!entry.isTable, 'Resize the table from the worksheet or Table Design.');
      let updated: WorkbookName;
      try {
        const area = parseNameExtent(basis.document, entry.area.sheetId, extentText);
        const { formula: _dropFormula, ...rest } = entry;
        updated = { ...rest, area };
      } catch (extentErr) {
        const rawBody = extentText.trim();
        const body = rawBody.startsWith('=') ? rawBody.slice(1).trim() : rawBody;
        if (!body) throw extentErr;
        const candidateFormula = parseDefinedNameFormula(rawBody);
        updated = {
          ...entry,
          formula: candidateFormula,
          area: { sheetId: entry.scopeSheetId ?? entry.area.sheetId, row: 1, column: 1, rows: 1, columns: 1, invalid: true },
        };
      }
      const command = entry.isTable ? resizeTable(basis, updated, makeId) : defineName(basis, updated);
      applyStructure(basis, command);
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function handleDeleteNames(ids: readonly string[]) {
    try {
      const basis = session.capture();
      applyStructure(basis, deleteNames(basis, ids));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function openApplyNames() {
    if (!editing.commit()) return;
    const basis = session.capture();
    if (!visibleDefinedNames(basis.document, sheet.id).some(n => !n.area.invalid)) {
      editing.reject(new Error('There are no defined names to apply.'));
      return;
    }
    setApplyNamesOpen(true);
  }

  function handleApplyNamesSubmit(options: ApplyNamesOptions): string | undefined {
    try {
      const basis = session.capture();
      const command = applyNames(basis, sheet.id, ranges(), options);
      applyStructure(basis, command);
      setApplyNamesOpen(false);
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function openCreateFromSelection() {
    if (!editing.commit()) return;
    const areas = selectionAreas(selection);
    if (areas.length !== 1) {
      editing.reject(new Error('Select one contiguous range of at least two cells.'));
      return;
    }
    const sel = areas[0]!;
    const extent: CellExtent = {
      row: sel.top,
      column: sel.left,
      rows: sel.bottom - sel.top + 1,
      columns: sel.right - sel.left + 1,
    };
    if (extent.rows < 2 && extent.columns < 2) {
      editing.reject(new Error('Select a range of at least two cells to create names from selection.'));
      return;
    }
    const basis = session.capture();
    setCreateFromSelectionOpen(inferCreateFromSelectionDefaults(basis.document, sheet.id, extent));
  }

  function handlePlanCreateFromSelection(
    options: CreateFromSelectionOptions,
  ): { readonly ok: true; readonly candidates: readonly CreateNameCandidate[] } | { readonly ok: false; readonly error: string } {
    try {
      const areas = selectionAreas(selection);
      requireDocument(areas.length === 1, 'Select one contiguous range of at least two cells.');
      const sel = areas[0]!;
      const extent: CellExtent = {
        row: sel.top,
        column: sel.left,
        rows: sel.bottom - sel.top + 1,
        columns: sel.right - sel.left + 1,
      };
      const basis = session.capture();
      return { ok: true, candidates: planCreateNamesFromSelection(basis.document, sheet.id, extent, options) };
    } catch (err: unknown) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) };
    }
  }

  function handleCommitCreateFromSelection(candidates: readonly CreateNameCandidate[]): string | undefined {
    try {
      const basis = session.capture();
      const command = createNamesFromSelection(basis, candidates, makeId);
      applyStructure(basis, command);
      setCreateFromSelectionOpen(undefined);
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function handleUseInFormula(name: string) {
    if (editing.draft) {
      const caret = editorSelection() ?? { start: editing.draft.text.length, end: editing.draft.text.length };
      editing.insertText(name, caret);
      return;
    }
    const initial = '=' + name;
    editing.begin(activeTarget, 'inline', initial, false, { start: initial.length, end: initial.length });
  }

  function openPasteNameDialog() {
    const basis = session.capture();
    if (visibleDefinedNames(basis.document, sheet.id).length === 0) {
      editing.reject(new Error('There are no defined names to paste.'));
      return;
    }
    if (editing.draft) {
      const caret = editorSelection() ?? { start: editing.draft.text.length, end: editing.draft.text.length };
      editing.suspendBlur(true);
      setPasteNameState({ editingFormula: true, selection: caret });
      return;
    }
    setPasteNameState({ editingFormula: false });
  }

  function showNamedExtent(extentText: string) {
    const resolved = parseRefersToAreas(session.capture().document, extentText, sheet.id);
    if (resolved.length === 0) {
      scheduleFocusGrid();
      return;
    }
    const targetSheetId = resolved[0]!.sheetId;
    const areas: Area[] = resolved
      .filter(item => item.sheetId === targetSheetId)
      .map(item => ({
        top: item.extent.row,
        left: item.extent.column,
        bottom: lastRow(item.extent),
        right: lastColumn(item.extent),
      }));
    const last = areas[areas.length - 1]!;
    const next: GridSelection = {
      anchor: { row: last.top, column: last.left },
      end: { row: last.bottom, column: last.right },
      kind: 'cells',
      additional: areas.slice(0, -1),
    };
    setSelections(current => new Map(current).set(targetSheetId, next));
    if (targetSheetId !== sheet.id) {
      requestedFocus.current = true;
      setActiveSheetId(targetSheetId);
    }
    const first = areas[0]!;
    requestAnimationFrame(() => {
      worksheet.current?.reveal({ row: first.top, column: first.left });
      worksheet.current?.focus();
    });
  }

  function handlePickRangeFromDefinition(name: string, comment: string, extentText: string, scopeSheetId?: string) {
    setDefinitionDraft(current => {
      if (!current) return current;
      const { scopeSheetId: _prevScope, ...rest } = current;
      return { ...rest, name, comment, extentText, ...(scopeSheetId !== undefined ? { scopeSheetId } : {}) };
    });
    showNamedExtent(extentText);
    setRangePicker({
      initial: extentText,
      multiArea: !(definitionDraft?.isTable),
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) setDefinitionDraft(current => current && { ...current, extentText: picked });
      },
    });
  }

  function handlePickRangeFromManager(extentText: string) {
    showNamedExtent(extentText);
    setRangePicker({
      initial: extentText,
      multiArea: true,
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) setPickedManagerExtent(picked);
      },
    });
  }

  function handlePickRangeFromFunctionArgs(index: number, currentValue: string) {
    if (!functionArgsDialog) return;
    const originSheet = snapshot.document.sheets.find(item => item.id === functionArgsDialog.target.sheetId)?.name ?? sheet.name;
    const initial = currentValue.trim()
      ? (currentValue.trim().startsWith('=') ? currentValue.trim() : `=${currentValue.trim()}`)
      : '';
    setRangePicker({
      initial,
      onDone: picked => {
        setRangePicker(undefined);
        if (!picked) return;
        const formatted = formatArgumentReference(picked, originSheet);
        setFunctionArgsDialog(current => current ? {
          ...current,
          values: current.values.map((val, i) => (i === index ? formatted : val)),
          activeIndex: index,
        } : undefined);
      },
    });
  }

  function handleConfirmFunctionArgs(localizedFormula: string) {
    if (!functionArgsDialog) return;
    const { target } = functionArgsDialog;
    if (!editing.commitFormula(target, localizedFormula)) return;
    setFunctionArgsDialog(undefined);
    scheduleFocusGrid();
  }

  function resolveChartSourceFormula(doc: WorkbookDocument): string {
    const selAreas = selectionAreas(selection);
    if (selAreas.length > 1) {
      return '=' + selAreas.map(area => refersTo(doc, {
        sheetId: sheet.id,
        row: area.top,
        column: area.left,
        rows: area.bottom - area.top + 1,
        columns: area.right - area.left + 1,
      }).slice(1)).join(',');
    }
    if (activeTable) {
      return refersTo(doc, activeTable.area);
    }
    const selArea = selAreas[0];
    if (selArea && (selArea.bottom > selArea.top || selArea.right > selArea.left)) {
      return refersTo(doc, {
        sheetId: sheet.id,
        row: selArea.top,
        column: selArea.left,
        rows: selArea.bottom - selArea.top + 1,
        columns: selArea.right - selArea.left + 1,
      });
    }
    const region = currentRegion(doc, {
      sheetId: sheet.id,
      row: selection.anchor.row,
      column: selection.anchor.column,
      rows: 1,
      columns: 1,
    });
    return refersTo(doc, region);
  }

  function insertChartWithType(
    chartType: ChartType,
    explicitSourceFormula?: string,
    explicitSeriesBy?: 'columns' | 'rows',
    comboPreset?: ComboPresetId,
    comboOverrides?: readonly ComboSeriesOverride[],
  ) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const formula = explicitSourceFormula ?? resolveChartSourceFormula(basis.document);
    const sourceArea = resolveFormulaExtent(basis.document, sheet.id, formula);
    const selArea = selectionAreas(selection)[0];
    const anchorRow = Math.max(1, sourceArea?.row ?? selArea?.top ?? selection.anchor.row);
    const anchorCol = Math.min(
      documentLimits.columns,
      (sourceArea ? sourceArea.column + sourceArea.columns : (selArea?.right ?? selection.anchor.column) + 1) + 1,
    );
    let customSeries;
    let resolvedSeriesBy = explicitSeriesBy;
    if (chartType === 'combo') {
      const inferred = inferChartSeriesFromSource(basis.document, { kind: 'range', formula }, sheet.id, chartType, explicitSeriesBy);
      resolvedSeriesBy = inferred.seriesBy;
      const ovList = comboOverrides ?? buildComboPresetOverrides(inferred.series.length, comboPreset ?? 'colLine');
      customSeries = inferred.series.map((s, idx) => {
        const ov = ovList[idx];
        return {
          id: makeId(),
          ...s,
          ...(ov && { chartType: ov.chartType, secondaryAxis: ov.secondaryAxis }),
        };
      });
    }
    const prevCount = basis.document.charts?.length ?? 0;
    const cmd = createChart(basis, {
      chartType,
      source: { kind: 'range', formula },
      ...(resolvedSeriesBy && { seriesBy: resolvedSeriesBy }),
      ...(customSeries && { series: customSeries }),
      placement: { sheetId: sheet.id, row: anchorRow, column: anchorCol, offsetX: 12, offsetY: 8, width: 480, height: 300 },
    }, makeId);
    applyStructure(basis, cmd);
    const inserted = cmd.document.charts?.[prevCount];
    if (inserted) setSelectedChartIds([inserted.id]);
    setInsertChartDraft(undefined);
  }

  function openInsertChartDialog(tab: 'recommended' | 'all', category?: CoreChartCategoryTab) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const sourceFormula = resolveChartSourceFormula(basis.document);
    setInsertChartDraft({ tab, ...(category && { category }), sourceFormula });
  }

  function handleChartPlacement(chartId: DocumentId, placement: Partial<ChartPlacement>) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, moveResizeChart(basis, chartId, placement), undefined, true);
  }

  function handleChartDelete(chartId: DocumentId) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const chartSet = new Set(selectedChartIds);
    const refsToDelete: readonly FloatingObjectRef[] = chartSet.has(chartId) && selectedFloatingRefs.length > 1
      ? selectedFloatingRefs
      : expandRefsToList(expandFloatingGroupRefs(basis.document, sheet.id, [{ kind: 'chart', id: chartId }]));
    applyStructure(basis, deleteFloatingObjects(basis, sheet.id, refsToDelete));
    clearDeletedSelection(refsToDelete);
  }

  function handleUpdateChart(chartId: DocumentId, patch: ChartUpdatePatch) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, updateChart(basis, chartId, patch), undefined, true);
  }

  function handleReorderChart(chartId: DocumentId, action: ChartReorderAction) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const chartSet = new Set(selectedChartIds);
    const refs: readonly FloatingObjectRef[] = chartSet.has(chartId) && selectedFloatingRefs.length > 1
      ? selectedFloatingRefs
      : [{ kind: 'chart', id: chartId }];
    applyStructure(basis, reorderFloatingObjects(basis, sheet.id, refs, action));
  }

  function handleResetChartToStyle(chartId: DocumentId) {
    const target = snapshot.document.charts?.find(c => c.id === chartId);
    if (!target) return;
    handleUpdateChart(chartId, resetChartToStyle(target));
  }

  async function handleInsertPictureFile(file: File, mode: PictureInsertMode = 'overCells') {
    if (!editing.commit()) return;
    try {
      const loaded = await readPictureFile(file);
      const basis = session.capture();
      const targetAnchor = selection.anchor;
      const inCell = mode === 'inCell';
      const command = insertPicture(basis, {
        media: {
          mimeType: loaded.mimeType,
          dataBase64: loaded.dataBase64,
          width: loaded.width,
          height: loaded.height,
          fileName: loaded.fileName,
        },
        placement: {
          sheetId: sheet.id,
          row: targetAnchor.row,
          column: targetAnchor.column,
          width: loaded.initialWidth,
          height: loaded.initialHeight,
        },
        inCell,
      }, makeId);
      const inserted = command.document.drawings?.at(-1);
      applyStructure(basis, command, undefined, true);
      if (inCell) {
        setSelectedDrawingIds([]);
        setDrawingCropMode(false);
        focusGrid();
      } else if (inserted) {
        setSelectedChartIds([]);
        setFormatChartPaneOpen(false);
        setSelectedDrawingIds([inserted.id]);
        setDrawingCropMode(false);
      }
    } catch (error: unknown) {
      editing.reject(error instanceof Error ? error : new Error(String(error)));
    }
  }

  function handleDrawingPlacement(drawingId: DocumentId, patch: Partial<DrawingPlacement>) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, updateDrawingPlacement(basis, drawingId, patch), undefined, true);
  }

  function handleUpdatePictureStyle(drawingId: DocumentId, patch: PictureStylePatch) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, updatePictureStyle(basis, drawingId, patch), undefined, true);
  }

  function expandRefsToList(expanded: {
    readonly drawingIds: ReadonlySet<DocumentId>;
    readonly chartIds: ReadonlySet<DocumentId>;
    readonly inkIds: ReadonlySet<DocumentId>;
  }): FloatingObjectRef[] {
    return [
      ...[...expanded.drawingIds].map(id => ({ kind: 'drawing' as const, id })),
      ...[...expanded.chartIds].map(id => ({ kind: 'chart' as const, id })),
      ...[...expanded.inkIds].map(id => ({ kind: 'ink' as const, id })),
    ];
  }

  function clearDeletedSelection(refs: readonly FloatingObjectRef[]) {
    const dDel = new Set(refs.filter(r => r.kind === 'drawing').map(r => r.id));
    const cDel = new Set(refs.filter(r => r.kind === 'chart').map(r => r.id));
    const iDel = new Set(refs.filter(r => r.kind === 'ink').map(r => r.id));
    const sDel = new Set(refs.filter(r => r.kind === 'slicer').map(r => r.id));
    const tDel = new Set(refs.filter(r => r.kind === 'timeline').map(r => r.id));
    if (dDel.size > 0) {
      setSelectedDrawingIds(cur => cur.filter(id => !dDel.has(id)));
      setDrawingCropMode(false);
    }
    if (cDel.size > 0) {
      setSelectedChartIds(cur => {
        const next = cur.filter(id => !cDel.has(id));
        if (next.length !== 1) setFormatChartPaneOpen(false);
        return next;
      });
    }
    if (iDel.size > 0) {
      setSelectedInkIds(cur => cur.filter(id => !iDel.has(id)));
    }
    if (sDel.size > 0) {
      setSelectedSlicerIds(cur => cur.filter(id => !sDel.has(id)));
      setSelectedSlicerId(cur => (cur && sDel.has(cur) ? undefined : cur));
    }
    if (tDel.size > 0) {
      setSelectedTimelineIds(cur => cur.filter(id => !tDel.has(id)));
      setSelectedTimelineId(cur => (cur && tDel.has(cur) ? undefined : cur));
    }
  }

  function handleUpdateFloatingPlacements(
    updates: {
      readonly drawings?: readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[];
      readonly charts?: readonly { readonly id: DocumentId; readonly patch: Partial<ChartPlacement> }[];
      readonly ink?: readonly { readonly id: DocumentId; readonly points: readonly InkPoint[] }[];
      readonly slicers?: readonly { readonly id: DocumentId; readonly patch: Partial<import('../core/slicer').SlicerAnchor> }[];
      readonly timelines?: readonly { readonly id: DocumentId; readonly patch: Partial<TimelineAnchor> }[];
    },
    label = 'Move/Resize Objects',
  ) {
    const count =
      (updates.drawings?.length ?? 0) +
      (updates.charts?.length ?? 0) +
      (updates.ink?.length ?? 0) +
      (updates.slicers?.length ?? 0) +
      (updates.timelines?.length ?? 0);
    if (count === 0 || !editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, updateFloatingPlacements(basis, sheet.id, updates, label), undefined, true);
  }

  function handleAlignDrawings(alignment: DrawingAlignAction) {
    if (selectedFloatingRefs.length < 2) return;
    const result = worksheet.current?.alignFloatingObjects(
      selectedDrawings,
      selectedChartsOnSheet,
      selectedInkStrokes,
      alignment,
      selectedSlicersOnSheet,
      selectedTimelinesOnSheet,
    );
    if (
      result && (
        result.drawings.length > 0 ||
        result.charts.length > 0 ||
        result.ink.length > 0 ||
        (result.slicers?.length ?? 0) > 0 ||
        (result.timelines?.length ?? 0) > 0
      )
    ) {
      handleUpdateFloatingPlacements(result, 'Align Objects');
    }
  }

  function handleRotateDrawings(action: DrawingRotateAction) {
    if (!canRotateFloating || selectedFloatingRefs.length === 0) return;
    const result = worksheet.current?.rotateFloatingObjects(
      selectedDrawings,
      selectedInkStrokes,
      action,
      isSingleFloatingGroup,
    );
    if (result && (result.drawings.length > 0 || result.ink.length > 0)) {
      handleUpdateFloatingPlacements(result, 'Rotate Objects');
    }
  }

  function handleGroupFloating() {
    if (!canGroupFloating || !editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, groupFloatingObjects(basis, sheet.id, selectedFloatingRefs, makeId), undefined, true);
    setLastUngroupedRefs([]);
  }

  function handleUngroupFloating() {
    if (floatingGroupIds.length === 0 || !editing.commit()) return;
    const basis = session.capture();
    const targetGroups = new Set(floatingGroupIds);
    const memberRefs: FloatingObjectRef[] = [
      ...sheetDrawings
        .filter(d => d.groupId && targetGroups.has(d.groupId) && !(d.kind === 'picture' && d.inCell) && !d.hidden)
        .map(d => ({ kind: 'drawing' as const, id: d.id })),
      ...sheetCharts
        .map(c => c.chart)
        .filter(c => c.groupId && targetGroups.has(c.groupId))
        .map(c => ({ kind: 'chart' as const, id: c.id })),
      ...sheetInkStrokes
        .filter(s => s.groupId && targetGroups.has(s.groupId) && !s.hidden)
        .map(s => ({ kind: 'ink' as const, id: s.id })),
      ...sheetSlicers
        .filter(s => s.groupId && targetGroups.has(s.groupId))
        .map(s => ({ kind: 'slicer' as const, id: s.id })),
      ...sheetTimelines
        .filter(t => t.groupId && targetGroups.has(t.groupId))
        .map(t => ({ kind: 'timeline' as const, id: t.id })),
    ];
    applyStructure(basis, ungroupFloatingObjects(basis, sheet.id, floatingGroupIds), undefined, true);
    setLastUngroupedRefs(memberRefs);
  }

  function handleRegroupFloating() {
    if (!canRegroupFloating || !editing.commit()) return;
    const validDrawings = lastUngroupedRefs
      .filter(r => r.kind === 'drawing' && sheetDrawings.some(d => d.id === r.id && !(d.kind === 'picture' && d.inCell) && !d.hidden))
      .map(r => r.id);
    const validCharts = lastUngroupedRefs
      .filter(r => r.kind === 'chart' && sheetCharts.some(c => c.chart.id === r.id))
      .map(r => r.id);
    const validInk = lastUngroupedRefs
      .filter(r => r.kind === 'ink' && sheetInkStrokes.some(s => s.id === r.id && !s.hidden))
      .map(r => r.id);
    const validRefs: FloatingObjectRef[] = [
      ...validDrawings.map(id => ({ kind: 'drawing' as const, id })),
      ...validCharts.map(id => ({ kind: 'chart' as const, id })),
      ...validInk.map(id => ({ kind: 'ink' as const, id })),
    ];
    if (validRefs.length < 2) return;
    const basis = session.capture();
    applyStructure(basis, groupFloatingObjects(basis, sheet.id, validRefs, makeId), undefined, true);
    setSelectedDrawingIds(validDrawings);
    setSelectedChartIds(validCharts);
    setSelectedInkIds(validInk);
    setLastUngroupedRefs([]);
  }

  function handleReorderFloating(action: DrawingReorderAction, refs: readonly FloatingObjectRef[] = selectedFloatingRefs) {
    if (refs.length === 0 || !editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, reorderFloatingObjects(basis, sheet.id, refs, action), undefined, true);
  }

  function handleDeleteFloating(refs: readonly FloatingObjectRef[] = selectedFloatingRefs) {
    if (refs.length === 0 || !editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, deleteFloatingObjects(basis, sheet.id, refs));
    clearDeletedSelection(refs);
  }

  function handleResetPicture(drawingId: DocumentId, resetSize = false) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, resetPicture(basis, drawingId, resetSize), undefined, true);
    setDrawingCropMode(false);
  }

  function handleReorderDrawing(drawingId: DocumentId, action: DrawingReorderAction) {
    if (!editing.commit()) return;
    const basis = session.capture();
    if (selectedDrawingSet.has(drawingId) && selectedFloatingRefs.length > 1) {
      applyStructure(basis, reorderFloatingObjects(basis, sheet.id, selectedFloatingRefs, action), undefined, true);
      return;
    }
    const current = basis.document.drawings?.find(d => d.id === drawingId);
    if (current?.groupId) {
      applyStructure(basis, reorderFloatingObjects(basis, sheet.id, [{ kind: 'drawing', id: drawingId }], action), undefined, true);
      return;
    }
    applyStructure(basis, reorderDrawing(basis, drawingId, action), undefined, true);
  }

  function handleSetPictureInCell(drawingId: DocumentId, inCell: boolean) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const targetCell = inCell ? selection.anchor : undefined;
    applyStructure(basis, setPictureInCell(basis, drawingId, inCell, targetCell), undefined, true);
    if (inCell) {
      setSelectedDrawingIds([]);
      setDrawingCropMode(false);
      focusGrid();
    } else {
      setSelectedChartIds([]);
      setFormatChartPaneOpen(false);
      setSelectedDrawingIds([drawingId]);
      setDrawingCropMode(false);
    }
  }

  async function handleChangePictureFile(drawingId: DocumentId, file: File) {
    if (!editing.commit()) return;
    try {
      const loaded = await readPictureFile(file);
      const basis = session.capture();
      applyStructure(basis, replacePictureMedia(basis, drawingId, {
        mimeType: loaded.mimeType,
        dataBase64: loaded.dataBase64,
        width: loaded.width,
        height: loaded.height,
        fileName: loaded.fileName,
      }, makeId), undefined, true);
    } catch (error: unknown) {
      editing.reject(error instanceof Error ? error : new Error(String(error)));
    }
  }

  async function handleCompressPicturesSubmit(drawingId: DocumentId, payload: CompressPicturesSubmit) {
    setCompressDialogDrawingId(undefined);
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      const targets = (basis.document.drawings ?? []).filter(
        (d): d is PictureObject => d.kind === 'picture' && (!payload.applyToThisOnly || d.id === drawingId),
      );
      const targetPpi =
        payload.resolution === '330' ? 330
          : payload.resolution === '220' ? 220
            : payload.resolution === '150' ? 150
              : payload.resolution === '96' ? 96
                : undefined;
      const updates: CompressPictureUpdate[] = [];
      for (const pic of targets) {
        const asset = basis.document.media?.find(m => m.id === pic.mediaId);
        if (!asset) continue;
        const compressed = await compressPictureAsset(asset, pic, {
          deleteCropped: payload.deleteCropped,
          ...(targetPpi !== undefined && { targetPpi }),
        });
        const clearCrop = payload.deleteCropped && pic.crop !== undefined;
        if (compressed || clearCrop) {
          updates.push({
            drawingId: pic.id,
            ...(compressed && { media: compressed }),
            ...(clearCrop && { clearCrop: true }),
          });
        }
      }
      if (updates.length > 0) {
        applyStructure(basis, compressPictures(basis, updates, makeId), undefined, true);
      }
    } catch (error: unknown) {
      editing.reject(error instanceof Error ? error : new Error(String(error)));
    }
  }

  function handleDeleteDrawing(drawingId: DocumentId) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const refs: readonly FloatingObjectRef[] = selectedDrawingSet.has(drawingId) && selectedFloatingRefs.length > 1
      ? selectedFloatingRefs
      : expandRefsToList(expandFloatingGroupRefs(basis.document, sheet.id, [{ kind: 'drawing', id: drawingId }]));
    if (refs.length > 1) {
      applyStructure(basis, deleteFloatingObjects(basis, sheet.id, refs));
      clearDeletedSelection(refs);
      return;
    }
    applyStructure(basis, deleteDrawing(basis, drawingId));
    clearDeletedSelection([{ kind: 'drawing', id: drawingId }]);
  }

  function handleDeleteDrawings(drawingIds: readonly DocumentId[]) {
    if (drawingIds.length === 0 || !editing.commit()) return;
    const refs: readonly FloatingObjectRef[] = selectedFloatingRefs.length > drawingIds.length
      ? selectedFloatingRefs
      : drawingIds.map(id => ({ kind: 'drawing' as const, id }));
    handleDeleteFloating(refs);
  }

  function handleDuplicateDrawing(drawingId: DocumentId) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const command = duplicateDrawing(basis, drawingId, makeId);
    const cloned = command.document.drawings?.at(-1);
    applyStructure(basis, command, undefined, true);
    if (cloned) {
      setSelectedChartIds([]);
      setFormatChartPaneOpen(false);
      setSelectedDrawingIds([cloned.id]);
      setSelectedInkIds([]);
      setDrawingCropMode(false);
    }
  }

  function captureFloatingPayload(refs: readonly FloatingObjectRef[]): FloatingClipboardPayload | undefined {
    if (refs.length === 0) return undefined;
    const expanded = expandFloatingGroupRefs(snapshot.document, sheet.id, refs);
    const drawings = (snapshot.document.drawings ?? []).filter(d => expanded.drawingIds.has(d.id));
    const charts = (snapshot.document.charts ?? []).filter(c => expanded.chartIds.has(c.id));
    const inkStrokes = sheetInkStrokes.filter(s => expanded.inkIds.has(s.id));
    const slicers = (snapshot.document.slicers ?? []).filter(s => expanded.slicerIds.has(s.id));
    const timelines = (snapshot.document.timelines ?? []).filter(t => expanded.timelineIds.has(t.id));
    if (drawings.length + charts.length + inkStrokes.length + slicers.length + timelines.length === 0) return undefined;
    const usedMediaIds = new Set<DocumentId>();
    for (const d of drawings) {
      if (d.kind === 'picture') usedMediaIds.add(d.mediaId);
      else if (d.kind === 'shape' && d.fill?.kind === 'picture' && d.fill.mediaId) usedMediaIds.add(d.fill.mediaId);
    }
    const media = (snapshot.document.media ?? []).filter(m => usedMediaIds.has(m.id));
    return {
      drawings,
      media,
      charts,
      inkStrokes,
      ...(slicers.length > 0 ? { slicers } : {}),
      ...(timelines.length > 0 ? { timelines } : {}),
    };
  }

  function handleCopyFloating(refs: readonly FloatingObjectRef[] = selectedFloatingRefs) {
    const payload = captureFloatingPayload(refs);
    if (!payload) return;
    editing.clearClipboard();
    setFloatingClipboard({ mode: 'copy', ...payload });
  }

  function handleCutFloating(refs: readonly FloatingObjectRef[] = selectedFloatingRefs) {
    const payload = captureFloatingPayload(refs);
    if (!payload || !editing.commit()) return;
    editing.clearClipboard();
    setFloatingClipboard({ mode: 'cut', ...payload });
    const expanded = expandFloatingGroupRefs(snapshot.document, sheet.id, refs);
    const expandedRefs = expandRefsToList(expanded);
    const basis = session.capture();
    applyStructure(basis, deleteFloatingObjects(basis, sheet.id, expandedRefs));
    clearDeletedSelection(expandedRefs);
  }

  function handleCopyDrawing(drawingId: DocumentId) {
    const refs: readonly FloatingObjectRef[] = selectedDrawingSet.has(drawingId) && selectedFloatingRefs.length > 1
      ? selectedFloatingRefs
      : [{ kind: 'drawing', id: drawingId }];
    handleCopyFloating(refs);
  }

  function handleCutDrawing(drawingId: DocumentId) {
    const refs: readonly FloatingObjectRef[] = selectedDrawingSet.has(drawingId) && selectedFloatingRefs.length > 1
      ? selectedFloatingRefs
      : [{ kind: 'drawing', id: drawingId }];
    handleCutFloating(refs);
  }

  function handleCopyChart(chartId: DocumentId) {
    const refs: readonly FloatingObjectRef[] = selectedChartIds.includes(chartId) && selectedFloatingRefs.length > 1
      ? selectedFloatingRefs
      : [{ kind: 'chart', id: chartId }];
    handleCopyFloating(refs);
  }

  function handleCutChart(chartId: DocumentId) {
    const refs: readonly FloatingObjectRef[] = selectedChartIds.includes(chartId) && selectedFloatingRefs.length > 1
      ? selectedFloatingRefs
      : [{ kind: 'chart', id: chartId }];
    handleCutFloating(refs);
  }

  function handlePasteFloating() {
    if (!floatingClipboard) return;
    if (!editing.commit()) return;
    const basis = session.capture();
    const res = pasteFloatingObjects(basis, sheet.id, floatingClipboard, makeId);
    applyStructure(basis, res.command, undefined, true);
    setSelectedDrawingIds(res.createdDrawingIds);
    setSelectedChartIds(res.createdChartIds);
    setSelectedInkIds(res.createdInkIds);
    setDrawingCropMode(false);
    if (res.createdChartIds.length !== 1) setFormatChartPaneOpen(false);
    if (floatingClipboard.mode === 'cut') {
      setFloatingClipboard(undefined);
    }
    focusGrid();
  }

  function handleSelectShapeTool(item: ShapeGalleryItem) {
    setBorderTool(undefined);
    setBrush(undefined);
    setSelectObjectsMode(false);
    setSelectedChartIds([]);
    setFormatChartPaneOpen(false);
    setSelectedDrawingIds([]);
    setSelectedInkIds([]);
    setFormatInkPane(undefined);
    setDrawTool('select');
    setDrawingCropMode(false);
    setPendingDrawTool(item);
    focusGrid();
  }

  function handleToggleSelectObjects() {
    setBorderTool(undefined);
    setBrush(undefined);
    setPendingDrawTool(undefined);
    setSelectObjectsMode(cur => !cur);
    focusGrid();
  }

  function handleToggleSelectionPane() {
    setSelectionPaneOpen(cur => {
      const next = !cur;
      if (next) {
        setFormatPicturePane(undefined);
        setFormatShapePane(undefined);
        setFormatInkPane(undefined);
        setFormatChartPaneOpen(false);
        setPivotFieldListOpen(false);
      }
      return next;
    });
  }

  function handleUpdateDrawingMeta(drawingId: DocumentId, patch: DrawingMetaPatch) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, updateDrawingMeta(basis, drawingId, patch), undefined, true);
    if (patch.hidden === true) {
      setSelectedDrawingIds(cur => cur.filter(id => id !== drawingId));
    }
  }

  function handleSetAllDrawingsHidden(hidden: boolean) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, setAllDrawingsHidden(basis, sheet.id, hidden), undefined, true);
    if (sheetInkStrokes.length > 0) {
      updateInkStrokes(
        session,
        sheet.id,
        sheetInkStrokes.map(s => ({ id: s.id, patch: { hidden: hidden || null } })),
        hidden ? 'Hide All Ink' : 'Show All Ink',
      );
      workbookChanged(true);
    }
    if (hidden) {
      setSelectedDrawingIds([]);
      setSelectedInkIds([]);
    }
  }

  function runInkMutation(fn: () => boolean) {
    if (!editing.commit()) return;
    const rev = session.revision;
    if (fn() && session.revision !== rev) {
      editing.selectionChanged();
      editing.clearCut();
      workbookChanged(true);
    }
  }

  function handleSelectInk(inkIds: readonly DocumentId[], additive = false) {
    if (inkIds.length === 0) {
      setSelectedInkIds([]);
      setFormatInkPane(undefined);
      return;
    }
    if (!additive) {
      const expanded = expandFloatingGroupRefs(
        snapshot.document,
        sheet.id,
        inkIds.map(id => ({ kind: 'ink' as const, id })),
      );
      setSelectedInkIds([...expanded.inkIds]);
      setSelectedDrawingIds([...expanded.drawingIds]);
      setSelectedChartIds([...expanded.chartIds]);
      if (expanded.chartIds.size === 0) setFormatChartPaneOpen(false);
      if (expanded.drawingIds.size === 0) {
        setFormatPicturePane(undefined);
        setFormatShapePane(undefined);
      }
      setDrawingCropMode(false);
      setPendingDrawTool(undefined);
      return;
    }
    const nextInkSet = new Set(inkIds);
    const prevInkSet = new Set(selectedInkIds);
    const added = inkIds.filter(id => !prevInkSet.has(id));
    const removed = selectedInkIds.filter(id => !nextInkSet.has(id));
    let nextDrawings = selectedDrawingIds;
    let nextCharts = selectedChartIds;
    let finalInk = [...inkIds];

    if (added.length > 0) {
      const exp = expandFloatingGroupRefs(
        snapshot.document,
        sheet.id,
        added.map(id => ({ kind: 'ink' as const, id })),
      );
      finalInk = [...new Set([...finalInk, ...exp.inkIds])];
      nextDrawings = [...new Set([...nextDrawings, ...exp.drawingIds])];
      nextCharts = [...new Set([...nextCharts, ...exp.chartIds])];
    }
    if (removed.length > 0) {
      const exp = expandFloatingGroupRefs(
        snapshot.document,
        sheet.id,
        removed.map(id => ({ kind: 'ink' as const, id })),
      );
      finalInk = finalInk.filter(id => !exp.inkIds.has(id));
      nextDrawings = nextDrawings.filter(id => !exp.drawingIds.has(id));
      nextCharts = nextCharts.filter(id => !exp.chartIds.has(id));
    }
    if (finalInk.length === 0 && nextDrawings.length === 0 && nextCharts.length === 0) return;
    setSelectedInkIds(finalInk);
    setSelectedDrawingIds(nextDrawings);
    setSelectedChartIds(nextCharts);
    setDrawingCropMode(false);
    setPendingDrawTool(undefined);
  }

  function handleSelectChart(id: DocumentId | undefined, additive = false) {
    if (id === undefined) {
      setSelectedChartIds([]);
      setFormatChartPaneOpen(false);
      return;
    }
    const expanded = expandFloatingGroupRefs(snapshot.document, sheet.id, [{ kind: 'chart', id }]);
    if (additive) {
      const dSet = new Set(selectedDrawingIds);
      const cSet = new Set(selectedChartIds);
      const iSet = new Set(selectedInkIds);
      const sSet = new Set(selectedSlicerIds);
      const tSet = new Set(selectedTimelineIds);
      const allPresent =
        [...expanded.drawingIds].every(did => dSet.has(did)) &&
        [...expanded.chartIds].every(cid => cSet.has(cid)) &&
        [...expanded.inkIds].every(iid => iSet.has(iid)) &&
        [...expanded.slicerIds].every(sid => sSet.has(sid)) &&
        [...expanded.timelineIds].every(tid => tSet.has(tid));
      const nextDrawings = allPresent
        ? selectedDrawingIds.filter(did => !expanded.drawingIds.has(did))
        : [...selectedDrawingIds, ...[...expanded.drawingIds].filter(did => !dSet.has(did))];
      const nextCharts = allPresent
        ? selectedChartIds.filter(cid => !expanded.chartIds.has(cid))
        : [...selectedChartIds, ...[...expanded.chartIds].filter(cid => !cSet.has(cid))];
      const nextInk = allPresent
        ? selectedInkIds.filter(iid => !expanded.inkIds.has(iid))
        : [...selectedInkIds, ...[...expanded.inkIds].filter(iid => !iSet.has(iid))];
      const nextSlicers = allPresent
        ? selectedSlicerIds.filter(sid => !expanded.slicerIds.has(sid))
        : [...selectedSlicerIds, ...[...expanded.slicerIds].filter(sid => !sSet.has(sid))];
      const nextTimelines = allPresent
        ? selectedTimelineIds.filter(tid => !expanded.timelineIds.has(tid))
        : [...selectedTimelineIds, ...[...expanded.timelineIds].filter(tid => !tSet.has(tid))];
      if (nextDrawings.length + nextCharts.length + nextInk.length + nextSlicers.length + nextTimelines.length === 0) return;
      setSelectedDrawingIds(nextDrawings);
      setSelectedChartIds(nextCharts);
      setSelectedInkIds(nextInk);
      setSelectedSlicerIds(nextSlicers);
      setSelectedSlicerId(nextSlicers.at(-1));
      setSelectedTimelineIds(nextTimelines);
      setSelectedTimelineId(nextTimelines.at(-1));
      setDrawingCropMode(false);
      setPendingDrawTool(undefined);
      return;
    }
    setSelectedChartIds([...expanded.chartIds]);
    setSelectedDrawingIds([...expanded.drawingIds]);
    setSelectedInkIds([...expanded.inkIds]);
    setSelectedSlicerIds([...expanded.slicerIds]);
    setSelectedSlicerId([...expanded.slicerIds].at(-1));
    setSelectedTimelineIds([...expanded.timelineIds]);
    setSelectedTimelineId([...expanded.timelineIds].at(-1));
    if (expanded.inkIds.size === 0) setFormatInkPane(undefined);
    if (expanded.drawingIds.size === 0) {
      setFormatPicturePane(undefined);
      setFormatShapePane(undefined);
    }
    setDrawingCropMode(false);
    setPendingDrawTool(undefined);
  }

  function handleCommitInkStroke(points: readonly InkPoint[]) {
    setInkHidden(false);
    runInkMutation(() => {
      addInkStroke(session, sheet.id, {
        tool: activePenSlot.tool,
        colorRgb: activePenSlot.colorRgb,
        ...(activePenSlot.effect ? { effect: activePenSlot.effect } : {}),
        width: activePenSlot.width,
        opacity: activePenSlot.opacity,
        points,
      }, makeId);
      return true;
    });
  }

  function handleEraseInkStrokes(inkIds: readonly DocumentId[]) {
    const removeSet = new Set(inkIds);
    runInkMutation(() => eraseInkStrokes(session, sheet.id, inkIds));
    setSelectedInkIds(cur => cur.filter(id => !removeSet.has(id)));
  }

  function handleUpdateInkStrokes(
    updates: readonly { readonly id: DocumentId; readonly patch: InkStrokePatch }[],
    label = 'Format Ink',
  ) {
    runInkMutation(() => updateInkStrokes(session, sheet.id, updates, label));
  }

  function handleReorderInk(inkIds: readonly DocumentId[], action: InkReorderAction) {
    if (inkIds.length === 0 || !editing.commit()) return;
    const basis = session.capture();
    const refs: readonly FloatingObjectRef[] = selectedFloatingRefs.length > inkIds.length && inkIds.some(id => selectedInkSet.has(id))
      ? selectedFloatingRefs
      : inkIds.map(id => ({ kind: 'ink' as const, id }));
    applyStructure(basis, reorderFloatingObjects(basis, sheet.id, refs, action), undefined, true);
  }

  function handleGroupInk(inkIds: readonly DocumentId[]) {
    if (!editing.commit()) return;
    const refs: readonly FloatingObjectRef[] = selectedFloatingRefs.length > inkIds.length
      ? selectedFloatingRefs
      : inkIds.map(id => ({ kind: 'ink' as const, id }));
    if (refs.length < 2) return;
    const basis = session.capture();
    applyStructure(basis, groupFloatingObjects(basis, sheet.id, refs, makeId), undefined, true);
    setLastUngroupedRefs([]);
  }

  function handleUngroupInk(inkIds: readonly DocumentId[]) {
    const idsSet = new Set(inkIds);
    const groupIds = [
      ...new Set(
        sheetInkStrokes
          .filter(s => idsSet.has(s.id) && s.groupId)
          .map(s => s.groupId!),
      ),
    ];
    if (groupIds.length === 0 || !editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, ungroupFloatingObjects(basis, sheet.id, groupIds), undefined, true);
  }

  function handleCopyInk(inkIds: readonly DocumentId[]) {
    const refs: readonly FloatingObjectRef[] = selectedFloatingRefs.length > inkIds.length && inkIds.some(id => selectedInkSet.has(id))
      ? selectedFloatingRefs
      : inkIds.map(id => ({ kind: 'ink' as const, id }));
    handleCopyFloating(refs);
  }

  function handleCutInk(inkIds: readonly DocumentId[]) {
    const refs: readonly FloatingObjectRef[] = selectedFloatingRefs.length > inkIds.length && inkIds.some(id => selectedInkSet.has(id))
      ? selectedFloatingRefs
      : inkIds.map(id => ({ kind: 'ink' as const, id }));
    handleCutFloating(refs);
  }

  function handlePasteInk() {
    handlePasteFloating();
  }

  function handleDuplicateInk(inkIds: readonly DocumentId[]) {
    runInkMutation(() => {
      const created = duplicateInkStrokes(session, sheet.id, inkIds, makeId);
      if (created.length > 0) {
        setSelectedInkIds(created.map(s => s.id));
      }
      return created.length > 0;
    });
  }

  function handleDeleteInk(inkIds: readonly DocumentId[]) {
    const refs: readonly FloatingObjectRef[] = selectedFloatingRefs.length > inkIds.length && inkIds.some(id => selectedInkSet.has(id))
      ? selectedFloatingRefs
      : expandRefsToList(expandFloatingGroupRefs(snapshot.document, sheet.id, inkIds.map(id => ({ kind: 'ink' as const, id }))));
    handleDeleteFloating(refs);
  }

  function handleOpenFormatPicturePane(category: FormatPictureCategory, section?: FormatPictureSection) {
    setFormatShapePane(undefined);
    setFormatInkPane(undefined);
    setFormatChartPaneOpen(false);
    setSelectionPaneOpen(false);
    setPivotFieldListOpen(false);
    const seq = ++paneRequestSeqRef.current;
    setFormatPicturePane(section ? { category, section, seq } : { category, seq });
  }

  function handleOpenFormatShapePane(category: FormatShapeCategory, section?: FormatShapeSection) {
    setFormatPicturePane(undefined);
    setFormatInkPane(undefined);
    setFormatChartPaneOpen(false);
    setSelectionPaneOpen(false);
    setPivotFieldListOpen(false);
    const seq = ++paneRequestSeqRef.current;
    setFormatShapePane(section ? { category, section, seq } : { category, seq });
  }

  function handleOpenFormatInkPane(category: FormatInkCategory, section?: FormatInkSection) {
    setFormatPicturePane(undefined);
    setFormatShapePane(undefined);
    setFormatChartPaneOpen(false);
    setSelectionPaneOpen(false);
    setPivotFieldListOpen(false);
    const seq = ++paneRequestSeqRef.current;
    setFormatInkPane(section ? { category, section, seq } : { category, seq });
  }

  function handleOpenFormatChartPane(tab?: FormatChartPaneTab, section?: FormatChartPaneSection) {
    setFormatPicturePane(undefined);
    setFormatShapePane(undefined);
    setFormatInkPane(undefined);
    setSelectionPaneOpen(false);
    setPivotFieldListOpen(false);
    const seq = ++paneRequestSeqRef.current;
    setFormatChartPaneOpen(true);
    setFormatChartPaneNav({
      ...(tab ? { tab } : {}),
      ...(section ? { section } : {}),
      seq,
    });
  }

  function handleAlignInk(alignment: DrawingAlignAction) {
    if (selectedInkStrokes.length < 2) return;
    const outer = inkSelectionBounds(selectedInkStrokes);
    if (!outer) return;
    const items = selectedInkStrokes.map(s => ({ stroke: s, b: inkStrokeBounds(s) }));
    const updates: { readonly id: DocumentId; readonly patch: InkStrokePatch }[] = [];
    if (alignment === 'distributeH' && items.length >= 3) {
      const sorted = [...items].sort((a, b) => a.b.x - b.b.x);
      const first = sorted[0]!;
      const last = sorted[sorted.length - 1]!;
      const span = (last.b.x + last.b.width / 2) - (first.b.x + first.b.width / 2);
      const step = span / (sorted.length - 1);
      sorted.forEach((item, idx) => {
        const targetCx = first.b.x + first.b.width / 2 + idx * step;
        const dx = targetCx - (item.b.x + item.b.width / 2);
        if (Math.abs(dx) > 0.01) {
          updates.push({
            id: item.stroke.id,
            patch: { points: item.stroke.points.map(p => ({ ...p, x: Math.max(0, p.x + dx) })) },
          });
        }
      });
    } else if (alignment === 'distributeV' && items.length >= 3) {
      const sorted = [...items].sort((a, b) => a.b.y - b.b.y);
      const first = sorted[0]!;
      const last = sorted[sorted.length - 1]!;
      const span = (last.b.y + last.b.height / 2) - (first.b.y + first.b.height / 2);
      const step = span / (sorted.length - 1);
      sorted.forEach((item, idx) => {
        const targetCy = first.b.y + first.b.height / 2 + idx * step;
        const dy = targetCy - (item.b.y + item.b.height / 2);
        if (Math.abs(dy) > 0.01) {
          updates.push({
            id: item.stroke.id,
            patch: { points: item.stroke.points.map(p => ({ ...p, y: Math.max(0, p.y + dy) })) },
          });
        }
      });
    } else {
      for (const { stroke, b } of items) {
        let dx = 0;
        let dy = 0;
        if (alignment === 'left') dx = outer.x - b.x;
        else if (alignment === 'center') dx = (outer.x + outer.width / 2) - (b.x + b.width / 2);
        else if (alignment === 'right') dx = (outer.x + outer.width) - (b.x + b.width);
        else if (alignment === 'top') dy = outer.y - b.y;
        else if (alignment === 'middle') dy = (outer.y + outer.height / 2) - (b.y + b.height / 2);
        else if (alignment === 'bottom') dy = (outer.y + outer.height) - (b.y + b.height);
        if (Math.abs(dx) > 0.01 || Math.abs(dy) > 0.01) {
          updates.push({
            id: stroke.id,
            patch: {
              points: stroke.points.map(p => ({
                ...p,
                x: Math.max(0, p.x + dx),
                y: Math.max(0, p.y + dy),
              })),
            },
          });
        }
      }
    }
    if (updates.length > 0) handleUpdateInkStrokes(updates, 'Align Ink');
  }

  function handleRotateInk(action: DrawingRotateAction) {
    const bounds = inkSelectionBounds(selectedInkStrokes);
    if (!bounds) return;
    const cx = bounds.x + bounds.width / 2;
    const cy = bounds.y + bounds.height / 2;
    const updates = selectedInkStrokes.map(s => ({
      id: s.id,
      patch:
        action === 'right90'
          ? rotateStrokeAboutCenter(s, cx, cy, 90)
          : action === 'left90'
            ? rotateStrokeAboutCenter(s, cx, cy, -90)
            : flipStrokeAboutCenter(s, cx, cy, action === 'flipH' ? 'horizontal' : 'vertical'),
    }));
    handleUpdateInkStrokes(updates, 'Rotate Ink');
  }

  function handleResizeInkFromRibbon(patch: Partial<DrawingPlacement>) {
    const bounds = inkSelectionBounds(selectedInkStrokes);
    if (!bounds) return;
    const target: InkBounds = {
      x: bounds.x,
      y: bounds.y,
      width: patch.width ?? bounds.width,
      height: patch.height ?? bounds.height,
    };
    const updates = selectedInkStrokes.map(s => ({
      id: s.id,
      patch: { points: scaleInkPoints(s.points, bounds, target, 4) },
    }));
    handleUpdateInkStrokes(updates, 'Resize Ink');
  }

  function handleCommitDrawTool(
    tool: ShapeGalleryItem,
    placement: Omit<DrawingPlacement, 'sheetId'>,
    connectorPoints?: { readonly startPoint: ConnectorPoint; readonly endPoint: ConnectorPoint },
  ) {
    setPendingDrawTool(undefined);
    if (!editing.commit()) return;
    const basis = session.capture();
    const defaultShapeStyle = basis.document.defaultShapeStyle;
    const command = tool.kind === 'connector'
      ? insertConnector(basis, {
        routing: tool.routing ?? 'straight',
        placement: { sheetId: sheet.id, ...placement },
        startPoint: connectorPoints?.startPoint ?? { x: 0, y: 0 },
        endPoint: connectorPoints?.endPoint ?? { x: 1, y: 1 },
        ...(tool.startArrow && { startArrow: tool.startArrow }),
        ...(tool.endArrow && { endArrow: tool.endArrow }),
      }, makeId)
      : insertShape(basis, {
        preset: tool.preset ?? 'rect',
        placement: { sheetId: sheet.id, ...placement },
        ...(tool.preset !== 'textBox' && defaultShapeStyle ? {
          fill: defaultShapeStyle.fill,
          outline: defaultShapeStyle.outline,
          textStyle: defaultShapeStyle.textStyle
            ? { ...defaultShapeStyle.textStyle, colorRgb: defaultShapeStyle.textStyle.colorRgb ?? defaultShapeStyle.textColorRgb }
            : { colorRgb: defaultShapeStyle.textColorRgb },
          ...(defaultShapeStyle.opacity !== undefined ? { opacity: defaultShapeStyle.opacity } : {}),
          ...(defaultShapeStyle.effects ? { effects: defaultShapeStyle.effects } : {}),
        } : {}),
      }, makeId);
    const inserted = command.document.drawings?.at(-1);
    applyStructure(basis, command, undefined, true);
    if (inserted) {
      setSelectedChartIds([]);
      setFormatChartPaneOpen(false);
      setSelectedDrawingIds([inserted.id]);
      setSelectedInkIds([]);
      setDrawingCropMode(false);
      if (inserted.kind === 'shape' && inserted.preset === 'textBox') {
        setAutoEditDrawingId(inserted.id);
      }
    }
  }

  function handleSetDefaultShapeFromDrawing(drawingId: DocumentId) {
    const target = (session.active.drawings ?? []).find(d => d.id === drawingId);
    if (!target || target.kind !== 'shape') return;
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, setDefaultShapeStyle(basis, {
      fill: target.fill ?? { kind: 'none' },
      outline: target.outline ?? {},
      textColorRgb: target.textStyle?.colorRgb ?? 'FFFFFF',
      ...(target.textStyle ? { textStyle: target.textStyle } : {}),
      ...(target.opacity !== undefined ? { opacity: target.opacity } : {}),
      ...(target.effects ? { effects: target.effects } : {}),
    }), undefined, true);
  }

  function handleUpdateShapeText(drawingId: DocumentId, text: string) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, updateShapeText(basis, drawingId, text), undefined, true);
  }

  function handleUpdateShapeStyle(drawingId: DocumentId, patch: ShapeStylePatch) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, updateShapeStyle(basis, drawingId, patch), undefined, true);
  }

  function handleUpdateSelectedShapesStyle(patch: ShapeStylePatch) {
    if (selectedDrawings.length === 0 || !editing.commit()) return;
    const basis = session.capture();
    if (
      patch.textStyle &&
      Object.keys(patch).length === 1 &&
      shapeTextSelection &&
      shapeTextSelection.start < shapeTextSelection.end &&
      selectedDrawings.some(d => d.id === shapeTextSelection.drawingId)
    ) {
      const targetShape = (basis.document.drawings ?? []).find(
        (item): item is ShapeObject => item.kind === 'shape' && item.id === shapeTextSelection.drawingId,
      );
      if (targetShape) {
        const nextRuns = applyStyleToTextRange(
          shapeTextSelection.text,
          targetShape.textRuns,
          shapeTextSelection.start,
          shapeTextSelection.end,
          patch.textStyle,
        );
        applyStructure(basis, updateShapeStyle(basis, targetShape.id, { text: shapeTextSelection.text, textRuns: nextRuns }), undefined, true);
        return;
      }
    }
    applyStructure(basis, updateShapesStyle(basis, selectedDrawings.map(d => d.id), patch), undefined, true);
  }

  async function handleSetShapePictureFill(file: File) {
    if (selectedShapes.length === 0 || !editing.commit()) return;
    try {
      const loaded = await readPictureFile(file);
      const basis = session.capture();
      applyStructure(basis, setShapePictureFill(basis, selectedShapes.map(s => s.id), {
        mimeType: loaded.mimeType,
        dataBase64: loaded.dataBase64,
        width: loaded.width,
        height: loaded.height,
        fileName: loaded.fileName,
      }, makeId), undefined, true);
    } catch (error: unknown) {
      editing.reject(error instanceof Error ? error : new Error(String(error)));
    }
  }

  function handleChangeSelectedShapePreset(preset: ShapePreset) {
    if (selectedShapes.length === 0 || !editing.commit()) return;
    const basis = session.capture();
    let doc = basis.document;
    for (const s of selectedShapes) {
      doc = convertShapePreset({ ...basis, document: doc }, s.id, preset).document;
    }
    applyStructure(basis, { kind: 'structure', label: 'Change Shape', document: doc }, undefined, true);
  }

  function handleUpdateConnector(drawingId: DocumentId, patch: ConnectorPatch) {
    if (!editing.commit()) return;
    const basis = session.capture();
    applyStructure(basis, updateConnector(basis, drawingId, patch), undefined, true);
  }

  function handleSwitchChartRowColumn(chartId: DocumentId) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const target = basis.document.charts?.find(c => c.id === chartId);
    if (!target || target.source.kind !== 'range') return;
    const nextOrientation = target.seriesBy === 'columns' ? 'rows' : 'columns';
    const transposed = transposeChartSeries(
      basis.document,
      target.placement.sheetId,
      target.series,
      nextOrientation,
      target.chartType,
      target.source,
    );
    const nextSeries = transposed.series.map((s, idx) => ({
      id: target.series[idx]?.id ?? makeId(),
      ...s,
    }));
    applyStructure(basis, updateChart(basis, chartId, {
      seriesBy: transposed.seriesBy,
      series: nextSeries,
      hiddenCategories: undefined,
    }));
  }

  function handlePickSelectDataRange(target: SelectDataPickTarget, currentRange: string) {
    const trimmed = currentRange.trim();
    const initial = trimmed && !trimmed.startsWith('={')
      ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`)
      : '';
    setRangePicker({
      initial,
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setSelectDataModal(current => current ? { ...current, pickedRange: { target, range: picked } } : undefined);
        }
      },
    });
  }

  function handleChangeChartTypeSubmit(
    chartId: DocumentId,
    chartType: ChartType,
    seriesBy?: 'columns' | 'rows',
    comboOverrides?: readonly ComboSeriesOverride[],
  ) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const target = basis.document.charts?.find(c => c.id === chartId);
    if (!target) return;
    let nextSeries = target.series;
    if (chartType === 'combo' && comboOverrides) {
      nextSeries = target.series.map((s, idx) => {
        const ov = comboOverrides[idx];
        return ov ? { ...s, chartType: ov.chartType, secondaryAxis: ov.secondaryAxis } : s;
      });
    } else if (chartType !== 'combo') {
      nextSeries = target.series.map(s => {
        const { chartType: _ct, secondaryAxis: _sa, ...rest } = s;
        return rest;
      });
    }
    applyStructure(basis, updateChart(basis, chartId, {
      chartType,
      ...(seriesBy && { seriesBy }),
      series: nextSeries,
    }));
    setChangeTypeChartId(undefined);
  }

  function handleMoveChartSubmit(chartId: DocumentId, target: MoveChartTarget) {
    if (!editing.commit()) return;
    const basis = session.capture();
    try {
      if (target.kind === 'newSheet') {
        const result = moveChartToNewChartSheet(basis, chartId, target.name, makeId);
        applyStructure(basis, result.command, result.sheetId);
        setSelectedChartIds([chartId]);
      } else {
        applyStructure(basis, moveChartToSheet(basis, chartId, target.sheetId), target.sheetId);
        setSelectedChartIds([chartId]);
      }
      setMoveChartId(undefined);
    } catch (error) {
      editing.reject(error);
    }
  }

  function handleInsertPivotChart(explicitPivotId?: DocumentId) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const pivots = basis.document.pivots ?? [];
    const targetPivot = explicitPivotId
      ? pivots.find(p => p.id === explicitPivotId)
      : activePivot ?? pivots.find(p => p.target.sheetId === sheet.id);
    if (!targetPivot) {
      openCreatePivotDialog(true);
      return;
    }
    const anchorRow = Math.max(1, targetPivot.extent?.row ?? targetPivot.target.row);
    const anchorCol = Math.min(
      documentLimits.columns,
      (targetPivot.extent ? targetPivot.extent.column + targetPivot.extent.columns : targetPivot.target.column + 3) + 1,
    );
    const prevCount = basis.document.charts?.length ?? 0;
    const cmd = createChart(basis, {
      chartType: 'clusteredColumn',
      source: { kind: 'pivot', pivotId: targetPivot.id },
      showFieldButtons: true,
      placement: {
        sheetId: targetPivot.target.sheetId,
        row: anchorRow,
        column: anchorCol,
        offsetX: 12,
        offsetY: 8,
        width: 480,
        height: 300,
      },
    }, makeId);
    applyStructure(basis, cmd, targetPivot.target.sheetId, true);
    const inserted = cmd.document.charts?.[prevCount];
    if (inserted) setSelectedChartIds([inserted.id]);
  }

  function openCreatePivotDialog(withPivotChart = false) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const selArea = selectionAreas(selection)[0];
    let sourceText = '';
    if (activeTable) {
      sourceText = activeTable.name;
    } else if (selArea && (selArea.bottom > selArea.top || selArea.right > selArea.left)) {
      sourceText = refersTo(basis.document, {
        sheetId: sheet.id,
        row: selArea.top,
        column: selArea.left,
        rows: selArea.bottom - selArea.top + 1,
        columns: selArea.right - selArea.left + 1,
      }).replace(/^=/u, '');
    } else {
      const region = currentRegion(basis.document, {
        sheetId: sheet.id,
        row: selection.anchor.row,
        column: selection.anchor.column,
        rows: 1,
        columns: 1,
      });
      sourceText = refersTo(basis.document, region).replace(/^=/u, '');
    }
    const locationText = refersTo(basis.document, {
      sheetId: sheet.id,
      row: selection.anchor.row,
      column: selection.anchor.column,
      rows: 1,
      columns: 1,
    }).replace(/^=/u, '');
    setCreatePivotDraft({
      sourceText,
      placement: 'new',
      locationText,
      ...(withPivotChart && { createPivotChartAfter: true }),
    });
  }

  function handlePickPivotSource() {
    if (!createPivotDraft) return;
    const trimmed = createPivotDraft.sourceText.trim();
    setRangePicker({
      initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setCreatePivotDraft(current => current ? { ...current, sourceText: picked.replace(/^=/u, '') } : undefined);
        }
      },
    });
  }

  function handlePickPivotLocation() {
    if (!createPivotDraft) return;
    const trimmed = createPivotDraft.locationText.trim();
    setRangePicker({
      initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setCreatePivotDraft(current => current ? { ...current, placement: 'existing', locationText: picked.replace(/^=/u, '') } : undefined);
        }
      },
    });
  }

  function handleCreatePivotSubmit(): string | undefined {
    if (!createPivotDraft) return undefined;
    try {
      const basis = session.capture();
      const source = parsePivotRangeReference(basis.document, sheet.id, createPivotDraft.sourceText);
      requireDocument(source, 'Enter a valid table name or worksheet cell range.');
      let created: ReturnType<typeof createPivotTableWithSheet>;
      let targetCell: { row: number; column: number };
      if (createPivotDraft.placement === 'new') {
        created = createPivotTableWithSheet(basis, { source, newSheet: true, insertBeforeSheetId: sheet.id }, makeId);
        targetCell = { row: 3, column: 1 };
      } else {
        const target = parsePivotTargetCell(basis.document, sheet.id, createPivotDraft.locationText);
        requireDocument(target, 'Enter a valid destination cell reference.');
        created = createPivotTableWithSheet(basis, { source, target }, makeId);
        targetCell = { row: target.row, column: target.column };
      }
      const wantChart = Boolean(createPivotDraft.createPivotChartAfter);
      const newPivot = created.command.document.pivots?.[(created.command.document.pivots?.length ?? 1) - 1];
      applyStructure(basis, created.command, created.sheetId);
      setSelections(current => new Map(current).set(created.sheetId, singleSelection(targetCell)));
      setPivotFieldListOpen(true);
      setCreatePivotDraft(undefined);
      if (wantChart && newPivot) {
        const nextBasis = session.capture();
        const prevCount = nextBasis.document.charts?.length ?? 0;
        const chartCmd = createChart(nextBasis, {
          chartType: 'clusteredColumn',
          source: { kind: 'pivot', pivotId: newPivot.id },
          showFieldButtons: true,
          placement: {
            sheetId: created.sheetId,
            row: targetCell.row,
            column: Math.min(documentLimits.columns, (newPivot.extent ? newPivot.extent.column + newPivot.extent.columns : targetCell.column + 3) + 1),
            offsetX: 12,
            offsetY: 8,
            width: 480,
            height: 300,
          },
        }, makeId);
        applyStructure(nextBasis, chartCmd, created.sheetId, true);
        const inserted = chartCmd.document.charts?.[prevCount];
        if (inserted) setSelectedChartIds([inserted.id]);
      }
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function openDataValidationDialog() {
    if (!editing.commit()) return;
    const areas = selectionAreas(selection).map(a => ({
      row: a.top,
      column: a.left,
      rows: a.bottom - a.top + 1,
      columns: a.right - a.left + 1,
    }));
    const existing = findDataValidationAt(sheet, selection.anchor);
    const hasMatchingPeers = existing
      ? (sheet.dataValidations ?? []).some(r => r.id !== existing.id && dataValidationSettingsEqual(r, existing))
      : false;
    setValidationDialogDraft({
      sheetId: sheet.id,
      areas,
      draft: createInitialDataValidationDraft(existing, hasMatchingPeers),
    });
  }

  function handlePickValidationFormula(field: 'formula1' | 'formula2') {
    if (!validationDialogDraft) return;
    const raw = validationDialogDraft.draft[field].trim();
    setRangePicker({
      initial: raw ? (raw.startsWith('=') ? raw : `=${raw}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          const formatted = picked.startsWith('=') ? picked : `=${picked}`;
          setValidationDialogDraft(current => current ? {
            ...current,
            draft: { ...current.draft, [field]: formatted },
          } : undefined);
        }
      },
    });
  }

  function handleDataValidationSubmit(nextDraft: DataValidationDraft): string | undefined {
    if (!validationDialogDraft) return undefined;
    try {
      const basis = session.capture();
      if (nextDraft.type === 'any' && !nextDraft.inputTitle.trim() && !nextDraft.inputMessage.trim()) {
        if (nextDraft.applyToMatching && nextDraft.existingRuleId) {
          applyStructure(basis, updateDataValidationRule(
            basis,
            validationDialogDraft.sheetId,
            nextDraft.existingRuleId,
            { type: 'any', inputTitle: '', inputMessage: '' },
            true,
          ), validationDialogDraft.sheetId);
        } else {
          applyStructure(basis, clearDataValidation(
            basis,
            validationDialogDraft.sheetId,
            { ranges: validationDialogDraft.areas },
          ), validationDialogDraft.sheetId);
        }
      } else {
        const needOp = ruleRequiresOperator(nextDraft.type);
        const needF2 = needOp && operatorRequiresSecondFormula(nextDraft.operator);
        const input: DataValidationRuleInput = {
          type: nextDraft.type,
          ...(needOp ? { operator: nextDraft.operator } : {}),
          ...(nextDraft.type !== 'any' && nextDraft.formula1.trim() ? { formula1: nextDraft.formula1.trim() } : {}),
          ...(needF2 && nextDraft.formula2.trim() ? { formula2: nextDraft.formula2.trim() } : {}),
          allowBlank: nextDraft.allowBlank,
          ...(nextDraft.type === 'list' ? { showDropDown: nextDraft.showDropDown } : {}),
          showInputMessage: nextDraft.showInputMessage,
          ...(nextDraft.inputTitle.trim() ? { inputTitle: nextDraft.inputTitle.trim() } : {}),
          ...(nextDraft.inputMessage.trim() ? { inputMessage: nextDraft.inputMessage.trim() } : {}),
          showErrorMessage: nextDraft.showErrorMessage,
          errorStyle: nextDraft.errorStyle,
          ...(nextDraft.errorTitle.trim() ? { errorTitle: nextDraft.errorTitle.trim() } : {}),
          ...(nextDraft.errorMessage.trim() ? { errorMessage: nextDraft.errorMessage.trim() } : {}),
        };
        if (nextDraft.applyToMatching && nextDraft.existingRuleId) {
          applyStructure(basis, updateDataValidationRule(
            basis,
            validationDialogDraft.sheetId,
            nextDraft.existingRuleId,
            input,
            true,
          ), validationDialogDraft.sheetId);
        } else {
          applyStructure(basis, setDataValidation(
            basis,
            validationDialogDraft.sheetId,
            validationDialogDraft.areas,
            input,
            makeId,
          ), validationDialogDraft.sheetId);
        }
      }
      setValidationDialogDraft(undefined);
      scheduleFocusGrid();
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function handleCircleInvalidData() {
    setValidationCircleSheets(prev => {
      const next = new Set(prev);
      next.add(sheet.id);
      return next;
    });
  }

  function handleClearValidationCircles() {
    setValidationCircleSheets(prev => {
      if (!prev.has(sheet.id)) return prev;
      const next = new Set(prev);
      next.delete(sheet.id);
      return next;
    });
  }

  function handleCommitValidationValue(point: Coordinate, value: string) {
    try {
      const basis = session.capture();
      const target = { sheetId: sheet.id, row: point.row, column: point.column };
      const validated = commitValidatedCellEdit(basis, target, value, makeId, { locale, confirmWarning: true });
      if (validated.ok) {
        const outcome = session.execute(validated.command);
        if (outcome.changed) workbookChanged(false);
      }
    } catch (err: unknown) {
      editing.reject(err);
    }
  }

  function handleInsertOrEditComment(coord?: Coordinate) {
    if (!python.barrier() || !editing.commit()) return;
    setPreviewedComment(undefined);
    const raw = coord ?? selection.anchor;
    const anchor = resolveCommentAnchor(sheet, raw);
    if (anchor.row !== selection.anchor.row || anchor.column !== selection.anchor.column) {
      setSelection(singleSelection(anchor));
    }
    const existing = findCommentAt(sheet, anchor);
    setEditingComment({
      sheetId: sheet.id,
      row: anchor.row,
      column: anchor.column,
      isNew: !existing,
    });
  }

  function handleCommitComment(coord: Coordinate, text: string, geometry?: Partial<CommentGeometry>) {
    setEditingComment(undefined);
    try {
      const basis = session.capture();
      const activeSheet = basis.document.sheets.find(s => s.id === sheet.id);
      const existing = activeSheet ? findCommentAt(activeSheet, coord) : undefined;
      const author = existing ? existing.author : (preferences.userName ?? '').trim();
      if (existing && existing.text === text &&
        (geometry?.offsetX === undefined || geometry.offsetX === (existing.offsetX ?? 14)) &&
        (geometry?.offsetY === undefined || geometry.offsetY === (existing.offsetY ?? -10)) &&
        (geometry?.width === undefined || geometry.width === (existing.width ?? 180)) &&
        (geometry?.height === undefined || geometry.height === (existing.height ?? 96))) {
        return;
      }
      const cmd = setCellComment(basis, sheet.id, coord, {
        author,
        text,
        ...geometry,
      });
      applyStructure(basis, cmd);
    } catch (err: unknown) {
      editing.reject(err);
    } finally {
      scheduleFocusGrid();
    }
  }

  function handleCancelNewComment() {
    setEditingComment(undefined);
    scheduleFocusGrid();
  }

  function handleMoveResizeComment(coord: Coordinate, geometry: Partial<CommentGeometry>) {
    try {
      const basis = session.capture();
      const cmd = moveResizeComment(basis, sheet.id, coord, geometry);
      if (cmd) applyStructure(basis, cmd);
    } catch (err: unknown) {
      editing.reject(err);
    }
  }

  function handleDeleteComments(extents: readonly CellExtent[] = selectedCellExtents()) {
    if (!python.barrier() || !editing.commit()) return;
    setEditingComment(undefined);
    setPreviewedComment(undefined);
    try {
      const basis = session.capture();
      const cmd = deleteComments(basis, sheet.id, extents);
      if (cmd) applyStructure(basis, cmd);
    } catch (err: unknown) {
      editing.reject(err);
    }
  }

  function handleToggleCommentVisible(coord?: Coordinate) {
    if (!python.barrier() || !editing.commit()) return;
    setEditingComment(undefined);
    setPreviewedComment(undefined);
    try {
      const basis = session.capture();
      const anchor = resolveCommentAnchor(sheet, coord ?? selection.anchor);
      const existing = findCommentAt(sheet, anchor);
      if (!existing) return;
      if (showAllComments) {
        setShowAllComments(false);
        const cmd = setAllCommentsVisibility(basis, sheet.id, true, anchor);
        if (cmd) applyStructure(basis, cmd);
      } else {
        const cmd = setCommentVisibility(basis, sheet.id, anchor, !existing.visible);
        if (cmd) applyStructure(basis, cmd);
      }
    } catch (err: unknown) {
      editing.reject(err);
    }
  }

  function handleToggleShowAllComments() {
    if (!python.barrier() || !editing.commit()) return;
    setEditingComment(undefined);
    setPreviewedComment(undefined);
    if (showAllComments) {
      setShowAllComments(false);
      try {
        const basis = session.capture();
        const cmd = setAllCommentsVisibility(basis, sheet.id, false);
        if (cmd) applyStructure(basis, cmd);
      } catch (err: unknown) {
        editing.reject(err);
      }
    } else {
      setShowAllComments(true);
    }
  }

  function handleOpenHyperlinkDialog(coord?: Coordinate) {
    if (!python.barrier() || !editing.commit()) return;
    const raw = coord ?? selection.anchor;
    const anchor = resolveHyperlinkAnchor(sheet, raw);
    const currentExtents = selectedCellExtents();
    const extents = coord
      ? [{ row: anchor.row, column: anchor.column, rows: 1, columns: 1 }]
      : currentExtents;
    const existingLink = findHyperlinkAt(sheet, anchor);
    const cellCount = extents.reduce((sum, ext) => sum + ext.rows * ext.columns, 0);
    const activeMerge = mergeAt(sheet, anchor.row, anchor.column);
    const isSingleTarget = extents.length === 1 && (
      cellCount === 1 ||
      Boolean(
        activeMerge &&
        extents[0]!.row === activeMerge.row &&
        extents[0]!.column === activeMerge.column &&
        extents[0]!.rows === activeMerge.rows &&
        extents[0]!.columns === activeMerge.columns,
      )
    );
    const targetCell = findCell(sheet, anchor);
    const displayTextDisabled = !isSingleTarget || targetCell?.content.kind === 'formula' || targetCell?.content.kind === 'python';
    const targetStyle = targetCell ? resolvedCellStyle(sheet, anchor, targetCell) : undefined;
    const initialDisplayText = !displayTextDisabled && targetCell
      ? presentCell(targetCell, false, separator, targetStyle?.numberFormat).text
      : '';
    setHyperlinkDialog({
      sheetId: sheet.id,
      anchor,
      extents,
      ...(existingLink ? { existingLink } : {}),
      initialDisplayText,
      displayTextDisabled,
    });
  }

  function handleCommitHyperlink(result: HyperlinkDialogResult): string | undefined {
    if (!hyperlinkDialog) return undefined;
    try {
      const basis = session.capture();
      const isSingle = hyperlinkDialog.extents.length === 1 &&
        hyperlinkDialog.extents[0]!.rows === 1 &&
        hyperlinkDialog.extents[0]!.columns === 1;
      const cmd = isSingle
        ? setHyperlink(basis, hyperlinkDialog.sheetId, hyperlinkDialog.anchor, result)
        : setHyperlinksRange(basis, hyperlinkDialog.sheetId, hyperlinkDialog.extents, result);
      applyStyleCommand(cmd);
      setHyperlinkDialog(undefined);
      scheduleFocusGrid();
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function handleRemoveHyperlink(extents: readonly CellExtent[], sheetId: DocumentId = sheet.id) {
    if (!python.barrier() || !editing.commit()) return;
    try {
      const basis = session.capture();
      const cmd = removeHyperlinks(basis, sheetId, extents, { clearStyle: true });
      if (cmd) applyStyleCommand(cmd);
      setHyperlinkDialog(undefined);
      scheduleFocusGrid();
    } catch (err: unknown) {
      editing.reject(err);
    }
  }

  function handleActivateDrawingHyperlink(drawingId: DocumentId) {
    if (!python.barrier() || !editing.commit()) return;
    const targetDrawing = snapshot.document.drawings?.find(d => d.id === drawingId);
    const link = targetDrawing?.hyperlink;
    if (!link) return;
    if (link.location) {
      const resolved = parseInternalLocation(session.active, sheet.id, link.location);
      const targetSheet = resolved ? session.active.sheets.find(s => s.id === resolved.sheetId) : undefined;
      if (!resolved || !targetSheet || targetSheet.hidden) {
        editing.reject(new Error("Reference isn't valid."));
        return;
      }
      const nextSelection: GridSelection = {
        anchor: { row: resolved.extent.row, column: resolved.extent.column },
        end: {
          row: resolved.extent.row + resolved.extent.rows - 1,
          column: resolved.extent.column + resolved.extent.columns - 1,
        },
        kind: 'cells',
        additional: [],
      };
      setSelections(current => new Map(current).set(resolved.sheetId, nextSelection));
      if (resolved.sheetId !== activeSheetId) setActiveSheetId(resolved.sheetId);
      setSelectedDrawingIds([]);
      requestAnimationFrame(() => {
        worksheet.current?.reveal({ row: resolved.extent.row, column: resolved.extent.column }, false);
        worksheet.current?.focus();
      });
      return;
    }
    if (link.target) {
      setOpenHyperlinkTarget(link.target);
    }
  }

  function handleActivateHyperlink(coord: Coordinate) {
    if (!python.barrier() || !editing.commit()) return;
    const anchor = resolveHyperlinkAnchor(sheet, coord);
    const link = findHyperlinkAt(sheet, anchor);
    if (!link) return;
    if (link.location) {
      const resolved = parseInternalLocation(session.active, sheet.id, link.location);
      const targetSheet = resolved ? session.active.sheets.find(s => s.id === resolved.sheetId) : undefined;
      if (!resolved || !targetSheet || targetSheet.hidden) {
        editing.reject(new Error("Reference isn't valid."));
        return;
      }
      const nextSelection: GridSelection = {
        anchor: { row: resolved.extent.row, column: resolved.extent.column },
        end: {
          row: resolved.extent.row + resolved.extent.rows - 1,
          column: resolved.extent.column + resolved.extent.columns - 1,
        },
        kind: 'cells',
        additional: [],
      };
      setSelections(current => new Map(current).set(resolved.sheetId, nextSelection));
      if (resolved.sheetId !== activeSheetId) setActiveSheetId(resolved.sheetId);
      requestAnimationFrame(() => {
        worksheet.current?.reveal({ row: resolved.extent.row, column: resolved.extent.column }, false);
        worksheet.current?.focus();
      });
      return;
    }
    if (link.target) {
      setOpenHyperlinkTarget(link.target);
    }
  }

  function handleConfirmOpenHyperlink() {
    const target = openHyperlinkTarget;
    setOpenHyperlinkTarget(undefined);
    if (target) {
      if (target.toLowerCase().startsWith('mailto:')) {
        const anchor = document.createElement('a');
        anchor.href = target;
        anchor.rel = 'noopener noreferrer';
        anchor.style.display = 'none';
        document.body.appendChild(anchor);
        anchor.click();
        anchor.remove();
      } else {
        window.open(target, '_blank', 'noopener,noreferrer');
      }
    }
    scheduleFocusGrid();
  }

  function handleNavigateComment(direction: 'next' | 'previous') {
    if (!python.barrier() || !editing.commit()) return;
    setEditingComment(undefined);
    const target = nextCommentInSheet(sheet, selection.anchor, direction);
    if (!target) return;
    const coord = { row: target.row, column: target.column };
    setSelection(singleSelection(coord));
    worksheet.current?.goTo(coord);
    setPreviewedComment({
      sheetId: sheet.id,
      row: target.row,
      column: target.column,
    });
  }

  function handleUserNameChange(userName: string) {
    const trimmed = userName.slice(0, 200);
    setPreferences(current => (current.userName === trimmed ? current : { ...current, userName: trimmed }));
  }

  function handleUpdatePivotLayout(
    pivotId: DocumentId,
    patch: Partial<Omit<PivotTableDocument, 'id' | 'extent'>>,
  ) {
    try {
      const basis = session.capture();
      applyStructure(basis, updatePivotLayout(
        basis,
        pivotId,
        patch,
        makeId,
        preferences.customSortLists?.length ? { customSortLists: preferences.customSortLists } : undefined,
      ));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function formatLocalA1Selection(area: { readonly top: number; readonly left: number; readonly bottom: number; readonly right: number }): string {
    const start = `$${columnLetters(area.left)}$${area.top}`;
    if (area.top === area.bottom && area.left === area.right) return start;
    return `${start}:$${columnLetters(area.right)}$${area.bottom}`;
  }

  function openCreateSparklinesDialog(type: SparklineType) {
    if (!editing.commit()) return;
    const selArea = selectionAreas(selection)[0];
    const areaText = selArea ? formatLocalA1Selection(selArea) : '';
    const hasPopulated = selArea
      ? sheet.cells.some(c =>
          c.row >= selArea.top && c.row <= selArea.bottom &&
          c.column >= selArea.left && c.column <= selArea.right &&
          c.content.kind !== 'blank')
      : false;
    setCreateSparklineDraft({
      type,
      dataText: hasPopulated ? areaText : '',
      locationText: hasPopulated ? '' : areaText,
    });
  }

  function handlePickSparklineData() {
    if (!createSparklineDraft) return;
    const trimmed = createSparklineDraft.dataText.trim();
    setRangePicker({
      initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setCreateSparklineDraft(current => current ? { ...current, dataText: picked.replace(/^=/u, '') } : undefined);
        }
      },
    });
  }

  function handlePickSparklineLocation() {
    if (!createSparklineDraft) return;
    const trimmed = createSparklineDraft.locationText.trim();
    setRangePicker({
      initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setCreateSparklineDraft(current => current ? { ...current, locationText: picked.replace(/^=/u, '') } : undefined);
        }
      },
    });
  }

  function handleCreateSparklineSubmit(): string | undefined {
    if (!createSparklineDraft) return undefined;
    try {
      const basis = session.capture();
      const dataText = createSparklineDraft.dataText.trim();
      const locationText = createSparklineDraft.locationText.trim();
      requireDocument(dataText.length > 0, 'Enter a valid data range for the sparkline.');
      requireDocument(locationText.length > 0, 'Enter a valid location range for the sparklines.');
      const targetLoc = parseNameExtent(basis.document, sheet.id, locationText);
      const items = pairSparklineDataAndLocations(basis.document, targetLoc.sheetId, dataText, targetLoc);
      const cmd = createSparklineGroup(basis, targetLoc.sheetId, {
        type: createSparklineDraft.type,
        sparklines: items,
      }, makeId);
      applyStructure(basis, cmd, targetLoc.sheetId);
      setSelections(current => new Map(current).set(targetLoc.sheetId, {
        anchor: { row: targetLoc.row, column: targetLoc.column },
        end: { row: targetLoc.row + targetLoc.rows - 1, column: targetLoc.column + targetLoc.columns - 1 },
        kind: 'cells',
        additional: [],
      }));
      setCreateSparklineDraft(undefined);
      scheduleFocusGrid();
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function selectedCellExtents(sel: GridSelection = selection): readonly CellExtent[] {
    return selectionAreas(sel).map(area => ({
      row: area.top,
      column: area.left,
      rows: area.bottom - area.top + 1,
      columns: area.right - area.left + 1,
    }));
  }

  function findSparklineInExtents(groups: readonly SparklineGroup[] | undefined, extents: readonly CellExtent[]) {
    if (!groups?.length) return undefined;
    for (const group of groups) {
      for (let i = 0; i < group.sparklines.length; i++) {
        const item = group.sparklines[i]!;
        if (extents.some(ext => extentContainsPoint(ext, item.location))) {
          return { group, item, index: i };
        }
      }
    }
    return undefined;
  }

  function sparklineSelectionFlags(groups: readonly SparklineGroup[] | undefined, extents: readonly CellExtent[]) {
    if (!groups?.length) return { canGroup: false, canUngroup: false };
    const hitGroups: SparklineGroup[] = [];
    let selectedCount = 0;
    let canUngroup = false;
    for (const group of groups) {
      let groupHits = 0;
      for (const item of group.sparklines) {
        if (extents.some(ext => extentContainsPoint(ext, item.location))) groupHits++;
      }
      if (groupHits === 0) continue;
      hitGroups.push(group);
      selectedCount += groupHits;
      if (group.sparklines.length > 1) canUngroup = true;
    }
    const canGroup = selectedCount >= 2 && (
      hitGroups.length >= 2 ||
      (hitGroups.length === 1 && selectedCount < hitGroups[0]!.sparklines.length)
    );
    return { canGroup, canUngroup };
  }

  function groupLocationSummary(group: SparklineGroup): string {
    let minRow = Number.POSITIVE_INFINITY;
    let maxRow = 0;
    let minCol = Number.POSITIVE_INFINITY;
    let maxCol = 0;
    for (const item of group.sparklines) {
      minRow = Math.min(minRow, item.location.row);
      maxRow = Math.max(maxRow, item.location.row);
      minCol = Math.min(minCol, item.location.column);
      maxCol = Math.max(maxCol, item.location.column);
    }
    return formatLocalA1Selection({ top: minRow, left: minCol, bottom: maxRow, right: maxCol });
  }

  function groupDataSummary(group: SparklineGroup): string {
    if (group.sparklines.length === 1) return group.sparklines[0]!.formula;
    let targetSheetId: DocumentId | undefined;
    let minRow = Number.POSITIVE_INFINITY;
    let maxRow = 0;
    let minCol = Number.POSITIVE_INFINITY;
    let maxCol = 0;
    for (const item of group.sparklines) {
      const resolved = resolveFormulaExtent(snapshot.document, sheet.id, item.formula);
      if (!resolved) return group.sparklines[0]!.formula;
      if (targetSheetId === undefined) targetSheetId = resolved.sheetId;
      else if (targetSheetId !== resolved.sheetId) return group.sparklines[0]!.formula;
      minRow = Math.min(minRow, resolved.row);
      maxRow = Math.max(maxRow, resolved.row + resolved.rows - 1);
      minCol = Math.min(minCol, resolved.column);
      maxCol = Math.max(maxCol, resolved.column + resolved.columns - 1);
    }
    if (!targetSheetId) return group.sparklines[0]!.formula;
    return refersTo(snapshot.document, {
      sheetId: targetSheetId,
      row: minRow,
      column: minCol,
      rows: maxRow - minRow + 1,
      columns: maxCol - minCol + 1,
    }).replace(/^=/u, '');
  }

  function handleUpdateActiveSparklineGroup(groupId: DocumentId, patch: SparklineGroupPatch) {
    try {
      const basis = session.capture();
      applyStructure(basis, updateSparklineGroup(basis, sheet.id, groupId, patch));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function openEditSparklineDataDialog(mode: 'group' | 'single', target?: { group: SparklineGroup; location: Coordinate; formula: string }) {
    if (!editing.commit()) return;
    const found = target ?? activeSparkline;
    if (!found) return;
    const group = 'group' in found ? found.group : found;
    const loc = 'item' in found ? found.item.location : found.location;
    const singleFormula = 'item' in found ? found.item.formula : found.formula;
    setEditSparklineDraft({
      mode,
      groupId: group.id,
      location: loc,
      dataText: mode === 'group' ? groupDataSummary(group) : singleFormula,
      locationText: mode === 'group' ? groupLocationSummary(group) : formatLocalA1Selection({ top: loc.row, left: loc.column, bottom: loc.row, right: loc.column }),
    });
  }

  function handlePickEditSparklineData() {
    if (!editSparklineDraft) return;
    const trimmed = editSparklineDraft.dataText.trim();
    setRangePicker({
      initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setEditSparklineDraft(current => current ? { ...current, dataText: picked.replace(/^=/u, '') } : undefined);
        }
      },
    });
  }

  function handlePickEditSparklineLocation() {
    if (!editSparklineDraft) return;
    const trimmed = editSparklineDraft.locationText.trim();
    setRangePicker({
      initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setEditSparklineDraft(current => current ? { ...current, locationText: picked.replace(/^=/u, '') } : undefined);
        }
      },
    });
  }

  function handleEditSparklineSubmit(): string | undefined {
    if (!editSparklineDraft) return undefined;
    try {
      const basis = session.capture();
      const dataText = editSparklineDraft.dataText.trim();
      requireDocument(dataText.length > 0, 'Enter a valid data range for the sparkline.');
      if (editSparklineDraft.mode === 'group') {
        const locText = editSparklineDraft.locationText.trim();
        requireDocument(locText.length > 0, 'Enter a valid location range for the sparklines.');
        const locArea = parseNameExtent(basis.document, sheet.id, locText);
        requireDocument(locArea.sheetId === sheet.id, 'Sparkline location range must stay on the active worksheet.');
        applyStructure(basis, editSparklineGroupData(basis, sheet.id, editSparklineDraft.groupId, dataText, locArea));
      } else {
        applyStructure(basis, editSingleSparklineData(basis, sheet.id, editSparklineDraft.location, dataText));
      }
      setEditSparklineDraft(undefined);
      scheduleFocusGrid();
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function handleHiddenEmptySubmit(emptyMode: SparklineEmptyCellMode, displayHidden: boolean) {
    if (!hiddenEmptySparklineGroupId) return;
    handleUpdateActiveSparklineGroup(hiddenEmptySparklineGroupId, {
      displayEmptyCellsAs: emptyMode,
      displayHidden,
    });
    setHiddenEmptySparklineGroupId(undefined);
    scheduleFocusGrid();
  }

  function handlePickSparklineDateAxis() {
    if (!dateAxisSparklineDraft) return;
    const trimmed = dateAxisSparklineDraft.dateText.trim();
    setRangePicker({
      initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setDateAxisSparklineDraft(current => current ? { ...current, dateText: picked.replace(/^=/u, '') } : undefined);
        }
      },
    });
  }

  function handleDateAxisSubmit(): string | undefined {
    if (!dateAxisSparklineDraft) return undefined;
    try {
      const basis = session.capture();
      const dateText = dateAxisSparklineDraft.dateText.trim();
      requireDocument(dateText.length > 0, 'Enter a valid date range.');
      const resolved = resolveFormulaExtent(basis.document, sheet.id, dateText);
      requireDocument(resolved, 'Enter a valid A1 range or defined name for the date axis.');
      applyStructure(basis, updateSparklineGroup(basis, sheet.id, dateAxisSparklineDraft.groupId, {
        dateAxis: true,
        dateAxisRange: dateText,
      }));
      setDateAxisSparklineDraft(undefined);
      scheduleFocusGrid();
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function handleCustomAxisSubmit(value: number) {
    if (!customAxisSparklineDraft) return;
    const patch: SparklineGroupPatch = customAxisSparklineDraft.bound === 'min'
      ? { minAxisType: 'custom', manualMin: value }
      : { maxAxisType: 'custom', manualMax: value };
    handleUpdateActiveSparklineGroup(customAxisSparklineDraft.groupId, patch);
    setCustomAxisSparklineDraft(undefined);
    scheduleFocusGrid();
  }

  function handleGroupSparklinesAction(extents: readonly CellExtent[] = selectedCellExtents()) {
    try {
      const basis = session.capture();
      applyStructure(basis, groupSparklines(basis, sheet.id, extents, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handleUngroupSparklinesAction(extents: readonly CellExtent[] = selectedCellExtents()) {
    try {
      const basis = session.capture();
      applyStructure(basis, ungroupSparklines(basis, sheet.id, extents, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handleClearSparklinesAction(scope: 'selected' | 'groups', extents: readonly CellExtent[] = selectedCellExtents()) {
    try {
      const basis = session.capture();
      applyStructure(basis, clearSparklines(basis, sheet.id, extents, scope));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handleSaveValueFieldSettings(updated: PivotValueField) {
    if (!fieldSettingsModal || fieldSettingsModal.request.mode !== 'value') return;
    const { pivotId, request } = fieldSettingsModal;
    const currentPivot = snapshot.document.pivots?.find(item => item.id === pivotId);
    if (!currentPivot) { setFieldSettingsModal(undefined); return; }
    const values = currentPivot.values.map(item => (item.id === request.field.id ? updated : item));
    handleUpdatePivotLayout(pivotId, { values });
    setFieldSettingsModal(undefined);
  }

  function handleSaveAxisFieldSettings(area: 'rows' | 'columns', updated: PivotAxisField) {
    if (!fieldSettingsModal || fieldSettingsModal.request.mode !== 'axis') return;
    const { pivotId, request } = fieldSettingsModal;
    const currentPivot = snapshot.document.pivots?.find(item => item.id === pivotId);
    if (!currentPivot) { setFieldSettingsModal(undefined); return; }
    const list = (area === 'rows' ? currentPivot.rows : currentPivot.columns)
      .map(item => (item.fieldName === request.field.fieldName ? updated : item));
    handleUpdatePivotLayout(pivotId, area === 'rows' ? { rows: list } : { columns: list });
    setFieldSettingsModal(undefined);
  }

  function handlePivotToggle(pivotId: DocumentId, key: string) {
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      applyStructure(basis, togglePivotCollapse(basis, pivotId, key, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handlePivotFilterApply(
    pivotId: DocumentId,
    kind: 'reportFilter' | 'rowLabel' | 'colLabel',
    fieldName: string,
    hiddenItems: readonly string[],
  ) {
    setPivotFilterMenu(undefined);
    const basis = session.capture();
    const currentPivot = basis.document.pivots?.find(item => item.id === pivotId);
    if (!currentPivot) return;
    const updateItems = <T extends { readonly fieldName: string; readonly hiddenItems?: readonly string[] }>(items: readonly T[]) =>
      items.map(item => {
        if (item.fieldName !== fieldName) return item;
        if (hiddenItems.length === 0 && kind !== 'reportFilter') {
          const { hiddenItems: _prev, labelFilter: _lf, valueFilter: _vf, ...rest } = item as PivotAxisField;
          return rest as unknown as T;
        }
        const { hiddenItems: _prev, ...rest } = item;
        return (hiddenItems.length > 0 ? { ...rest, hiddenItems } : rest) as T;
      });
    if (kind === 'reportFilter') {
      handleUpdatePivotLayout(pivotId, { filters: updateItems(currentPivot.filters) });
    } else if (kind === 'rowLabel') {
      handleUpdatePivotLayout(pivotId, { rows: updateItems(currentPivot.rows) });
    } else {
      handleUpdatePivotLayout(pivotId, { columns: updateItems(currentPivot.columns) });
    }
  }

  function handlePivotFilterSort(
    pivotId: DocumentId,
    kind: 'rowLabel' | 'colLabel',
    fieldName: string,
    direction: 'asc' | 'desc',
  ) {
    setPivotFilterMenu(undefined);
    const currentPivot = snapshot.document.pivots?.find(item => item.id === pivotId);
    if (!currentPivot) return;
    const list = (kind === 'rowLabel' ? currentPivot.rows : currentPivot.columns).map(item =>
      item.fieldName === fieldName
        ? { ...item, sort: { direction } }
        : item,
    );
    handleUpdatePivotLayout(pivotId, kind === 'rowLabel' ? { rows: list } : { columns: list });
  }

  function handlePivotMoreSortOptions(
    pivotId: DocumentId,
    kind: 'rowLabel' | 'colLabel',
    fieldName: string,
  ) {
    setPivotFilterMenu(undefined);
    const currentPivot = snapshot.document.pivots?.find(item => item.id === pivotId);
    if (!currentPivot) return;
    const area = kind === 'colLabel' ? 'columns' : 'rows';
    const field = (area === 'columns' ? currentPivot.columns : currentPivot.rows).find(item => item.fieldName === fieldName);
    if (!field) return;
    setFieldSettingsModal({ pivotId, request: { mode: 'axis', area, field } });
  }

  function handlePivotDrillDown(target: CellReference): boolean {
    const pivot = findPivotAt(snapshot.document, target);
    if (!pivot) return false;
    if (!editing.commit()) return true;
    try {
      const basis = session.capture();
      const result = drillDownPivotCell(basis, pivot.id, target, makeId);
      if (!result) return false;
      applyStructure(basis, result.command, result.sheetId);
      setSelections(current => new Map(current).set(result.sheetId, singleSelection({ row: 1, column: 1 })));
      return true;
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
      return true;
    }
  }

  function handlePivotRename(name: string) {
    if (!activePivot || !editing.commit()) return;
    try {
      const basis = session.capture();
      applyStructure(basis, renamePivotTable(basis, activePivot.id, name, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handleOpenPivotFieldSettings() {
    if (!activePivot || !activePivotField) return;
    if (activePivotField.valueField) {
      setFieldSettingsModal({ pivotId: activePivot.id, request: { mode: 'value', field: activePivotField.valueField } });
    } else if (activePivotField.axisField && (activePivotField.area === 'rows' || activePivotField.area === 'columns')) {
      setFieldSettingsModal({
        pivotId: activePivot.id,
        request: { mode: 'axis', area: activePivotField.area, field: activePivotField.axisField },
      });
    }
  }

  function handlePivotExpandCollapse(expand: boolean) {
    if (!activePivot || !activePivotField?.canExpandCollapse || !editing.commit()) return;
    try {
      const basis = session.capture();
      applyStructure(basis, expandCollapsePivotField(basis, activePivot.id, activePivotField.fieldName, expand, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handlePivotRefresh() {
    if (!activePivot || !editing.commit()) return;
    try {
      const basis = session.capture();
      applyStructure(basis, refreshPivotTable(basis, activePivot.id, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handlePivotRefreshAll() {
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      applyStructure(basis, refreshAllPivotTables(basis, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handlePivotClear(mode: 'all' | 'filters') {
    if (!activePivot || !editing.commit()) return;
    try {
      const basis = session.capture();
      applyStructure(basis, clearPivotTable(basis, activePivot.id, mode, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handlePivotSelectEntire() {
    if (!activePivot?.extent || !editing.commit()) return;
    const ext = activePivot.extent;
    setSelections(current => new Map(current).set(activePivot.target.sheetId, {
      ...singleSelection({ row: ext.row, column: ext.column }),
      end: { row: ext.row + ext.rows - 1, column: ext.column + ext.columns - 1 },
    }));
    scheduleFocusGrid();
  }

  function handleOpenChangePivotSource() {
    if (!activePivot || !editing.commit()) return;
    const src = activePivot.source;
    const sourceText = src.kind === 'table'
      ? (snapshot.document.names.find(entry => entry.id === src.tableId)?.name ?? '')
      : src.kind === 'consolidation'
        ? src.rangeSets.map(rs => refersTo(snapshot.document, rs.area).replace(/^=/u, '')).join(', ')
        : refersTo(snapshot.document, src.area).replace(/^=/u, '');
    setChangePivotSourceDraft({ pivotId: activePivot.id, sourceText });
  }

  function handlePickChangePivotSource() {
    if (!changePivotSourceDraft) return;
    const trimmed = changePivotSourceDraft.sourceText.trim();
    setRangePicker({
      initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setChangePivotSourceDraft(current => current ? { ...current, sourceText: picked.replace(/^=/u, '') } : undefined);
        }
      },
    });
  }

  function handleChangePivotSourceSubmit(): string | undefined {
    if (!changePivotSourceDraft) return undefined;
    try {
      const basis = session.capture();
      const source = parsePivotRangeReference(basis.document, sheet.id, changePivotSourceDraft.sourceText);
      requireDocument(source, 'Enter a valid table name or worksheet cell range.');
      applyStructure(basis, changePivotSource(basis, changePivotSourceDraft.pivotId, source, makeId));
      setChangePivotSourceDraft(undefined);
      scheduleFocusGrid();
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function handleOpenMovePivot() {
    if (!activePivot || !editing.commit()) return;
    const locationText = refersTo(snapshot.document, {
      sheetId: activePivot.target.sheetId,
      row: activePivot.target.row,
      column: activePivot.target.column,
      rows: 1,
      columns: 1,
    }).replace(/^=/u, '');
    setMovePivotDraft({ pivotId: activePivot.id, placement: 'existing', locationText });
  }

  function handlePickMovePivotLocation() {
    if (!movePivotDraft) return;
    const trimmed = movePivotDraft.locationText.trim();
    setRangePicker({
      initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
      onDone: picked => {
        setRangePicker(undefined);
        if (picked) {
          setMovePivotDraft(current => current ? { ...current, placement: 'existing', locationText: picked.replace(/^=/u, '') } : undefined);
        }
      },
    });
  }

  function handleMovePivotSubmit(): string | undefined {
    if (!movePivotDraft) return undefined;
    try {
      const basis = session.capture();
      const currentPivot = basis.document.pivots?.find(item => item.id === movePivotDraft.pivotId);
      requireDocument(currentPivot, 'PivotTable no longer exists.');
      let moved: ReturnType<typeof movePivotTableWithSheet>;
      let targetAnchor: Coordinate;
      if (movePivotDraft.placement === 'new') {
        moved = movePivotTableWithSheet(basis, movePivotDraft.pivotId, { newSheet: true, insertBeforeSheetId: sheet.id }, makeId);
        targetAnchor = { row: 3, column: 1 };
      } else {
        const target = parsePivotTargetCell(basis.document, sheet.id, movePivotDraft.locationText);
        requireDocument(target, 'Enter a valid destination cell reference.');
        moved = movePivotTableWithSheet(basis, movePivotDraft.pivotId, { target }, makeId);
        targetAnchor = { row: target.row, column: target.column };
      }
      applyStructure(basis, moved.command, moved.sheetId);
      setSelections(current => new Map(current).set(moved.sheetId, singleSelection(targetAnchor)));
      setMovePivotDraft(undefined);
      scheduleFocusGrid();
      return undefined;
    } catch (err: unknown) {
      return err instanceof Error ? err.message : String(err);
    }
  }

  function handleTableRename(name: string) {
    if (!activeTable) return;
    try {
      const basis = session.capture();
      applyStructure(basis, renameTable(basis, activeTable.id, name));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handleTableChangeDesign(patch: Partial<TableDesign>) {
    if (!activeTable) return;
    try {
      const basis = session.capture();
      applyStructure(basis, changeTableDesign(basis, activeTable.id, patch, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handleTableResize(table: WorkbookName, rows: number, cols: number) {
    try {
      const basis = session.capture();
      const nextArea = { ...table.area, rows, columns: cols };
      applyStructure(basis, resizeTable(basis, { ...table, area: nextArea }, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  const cfSelectionExtents = useMemo(
    () => selectionAreas(selection).map(a => ({
      row: a.top,
      column: a.left,
      rows: a.bottom - a.top + 1,
      columns: a.right - a.left + 1,
    })),
    [selection],
  );

  const previewCfRule = useMemo<ConditionalFormatRule | undefined>(() => {
    if (!previewCfInput) return undefined;
    return {
      ...previewCfInput,
      id: '00000000-0000-4000-8000-0000000000ff',
      priority: 1,
    } as ConditionalFormatRule;
  }, [previewCfInput]);

  function borderEditorForDxf(style: CellStyle | undefined): BorderEditorState {
    const borders = cellBorders(style);
    return {
      rows: 1,
      columns: 1,
      edges: {
        top: borders.top ?? null,
        bottom: borders.bottom ?? null,
        left: borders.left ?? null,
        right: borders.right ?? null,
        horizontal: null,
        vertical: null,
        diagonalUp: borders.diagonalUp ?? null,
        diagonalDown: borders.diagonalDown ?? null,
      },
    };
  }

  function applyFormatCellsToDxf(
    base: CellStyle | undefined,
    patch: AppearancePatch,
    code: string | undefined,
    borders: BorderDraft,
  ): CellStyle {
    let next: CellStyle = updateAppearance(base, patch);
    if (code !== undefined) {
      if (code && code !== 'General') {
        next = { ...next, numberFormat: code };
      } else {
        const { numberFormat: _removed, ...rest } = next;
        next = rest;
      }
    }
    if (Object.keys(borders).length > 0) {
      const edges = { ...cellBorders(next) };
      for (const [key, pen] of Object.entries(borders) as [keyof BorderDraft, CellBorder | null | undefined][]) {
        if (key === 'horizontal' || key === 'vertical' || pen === undefined) continue;
        setBorder(edges, key, pen);
      }
      next = withBorders(next, edges);
    }
    return normalizeDxfStyle(next);
  }

  function openQuickCfDialog(kind: QuickConditionalFormatKind) {
    if (!python.barrier() || !editing.commit()) return;
    const defaults = computeQuickThresholdDefaults(sheet, cfSelectionExtents, selection.anchor);
    setCfCustomFormatState(undefined);
    setQuickCfDraft(createInitialQuickDraft(kind, cfSelectionExtents, defaults));
  }

  function openNewCfRuleDialog(preset?: EditRuleInitialPreset) {
    if (!python.barrier() || !editing.commit()) return;
    setCfCustomFormatState(undefined);
    setEditCfRuleState({
      mode: 'new',
      sheetId: sheet.id,
      areas: cfSelectionExtents,
      ...(preset ? { initialPreset: preset } : {}),
      onDone: input => handleApplyCfRule(input),
    });
  }

  function openManageCfRulesDialog() {
    if (!python.barrier() || !editing.commit()) return;
    setManageCfOpen(true);
  }

  function pickRangeForSheet(sheetId: DocumentId, currentValue: string, onPicked: (expr: string) => void) {
    const originSheet = snapshot.document.sheets.find(s => s.id === sheetId)?.name ?? sheet.name;
    const priorSheetId = sheet.id;
    const hadPriorTargetSelection = selections.has(sheetId);
    const priorTargetSelection = selections.get(sheetId);
    const initial = currentValue.trim()
      ? (currentValue.trim().startsWith('=') ? currentValue.trim() : `=${currentValue.trim()}`)
      : '';

    let highlightSheetId = sheetId;
    let nextSelection: GridSelection | undefined;
    try {
      const areas = parseAppliesToRanges(snapshot.document, sheetId, currentValue);
      const first = areas[0]!;
      nextSelection = {
        anchor: { row: first.row, column: first.column },
        end: { row: first.row + first.rows - 1, column: first.column + first.columns - 1 },
        kind: 'cells',
        additional: areas.slice(1).map(area => ({
          top: area.row,
          left: area.column,
          bottom: area.row + area.rows - 1,
          right: area.column + area.columns - 1,
        })),
      };
    } catch {
      try {
        const area = parseNameExtent(snapshot.document, sheetId, currentValue);
        highlightSheetId = area.sheetId;
        nextSelection = {
          anchor: { row: area.row, column: area.column },
          end: { row: lastRow(area), column: lastColumn(area) },
          kind: 'cells',
          additional: [],
        };
      } catch {
        nextSelection = undefined;
      }
    }

    const hadPriorHighlightSelection = selections.has(highlightSheetId);
    const priorHighlightSelection = selections.get(highlightSheetId);

    if (nextSelection) {
      const targetAnchor = nextSelection.anchor;
      setSelections(current => new Map(current).set(highlightSheetId, nextSelection));
      if (highlightSheetId !== sheet.id) {
        requestedFocus.current = true;
        setActiveSheetId(highlightSheetId);
      }
      requestAnimationFrame(() => {
        worksheet.current?.reveal(targetAnchor);
        worksheet.current?.focus();
      });
    } else {
      scheduleFocusGrid();
    }

    setRangePicker({
      initial,
      onDone: picked => {
        setRangePicker(undefined);
        setSelections(current => {
          const next = new Map(current);
          if (hadPriorTargetSelection && priorTargetSelection) next.set(sheetId, priorTargetSelection);
          else next.delete(sheetId);
          if (highlightSheetId !== sheetId) {
            if (hadPriorHighlightSelection && priorHighlightSelection) next.set(highlightSheetId, priorHighlightSelection);
            else next.delete(highlightSheetId);
          }
          return next;
        });
        if (highlightSheetId !== priorSheetId) {
          setActiveSheetId(priorSheetId);
        }
        if (!picked) return;
        const escaped = originSheet.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const escapedQuoted = originSheet.replaceAll("'", "''").replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
        const prefixRe = new RegExp(`^=?\\s*(?:'${escapedQuoted}'|${escaped})!`, 'iu');
        const cleaned = picked.trim().replace(prefixRe, '=');
        const expr = cleaned.startsWith('=') ? cleaned : `=${cleaned}`;
        onPicked(expr);
      },
    });
  }

  function handlePickRangeFromQuickCf(field: 'value1' | 'value2', currentValue: string) {
    pickRangeForSheet(sheet.id, currentValue, expr => {
      setQuickCfDraft(current => (current ? { ...current, [field]: expr } : undefined));
    });
  }

  function handleApplyCfRule(input: ConditionalFormatRuleInput) {
    if (!python.barrier() || !editing.commit()) return;
    setPreviewCfInput(undefined);
    try {
      const basis = session.capture();
      applyStructure(basis, addConditionalFormatRule(basis, sheet.id, input, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handleCommitManageCfRules(updates: ReadonlyMap<DocumentId, readonly ConditionalFormatRule[]>) {
    if (!python.barrier() || !editing.commit()) return;
    try {
      const basis = session.capture();
      applyStructure(basis, replaceWorkbookConditionalFormatRules(basis, updates));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handleClearCfRules(scope: 'selection' | 'sheet' | 'table' | 'pivot') {
    if (!python.barrier() || !editing.commit()) return;
    try {
      const basis = session.capture();
      if (scope === 'sheet') {
        applyStructure(basis, clearConditionalFormatRules(basis, sheet.id, 'sheet'));
      } else if (scope === 'selection') {
        applyStructure(basis, clearConditionalFormatRules(basis, sheet.id, { ranges: cfSelectionExtents }));
      } else if (scope === 'table' && activeTable) {
        applyStructure(basis, clearConditionalFormatRules(basis, sheet.id, { ranges: [activeTable.area] }));
      } else if (scope === 'pivot' && activePivot?.extent) {
        applyStructure(basis, clearConditionalFormatRules(basis, sheet.id, { ranges: [activePivot.extent] }));
      }
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function handleTotalFunction(tableId: string, col: number, code: number) {
    try {
      const basis = session.capture();
      applyStructure(basis, setTotalFunction(basis, tableId, col, code, makeId));
    } catch (err: unknown) {
      editing.reject(err instanceof Error ? err : new Error(String(err)));
    }
  }

  function runSort(range: SortExtent, draft: SortDraft, confirmRemoveSubtotals = false) {
    const basis = session.capture();
    const basisSheet = basis.document.sheets.find(item => item.id === sheet.id)!;
    const subInfo = inspectSubtotalsInRange(basisSheet, range, draft.header);
    if (subInfo.hasSubtotals && subInfo.hasVisibleDetailRows && !confirmRemoveSubtotals) {
      setSubtotalSortWarning({ basis, range, draft });
      return;
    }
    const cmd = subInfo.hasSubtotals && subInfo.hasVisibleDetailRows && confirmRemoveSubtotals
      ? removeSubtotalsAndSort(basis, sheet.id, range, draft.levels, draft.header, draft.caseSensitive, textOrder)
      : subInfo.hasSubtotals && !subInfo.hasVisibleDetailRows
        ? sortCollapsedSubtotalGroups(basis, sheet.id, range, draft.levels, draft.header, draft.caseSensitive, textOrder)
        : sortDataMulti(basis, { sheetId: sheet.id, ...range }, draft.levels,
            draft.header, draft.caseSensitive, textOrder);
    const outcome = session.execute(cmd);
    if (outcome.changed) {
      editing.selectionChanged();
      editing.clearCut();
      workbookChanged(true);
    }
    const primary = draft.levels[0]!;
    editing.report(
      subInfo.hasSubtotals && subInfo.hasVisibleDetailRows
        ? 'Removed subtotals and sorted ' + rangeLabel(range) + '.'
        : subInfo.hasSubtotals && !subInfo.hasVisibleDetailRows
          ? 'Sorted subtotaled groups in ' + rangeLabel(range) + '.'
          : draft.levels.length === 1 && primary.on === 'values'
            ? 'Sorted ' + rangeLabel(range) + ' by column ' + columnLetters(primary.column) + ', ' +
              (primary.ascending ? 'smallest to largest' : 'largest to smallest') + '. Records moved together.'
            : 'Sorted ' + rangeLabel(range) + ' by ' + draft.levels.length + ' ' +
              (draft.levels.length === 1 ? 'level' : 'levels') + '. Records moved together.',
    );
    scheduleFocusGrid();
  }

  function requestSort(ascending: boolean, dialog: boolean, choice?: 'expand' | 'current') {
    if (!editing.commit()) return;
    let selectedRange: EditRange;
    try {
      const chosen = ranges();
      requireDocument(chosen.length === 1, 'Select one contiguous range to sort.');
      selectedRange = chosen[0]!;
    } catch (error) { editing.reject(error); return; }
    try {
      const basis = session.capture();
      const origin = activeTable ? activeTable.area : currentRegion(basis.document, selectedRange);
      const top = Math.min(origin.row, selectedRange.row);
      const left = Math.min(origin.column, selectedRange.column);
      const region: SortExtent = { row: top, column: left,
        rows: Math.max(lastRow(origin), lastRow(selectedRange)) - top + 1,
        columns: Math.max(lastColumn(origin), lastColumn(selectedRange)) - left + 1 };
      let range: SortExtent;
      if (selectedRange.rows * selectedRange.columns === 1) range = region;
      else if (region.row < selectedRange.row || lastRow(region) > lastRow(selectedRange) ||
          region.column < selectedRange.column || lastColumn(region) > lastColumn(selectedRange)) {
        if (choice === undefined) {
          setSortWarning({ selection: selectedRange, region, resume: expand => {
            setSortWarning(undefined);
            if (expand !== null) requestSort(ascending, dialog, expand ? 'expand' : 'current');
          } });
          return;
        }
        range = choice === 'expand' ? region : selectedRange;
      } else range = selectedRange;
      const tableInput = activeTable ? tableInputExtent(activeTable) : undefined;
      const expectedTop = tableInput ? tableInput.row : range.row;
      const expectedBottom = tableInput ? lastRow(tableInput) : lastRow(range);
      const filterHeader = sheet.filter && expectedTop === sheet.filter.row &&
        range.column === sheet.filter.column &&
        lastColumn(range) === lastColumn(sheet.filter) &&
        expectedBottom === lastRow(sheet.filter);
      const existingLevels = filterHeader && sheet.filter?.sortLevels?.length
        ? sheet.filter.sortLevels.filter(level => level.column >= range.column && level.column <= lastColumn(range))
        : undefined;
      const applied = filterHeader && sheet.filter?.sort && sheet.filter.sort.column >= range.column &&
        sheet.filter.sort.column <= lastColumn(range) ? sheet.filter.sort : undefined;
      const savedSort = sheet.sortState;
      const matchesSavedSort = !!savedSort && savedSort.levels.length > 0 && (
        (savedSort.range.row === range.row && savedSort.range.column === range.column &&
          savedSort.range.rows === range.rows && savedSort.range.columns === range.columns) ||
        (!savedSort.header && savedSort.range.column === range.column && savedSort.range.columns === range.columns &&
          savedSort.range.row === range.row + 1 && savedSort.range.rows === range.rows - 1)
      );
      const restoredLevels = existingLevels?.length
        ? existingLevels
        : matchesSavedSort
          ? savedSort.levels
          : undefined;
      const draft: SortDraft = {
        levels: dialog && restoredLevels?.length
          ? restoredLevels
          : [{
              column: dialog && applied ? applied.column : clamp(selection.anchor.column, range.column, lastColumn(range)),
              on: 'values',
              ascending: dialog && applied ? applied.ascending : ascending,
            }],
        header: activeTable ? tableDesign(activeTable).headerRow :
          dialog && matchesSavedSort ? (savedSort.header || !!(filterHeader || looksLikeHeader(basis, { sheetId: sheet.id, ...range }))) :
          !!(filterHeader || looksLikeHeader(basis, { sheetId: sheet.id, ...range })),
        caseSensitive: dialog && matchesSavedSort ? savedSort.caseSensitive : false,
      };
      if (dialog) { setSortDialog({ basis, range, draft }); return; }
      runSort(range, draft);
    } catch (error) { editing.reject(error); }
  }

  function submitSort(draft: SortDraft) {
    const open = sortDialog;
    if (!open) return;
    setSortDialog(undefined);
    try {
      requireDocument(session.isCurrentAuthored(open.basis), 'The workbook changed. Open Sort again.');
      if (draft.levels.length === 0) {
        const outcome = session.execute(clearSortState(open.basis, sheet.id, open.range));
        if (outcome.changed) {
          editing.selectionChanged();
          editing.clearCut();
          workbookChanged(true);
        }
        editing.report('Cleared sort levels.');
        scheduleFocusGrid();
        return;
      }
      runSort(open.range, draft);
    } catch (error) { editing.reject(error); }
  }

  function openSortOptions(draft: SortDraft) {
    if (!sortDialog) return;
    setSortOptions({ ...sortDialog, draft });
    setSortDialog(undefined);
  }

  function finishSortOptions(caseSensitive: boolean) {
    if (!sortOptions) return;
    setSortDialog({ ...sortOptions, draft: { ...sortOptions.draft, caseSensitive } });
    setSortOptions(undefined);
  }

  function cancelSortOptions() {
    if (!sortOptions) return;
    setSortDialog(sortOptions);
    setSortOptions(undefined);
  }

  function requestRemoveDuplicates(choice?: 'expand' | 'current') {
    if (!editing.commit()) return;
    let selectedRange: EditRange;
    try {
      const chosen = ranges();
      requireDocument(chosen.length === 1, 'Select one contiguous range to remove duplicates.');
      selectedRange = chosen[0]!;
    } catch (error) { editing.reject(error); return; }
    try {
      const basis = session.capture();
      const current = basis.document.sheets.find(item => item.id === sheet.id)!;
      const origin = activeTable ? activeTable.area : currentRegion(basis.document, selectedRange);
      const top = Math.min(origin.row, selectedRange.row);
      const left = Math.min(origin.column, selectedRange.column);
      const region: SortExtent = {
        row: top,
        column: left,
        rows: Math.max(lastRow(origin), lastRow(selectedRange)) - top + 1,
        columns: Math.max(lastColumn(origin), lastColumn(selectedRange)) - left + 1,
      };
      let range: SortExtent;
      if (selectedRange.rows * selectedRange.columns === 1) range = region;
      else if (region.row < selectedRange.row || lastRow(region) > lastRow(selectedRange) ||
          region.column < selectedRange.column || lastColumn(region) > lastColumn(selectedRange)) {
        if (choice === undefined) {
          setRemoveDuplicatesWarning({
            selection: selectedRange,
            region,
            resume: expand => {
              setRemoveDuplicatesWarning(undefined);
              if (expand !== null) requestRemoveDuplicates(expand ? 'expand' : 'current');
              else scheduleFocusGrid();
            },
          });
          return;
        }
        range = choice === 'expand' ? region : selectedRange;
      } else range = selectedRange;

      const hasData = current.cells.some(cell =>
        extentContains(range, cell) &&
        cell.content.kind !== 'blank' &&
        !(cell.content.kind === 'text' && cell.content.value.length === 0));
      requireDocument(activeTable || hasData, 'Select a range containing data to remove duplicates.');

      const filterHeader = current.filter && range.row === current.filter.row && lastRow(range) === lastRow(current.filter);
      const hasHeaders = activeTable
        ? tableDesign(activeTable).headerRow
        : !!(filterHeader || looksLikeHeader(basis, { sheetId: sheet.id, ...range }));
      setRemoveDuplicatesDialog({ basis, range, hasHeaders });
    } catch (error) { editing.reject(error); }
  }

  function submitRemoveDuplicates(columns: readonly number[], hasHeaders: boolean) {
    const open = removeDuplicatesDialog;
    if (!open) return;
    setRemoveDuplicatesDialog(undefined);
    try {
      requireDocument(session.isCurrentAuthored(open.basis), 'The workbook changed. Open Remove Duplicates again.');
      const result = removeDuplicates(open.basis, { sheetId: sheet.id, ...open.range }, columns, hasHeaders);
      if (result.command) {
        const outcome = session.execute(result.command);
        if (outcome.changed) {
          editing.selectionChanged();
          editing.clearCut();
          workbookChanged(true);
        }
      }
      const summary = result.removedCount === 0
        ? 'No duplicate values found.'
        : `${result.removedCount} duplicate ${result.removedCount === 1 ? 'value' : 'values'} found and removed; ${result.uniqueCount} unique ${result.uniqueCount === 1 ? 'value' : 'values'} remain.`;
      editing.report(summary);
      setRemoveDuplicatesResult({ removedCount: result.removedCount, uniqueCount: result.uniqueCount });
    } catch (error) { editing.reject(error); }
  }

  function openFillSeriesDialog() {
    if (!python.barrier() || !editing.commit()) return;
    let selectedRange: EditRange;
    try {
      const chosen = ranges();
      requireDocument(chosen.length === 1, 'Select a single rectangular range to fill a series.');
      selectedRange = chosen[0]!;
    } catch (error) { editing.reject(error); return; }
    const initial = inferSeriesDefaults(sheet, selectedRange, session.active, locale);
    const first = findCell(sheet, { row: selectedRange.row, column: selectedRange.column });
    const firstStyle = resolvedCellStyle(sheet, { row: selectedRange.row, column: selectedRange.column }, first);
    const resolvedDateFormat = firstStyle?.numberFormat
      ?? (first?.content.kind === 'formula'
        ? inferFormulaNumberFormat(session.active, sheet.id, first.content.source, locale)
        : undefined);
    setFillSeriesError('');
    setFillSeriesDialog({
      range: selectedRange,
      initial,
      ...(resolvedDateFormat !== undefined && { dateFormat: resolvedDateFormat }),
    });
  }

  function submitFillSeries(options: FillSeriesOptions) {
    if (!fillSeriesDialog) return;
    try {
      const basis = session.capture();
      const command = fillSeries(basis, fillSeriesDialog.range, options, makeId, preferences.customSortLists ?? [], locale);
      const outcome = session.execute(command);
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      setFillSeriesDialog(undefined);
      setFillSeriesError('');
      scheduleFocusGrid();
    } catch (error) {
      setFillSeriesError(error instanceof Error ? error.message : String(error));
    }
  }

  function runFillJustify() {
    if (!python.barrier() || !editing.commit()) return;
    let selectedRange: EditRange;
    try {
      const chosen = ranges();
      requireDocument(chosen.length === 1, 'Select a single rectangular range to justify text.');
      selectedRange = chosen[0]!;
    } catch (error) { editing.reject(error); return; }
    try {
      const canvas = document.createElement('canvas');
      const ctx = canvas.getContext('2d');
      const measureText = ctx
        ? (text: string, fontFamily: string, fontSize: number, bold: boolean) => {
            ctx.font = `${bold ? '700 ' : ''}${fontSize * 4 / 3}px "${fontFamily.replace(/["\\]/gu, '\\$&')}", "Segoe UI", sans-serif`;
            return ctx.measureText(text).width;
          }
        : undefined;
      const basis = session.capture();
      const result = fillJustify(basis, selectedRange, measureText ? { measureText } : undefined);
      const outcome = session.execute(result.command);
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      editing.report(
        result.lineCount === 0
          ? 'No text to justify in the selected range.'
          : `Justified text across ${result.lineCount} ${result.lineCount === 1 ? 'row' : 'rows'}.`,
      );
      scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function areaToEditRange(area: Area): EditRange {
    return {
      sheetId: sheet.id,
      row: area.top,
      column: area.left,
      rows: area.bottom - area.top + 1,
      columns: area.right - area.left + 1,
    };
  }

  function handleFillHandleDrag(source: Area, target: Area, direction: AutoFillDirection, ctrlKey: boolean) {
    if (!python.barrier() || !editing.commit()) return;
    try {
      const basis = session.capture();
      const command = autoFillRange(
        basis,
        {
          source: areaToEditRange(source),
          target: areaToEditRange(target),
          direction,
          ctrlKey,
          customLists: preferences.customSortLists ?? [],
          locale,
        },
        makeId,
      );
      const outcome = session.execute(command);
      setSelection({
        anchor: { row: target.top, column: target.left },
        end: { row: target.bottom, column: target.right },
        kind: 'cells',
        additional: [],
      });
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function handlePreviewFillHandle(source: Area, target: Area, direction: AutoFillDirection, ctrlKey: boolean): string | undefined {
    return previewAutoFillLastValue(sheet, {
      source: areaToEditRange(source),
      target: areaToEditRange(target),
      direction,
      ctrlKey,
      customLists: preferences.customSortLists ?? [],
      locale,
    });
  }

  function runFlashFill() {
    if (!editing.commit()) return;
    let selectedRange: EditRange;
    try {
      const chosen = ranges();
      requireDocument(chosen.length === 1, 'Select a single cell or single-column range to use Flash Fill.');
      selectedRange = chosen[0]!;
    } catch (error) { editing.reject(error); return; }
    try {
      const basis = session.capture();
      const result = flashFill(basis, selectedRange, makeId, locale);
      const outcome = session.execute(result.command);
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      editing.report(
        'Flash Fill filled ' + result.filledCount + (result.filledCount === 1 ? ' cell in ' : ' cells in ') +
        rangeLabel(result.range) + '.',
      );
      scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function requestTextToColumns() {
    if (!editing.commit()) return;
    let selectedRange: EditRange;
    try {
      const chosen = ranges();
      requireDocument(
        chosen.length === 1,
        'You can only convert one column at a time. The range can be many rows tall, but no more than one column wide.',
      );
      selectedRange = chosen[0]!;
    } catch (error) { editing.reject(error); return; }
    try {
      const basis = session.capture();
      const source = resolveTextToColumnsSource(basis.document, sheet.id, selectedRange);
      const destinationText = `$${columnLetters(source.extent.column)}$${source.extent.row}`;
      setTextToColumnsDialog({ basis, source, destinationText });
    } catch (error) { editing.reject(error); }
  }

  function handlePickTextToColumnsDestination() {
    if (!textToColumnsDialog) return;
    const trimmed = textToColumnsDialog.destinationText.trim();
    const initial = trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '';
    setRangePicker({
      initial,
      onDone: picked => {
        setRangePicker(undefined);
        if (!picked) return;
        try {
          const doc = session.capture().document;
          const parsed = parseTextToColumnsDestination(picked, doc, sheet.id);
          const targetSheet = doc.sheets.find(s => s.id === parsed.sheetId);
          const cellRef = `$${columnLetters(parsed.column)}$${parsed.row}`;
          const display = targetSheet && targetSheet.id !== sheet.id
            ? `${/[^A-Za-z0-9_.]/.test(targetSheet.name) ? `'${targetSheet.name.replace(/'/g, "''")}'` : targetSheet.name}!${cellRef}`
            : cellRef;
          setTextToColumnsDialog(current => (current ? { ...current, destinationText: display } : undefined));
        } catch {
          // Ignore malformed pick text.
        }
      },
    });
  }

  function requestDataTable() {
    if (!editing.commit()) return;
    let selectedRange: EditRange;
    try {
      const chosen = ranges();
      requireDocument(chosen.length === 1, 'Select a single bounded range for a data table.');
      selectedRange = chosen[0]!;
      requireDocument(
        selectedRange.rows >= 2 && selectedRange.columns >= 2,
        'Select at least 2 rows and 2 columns for a data table.',
      );
    } catch (error) { editing.reject(error); return; }
    setDataTableDialog({
      basis: session.capture(),
      range: selectedRange,
      rowInputText: '',
      columnInputText: '',
      error: '',
    });
  }

  function handlePickDataTableInput(axis: 'row' | 'column') {
    if (!dataTableDialog) return;
    const raw = axis === 'row' ? dataTableDialog.rowInputText : dataTableDialog.columnInputText;
    const trimmed = raw.trim();
    const initial = trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '';
    setRangePicker({
      initial,
      onDone: picked => {
        setRangePicker(undefined);
        if (!picked) return;
        const cleaned = picked.startsWith('=') ? picked.slice(1) : picked;
        setDataTableDialog(current => (current ? {
          ...current,
          ...(axis === 'row' ? { rowInputText: cleaned } : { columnInputText: cleaned }),
          error: '',
        } : undefined));
      },
    });
  }

  function submitDataTable(rowInput: string, columnInput: string) {
    const open = dataTableDialog;
    if (!open) return;
    try {
      requireDocument(session.isCurrentAuthored(open.basis), 'The workbook changed. Open Data Table again.');
      const cmd = createDataTable(open.basis, open.range, rowInput, columnInput);
      const outcome = session.execute(cmd);
      setDataTableDialog(undefined);
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
        if (calculationModeRef.current === 'automaticNoTable') {
          scheduler.current?.calculate({ sheetId: open.range.sheetId });
        }
      }
      scheduleFocusGrid();
    } catch (error) {
      setDataTableDialog(current => (current ? {
        ...current,
        error: error instanceof Error ? error.message : String(error),
      } : undefined));
    }
  }

  function requestGoalSeek() {
    if (!editing.commit()) return;
    const basis = session.capture();
    const activeAddress = `${columnLetters(selection.anchor.column)}${selection.anchor.row}`;
    setGoalSeekDialog({
      basis,
      sheetId: sheet.id,
      setCellText: activeAddress,
      toValueText: '',
      changingCellText: '',
      error: '',
    });
  }

  function handlePickGoalSeekCell(field: 'set' | 'changing') {
    if (!goalSeekDialog) return;
    const raw = field === 'set' ? goalSeekDialog.setCellText : goalSeekDialog.changingCellText;
    const trimmed = raw.trim();
    const initial = trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '';
    setRangePicker({
      initial,
      onDone: picked => {
        setRangePicker(undefined);
        if (!picked) return;
        const cleaned = picked.startsWith('=') ? picked.slice(1) : picked;
        setGoalSeekDialog(current => (current ? {
          ...current,
          ...(field === 'set' ? { setCellText: cleaned } : { changingCellText: cleaned }),
          error: '',
        } : undefined));
      },
    });
  }

  function submitGoalSeek(setCellText: string, toValueText: string, changingCellText: string) {
    const open = goalSeekDialog;
    if (!open) return;
    try {
      requireDocument(session.isCurrentAuthored(open.basis), 'The workbook changed. Open Goal Seek again.');
      const validated = validateGoalSeekInputs(open.basis, open.sheetId, setCellText, toValueText, changingCellText);
      const seekSession = createGoalSeekSession(open.basis.document, {
        setCell: validated.setCell,
        targetValue: validated.targetValue,
        changingCell: validated.changingCell,
      }, { locale });
      const setSheet = open.basis.document.sheets.find(s => s.id === validated.setCell.sheetId);
      const setCellDoc = setSheet ? findCell(setSheet, validated.setCell) : undefined;
      const setCellNumberFormat = setSheet
        ? resolvedCellStyle(setSheet, validated.setCell, setCellDoc)?.numberFormat
        : undefined;
      setGoalSeekDialog(undefined);
      setGoalSeekStatus({
        basis: open.basis,
        setCellAddress: validated.setCellAddress,
        ...(setCellNumberFormat ? { setCellNumberFormat } : {}),
        changingCell: validated.changingCell,
        session: seekSession,
        paused: false,
      });
    } catch (error) {
      setGoalSeekDialog(current => (current ? {
        ...current,
        error: error instanceof Error ? error.message : String(error),
      } : undefined));
    }
  }

  useEffect(() => {
    if (!goalSeekStatus || goalSeekStatus.paused || goalSeekStatus.session.state.status !== 'running') return;
    const timer = window.setTimeout(() => {
      setGoalSeekStatus(current => {
        if (!current || current.paused || current.session.state.status !== 'running') return current;
        return { ...current, session: stepGoalSeek(current.session) };
      });
    }, 0);
    return () => window.clearTimeout(timer);
  }, [goalSeekStatus]);

  function applyGoalSeekStatus() {
    const current = goalSeekStatus;
    if (!current || current.session.state.status === 'running') return;
    setGoalSeekStatus(undefined);
    try {
      requireDocument(session.isCurrentAuthored(current.basis), 'The workbook changed. Run Goal Seek again.');
      const cmd = applyGoalSeek(current.basis, current.changingCell, current.session.state.currentX);
      const outcome = session.execute(cmd);
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      scheduleFocusGrid();
    } catch (error) {
      editing.reject(error);
    }
  }

  function requestScenarioManager() {
    if (!editing.commit()) return;
    setScenarioManagerError('');
    setScenarioManagerOpen(true);
  }

  function openAddScenario() {
    const selectedAreas = ranges().map(r => ({ row: r.row, column: r.column, rows: r.rows, columns: r.columns }));
    setScenarioManagerError('');
    setScenarioEditDraft({
      mode: 'add',
      name: '',
      changingCellsText: formatChangingCellsRef(selectedAreas),
      comment: '',
      locked: true,
      hidden: false,
      error: '',
    });
  }

  function openEditScenario(scenario: SheetScenario) {
    setScenarioManagerError('');
    setScenarioEditDraft({
      mode: 'edit',
      scenarioId: scenario.id,
      name: scenario.name,
      changingCellsText: formatChangingCellsRef(scenario.changingCells),
      comment: scenario.comment ?? '',
      locked: Boolean(scenario.locked),
      hidden: Boolean(scenario.hidden),
      existingValues: scenario.values,
      error: '',
    });
  }

  function handlePickScenarioChangingCells() {
    if (!scenarioEditDraft) return;
    const raw = scenarioEditDraft.changingCellsText.trim();
    const initial = raw ? (raw.startsWith('=') ? raw : `=${raw}`) : '';
    setRangePicker({
      initial,
      multiArea: true,
      onDone: picked => {
        setRangePicker(undefined);
        if (!picked) return;
        const cleaned = picked.startsWith('=') ? picked.slice(1) : picked;
        setScenarioEditDraft(current => (current ? { ...current, changingCellsText: cleaned, error: '' } : undefined));
      },
    });
  }

  function advanceScenarioEditToValues() {
    const draft = scenarioEditDraft;
    if (!draft) return;
    try {
      const name = draft.name.trim();
      requireDocument(name.length > 0, 'Enter a scenario name.');
      const key = name.toUpperCase();
      const dup = (sheet.scenarios ?? []).some(sc => sc.id !== draft.scenarioId && sc.name.trim().toUpperCase() === key);
      requireDocument(!dup, 'A scenario with this name already exists.');
      const extents = parseChangingCellsRef(draft.changingCellsText, sheet.name, columnIndex, documentLimits);
      const coords = expandChangingCells(extents);
      const prevByKey = new Map((draft.existingValues ?? []).map(v => [`${v.row}:${v.column}`, v]));
      const values: ScenarioCellValue[] = coords.map(coord => {
        const prior = prevByKey.get(`${coord.row}:${coord.column}`);
        if (prior && draft.mode === 'edit') return prior;
        const cell = findCell(sheet, coord);
        const text = cell && (cell.content.kind === 'number' || cell.content.kind === 'text' || cell.content.kind === 'boolean')
          ? String(cell.content.value)
          : cell?.cache && cell.cache.kind !== 'error'
            ? String(cell.cache.value)
            : '';
        return { row: coord.row, column: coord.column, value: text };
      });
      setScenarioEditDraft(undefined);
      setScenarioValuesDraft({
        mode: draft.mode,
        ...(draft.scenarioId ? { scenarioId: draft.scenarioId } : {}),
        name,
        changingCells: extents,
        comment: draft.comment,
        locked: draft.locked,
        hidden: draft.hidden,
        values,
        error: '',
      });
    } catch (error) {
      setScenarioEditDraft(current => (current ? {
        ...current,
        error: error instanceof Error ? error.message : String(error),
      } : undefined));
    }
  }

  function saveScenarioValues(values: readonly ScenarioCellValue[], addAnother: boolean) {
    const draft = scenarioValuesDraft;
    if (!draft) return;
    try {
      const basis = session.capture();
      const cmd = draft.mode === 'edit' && draft.scenarioId
        ? editScenario(basis, sheet.id, draft.scenarioId, {
            name: draft.name,
            changingCells: draft.changingCells,
            values,
            comment: draft.comment,
            locked: draft.locked,
            hidden: draft.hidden,
          })
        : addScenario(basis, sheet.id, {
            name: draft.name,
            changingCells: draft.changingCells,
            values,
            comment: draft.comment,
            locked: draft.locked,
            hidden: draft.hidden,
          }, makeId);
      const outcome = session.execute(cmd);
      if (outcome.changed) workbookChanged(true);
      const nextSheet = session.active.sheets.find(s => s.id === sheet.id);
      const saved = nextSheet?.scenarios?.find(sc => sc.name.toUpperCase() === draft.name.toUpperCase());
      if (saved) setScenarioManagerSelectedId(saved.id);
      setScenarioValuesDraft(undefined);
      if (addAnother) openAddScenario();
    } catch (error) {
      setScenarioValuesDraft(current => (current ? {
        ...current,
        error: error instanceof Error ? error.message : String(error),
      } : undefined));
    }
  }

  function handleDeleteScenario(scenario: SheetScenario) {
    try {
      const cmd = deleteScenario(session.capture(), sheet.id, scenario.id);
      const outcome = session.execute(cmd);
      if (outcome.changed) workbookChanged(true);
      setScenarioManagerError('');
    } catch (error) {
      setScenarioManagerError(error instanceof Error ? error.message : String(error));
    }
  }

  function handleShowScenario(scenario: SheetScenario) {
    try {
      const cmd = showScenario(session.capture(), sheet.id, scenario.id, makeId, locale);
      const outcome = session.execute(cmd);
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      setScenarioManagerError('');
      setScenarioManagerSelectedId(scenario.id);
    } catch (error) {
      setScenarioManagerError(error instanceof Error ? error.message : String(error));
    }
  }

  async function handleBrowseScenarioBook(file: File) {
    try {
      const lower = file.name.toLowerCase();
      const loadedDoc = lower.endsWith('.xlsx')
        ? (await importXlsx(file)).document
        : lower.endsWith('.exlt')
          ? await loadNativePackage(file)
          : undefined;
      if (!loadedDoc) {
        setMergeScenariosError('Choose an .xlsx or .exlt workbook.');
        return;
      }
      const nextBook: MergeSourceBook = {
        id: `ext:${makeId()}`,
        label: file.name,
        sheets: loadedDoc.sheets
          .filter(s => s.kind !== 'chartsheet')
          .map(s => ({ id: s.id, name: s.name, scenarios: s.scenarios ?? [] })),
      };
      setExternalScenarioBooks(prev => [...prev, nextBook]);
      setMergeScenariosError('');
    } catch (error) {
      setMergeScenariosError(error instanceof Error ? error.message : String(error));
    }
  }

  function handleMergeScenarios(sourceScenarios: readonly SheetScenario[]) {
    try {
      const { command, mergedCount } = mergeScenarios(session.capture(), sheet.id, sourceScenarios, makeId);
      if (mergedCount > 0) {
        const outcome = session.execute(command);
        if (outcome.changed) workbookChanged(true);
      }
      setMergeScenariosOpen(false);
      setMergeScenariosError('');
      setScenarioManagerError('');
    } catch (error) {
      setMergeScenariosError(error instanceof Error ? error.message : String(error));
    }
  }

  function parseForecastEndpoint(text: string, dateSystem: '1900' | '1904'): number | undefined {
    const trimmed = text.trim();
    if (!trimmed) return undefined;
    const asNum = Number(trimmed);
    if (Number.isFinite(asNum)) return asNum;
    const parsedDate = parseDateText(trimmed, locale, dateSystem);
    return Number.isFinite(parsedDate) ? parsedDate : Number.NaN;
  }

  function formatForecastSerial(serial: number, isDateFormatted: boolean, dateSystem: '1900' | '1904'): string {
    if (!isDateFormatted || !Number.isFinite(serial)) return String(serial);
    const [y, m, d] = excelDateParts(Math.floor(serial), dateSystem === '1904' ? 1904 : 1900);
    return `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  }

  function buildForecastOptions(draft: NonNullable<typeof forecastSheetDraft>, dateSystem: '1900' | '1904'): ForecastSheetOptions {
    const tParsed = parseUnboundedRangeRef(draft.timelineRangeText, sheet.name, columnIndex, documentLimits);
    const vParsed = parseUnboundedRangeRef(draft.valuesRangeText, sheet.name, columnIndex, documentLimits);
    if (tParsed.length !== 1) throw new Error('Enter a single Timeline Range.');
    if (vParsed.length !== 1) throw new Error('Enter a single Values Range.');
    const confPct = Number(draft.confidencePercent);
    const startVal = parseForecastEndpoint(draft.forecastStartText, dateSystem);
    const endVal = parseForecastEndpoint(draft.forecastEndText, dateSystem);
    if (startVal !== undefined && !Number.isFinite(startVal)) throw new Error('Forecast Start must be a valid date or number.');
    if (endVal !== undefined && !Number.isFinite(endVal)) throw new Error('Forecast End must be a valid date or number.');
    return {
      timelineRange: tParsed[0]!,
      valuesRange: vParsed[0]!,
      ...(startVal !== undefined ? { forecastStart: startVal } : {}),
      ...(endVal !== undefined ? { forecastEnd: endVal } : {}),
      confidenceInterval: draft.confidenceInterval,
      confidenceLevel: Number.isFinite(confPct) ? confPct / 100 : 0.95,
      seasonalityMode: draft.seasonalityMode,
      seasonalityValue: Math.trunc(Number(draft.seasonalityValue) || 0),
      includeStats: draft.includeStats,
      fillMissing: draft.fillMissing,
      aggregation: draft.aggregation,
      chartKind: draft.chartKind,
    };
  }

  function requestForecastSheet() {
    const snap = session.capture();
    const chosen = ranges();
    const firstSel = chosen[0];
    const detected = firstSel
      ? detectForecastSelection(sheet, {
          row: firstSel.row,
          column: firstSel.column,
          rows: firstSel.rows,
          columns: firstSel.columns,
        })
      : null;
    const tText = detected ? formatChangingCellsRef([detected.timelineRange]) : '';
    const vText = detected ? formatChangingCellsRef([detected.valuesRange]) : '';
    let startText = '';
    let endText = '';
    let seasonText = '0';
    if (detected) {
      try {
        const preview = planForecastSheet(snap.document, sheet.id, {
          timelineRange: detected.timelineRange,
          valuesRange: detected.valuesRange,
          confidenceInterval: true,
          confidenceLevel: 0.95,
          seasonalityMode: 'auto',
          seasonalityValue: 0,
          includeStats: false,
          fillMissing: 1,
          aggregation: 1,
          chartKind: 'line',
        });
        const isDateFmt = Boolean(preview.timelineNumberFormat && /[dmy]/iu.test(preview.timelineNumberFormat))
          || preview.timeline.kind === 'calendar';
        startText = formatForecastSerial(preview.forecastStartSerial, isDateFmt, snap.document.dateSystem);
        endText = formatForecastSerial(preview.forecastEndSerial, isDateFmt, snap.document.dateSystem);
        seasonText = String(preview.detectedSeasonality);
      } catch {
        // Leave defaults editable in dialog.
      }
    }
    setForecastSheetDraft({
      chartKind: 'line',
      timelineRangeText: tText,
      valuesRangeText: vText,
      forecastStartText: startText,
      forecastEndText: endText,
      confidenceInterval: true,
      confidencePercent: '95',
      seasonalityMode: 'auto',
      seasonalityValue: seasonText,
      includeStats: false,
      fillMissing: 1,
      aggregation: 1,
      error: '',
    });
  }

  function computeForecastPreview(): { readonly plan?: ForecastSheetPlan; readonly error?: string } {
    if (!forecastSheetDraft) return {};
    if (!forecastSheetDraft.timelineRangeText.trim() || !forecastSheetDraft.valuesRangeText.trim()) return {};
    try {
      const snap = session.capture();
      const opts = buildForecastOptions(forecastSheetDraft, snap.document.dateSystem);
      return { plan: planForecastSheet(snap.document, sheet.id, opts) };
    } catch (err) {
      return { error: err instanceof Error ? err.message : String(err) };
    }
  }

  function handlePickForecastRange(field: 'timelineRangeText' | 'valuesRangeText') {
    if (!forecastSheetDraft) return;
    const raw = forecastSheetDraft[field].trim();
    const initial = raw ? (raw.startsWith('=') ? raw : `=${raw}`) : '';
    setRangePicker({
      initial,
      multiArea: false,
      onDone: picked => {
        setRangePicker(undefined);
        if (!picked) return;
        const cleaned = picked.startsWith('=') ? picked.slice(1) : picked;
        setForecastSheetDraft(cur => (cur ? { ...cur, [field]: cleaned, error: '' } : undefined));
      },
    });
  }

  function handleSubmitForecastSheet() {
    if (!forecastSheetDraft) return;
    try {
      const snap = session.capture();
      const opts = buildForecastOptions(forecastSheetDraft, snap.document.dateSystem);
      const { command, sheetId: newSheetId } = createForecastSheet(snap, sheet.id, opts, () => crypto.randomUUID());
      const outcome = session.execute(command);
      setForecastSheetDraft(undefined);
      if (outcome.changed) {
        setActiveSheetId(newSheetId);
        workbookChanged(true);
      }
      scheduleFocusGrid();
    } catch (err) {
      setForecastSheetDraft(cur => (cur ? { ...cur, error: err instanceof Error ? err.message : String(err) } : undefined));
    }
  }

  function handlePickScenarioResultCells() {
    if (!scenarioSummaryDraft) return;
    const raw = scenarioSummaryDraft.resultCellsText.trim();
    const initial = raw ? (raw.startsWith('=') ? raw : `=${raw}`) : '';
    setRangePicker({
      initial,
      multiArea: true,
      onDone: picked => {
        setRangePicker(undefined);
        if (!picked) return;
        const cleaned = picked.startsWith('=') ? picked.slice(1) : picked;
        setScenarioSummaryDraft(current => (current ? { ...current, resultCellsText: cleaned, error: '' } : undefined));
      },
    });
  }

  function handleSubmitScenarioSummary(reportType: 'summary' | 'pivot', resultCellsText: string) {
    try {
      const resultExtents = parseResultCellsRef(resultCellsText, sheet.name, columnIndex, documentLimits);
      const { command, sheetId: newSheetId } = createScenarioSummary(
        session.capture(),
        sheet.id,
        resultExtents,
        reportType,
        makeId,
        locale,
      );
      const outcome = session.execute(command);
      setScenarioSummaryDraft(undefined);
      setScenarioManagerOpen(false);
      if (outcome.changed) {
        setActiveSheetId(newSheetId);
        workbookChanged(true);
      }
      scheduleFocusGrid();
    } catch (error) {
      setScenarioSummaryDraft(current => (current ? {
        ...current,
        error: error instanceof Error ? error.message : String(error),
      } : undefined));
    }
  }

  function submitTextToColumns(destination: TextToColumnsDestination, options: TextToColumnsOptions) {
    const open = textToColumnsDialog;
    if (!open) return;
    setTextToColumnsDialog(undefined);
    try {
      requireDocument(session.isCurrentAuthored(open.basis), 'The workbook changed. Open Text to Columns again.');
      const result = textToColumns(open.basis, open.source, destination, options, makeId, locale);
      const outcome = session.execute(result.command);
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      editing.report(
        `Text to Columns split ${open.source.lines.length} row(s) into ${rangeLabel(result.outputExtent)}.`,
      );
      scheduleFocusGrid();
    } catch (error) {
      editing.reject(error);
    }
  }

  function executeOutlineAxis(mode: 'group' | 'ungroup', axis: 'row' | 'column') {
    try {
      const basis = session.capture();
      const areas = selectionAreas(selection);
      const axisRanges = areas.map(a => axis === 'row' ? { start: a.top, end: a.bottom } : { start: a.left, end: a.right });
      const cmd = mode === 'group'
        ? groupAxis(basis, sheet.id, axis, axisRanges)
        : ungroupAxis(basis, sheet.id, axis, axisRanges);
      if (cmd) applyStructure(basis, cmd);
      else scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function requestOutlineGroup(mode: 'group' | 'ungroup') {
    if (!editing.commit()) return;
    if (selection.kind === 'rows') {
      executeOutlineAxis(mode, 'row');
      return;
    }
    if (selection.kind === 'columns') {
      executeOutlineAxis(mode, 'column');
      return;
    }
    setGroupAxisDialog(mode);
  }

  function handleAutoOutline() {
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      const cmd = autoOutline(basis, sheet.id);
      if (cmd) applyStructure(basis, cmd);
      else {
        editing.report('Cannot create an outline.');
        scheduleFocusGrid();
      }
    } catch (error) { editing.reject(error); }
  }

  function handleClearOutline() {
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      const cmd = clearOutline(basis, sheet.id);
      if (cmd) applyStructure(basis, cmd);
      else scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function handleShowHideDetail(show: boolean) {
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      const cmd = showHideDetailAtSelection(basis, sheet.id, selection.anchor, show);
      if (cmd) applyStructure(basis, cmd);
      else {
        editing.report(show ? 'No collapsed outline group at the active cell.' : 'No expanded outline group at the active cell.');
        scheduleFocusGrid();
      }
    } catch (error) { editing.reject(error); }
  }

  function handleToggleOutlineGroup(axis: 'row' | 'column', group: OutlineGroup) {
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      const cmd = toggleOutlineGroup(basis, sheet.id, axis, group);
      if (cmd) applyStructure(basis, cmd);
    } catch (error) { editing.reject(error); }
  }

  function handleOutlineLevel(axis: 'row' | 'column', level: number) {
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      const cmd = collapseOutlineToLevel(basis, sheet.id, axis, level);
      if (cmd) applyStructure(basis, cmd);
      else scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function handleOpenOutlineSettings() {
    if (!editing.commit()) return;
    setOutlineSettingsDialog(true);
  }

  function submitOutlineSettings(settings: { summaryBelow: boolean; summaryRight: boolean }) {
    setOutlineSettingsDialog(false);
    try {
      const basis = session.capture();
      const cmd = setOutlineSettings(basis, sheet.id, settings);
      if (cmd) applyStructure(basis, cmd);
      else scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function requestSubtotal() {
    if (!editing.commit()) return;
    try {
      const chosen = ranges();
      requireDocument(chosen.length === 1, 'Select a single contiguous range for subtotals.');
      const basis = session.capture();
      const current = basis.document.sheets.find(item => item.id === sheet.id)!;
      const sel = chosen[0]!;
      const range = sel.rows === 1 && sel.columns === 1
        ? detectSubtotalRange(current, { row: sel.row, column: sel.column })
        : { row: sel.row, column: sel.column, rows: sel.rows, columns: sel.columns };
      requireDocument(range && range.rows >= 2, 'Select a data range with a header row and at least one data row.');
      setSubtotalDialog({ basis, range });
    } catch (error) { editing.reject(error); }
  }

  function submitSubtotal(request: SubtotalRequest) {
    const open = subtotalDialog;
    if (!open) return;
    setSubtotalDialog(undefined);
    try {
      const basis = currentAuthoredBasis(open.basis);
      const cmd = applySubtotals(basis, sheet.id, request, makeId);
      applyStructure(basis, cmd);
    } catch (error) { editing.reject(error); }
  }

  function handleRemoveAllSubtotals() {
    const open = subtotalDialog;
    if (!open) return;
    setSubtotalDialog(undefined);
    try {
      const basis = currentAuthoredBasis(open.basis);
      const cmd = removeSubtotals(basis, sheet.id, open.range);
      if (cmd) applyStructure(basis, cmd);
      else scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function toggleFilter() {
    if (!editing.commit()) return;
    try {
      if (activeTable) {
        const design = tableDesign(activeTable);
        requireDocument(design.headerRow, "Show the table's Header Row before enabling filter buttons.");
        handleTableChangeDesign({ filterButton: !design.filterButton });
        return;
      }
      const basis = session.capture();
      const current = basis.document.sheets.find(item => item.id === sheet.id)!;
      const ownedByTable = !!current.filter && tables.some(table => ownsTableFilter(current.filter, table));
      if (current.filter && !ownedByTable) {
        session.execute(setFilter(basis, sheet.id, null));
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
        editing.report('Filter removed. Manually hidden rows stay hidden.');
        scheduleFocusGrid();
        return;
      }
      const chosen = ranges();
      requireDocument(chosen.length === 1, 'Select one contiguous range to filter.');
      const target = filterRange(basis.document, chosen[0]!);
      requireDocument(current.cells.some(cell => extentContains(target, { row: cell.row, column: cell.column })),
        'Select a range with data before turning on the filter.');
      // Outside a table the toggle reads off even while that table's filter runs, so it starts a range
      // filter on the caret's data instead of removing the table's. The sheet holds one filter, so this
      // replaces it the way the desktop ToggleFilterAsync does.
      session.execute(setFilter(basis, sheet.id, { row: target.row, column: target.column,
        rows: target.rows, columns: target.columns, criteria: [] }));
      editing.selectionChanged();
      editing.clearCut();
      workbookChanged(true);
      editing.report('Filter applied to ' + rangeLabel(target) + '. Choose values from a header funnel.');
      scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function clearFilter() {
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      const current = basis.document.sheets.find(item => item.id === sheet.id)!;
      requireDocument(current.filter, 'There is no filter to clear.');
      session.execute(setFilter(basis, sheet.id, { ...current.filter, criteria: [] }));
      editing.selectionChanged();
      editing.clearCut();
      workbookChanged(true);
      editing.report('Filter cleared. Manually hidden rows stay hidden.');
      scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function reapplyFilter() {
    if (!editing.commit()) return;
    if (!sheet.filter) { editing.reject(new Error('There is no filter to reapply.')); return; }
    workbookChanged(true);
    editing.report('Filter reapplied. ' + (recordSummary(sheet) ?? 'All records are visible.'));
    scheduleFocusGrid();
  }

  function openFilter(row: number, column: number, x: number, y: number) {
    setFilterMenu(undefined);
    if (!editing.commit()) return;
    try {
      let basis = session.capture();
      let current = basis.document.sheets.find(item => item.id === sheet.id)!;
      const table = tablesOnSheet(basis.document, sheet.id).find(item => item.area.row === row &&
        column >= item.area.column && column < lastColumn(item.area));
      if (table) {
        const design = tableDesign(table);
        if (!design.headerRow || !design.filterButton) return;
        const input = tableInputExtent(table);
        if (current.filter && (current.filter.row !== input.row || current.filter.column !== input.column) &&
            current.filter.criteria.length > 0) {
          throw new Error("Clear the other range's filter before filtering this table.");
        }
        if (!current.filter || current.filter.row !== input.row || current.filter.column !== input.column) {
          session.execute(setFilter(basis, sheet.id, { row: input.row, column: input.column,
            rows: input.rows, columns: input.columns, criteria: [] }));
          basis = session.capture();
          current = basis.document.sheets.find(item => item.id === sheet.id)!;
          workbookChanged(true);
        }
      }
      const filter = current.filter;
      if (!filter || column < filter.column || column > lastColumn(filter)) return;
      const values = columnValues(current, filter, column, textOrder);
      const colors = columnColors(current, filter, column);
      const criterion = filter.criteria.find(item => item.column === column);
      const textKeys = current.cells.filter(cell => cell.column === column && cell.row > filter.row &&
        cell.row <= lastRow(filter)).map(cell => sortKeyFor(cell, cell.row)).filter(key => key.kind !== 'blank');
      setFilterMenu({ basis, column, header: headerLabel(current, filter.row, column),
        textColumn: textKeys.length > 0 && textKeys.every(key => key.kind === 'text'),
        values, colors,
        selected: criterion?.allowed ? [...criterion.allowed] : values.map(value => value.key),
        ...(criterion?.condition ? { activeCondition: criterion.condition } : {}),
        hasColumnFilter: !!criterion, anchor: { x, y } });
    } catch (error) { editing.reject(error); }
  }

  function applyFilter(selected: readonly string[]) {
    const open = filterMenu;
    if (!open) return;
    setFilterMenu(undefined);
    try {
      requireDocument(session.isCurrentAuthored(open.basis), 'Workbook changed. Open the filter again to choose current values.');
      const latest = session.capture();
      const live = latest.document.sheets.find(item => item.id === sheet.id)?.filter;
      requireDocument(live, 'The filter was removed.');
      const valueKeys = new Set(open.values.map(value => value.key));
      const criterion = live.criteria.find(item => item.column === open.column);
      const chosen = new Set(selected);
      const picked = open.values.filter(value => chosen.has(value.key)).map(value => value.key);
      const kept = criterion?.allowed ? criterion.allowed.filter(key => !valueKeys.has(key)) : [];
      const criteria = live.criteria.filter(item => item.column !== open.column);
      if (picked.length !== open.values.length || (criterion?.allowed && criteria.length > 0)) {
        criteria.push({ column: open.column, allowed: [...picked, ...kept] });
      }
      criteria.sort((left, right) => left.column - right.column);
      const outcome = session.execute(setFilter(latest, sheet.id, { ...live, criteria }));
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      const applied = session.active.sheets.find(item => item.id === sheet.id)!;
      editing.report('Filtered ' + open.header + '. ' + (recordSummary(applied) ?? ''));
    } catch (error) { editing.reject(error); }
    scheduleFocusGrid();
  }

  function applyFilterCondition(basis: WorkbookSnapshot, column: number, header: string, condition: FilterCondition) {
    try {
      requireDocument(session.isCurrentAuthored(basis), 'Workbook changed. Open the filter again to apply this filter.');
      const latest = session.capture();
      const live = latest.document.sheets.find(item => item.id === sheet.id)?.filter;
      requireDocument(live, 'The filter was removed.');
      const criteria = [...live.criteria.filter(item => item.column !== column), { column, condition }]
        .sort((left, right) => left.column - right.column);
      const outcome = session.execute(setFilter(latest, sheet.id, { ...live, criteria }));
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      const applied = session.active.sheets.find(item => item.id === sheet.id)!;
      editing.report('Filtered ' + header + '. ' + (recordSummary(applied) ?? ''));
    } catch (error) { editing.reject(error); }
    scheduleFocusGrid();
  }

  function sortFilterColumnByColor(target: 'fill' | 'font', rgb: string) {
    const open = filterMenu;
    if (!open) return;
    setFilterMenu(undefined);
    try {
      const basis = session.capture();
      const live = basis.document.sheets.find(item => item.id === sheet.id)?.filter;
      requireDocument(live, 'There is no filter to sort.');
      const outcome = session.execute(sortDataMulti(
        basis,
        { sheetId: sheet.id, row: live.row, column: live.column, rows: live.rows, columns: live.columns },
        [{ column: open.column, on: target === 'fill' ? 'cellColor' : 'fontColor', ascending: true, color: rgb }],
        true,
        false,
        textOrder,
      ));
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      editing.report('Sorted filtered records by ' + (target === 'fill' ? 'cell' : 'font') + ' color.');
    } catch (error) { editing.reject(error); }
    scheduleFocusGrid();
  }

  function sortFilterColumn(ascending: boolean) {
    const open = filterMenu;
    if (!open) return;
    setFilterMenu(undefined);
    try {
      const basis = session.capture();
      const live = basis.document.sheets.find(item => item.id === sheet.id)?.filter;
      requireDocument(live, 'There is no filter to sort.');
      const outcome = session.execute(sortData(basis, { sheetId: sheet.id, row: live.row, column: live.column,
        rows: live.rows, columns: live.columns }, open.column, true, ascending, false, textOrder));
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      editing.report('Sorted the filtered records. Hidden rows were included and the filter still applies.');
    } catch (error) { editing.reject(error); }
    scheduleFocusGrid();
  }

  function clearFilterColumn() {
    const open = filterMenu;
    if (!open) return;
    setFilterMenu(undefined);
    try {
      const basis = session.capture();
      const live = basis.document.sheets.find(item => item.id === sheet.id)?.filter;
      requireDocument(live, 'There is no filter to clear.');
      const outcome = session.execute(setFilter(basis, sheet.id, { ...live,
        criteria: live.criteria.filter(item => item.column !== open.column) }));
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      editing.report('Cleared the filter for this column. Manually hidden rows stay hidden.');
    } catch (error) { editing.reject(error); }
    scheduleFocusGrid();
  }

  function errorText(error: unknown): string {
    return error instanceof Error ? error.message : String(error);
  }

  function rememberSearchValue(value: string, replacement = false) {
    setSearchHistory(current => replacement ?
      { ...current, replace: rememberSearch(current.replace, value, true) } :
      { ...current, find: rememberSearch(current.find, value) });
  }

  function openSearch(replace: boolean) {
    if (!editing.commit()) return;
    if (root.current?.querySelector('dialog[open]')) return;
    setSearchDialog({ replace, sheetId: sheet.id });
  }

  function openGoTo() {
    if (!editing.commit()) return;
    if (root.current?.querySelector('dialog[open]')) return;
    setGoToDialogOpen(true);
  }

  function openGoToSpecial() {
    if (!editing.commit()) return;
    if (!goToDialogOpen && root.current?.querySelector('dialog[open]')) return;
    setGoToDialogOpen(false);
    setGoToSpecialDialogOpen(true);
  }

  function handleApplyGoToSpecial(options: GoToSpecialOptions) {
    setGoToSpecialDialogOpen(false);
    if (!editing.commit()) return;
    const basis = session.capture();
    const res = resolveGoToSpecial(basis.document, sheet.id, {
      anchor: selection.anchor,
      areas: selectionAreas(selection),
    }, options);
    if (res.kind === 'none') {
      editing.reject(new Error('No cells were found.'));
      scheduleFocusGrid();
      return;
    }
    if (res.kind === 'objects') {
      const drawingIds = (basis.document.drawings ?? [])
        .filter(d => d.placement.sheetId === sheet.id && !d.hidden)
        .map(d => d.id);
      const chartIds = (basis.document.charts ?? [])
        .filter(c => c.placement.sheetId === sheet.id)
        .map(c => c.id);
      const inkIds = (sheet.inkStrokes ?? []).map(s => s.id);
      setSelectedDrawingIds(drawingIds);
      setSelectedChartIds(chartIds);
      setSelectedInkIds(inkIds);
      scheduleFocusGrid();
      return;
    }
    const [first, ...rest] = res.areas;
    if (!first) return;
    const nextAnchor = res.anchor ?? { row: first.top, column: first.left };
    setSelectedDrawingIds([]);
    setSelectedChartIds([]);
    setSelectedInkIds([]);
    setSelections(current => new Map(current).set(sheet.id, {
      kind: 'cells',
      anchor: nextAnchor,
      end: { row: first.bottom, column: first.right },
      additional: rest,
    }));
    worksheet.current?.reveal(nextAnchor);
    scheduleFocusGrid();
  }

  function handleGoToReference(raw: string): string | undefined {
    const trimmed = raw.trim();
    if (!trimmed) return 'Enter a valid reference or name.';
    const basis = session.capture();
    const resolvedName = resolveWorkbookNameAreas(basis.document, trimmed, sheet.id);
    if (resolvedName) {
      const destSheet = basis.document.sheets.find(s => s.id === resolvedName.sheetId);
      if (!destSheet || destSheet.hidden) return 'The target worksheet is hidden or no longer exists.';
      const areas: Area[] = resolvedName.areas.map(a => ({
        top: a.row,
        left: a.column,
        bottom: a.row + a.rows - 1,
        right: a.column + a.columns - 1,
      }));
      const first = areas[0];
      if (!first) return 'That reference is not valid.';
      setGoToHistory(prev => [trimmed, ...prev.filter(item => item.toLowerCase() !== trimmed.toLowerCase())].slice(0, 15));
      setGoToDialogOpen(false);
      const nextSel: GridSelection = {
        kind: 'cells',
        anchor: { row: first.top, column: first.left },
        end: { row: first.bottom, column: first.right },
        additional: areas.slice(1),
      };
      setSelections(current => new Map(current).set(destSheet.id, nextSel));
      if (destSheet.id !== sheet.id) {
        setActiveSheetId(destSheet.id);
      } else {
        worksheet.current?.reveal(nextSel.anchor, true);
      }
      scheduleFocusGrid();
      return undefined;
    }
    let target;
    try {
      target = parseNameExtent(basis.document, sheet.id, trimmed);
    } catch {
      return 'That reference is not valid.';
    }
    if (!target || target.invalid) {
      return 'That reference is not valid.';
    }
    const destSheet = basis.document.sheets.find(s => s.id === target.sheetId);
    if (!destSheet || destSheet.hidden) return 'The target worksheet is hidden or no longer exists.';
    setGoToHistory(prev => [trimmed, ...prev.filter(item => item.toLowerCase() !== trimmed.toLowerCase())].slice(0, 15));
    setGoToDialogOpen(false);
    const nextSel = {
      kind: 'cells' as const,
      anchor: { row: target.row, column: target.column },
      end: { row: target.row + target.rows - 1, column: target.column + target.columns - 1 },
      additional: [],
    };
    setSelections(current => new Map(current).set(destSheet.id, nextSel));
    if (destSheet.id !== sheet.id) {
      setActiveSheetId(destSheet.id);
    } else {
      worksheet.current?.reveal({ row: target.row, column: target.column });
    }
    scheduleFocusGrid();
    return undefined;
  }

  const searchRequest = useRef<(replace: boolean) => void>(() => {});
  searchRequest.current = openSearch;
  const goToRequest = useRef<() => void>(() => {});
  goToRequest.current = openGoTo;
  const visibleCellsRequest = useRef<() => void>(() => {});
  visibleCellsRequest.current = () => handleApplyGoToSpecial({ kind: 'visibleCells' });
  const flashFillRequest = useRef<() => void>(() => {});
  flashFillRequest.current = runFlashFill;
  const hyperlinkRequest = useRef<() => void>(() => {});
  hyperlinkRequest.current = () => handleOpenHyperlinkDialog();
  const flashFillBlocked = useRef(false);
  flashFillBlocked.current = backstageOpen || !!workspaceConflict;
  useEffect(() => {
    function keydown(event: globalThis.KeyboardEvent) {
      const key = event.key.toLowerCase();
      if (event.key === 'F5' && !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey) {
        if (flashFillBlocked.current || document.querySelector('dialog[open]')) return;
        const target = event.target;
        if (target instanceof Element && target.closest('input, textarea, select, [contenteditable], .monaco-editor')) return;
        event.preventDefault();
        goToRequest.current();
        return;
      }
      if (event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey && event.key === ';') {
        if (flashFillBlocked.current || document.querySelector('dialog[open]')) return;
        const target = event.target;
        if (target instanceof Element && target.closest('input, textarea, select, [contenteditable], .monaco-editor')) return;
        event.preventDefault();
        visibleCellsRequest.current();
        return;
      }
      if (!(event.ctrlKey || event.metaKey) || event.altKey || event.shiftKey) return;
      if (key === 'f' || key === 'h') {
        event.preventDefault();
        searchRequest.current(key === 'h');
        return;
      }
      if (key === 'g') {
        if (flashFillBlocked.current || document.querySelector('dialog[open]')) return;
        event.preventDefault();
        goToRequest.current();
        return;
      }
      if (key === 'e') {
        if (flashFillBlocked.current || document.querySelector('dialog[open]')) return;
        const target = event.target;
        if (target instanceof Element && target.closest('input, textarea, select, [contenteditable], .monaco-editor')) return;
        event.preventDefault();
        flashFillRequest.current();
        return;
      }
      if (key === 'k') {
        if (flashFillBlocked.current || document.querySelector('dialog[open]')) return;
        const target = event.target;
        if (target instanceof Element && target.closest('input, textarea, select, [contenteditable], .monaco-editor')) return;
        event.preventDefault();
        hyperlinkRequest.current();
      }
    }
    document.addEventListener('keydown', keydown);
    return () => document.removeEventListener('keydown', keydown);
  }, []);

  function searchScope(basis: WorkbookSnapshot, options: SearchOptions): readonly string[] {
    return options.within === 'workbook' ? basis.document.sheets.map(item => item.id) :
      [searchDialog?.sheetId ?? sheet.id];
  }

  function searchMatches(options: SearchOptions) {
    const basis = session.capture();
    return { basis, matches: findMatches(basis.document, searchScope(basis, options), options) };
  }

  function showSearchMatch(match: SearchMatch) {
    setSelections(current => new Map(current).set(match.sheetId, singleSelection({ row: match.row, column: match.column })));
    if (match.sheetId !== activeSheetId) setActiveSheetId(match.sheetId);
    requestAnimationFrame(() => worksheet.current?.reveal({ row: match.row, column: match.column }, false));
  }

  function runFindAll(options: SearchOptions): SearchOutcome {
    try {
      const { basis, matches } = searchMatches(options);
      rememberSearchValue(options.query);
      return { status: matches.length + ' cell(s) found.',
        rows: searchResultRows(basis, activeFile.name, matches, options) };
    } catch (error) { return { status: errorText(error) }; }
  }

  function runFindNext(options: SearchOptions, current: SearchMatch | undefined): SearchOutcome {
    try {
      const { basis, matches } = searchMatches(options);
      rememberSearchValue(options.query);
      if (!matches.length) return { status: 'No matches.' };
      let next: SearchMatch | undefined;
      const index = current ? matches.findIndex(match => match.sheetId === current.sheetId &&
        match.row === current.row && match.column === current.column) : -1;
      if (index >= 0) next = matches[(index + 1) % matches.length];
      else {
        const anchor = selection.anchor;
        next = matches.find(match => match.sheetId === sheet.id && (options.order === 'columns' ?
          match.column > anchor.column || match.column === anchor.column && match.row > anchor.row :
          match.row > anchor.row || match.row === anchor.row && match.column > anchor.column)) ?? matches[0];
      }
      if (next) showSearchMatch(next);
      return { status: matches.length + ' match(es). ' + (next ? matchLabel(basis.document, next, options.within) : ''),
        ...(next && { match: next }) };
    } catch (error) { return { status: errorText(error) }; }
  }

  function runReplace(options: SearchOptions, replacement: string, target: 'all' | 'one',
    selected: SearchMatch | undefined, current: SearchMatch | undefined, listShown: boolean): SearchOutcome {
    try {
      const { basis, matches } = searchMatches(options);
      rememberSearchValue(options.query);
      rememberSearchValue(replacement, true);
      const targets = target === 'all' ? matches : listShown && selected ? [selected] :
        listShown && current ? [current] :
        matches.filter(match => match.sheetId === sheet.id && match.row === selection.anchor.row &&
          match.column === selection.anchor.column);
      if (!targets.length) return { status: matches.length === 0 ? 'No matches.' : 'Find a matching cell first.' };
      requireDocument(session.isCurrent(basis), 'Workbook changed. Find again.');
      const outcome = session.execute(replaceMatches(basis, targets, options, replacement));
      if (outcome.changed) {
        editing.selectionChanged();
        editing.clearCut();
        workbookChanged(true);
      }
      let next: SearchMatch | undefined;
      if (target === 'one') {
        const index = matches.findIndex(match => match.sheetId === targets[0]!.sheetId &&
          match.row === targets[0]!.row && match.column === targets[0]!.column);
        // Replacing the last match does not wrap, matching the desktop Search dialog.
        if (index >= 0 && index + 1 < matches.length) {
          next = matches[index + 1];
          if (next) showSearchMatch(next);
        }
      }
      const refreshed = session.capture();
      const remaining = findMatches(refreshed.document, searchScope(refreshed, options), options);
      return { status: 'Replaced ' + targets.length + ' cell(s).',
        ...(listShown && { rows: searchResultRows(refreshed, activeFile.name, remaining, options) }),
        ...(next && { match: next }) };
    } catch (error) { return { status: errorText(error) }; }
  }

  function applyZoom(zoom: number | 'fit') {
    setZoomDialog(false);
    if (zoom === 'fit') {
      const fitted = worksheet.current?.zoomToSelection();
      if (fitted !== undefined) onView({ zoom: fitted });
    } else onView({ zoom });
    scheduleFocusGrid();
  }

  function runFreeze(mode: 'panes' | 'topRow' | 'firstColumn' | 'none') {
    if (!editing.commit()) return;
    const sheetId = sheet.id;
    try {
      const panes = mode === 'panes' ? freezeFromCaret(selection.anchor) :
        mode === 'topRow' ? { rows: 1, columns: 0 } :
        mode === 'firstColumn' ? { rows: 0, columns: 1 } : { rows: 0, columns: 0 };
      if (sheet.frozenPanes.rows === panes.rows && sheet.frozenPanes.columns === panes.columns) {
        editing.report('Pane boundaries are unchanged.');
        scheduleFocusGrid();
        return;
      }
      const basis = session.capture();
      applyStructure(basis, setFreeze(basis, sheetId, panes));
      editing.report(panes.rows === 0 && panes.columns === 0 ? 'Unfroze panes.' :
        mode === 'topRow' ? 'Froze the top row.' :
        mode === 'firstColumn' ? 'Froze the first column.' : 'Froze panes.');
    } catch (error) { editing.reject(error); }
    scheduleFocusGrid();
  }

  const tableFilter = !!sheet.filter && tables.some(table => ownsTableFilter(sheet.filter, table));
  const filterActive = tableFilter ? !!sheet.filter && !!activeTable && ownsTableFilter(sheet.filter, activeTable) : !!sheet.filter;
  const filterClearable = !!sheet.filter?.criteria.length;
  const filterReapplyable = !!sheet.filter;
  const filterCommands = useMemo(() => ({
    active: filterActive, clearable: filterClearable, reapplyable: filterReapplyable,
  }), [filterActive, filterClearable, filterReapplyable]);

  function currentAuthoredBasis(basis: WorkbookSnapshot) {
    requireDocument(session.isCurrentAuthored(basis), 'The workbook changed. Open the command again.');
    return session.capture();
  }

  function applyStyleCommand(command: WorkbookCommand) {
    const outcome = session.execute(command);
    editing.clearStatus();
    if (outcome.changed) {
      editing.selectionChanged();
      editing.clearCut();
      workbookChanged(true);
    }
  }

  function requestMerge(captured: WorkbookSnapshot, range: EditRange, mode: MergeMode,
    formatting?: { patch: AppearancePatch; code: string | undefined; borders: BorderDraft; alignment: AlignmentPatch }) {
    const basis = currentAuthoredBasis(captured);
    const proposal = proposeMerge(basis, range, mode, makeId);
    function apply() {
      const current = currentAuthoredBasis(captured);
      const { command, range: expanded } = current === basis ? proposal : proposeMerge(current, range, mode, makeId);
      if (formatting) {
        const formatted = formatStyles({ ...current, document: command.document }, [expanded],
          formatting.patch, formatting.code, formatting.borders, formatting.alignment);
        applyStructure(current, formatted.kind === 'set-cells'
          ? { ...command, label: 'Format Cells', edits: formatted.edits }
          : { ...command, label: 'Format Cells', document: formatted.document, ...(formatted.edits && { edits: formatted.edits }) });
        setFormatDraft(undefined);
      } else applyStructure(current, command);
      setMergeConfirmation(undefined);
      setSelections(values => new Map(values).set(range.sheetId, { ...singleSelection({ row: expanded.row, column: expanded.column }),
        end: { row: expanded.row + expanded.rows - 1, column: expanded.column + expanded.columns - 1 } }));
    }
    if (proposal.discards) setMergeConfirmation({ confirm: apply });
    else apply();
  }

  function runMerge(mode: MergeMode) {
    if (!editing.commit()) return;
    try {
      const selected = ranges();
      requireDocument(selected.length === 1, 'Select a single range before merging cells.');
      requestMerge(session.capture(), selected[0]!, mode);
    } catch (error) { editing.reject(error); }
  }

  function runEditorAlignment(action: AlignmentAction) {
    if (!editing.draft) { runAlignment(action); return; }
    try {
      const basis = session.capture();
      const target = editing.draft.target;
      const targetSheet = basis.document.sheets.find(item => item.id === target.sheetId);
      const style = targetSheet ? resolvedCellStyle(targetSheet, target) : undefined;
      const range: EditRange = { row: target.row, column: target.column, rows: 1, columns: 1, sheetId: target.sheetId };
      applyStyleCommand(changeAlignment(basis, [range], action, style));
      editing.refreshOriginal();
      editing.restoreEditor();
    } catch (error) { editing.reject(error); }
  }

  function runAlignment(action: AlignmentAction) {
    if (editing.draft && selectedDrawingIds.length === 0 && (action.kind === 'horizontal' || action.kind === 'vertical')) {
      runEditorAlignment(action);
      return;
    }
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      if (action.kind === 'horizontal' || action.kind === 'vertical') {
        const selectedSet = new Set(selectedDrawingIds);
        const shapeIds = (basis.document.drawings ?? [])
          .filter((item): item is ShapeObject =>
            item.kind === 'shape' &&
            item.placement.sheetId === sheet.id &&
            selectedSet.has(item.id) &&
            item.hidden !== true)
          .map(item => item.id);
        if (shapeIds.length > 0) {
          const patch = action.kind === 'horizontal'
            ? { align: action.value as 'left' | 'center' | 'right' }
            : { verticalAlign: (action.value === 'center' ? 'middle' : action.value) as 'top' | 'middle' | 'bottom' };
          applyStructure(basis, updateShapesTextStyle(basis, shapeIds, patch), undefined, true);
          return;
        }
      }
      const targetSheet = basis.document.sheets.find(item => item.id === activeTarget.sheetId);
      const style = targetSheet ? resolvedCellStyle(targetSheet, activeTarget) : findReferencedCell(basis.document, activeTarget)?.style;
      applyStyleCommand(changeAlignment(basis, ranges(), action, style));
      scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function runNumberFormat(change: NumberFormatChange) {
    if (!editing.commit()) return;
    setBorderTool(undefined);
    setBrush(undefined);
    try { applyStyleCommand(applyNumberFormat(session.capture(), ranges(), change)); }
    catch (error) { editing.reject(error); }
    scheduleFocusGrid();
  }

  function runAppearance(patch: AppearancePatch, focus = true) {
    if (editing.applyFontAppearance(patch)) {
      editing.restoreEditor();
      return;
    }
    if (!editing.commit()) return;
    if (Object.keys(patch).length) {
      const hasShapeFontPatch =
        'fontFamily' in patch ||
        'fontSize' in patch ||
        'bold' in patch ||
        'italic' in patch ||
        'underline' in patch ||
        'textRgb' in patch;
      if (hasShapeFontPatch && selectedDrawingIds.length > 0) {
        const basis = session.capture();
        const selectedSet = new Set(selectedDrawingIds);
        const shapeIds = (basis.document.drawings ?? [])
          .filter((item): item is ShapeObject =>
            item.kind === 'shape' &&
            item.placement.sheetId === sheet.id &&
            selectedSet.has(item.id) &&
            item.hidden !== true)
          .map(item => item.id);
        if (shapeIds.length > 0) {
          const textPatch: DrawingTextStylePatch = {
            ...('fontFamily' in patch && { fontFamily: patch.fontFamily }),
            ...('fontSize' in patch && { fontSize: patch.fontSize }),
            ...('bold' in patch && { bold: patch.bold ? true : undefined }),
            ...('italic' in patch && { italic: patch.italic ? true : undefined }),
            ...('underline' in patch && { underline: patch.underline ? true : undefined }),
            ...('textRgb' in patch && { colorRgb: patch.textRgb ?? 'FFFFFF' }),
          };
          if (
            shapeTextSelection &&
            shapeTextSelection.start < shapeTextSelection.end &&
            selectedSet.has(shapeTextSelection.drawingId)
          ) {
            const targetShape = (basis.document.drawings ?? []).find(
              (item): item is ShapeObject => item.kind === 'shape' && item.id === shapeTextSelection.drawingId,
            );
            if (targetShape) {
              const nextRuns = applyStyleToTextRange(
                shapeTextSelection.text,
                targetShape.textRuns,
                shapeTextSelection.start,
                shapeTextSelection.end,
                textPatch,
              );
              applyStructure(
                basis,
                updateShapeStyle(basis, targetShape.id, { text: shapeTextSelection.text, textRuns: nextRuns }),
                undefined,
                true,
              );
              return;
            }
          }
          applyStructure(basis, updateShapesTextStyle(basis, shapeIds, textPatch), undefined, true);
          return;
        }
      }
      setBrush(undefined);
      setBorderTool(undefined);
      try { applyStyleCommand(formatStyles(session.capture(), ranges(), patch)); }
      catch (error) { editing.reject(error); }
    }
    if (focus) scheduleFocusGrid();
  }

  function runStepFontSize(direction: 1 | -1) {
    if (editing.stepRunFontSize(direction)) {
      editing.restoreEditor();
      return;
    }
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      if (selectedDrawingIds.length > 0) {
        const selectedSet = new Set(selectedDrawingIds);
        const shapeIds = (basis.document.drawings ?? [])
          .filter((item): item is ShapeObject =>
            item.kind === 'shape' &&
            item.placement.sheetId === sheet.id &&
            selectedSet.has(item.id) &&
            item.hidden !== true)
          .map(item => item.id);
        if (shapeIds.length > 0) {
          if (
            shapeTextSelection &&
            shapeTextSelection.start < shapeTextSelection.end &&
            selectedSet.has(shapeTextSelection.drawingId)
          ) {
            const targetShape = (basis.document.drawings ?? []).find(
              (item): item is ShapeObject => item.kind === 'shape' && item.id === shapeTextSelection.drawingId,
            );
            if (targetShape) {
              const baseSize = targetShape.textStyle?.fontSize ?? 11;
              const nextRuns = stepFontSizeInTextRange(
                shapeTextSelection.text,
                targetShape.textRuns,
                baseSize,
                shapeTextSelection.start,
                shapeTextSelection.end,
                direction,
              );
              applyStructure(
                basis,
                updateShapeStyle(basis, targetShape.id, { text: shapeTextSelection.text, textRuns: nextRuns }),
                undefined,
                true,
              );
              return;
            }
          }
          applyStructure(basis, stepShapesFontSize(basis, shapeIds, direction), undefined, true);
          return;
        }
      }
      const nextSize = stepFontSizeValue(activeStyle?.fontSize ?? snapshot.document.defaultFontSize ?? defaultWorkbookFontSize, direction);
      applyStyleCommand(formatStyles(basis, ranges(), { fontSize: nextSize }));
      scheduleFocusGrid();
    } catch (error) { editing.reject(error); }
  }

  function armPainter(locked: boolean) {
    if (!editing.commit()) return;
    setBorderTool(undefined);
    try {
      if (painter && (!locked || painter.locked)) setBrush(undefined);
      else {
        const selected = ranges();
        requireDocument(selected.length === 1, 'Format Painter needs a contiguous source range.');
        setBrush({ ...(painter ?? captureFormatBrush(session.capture(), selected[0]!)), locked });
      }
      editing.clearStatus();
    } catch (error) { editing.reject(error); }
    scheduleFocusGrid();
  }

  function paint(area: Area) {
    if (!painter || !editing.commit()) return;
    try {
      const target = { sheetId: sheet.id, row: area.top, column: area.left, rows: area.bottom - area.top + 1,
        columns: area.right - area.left + 1 };
      if (target.rows === 1 && target.columns === 1) {
        requireDocument(target.row + painter.rows - 1 <= worksheetViewport.rows &&
          target.column + painter.columns - 1 <= worksheetViewport.columns, 'Format Painter destination is outside the worksheet view.');
      }
      applyStyleCommand(paintStyles(session.capture(), target, painter));
      if (!painter.locked) setBrush(undefined);
    } catch (error) { editing.reject(error); }
  }

  function runBorder(action: BorderAction) {
    if (!editing.commit()) return;
    try {
      const basis = session.capture();
      if (Object.hasOwn(borderModes, action)) {
        setBrush(undefined);
        setBorderTool({ mode: action as BorderMode, sheetId: sheet.id, sessionId: basis.sessionId });
        editing.clearStatus();
      } else {
        setBorderTool(undefined);
        const selected = ranges();
        requireDocument(selected.length === 1, 'Select one contiguous range for borders.');
        applyStyleCommand(applyBorderPreset(basis, selected[0]!, action as BorderPreset, borderPen(lineStyle, lineColor), lineColor));
      }
      rememberBorder(action);
    } catch (error) { editing.reject(error); }
    scheduleFocusGrid();
  }

  function beginBorderStroke() {
    if (!borderTool || !editing.commit()) return;
    const basis = session.capture();
    const pen = borderTool.mode === 'erase' ? null : borderPen(lineStyle, lineColor);
    return (gesture: DrawGesture) => {
      try {
        const current = currentAuthoredBasis(basis);
        applyStyleCommand('area' in gesture ? applyBorderPreset(current, { sheetId: sheet.id, ...gesture.area },
          borderTool.mode === 'grid' ? 'all' : 'outside', pen) : applyBorderStroke(current, sheet.id, gesture.segments, pen));
      } catch (error) { editing.reject(error); }
    };
  }

  function targetHeader(axis: Axis, index: number): StructureTarget {
    const area = primaryArea(selection);
    const first = axis === 'row' ? area.top : area.left;
    const last = axis === 'row' ? area.bottom : area.right;
    const selectedTrack = selection.kind === (axis === 'row' ? 'rows' : 'columns') && index >= first && index <= last;
    return { id: sheet.id, ranges: selectedTrack ? ranges() : [{
      sheetId: sheet.id, row: axis === 'row' ? index : 1, column: axis === 'column' ? index : 1, rows: 1, columns: 1,
    }], header: index };
  }

  function indexesFor(target: StructureTarget, axis: Axis): number[] {
    const indexes = new Set<number>();
    const count = axis === 'row' ? 'rows' : 'columns';
    for (const range of target.ranges) {
      for (let i = range[axis]; i < range[axis] + range[count]; i++) indexes.add(i);
    }
    return [...indexes];
  }

  function performStructure(action: StructureAction, target: StructureTarget, captured: WorkbookSnapshot, input?: StructureInput) {
    const basis = currentAuthoredBasis(captured);
    if (action === 'default-width') {
      applyStructure(basis, setDefaultColumnWidth(basis, target.id, input!.size));
      return;
    }
    if (action.endsWith('-sheet')) {
      if (action === 'unhide-sheet') {
        const ids = input?.selectedIds?.length ? input.selectedIds : (input?.before ? [input.before] : []);
        const next = unhideSheets(basis, ids);
        applyStructure(basis, next.command, next.active);
        return;
      }
      const change = action === 'insert-sheet' ? { kind: 'add', after: false, ...(preferences.defaultSheetView ? { viewMode: preferences.defaultSheetView } : {}) } as const :
        action === 'delete-sheet' ? { kind: 'delete' } as const :
        action === 'hide-sheet' ? { kind: 'hide' } as const :
        { kind: 'place', before: input!.before, copy: input!.copy } as const;
      const next = changeSheet(basis, target.id, change, makeId);
      applyStructure(basis, next.command, next.active);
      return;
    }
    const axis: Axis = input && action.endsWith('-cells') ? input.axis : action.endsWith('-row') ? 'row' : 'column';
    const count = axis === 'row' ? 'rows' : 'columns';
    if (action.startsWith('insert-') || action.startsWith('delete-')) {
      requireDocument(target.ranges.length === 1, 'Select one contiguous area for insertion or deletion.');
      const range = target.ranges[0]!;
      const other = axis === 'row' ? 'column' : 'row';
      const otherCount = axis === 'row' ? 'columns' : 'rows';
      applyStructure(basis, editAxis(basis, target.id, {
        axis, start: range[axis], count: range[count], delete: action.startsWith('delete-'),
        ...(action.endsWith('-cells') && !input?.entire && { lane: [range[other], range[other] + range[otherCount] - 1] }),
      }));
      return;
    }
    const source = basis.document.sheets.find(item => item.id === target.id)!;
    const span = target.ranges.reduce((sum, range) => sum + range[count], 0);
    requireDocument(span <= documentLimits.cells, 'Selection is too large.');
    const indexes = indexesFor(target, axis);
    if (action.startsWith('show-') && target.header !== undefined) {
      const hidden = new Set(source[count].filter(dimension => dimension.hidden).map(dimension => dimension.index));
      for (let index = Math.min(...indexes) - 1; hidden.has(index); index--) indexes.push(index);
      for (let index = Math.max(...indexes) + 1; hidden.has(index); index++) indexes.push(index);
    }
    const patches = action.startsWith('fit-') ? fitDimensions(source, axis, indexes, view.showFormulas, separator,
      snapshot.document.defaultFontFamily !== undefined || snapshot.document.defaultFontSize !== undefined
        ? { fontFamily: snapshot.document.defaultFontFamily, fontSize: snapshot.document.defaultFontSize }
        : undefined) : indexes.map(index => ({
      index, ...(action.startsWith('size-') ? { size: input!.size } : { hidden: action.startsWith('hide-') }),
    }));
    applyStructure(basis, changeDimensions(basis, target.id, axis, patches));
  }

  function openStructure(action: StructureAction, target: StructureTarget = { id: sheet.id, ranges: ranges() }, tab: FormatTab = 'Number') {
    setMenu(undefined);
    if (!python.barrier()) return;
    if (action === 'format-cells' && editing.canFormatRuns()) {
      editing.suspendBlur(true);
      const presented = editing.richPresentation();
      const basis = session.capture();
      setBrush(undefined);
      setBorderTool(undefined);
      const first = target.ranges[0]!;
      const inside = target.ranges.some(range => activeTarget.sheetId === range.sheetId &&
        activeTarget.row >= range.row && activeTarget.row < range.row + range.rows &&
        activeTarget.column >= range.column && activeTarget.column < range.column + range.columns);
      setFormatDraft({
        basis, tab, ranges: target.ranges, richEdit: true, ...(presented && { styleOverride: presented.style }),
        cell: inside ? activeTarget : { sheetId: first.sheetId, row: first.row, column: first.column },
      });
      return;
    }
    if (!editing.commit()) return;
    editing.selectionChanged();
    const basis = session.capture();
    if (action === 'format-cells') {
      if (!hasSheetPermission(sheet, 'formatCells')) {
        editing.reject(new ProtectionError(PROTECTED_SHEET_MESSAGE));
        return;
      }
      setBrush(undefined);
      setBorderTool(undefined);
      if (tab === 'Border' && target.ranges.length !== 1) {
        editing.reject(new Error('Select one contiguous range for borders.'));
        scheduleFocusGrid();
        return;
      }
      const first = target.ranges[0]!;
      const inside = target.ranges.some(range => activeTarget.sheetId === range.sheetId &&
        activeTarget.row >= range.row && activeTarget.row < range.row + range.rows &&
        activeTarget.column >= range.column && activeTarget.column < range.column + range.columns);
      setFormatDraft({ basis, tab, ranges: target.ranges, cell: inside ? activeTarget :
        { sheetId: first.sheetId, row: first.row, column: first.column } });
    } else if (action === 'rename-sheet') {
      renaming.current = true;
      setRename({ id: target.id, basis });
    } else if (dialogActions.has(action)) {
      setStructure({ action: action as DialogAction, target, basis });
    } else {
      try { performStructure(action, target, basis); } catch (error) { editing.reject(error); }
    }
  }

  function finishRename(value?: string) {
    if (!rename || !renaming.current) return;
    renaming.current = false;
    setRename(undefined);
    if (value === undefined) { scheduleFocusGrid(); return; }
    try {
      const basis = currentAuthoredBasis(rename.basis);
      const next = changeSheet(basis, rename.id, { kind: 'rename', name: value }, makeId);
      applyStructure(basis, next.command, next.active);
    } catch (error) { editing.reject(error); scheduleFocusGrid(); }
  }

  function openGridMenu(x: number, y: number, axis?: Axis, index?: number, point?: Coordinate) {
    if (!editing.commit()) return;
    if (!axis) {
      const clickCoord = point ?? selection.anchor;
      const hitPivot = findPivotAt(snapshot.document, { sheetId: sheet.id, row: clickCoord.row, column: clickCoord.column });
      if (hitPivot) {
        if (point && !selectionAreas(selection).some(area => includes(area, point))) {
          setSelection(singleSelection(clickCoord));
        }
        setMenu(undefined);
        setPivotContextMenu({ x, y, pivotId: hitPivot.id, coord: clickCoord });
        return;
      }
    }
    setPivotContextMenu(undefined);
    const cell = point && (mergeAt(sheet, point.row, point.column) ?? { ...point, rows: 1, columns: 1 });
    const target = axis && index !== undefined ? targetHeader(axis, index) : { id: sheet.id, ranges:
      point && cell && !selectionAreas(selection).some(area => includes(area, point))
        ? [{ sheetId: sheet.id, ...cell }] : ranges() };
    setMenu({ x, y, target, actions: axis ? [
      `insert-${axis}`, `delete-${axis}`, `size-${axis}`, `fit-${axis}`, `hide-${axis}`, `show-${axis}`,
    ] : ['insert-cells', 'delete-cells', 'format-cells'] });
  }

  function run(action: EditAction, event?: DataTransfer, targetRanges?: readonly EditRange[]) {
    if (!python.barrier()) return;
    setBrush(undefined);
    void editing.run(action, targetRanges ?? ranges(), event).then(target => { if (target) worksheet.current?.goTo(target); });
  }

  function openPasteSpecialDialog(targetRanges: readonly EditRange[] = ranges()) {
    if (!python.barrier() || !editing.canPaste || !editing.commit()) return;
    setBrush(undefined);
    setBorderTool(undefined);
    setPasteSpecialError('');
    setPasteSpecialDialog({ ranges: targetRanges });
  }

  async function submitPasteSpecial(options: PasteSpecialOptions) {
    if (!pasteSpecialDialog) return;
    const result = await editing.pasteSpecial(options, pasteSpecialDialog.ranges);
    if (result.ok) {
      setPasteSpecialDialog(undefined);
      setPasteSpecialError('');
      scheduleFocusGrid();
    } else {
      setPasteSpecialError(result.error);
    }
  }

  function moveHistory(undo: boolean) {
    if (!python.barrier()) return;
    editing.moveHistory(undo);
  }

  function requestPythonRun() {
    if (!python.barrier()) return;
    const context = python.context;
    const target = context && pythonAnchorAt(session.capture(), context.sheetId, context);
    if (!target) return;
    setFigureStatus(undefined);
    if (trustedPythonSession.current === target.sessionId) {
      void pythonExecution.run(target, calculation.stale);
    } else setPythonTrustPrompt({ target });
  }

  function requestFigurePlacement() {
    if (!python.barrier() || !editing.commit()) return;
    const context = python.context;
    const target = context && pythonAnchorAt(session.capture(), context.sheetId, context);
    const cell = target && session.active.sheets.find(item => item.id === target.sheetId)?.cells.find(item => item.id === target.cellId);
    const block = cell?.content.kind === 'python' ? cell.content.block : undefined;
    if (!block?.lastFigure) {
      setFileStatus('Run a Python Figure before placing it on the worksheet.');
      return;
    }
    setPendingFigureOwner(current => current === block.id ? undefined : block.id);
    worksheet.current?.focus();
    setFileStatus(pendingFigureOwner === block.id
      ? 'Figure placement cancelled.' : 'Move the pointer over the worksheet, then click or drag to place the Figure. Press Escape to cancel.');
  }

  async function saveFigureImage() {
    const figure = pythonBlock?.lastFigure;
    if (!figure) return;
    try {
      const binary = atob(figure.pngBase64);
      const bytes = new Uint8Array(binary.length);
      for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index);
      const url = URL.createObjectURL(new Blob([bytes], { type: 'image/png' }));
      const link = document.createElement('a');
      link.href = url;
      link.download = 'Python Figure.png';
      link.click();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
      setFileStatus('Saved the last successful Python Figure image.');
    } catch (error) { setFileStatus(error instanceof Error ? error.message : 'The Figure image could not be saved.'); }
  }

  async function saveFigurePlacement(ownerId: string, requested: FigurePlacement, original?: FigurePlacement) {
    if (!python.barrier() || !editing.commit()) return;
    const basis = session.capture();
    let source: PythonFigure | null | undefined;
    let placements: readonly FigurePlacement[] = [];
    let sourceTarget: PythonAnchorTarget | undefined;
    for (const sourceSheet of basis.document.sheets) for (const cell of sourceSheet.cells) {
      if (cell.content.kind === 'python' && cell.content.block?.id === ownerId) {
        source = cell.content.block.lastFigure;
        placements = cell.content.block.placements ?? [];
        sourceTarget = pythonAnchorAt(basis, sourceSheet.id, { row: cell.row, column: cell.column });
      }
    }
    if (!source) { setFileStatus('The Python Figure source is no longer available.'); return; }
    const prior = original && placements.find(item => item.id === original.id);
    if (original && (!prior || ['sheetId', 'row', 'column', 'rows', 'columns', 'offsetX', 'offsetY', 'width', 'height']
      .some(key => prior?.[key as keyof FigurePlacement] !== original[key as keyof FigurePlacement]))) {
      const message = 'The Figure placement changed while Python was running. The requested resize was not applied.';
      setFigureStatus({ ownerId, message });
      setFileStatus(message);
      return;
    }
    let placement = requested;
    const targetSheet = basis.document.sheets.find(item => item.id === requested.sheetId);
    if (!targetSheet) { setFileStatus('The destination worksheet no longer exists.'); return; }
    try {
      const newCanvas = figureCanvasForPlacement(requested, targetSheet, window.devicePixelRatio || 1);
      let placedFromCachedImage = false;
      let cacheReusable = false;
      if (prior?.renderedFigure && prior.renderedSourceId) {
        const oldCanvas = figureCanvasForPlacement(prior, targetSheet, window.devicePixelRatio || 1);
        cacheReusable = oldCanvas.width === newCanvas.width && oldCanvas.height === newCanvas.height && oldCanvas.dpi === newCanvas.dpi;
      }
      if (cacheReusable && prior?.renderedFigure && prior.renderedSourceId) {
        placement = { ...requested, renderedFigure: prior.renderedFigure, renderedSourceId: prior.renderedSourceId };
      } else {
        setFigureStatus({ ownerId, message: 'Redrawing the Figure at its placement size…' });
        const redraw = await pythonExecution.redrawFigure(source, newCanvas.width, newCanvas.height, newCanvas.dpi);
        if (!redraw.figure) {
          if (original) {
            if (pythonExecutionState?.running) {
              setFigureStatus({ ownerId, message: 'Wait for the current Python run to finish before resizing this Figure.' });
              setFileStatus('Figure resize paused until the current Python run finishes. The existing placement is unchanged.');
              return;
            }
            if (!sourceTarget) {
              setFigureStatus({ ownerId, message: 'The Python source for this Figure is no longer available.' });
              setFileStatus('The Figure could not be recalculated because its Python source is unavailable.');
              return;
            }
            setPendingFigureResize({ ownerId, requested, original, target: sourceTarget,
              baseRevision: basis.revision, runningObserved: false });
            setFigureStatus({ ownerId, message: 'Recalculating the Figure at its new size.' });
            setFileStatus('Recalculating the resized Figure from its Python source.');
            // The resize gesture is the explicit request to rebuild this Figure; ordinary Run remains consent-gated.
            void pythonExecution.run(sourceTarget, calculation.stale);
            return;
          }
          // Placement and geometry edits remain available after worker loss by retaining the last PNG.
          placedFromCachedImage = true;
          placement = { ...requested, renderedFigure: prior?.renderedFigure ?? source,
            renderedSourceId: prior?.renderedSourceId ?? await figureCacheKey(source) };
        } else {
          placement = { ...requested, renderedFigure: redraw.figure, renderedSourceId: await figureCacheKey(source) };
        }
      }
      const document = putFigurePlacement(basis.document, ownerId, placement);
      const isMove = !!prior;
      if (!session.tryExecute(basis, { kind: 'structure', document, label: isMove ? 'Move or resize Figure' : 'Place Figure' })) {
        const message = 'The workbook changed during Figure redraw. The previous placement remains.';
        setFigureStatus({ ownerId, message });
        setFileStatus(message);
        return;
      }
      setSnapshot(session.capture());
      workbookChanged(true);
      setFigureStatus(placedFromCachedImage ? { ownerId,
        message: 'Retained the cached Figure image. Rebuild Figure to redraw it at this size.' } : undefined);
      setPendingFigureOwner(undefined);
      setFileStatus(placedFromCachedImage
        ? isMove ? 'Figure placement geometry updated with its cached image. Rebuild Figure to redraw at this size.'
          : 'Figure placed from its cached image. Rebuild Figure to redraw at another size.'
        : isMove ? 'Figure placement updated.'
        : 'Figure placed on the worksheet.');
    } catch (error) {
      const message = error instanceof Error ? error.message : 'Figure placement failed.';
      setFigureStatus({ ownerId, message });
      setFileStatus(message);
    }
  }

  useEffect(() => {
    const pending = pendingFigureResize;
    const execution = pythonExecutionState;
    if (!pending || !execution || execution.key !== pending.target.sheetId + ':' + pending.target.cellId) return;
    if (execution.running) {
      if (!pending.runningObserved) setPendingFigureResize({ ...pending, runningObserved: true });
      return;
    }
    if (!pending.runningObserved) return;
    if (execution.message === 'Python run completed.') {
      const current = session.capture();
      if (current.sessionId === pending.target.sessionId && current.revision <= pending.baseRevision) return;
      setPendingFigureResize(undefined);
      const hasFigure = current.sessionId === pending.target.sessionId && current.document.sheets.some(sourceSheet =>
        sourceSheet.cells.some(cell => cell.content.kind === 'python' && cell.content.block?.id === pending.ownerId &&
          cell.content.block.lastFigure));
      if (hasFigure) {
        void saveFigurePlacement(pending.ownerId, pending.requested, pending.original);
        return;
      }
      const message = 'Python completed without a Figure; the previous placement remains unchanged.';
      setFigureStatus({ ownerId: pending.ownerId, message });
      setFileStatus(message);
      return;
    }
    setPendingFigureResize(undefined);
    const detail = execution.error ?? execution.message;
    const message = 'Python could not recalculate the resized Figure; the previous placement remains unchanged.' +
      (detail ? ' ' + detail : '');
    setFigureStatus({ ownerId: pending.ownerId, message });
    setFileStatus(message);
  }, [pendingFigureResize, pythonExecutionState, session, snapshot.revision]);

  function deleteFigurePlacement(placementId: string) {
    if (!python.barrier() || !editing.commit()) return;
    const basis = session.capture();
    try {
      const document = removeFigurePlacement(basis.document, placementId);
      if (!session.tryExecute(basis, { kind: 'structure', document, label: 'Delete Figure placement' })) {
        setFileStatus('The workbook changed before the Figure placement could be deleted.');
        return;
      }
      setSnapshot(session.capture());
      workbookChanged(true);
      setFileStatus('Figure placement deleted.');
    } catch (error) { setFileStatus(error instanceof Error ? error.message : 'Figure placement could not be deleted.'); }
  }

  function rebuildFigure() {
    setFigureStatus(undefined);
    requestPythonRun();
  }

  function requestPythonRunAll() {
    if (!python.barrier()) return;
    const first = session.capture().document.sheets.flatMap(current => current.cells.map(cell => ({ current, cell })))
      .find(item => item.cell.content.kind === 'python');
    const target = first && pythonAnchorAt(session.capture(), first.current.id,
      { row: first.cell.row, column: first.cell.column });
    if (!target) return;
    if (trustedPythonSession.current === target.sessionId) pythonExecution.runAll();
    else setPythonTrustPrompt({ target, all: true });
  }

  function confirmPythonRun(trustSession: boolean) {
    const prompt = pythonTrustPrompt;
    const target = prompt?.target;
    setPythonTrustPrompt(undefined);
    if (!target || target.sessionId !== session.sessionId) return;
    if (trustSession) trustedPythonSession.current = target.sessionId;
    if (prompt?.all) pythonExecution.runAll();
    else void pythonExecution.run(target, calculation.stale);
  }

  async function copyPythonResult() {
    if (!pythonBlock?.hasResult) return;
    const text = pythonResultText(pythonBlock);
    if (text === undefined) return;
    try {
      await navigator.clipboard.writeText(text);
      setFileStatus('Python result copied to the clipboard.');
    } catch {
      const fallback = document.createElement('textarea');
      fallback.value = text;
      fallback.setAttribute('aria-hidden', 'true');
      fallback.style.position = 'fixed';
      fallback.style.opacity = '0';
      document.body.append(fallback);
      fallback.select();
      const copied = document.execCommand('copy');
      fallback.remove();
      setFileStatus(copied ? 'Python result copied to the clipboard.' : 'Clipboard access is unavailable in this browser context.');
    }
  }

  function insertPythonValues() {
    if (!python.barrier()) return;
    const context = python.context;
    const current = context && pythonAnchorAt(session.capture(), context.sheetId, context);
    const cell = current && session.active.sheets.find(item => item.id === current.sheetId)?.cells.find(item => item.id === current.cellId);
    const block = cell?.content.kind === 'python' ? cell.content.block : undefined;
    if (!current || !block?.hasResult) return;
    try {
      const command = pythonInsertCommand(session.active, { sheetId: current.sheetId, row: current.row, column: current.column }, block, makeId);
      if (!python.leave()) return;
      session.execute(command);
      setSnapshot(session.capture());
      workbookChanged(true);
      setPythonOpen(false);
      setPythonPick(undefined);
    } catch (error) { setFileStatus(error instanceof Error ? error.message : 'Python values could not be inserted.'); }
  }

  function hidePython() {
    if (!python.leave()) return;
    setPythonHiddenFor(pythonTargetKey);
    setPythonOpen(false);
    setPythonPick(undefined);
    scheduleFocusGrid();
  }

  function togglePython() {
    if (pythonOpen) hidePython();
    else {
      setPythonHiddenFor(undefined);
      setPythonOpen(true);
    }
  }

  function beginPythonResize(event: ReactPointerEvent<HTMLDivElement>) {
    if (event.button !== 0) return;
    event.preventDefault();
    event.currentTarget.setPointerCapture(event.pointerId);
    pythonResize.current = { id: event.pointerId, startX: event.clientX, startWidth: pythonWidth };
  }

  function movePythonResize(event: ReactPointerEvent<HTMLDivElement>) {
    const active = pythonResize.current;
    if (!active || active.id !== event.pointerId) return;
    setPythonWidth(clamp(active.startWidth - (event.clientX - active.startX), 280, 720));
  }

  function endPythonResize(event: ReactPointerEvent<HTMLDivElement>) {
    if (pythonResize.current?.id === event.pointerId) pythonResize.current = undefined;
  }

  function resizePythonKeys(event: KeyboardEvent<HTMLDivElement>) {
    const step = event.shiftKey ? 48 : 16;
    if (event.key === 'ArrowLeft') setPythonWidth(width => clamp(width + step, 280, 720));
    else if (event.key === 'ArrowRight') setPythonWidth(width => clamp(width - step, 280, 720));
    else if (event.key === 'Home') setPythonWidth(280);
    else if (event.key === 'End') setPythonWidth(720);
    else return;
    event.preventDefault();
  }

  function beginPivotResize(event: ReactPointerEvent<HTMLDivElement>) {
    if (event.button !== 0) return;
    event.preventDefault();
    event.currentTarget.setPointerCapture(event.pointerId);
    pivotResize.current = { id: event.pointerId, startX: event.clientX, startWidth: pivotPaneWidth };
  }

  function movePivotResize(event: ReactPointerEvent<HTMLDivElement>) {
    const active = pivotResize.current;
    if (!active || active.id !== event.pointerId) return;
    setPivotPaneWidth(clamp(active.startWidth - (event.clientX - active.startX), 240, 560));
  }

  function endPivotResize(event: ReactPointerEvent<HTMLDivElement>) {
    if (pivotResize.current?.id === event.pointerId) pivotResize.current = undefined;
  }

  function resizePivotKeys(event: KeyboardEvent<HTMLDivElement>) {
    const step = event.shiftKey ? 48 : 16;
    if (event.key === 'ArrowLeft') setPivotPaneWidth(width => clamp(width + step, 240, 560));
    else if (event.key === 'ArrowRight') setPivotPaneWidth(width => clamp(width - step, 240, 560));
    else if (event.key === 'Home') setPivotPaneWidth(240);
    else if (event.key === 'End') setPivotPaneWidth(560);
    else return;
    event.preventDefault();
  }

  function beginFormatChartResize(event: ReactPointerEvent<HTMLDivElement>) {
    if (event.button !== 0) return;
    event.preventDefault();
    event.currentTarget.setPointerCapture(event.pointerId);
    formatChartResize.current = { id: event.pointerId, startX: event.clientX, startWidth: formatChartPaneWidth };
  }

  function moveFormatChartResize(event: ReactPointerEvent<HTMLDivElement>) {
    const active = formatChartResize.current;
    if (!active || active.id !== event.pointerId) return;
    setFormatChartPaneWidth(clamp(active.startWidth - (event.clientX - active.startX), 260, 520));
  }

  function endFormatChartResize(event: ReactPointerEvent<HTMLDivElement>) {
    if (formatChartResize.current?.id === event.pointerId) formatChartResize.current = undefined;
  }

  function resizeFormatChartKeys(event: KeyboardEvent<HTMLDivElement>) {
    const step = event.shiftKey ? 48 : 16;
    if (event.key === 'ArrowLeft') setFormatChartPaneWidth(width => clamp(width + step, 260, 520));
    else if (event.key === 'ArrowRight') setFormatChartPaneWidth(width => clamp(width - step, 260, 520));
    else if (event.key === 'Home') setFormatChartPaneWidth(260);
    else if (event.key === 'End') setFormatChartPaneWidth(520);
    else return;
    event.preventDefault();
  }

  function clipboardEvent(event: ClipboardEvent<HTMLDivElement>, kind: 'copy' | 'cut' | 'paste') {
    event.preventDefault();
    if (kind === 'paste' && floatingClipboard) {
      handlePasteFloating();
      return;
    }
    if (kind === 'copy' || kind === 'cut') {
      if (selectedFloatingRefs.length > 0) {
        if (kind === 'copy') handleCopyFloating();
        else handleCutFloating();
        return;
      }
      setFloatingClipboard(undefined);
    }
    run(kind === 'paste' ? { kind, mode: 'all' } : { kind }, event.clipboardData);
  }

  function beginInline(text?: string) {
    if (!python.barrier()) return;
    setBrush(undefined);
    setBorderTool(undefined);
    editing.begin(activeTarget, 'inline', text);
  }

  function shortcut(event: KeyboardEvent<HTMLDivElement>): boolean {
    const key = event.key.toLowerCase();
    const control = event.ctrlKey || event.metaKey;
    if (key === 'contextmenu' || key === 'f10' && event.shiftKey) {
      event.preventDefault();
      const bounds = event.currentTarget.getBoundingClientRect();
      openGridMenu(bounds.left + 44, bounds.top + 26);
      return true;
    }
    if (event.nativeEvent.isComposing || key === 'process' || key === 'dead' || event.nativeEvent.keyCode === 229) {
      beginInline();
      return true;
    }
    if (key === 'escape') {
      editing.clearClipboard();
      return false;
    }
    if (control && event.altKey && !event.shiftKey && !event.getModifierState('AltGraph') && (key === 'v' || event.code === 'KeyV')) {
      event.preventDefault();
      openPasteSpecialDialog();
      return true;
    }
    if (!control && event.altKey && event.shiftKey && !event.getModifierState('AltGraph') &&
        (key === 'arrowright' || key === 'arrowleft')) {
      event.preventDefault();
      requestOutlineGroup(key === 'arrowright' ? 'group' : 'ungroup');
      return true;
    }
    if (event.altKey && key !== '=' && !event.getModifierState('AltGraph')) return false;
    let handle: (() => void) | undefined;
    if (painter && key === 'enter' && !control && !selection.additional.length) {
      handle = () => paint(primaryArea(selection));
    } else if (control && ['b', 'i', 'u'].includes(key)) {
      const style = resolvedCellStyle(sheet, selection.anchor);
      handle = () => runAppearance(key === 'b' ? { bold: style?.bold ? undefined : true } :
        key === 'i' ? { italic: style?.italic ? undefined : true } : underlinePatch(style?.underline ? 'None' : 'Single'));
    } else if (control && key === '1') {
      handle = () => openStructure('format-cells');
    } else if (control && (key === 'z' || key === 'y')) {
      handle = () => moveHistory(key === 'z' && !event.shiftKey);
    } else if (control && (key === 'd' || key === 'r')) {
      handle = () => run({ kind: 'fill', direction: key === 'd' ? 'down' : 'right' });
    } else if (control && event.shiftKey && key === 'v') {
      handle = () => run({ kind: 'paste', mode: 'values' });
    } else if (event.altKey && key === '=') {
      handle = () => run({ kind: 'autosum', aggregate: 'SUM' });
    } else if (!control && key === 'delete') {
      handle = () => {
        if (selectedFloatingRefs.length > 0) {
          handleDeleteFloating();
          return;
        }
        if (!editing.commit()) return;
        const basis = session.capture();
        const selectionRanges = ranges();
        try {
          const deletePivotCmd = deletePivotSelection(basis, selectionRanges);
          if (deletePivotCmd) {
            applyStructure(basis, deletePivotCmd);
            return;
          }
        } catch (err: unknown) {
          editing.reject(err instanceof Error ? err : new Error(String(err)));
          return;
        }
        const deleteTableCmd = deleteTableSelection(basis, selectionRanges);
        if (deleteTableCmd) {
          applyStructure(basis, deleteTableCmd);
        } else {
          const inCellMatch = (basis.document.drawings ?? []).find(
            d => d.kind === 'picture' && d.inCell === true && d.placement.sheetId === sheet.id &&
              selectionRanges.some(r =>
                d.placement.row >= r.row && d.placement.row < r.row + r.rows &&
                d.placement.column >= r.column && d.placement.column < r.column + r.columns),
          );
          if (inCellMatch) {
            applyStructure(basis, deleteDrawing(basis, inCellMatch.id));
          } else {
            run({ kind: 'clear', mode: 'contents' });
          }
        }
      };
    } else if (!control && key === 'backspace') {
      handle = () => {
        if (selectedFloatingRefs.length > 0) {
          handleDeleteFloating();
          return;
        }
        run({ kind: 'clear', mode: 'contents' });
      };
    } else if (!control && event.shiftKey && key === 'f2') {
      handle = () => handleInsertOrEditComment();
    } else if (!control && !event.shiftKey && key === 'f2') {
      handle = () => beginInline();
    } else if (control && event.shiftKey && key === 'f3') {
      handle = openCreateFromSelection;
    } else if (control && !event.shiftKey && key === 'f3') {
      handle = () => { if (editing.commit()) setNameManagerOpen(true); };
    } else if (!control && !event.shiftKey && key === 'f3' && visibleDefinedNames(snapshot.document, sheet.id).length > 0) {
      handle = openPasteNameDialog;
    } else if ((!control || event.getModifierState('AltGraph')) && [...event.key].length === 1 &&
        !(event.shiftKey && key === ' ')) {
      handle = () => beginInline(event.key);
    }
    if (!handle) return false;
    event.preventDefault();
    handle();
    return true;
  }

  const sheetDrawings = useMemo(
    () => (snapshot.document.drawings ?? [])
      .filter(item => item.placement.sheetId === sheet.id),
    [snapshot.document.drawings, sheet.id],
  );
  const selectedDrawingSet = useMemo(() => new Set(selectedDrawingIds), [selectedDrawingIds]);
  const selectedDrawings = useMemo(
    () => sheetDrawings.filter(item =>
      selectedDrawingSet.has(item.id) &&
      !(item.kind === 'picture' && item.inCell === true) &&
      item.hidden !== true),
    [sheetDrawings, selectedDrawingSet],
  );
  const selectedPictures = useMemo(
    () => selectedDrawings.filter((item): item is PictureObject => item.kind === 'picture'),
    [selectedDrawings],
  );
  const selectedShapes = useMemo(
    () => selectedDrawings.filter((item): item is ShapeObject => item.kind === 'shape'),
    [selectedDrawings],
  );
  const selectedConnectors = useMemo(
    () => selectedDrawings.filter((item): item is ConnectorObject => item.kind === 'connector'),
    [selectedDrawings],
  );
  const allSelectedArePictures = selectedDrawings.length > 0 && selectedDrawings.length === selectedPictures.length;
  const selectedPicture = allSelectedArePictures ? selectedPictures.at(-1) : undefined;
  const selectedPictureAsset = useMemo(
    () => (selectedPicture ? snapshot.document.media?.find(m => m.id === selectedPicture.mediaId) : undefined),
    [selectedPicture, snapshot.document.media],
  );
  useEffect(() => {
    if (!selectedPicture) {
      setDrawingCropMode(false);
      setFormatPicturePane(undefined);
    }
  }, [selectedPicture]);
  const sheetInkStrokes = sheet.inkStrokes ?? [];
  const selectedInkSet = useMemo(() => new Set(selectedInkIds), [selectedInkIds]);
  const selectedInkStrokes = useMemo(
    () => sheetInkStrokes.filter(s => selectedInkSet.has(s.id) && s.hidden !== true),
    [sheetInkStrokes, selectedInkSet],
  );
  const activePenSlot = useMemo(
    () => penSlots.find(s => s.id === activePenSlotId) ?? penSlots[0]!,
    [penSlots, activePenSlotId],
  );
  useEffect(() => {
    if (selectedInkStrokes.length === 0) setFormatInkPane(undefined);
  }, [selectedInkStrokes.length]);

  const activeIsChartSheet = isChartSheet(sheet);
  activeIsChartSheetRef.current = activeIsChartSheet;
  const sheetCharts = useMemo(
    () => (snapshot.document.charts ?? [])
      .filter(chart => chart.placement.sheetId === sheet.id)
      .map(chart => ({ chart, data: resolveChartData(snapshot.document, chart) })),
    [snapshot.document, sheet.id],
  );
  useEffect(() => {
    if (!activeIsChartSheet) return;
    if (sheetCharts.length > 0) {
      const firstChartId = sheetCharts[0]!.chart.id;
      setSelectedChartIds(prev => (prev.length === 1 && prev[0] === firstChartId ? prev : [firstChartId]));
    } else {
      setSelectedChartIds(prev => (prev.length === 0 ? prev : []));
    }
  }, [activeIsChartSheet, sheet.id, sheetCharts]);
  const selectedChartSet = useMemo(() => new Set(selectedChartIds), [selectedChartIds]);
  const selectedChartsOnSheet = useMemo(
    () => sheetCharts.filter(c => selectedChartSet.has(c.chart.id)).map(c => c.chart),
    [sheetCharts, selectedChartSet],
  );
  const selectedChart = selectedChartsOnSheet.length === 1 ? selectedChartsOnSheet[0] : undefined;
  const selectedSlicersOnSheet = useMemo(() => {
    const ids = selectedSlicerIds.length > 0 ? new Set(selectedSlicerIds) : (selectedSlicerId ? new Set([selectedSlicerId]) : undefined);
    if (!ids) return [];
    return (snapshot.document.slicers ?? []).filter(s => s.sheetId === sheet.id && ids.has(s.id));
  }, [snapshot.document.slicers, sheet.id, selectedSlicerIds, selectedSlicerId]);
  const selectedTimelinesOnSheet = useMemo(() => {
    const ids = selectedTimelineIds.length > 0 ? new Set(selectedTimelineIds) : (selectedTimelineId ? new Set([selectedTimelineId]) : undefined);
    if (!ids) return [];
    return (snapshot.document.timelines ?? []).filter(t => t.sheetId === sheet.id && ids.has(t.id));
  }, [snapshot.document.timelines, sheet.id, selectedTimelineIds, selectedTimelineId]);
  const selectedFloatingRefs = useMemo<readonly FloatingObjectRef[]>(
    () => [
      ...selectedDrawings.map(d => ({ kind: 'drawing' as const, id: d.id })),
      ...selectedChartsOnSheet.map(c => ({ kind: 'chart' as const, id: c.id })),
      ...selectedInkStrokes.map(s => ({ kind: 'ink' as const, id: s.id })),
      ...selectedSlicersOnSheet.map(s => ({ kind: 'slicer' as const, id: s.id })),
      ...selectedTimelinesOnSheet.map(t => ({ kind: 'timeline' as const, id: t.id })),
    ],
    [selectedDrawings, selectedChartsOnSheet, selectedInkStrokes, selectedSlicersOnSheet, selectedTimelinesOnSheet],
  );
  const floatingGroupIds = useMemo(
    () => [
      ...new Set(
        [
          ...selectedDrawings.map(d => d.groupId),
          ...selectedChartsOnSheet.map(c => c.groupId),
          ...selectedInkStrokes.map(s => s.groupId),
          ...selectedSlicersOnSheet.map(s => s.groupId),
          ...selectedTimelinesOnSheet.map(t => t.groupId),
        ].filter((g): g is DocumentId => g !== undefined),
      ),
    ],
    [selectedDrawings, selectedChartsOnSheet, selectedInkStrokes, selectedSlicersOnSheet, selectedTimelinesOnSheet],
  );
  const isSingleFloatingGroup =
    selectedFloatingRefs.length >= 2 &&
    floatingGroupIds.length === 1 &&
    selectedDrawings.every(d => d.groupId === floatingGroupIds[0]) &&
    selectedChartsOnSheet.every(c => c.groupId === floatingGroupIds[0]) &&
    selectedInkStrokes.every(s => s.groupId === floatingGroupIds[0]) &&
    selectedSlicersOnSheet.every(s => s.groupId === floatingGroupIds[0]) &&
    selectedTimelinesOnSheet.every(t => t.groupId === floatingGroupIds[0]);
  const isSingleMixedGroup =
    isSingleFloatingGroup &&
    (
      Number(selectedDrawings.length > 0) +
      Number(selectedChartsOnSheet.length > 0) +
      Number(selectedInkStrokes.length > 0) +
      Number(selectedSlicersOnSheet.length > 0) +
      Number(selectedTimelinesOnSheet.length > 0) >= 2 ||
      selectedChartsOnSheet.length >= 2
    );
  const canGroupFloating = selectedFloatingRefs.length >= 2 && !isSingleFloatingGroup;
  const canUngroupFloating = floatingGroupIds.length > 0;
  const canRegroupFloating = !canUngroupFloating &&
    lastUngroupedRefs.filter(ref =>
      ref.kind === 'drawing'
        ? sheetDrawings.some(p => p.id === ref.id && !(p.kind === 'picture' && p.inCell) && !p.hidden)
        : ref.kind === 'chart'
          ? sheetCharts.some(c => c.chart.id === ref.id)
          : ref.kind === 'slicer'
            ? (snapshot.document.slicers ?? []).some(s => s.id === ref.id && s.sheetId === sheet.id)
            : ref.kind === 'timeline'
              ? (snapshot.document.timelines ?? []).some(t => t.id === ref.id && t.sheetId === sheet.id)
              : sheetInkStrokes.some(s => s.id === ref.id && !s.hidden),
    ).length >= 2;
  const canRotateFloating = canRotateFloatingSelection(selectedFloatingRefs, isSingleFloatingGroup);
  useEffect(() => {
    setSelectedChartElement({ kind: 'chartArea' });
    if (!selectedChart) setFormatChartPaneOpen(false);
  }, [selectedChart?.id]);

  const selectDataChart = selectDataModal
    ? snapshot.document.charts?.find(c => c.id === selectDataModal.chartId)
    : undefined;
  const changeTypeChart = changeTypeChartId
    ? snapshot.document.charts?.find(c => c.id === changeTypeChartId)
    : undefined;
  const moveChart = moveChartId
    ? snapshot.document.charts?.find(c => c.id === moveChartId)
    : undefined;
  const chartHighlights = useMemo(
    () => (selectedChart && !editing.draft ? chartRangeHighlights(snapshot.document, selectedChart) : []),
    [selectedChart, editing.draft, snapshot.document],
  );
  const chartRangeHandle = useMemo(() => {
    if (!selectedChart || editing.draft || selectedChart.source.kind !== 'range') return undefined;
    const valueHighlights = chartHighlights.filter(h => h.sheetId === sheet.id && h.kind === 'values');
    if (valueHighlights.length === 0) return undefined;
    const combinedValuesArea: Area = {
      top: Math.min(...valueHighlights.map(h => h.area.top)),
      left: Math.min(...valueHighlights.map(h => h.area.left)),
      bottom: Math.max(...valueHighlights.map(h => h.area.bottom)),
      right: Math.max(...valueHighlights.map(h => h.area.right)),
    };
    return {
      area: combinedValuesArea,
      color: valueHighlights[0]!.color,
      onResizeArea: (nextArea: Area) => {
        const basis = session.capture();
        const current = basis.document.charts?.find(c => c.id === selectedChart.id);
        if (!current || current.source.kind !== 'range') return;
        const nextRowCount = nextArea.bottom - nextArea.top + 1;
        const nextColCount = nextArea.right - nextArea.left + 1;
        const catHighlight = chartHighlights.find(h => h.sheetId === sheet.id && h.kind === 'categories');
        const nextSeries = current.series.flatMap((s, idx) => {
          const vh = valueHighlights.find(h => h.seriesIndex === idx);
          if (!vh) return [s];
          if (current.seriesBy === 'columns') {
            if (valueHighlights.length > 1 && vh.area.left > nextArea.right) return [];
            const colCount = valueHighlights.length === 1 ? nextColCount : vh.area.right - vh.area.left + 1;
            return [{
              ...s,
              valuesRef: formatAbsoluteAreaRef(sheet.name, nextArea.top, vh.area.left, nextRowCount, colCount),
              ...(catHighlight && idx === 0
                ? { categoriesRef: formatAbsoluteAreaRef(sheet.name, nextArea.top, catHighlight.area.left, nextRowCount, catHighlight.area.right - catHighlight.area.left + 1) }
                : {}),
            }];
          }
          if (valueHighlights.length > 1 && vh.area.top > nextArea.bottom) return [];
          const rowCount = valueHighlights.length === 1 ? nextRowCount : vh.area.bottom - vh.area.top + 1;
          return [{
            ...s,
            valuesRef: formatAbsoluteAreaRef(sheet.name, vh.area.top, nextArea.left, rowCount, nextColCount),
            ...(catHighlight && idx === 0
              ? { categoriesRef: formatAbsoluteAreaRef(sheet.name, catHighlight.area.top, nextArea.left, catHighlight.area.bottom - catHighlight.area.top + 1, nextColCount) }
              : {}),
          }];
        });
        if (nextSeries.length > 0) {
          applyStructure(basis, updateChart(basis, current.id, { series: nextSeries }));
        }
      },
    };
  }, [selectedChart, editing.draft, chartHighlights, sheet.id, sheet.name, session]);
  type SheetHighlightItem = { readonly area: Area; readonly color: string };
  const prevSheetHighlightsRef = useRef<readonly SheetHighlightItem[]>(emptyFormulaHighlights);
  const formulaHighlights = useMemo(
    () => (editing.draft && editing.draft.originalStyle?.numberFormat !== '@' && editing.draft.text.startsWith('=')
      ? formulaReferenceHighlights(editing.draft.text, snapshot.document, editing.draft.target.sheetId, editing.draft.target)
      : emptyFormulaHighlights),
    [editing.draft, snapshot.document],
  );
  const sheetFormulaHighlights = useMemo<readonly SheetHighlightItem[]>(() => {
    const filtered: readonly SheetHighlightItem[] = formulaHighlights.length > 0
      ? formulaHighlights.filter(item => item.sheetId === sheet.id)
      : chartHighlights.length > 0
        ? chartHighlights.filter(item => item.sheetId === sheet.id)
        : emptyFormulaHighlights;
    const prev = prevSheetHighlightsRef.current;
    if (
      prev.length === filtered.length &&
      prev.every((p, idx) => {
        const n = filtered[idx]!;
        return p.color === n.color &&
          p.area.top === n.area.top && p.area.left === n.area.left &&
          p.area.bottom === n.area.bottom && p.area.right === n.area.right;
      })
    ) {
      return prev;
    }
    return (prevSheetHighlightsRef.current = filtered);
  }, [formulaHighlights, chartHighlights, sheet.id]);

  function editorProps(surface: EditSurface): CellEditorProps {
    const cell = editing.draft ? editing.draft.original : findCell(sheet, selection.anchor);
    const draft = editing.draft;
    const formulaDraft = !!draft && draft.originalStyle?.numberFormat !== '@' && draft.text.startsWith('=');
    // Excel shows run formatting in the cell only. The formula bar stays plain text.
    const showRich = surface === 'inline' && !!draft && draft.formatted && !formulaDraft;
    const baseStyle = draft ? draft.originalStyle : resolvedCellStyle(sheet, selection.anchor, cell);
    const presented = draft && !formulaDraft && (draft.formatted || draft.runs?.length || draft.typingStyle)
      ? editing.richPresentation()
      : undefined;
    let displayValue = editing.draft?.text ?? (isCellFormulaHidden(sheet, selection.anchor, cell) ? '' : editing.editorText(cell));
    let ghostFormula = false;
    if (!editing.draft && surface === 'formula') {
      const cseAnchor = findCseAnchorAt(sheet, selection.anchor);
      if (
        cseAnchor?.content.kind === 'formula' &&
        !isCellFormulaHidden(sheet, cseAnchor, cseAnchor) &&
        !isCellFormulaHidden(sheet, selection.anchor, cell)
      ) {
        displayValue = `{${presentFormula(cseAnchor.content.source, ',', separator)}}`;
      } else if (cell?.spillKind === 'formula' && cell.spillOwner) {
        const spillAnchor = sheet.cells.find(c => c.id === cell.spillOwner);
        if (
          spillAnchor?.content.kind === 'formula' &&
          !isCellFormulaHidden(sheet, spillAnchor, spillAnchor) &&
          !isCellFormulaHidden(sheet, selection.anchor, cell)
        ) {
          displayValue = presentFormula(spillAnchor.content.source, ',', separator);
          ghostFormula = true;
        }
      }
    }
    return {
      surface,
      active: editing.draft?.surface === surface,
      value: displayValue,
      ...(ghostFormula && { ghostFormula: true }),
      label: surface === 'inline' ? 'Edit ' + address(editing.draft!.target) : 'Formula bar',
      onStart: () => editing.begin(activeTarget, surface),
      onChange: editing.update,
      onCommit: (key, reverse, cse) => {
        const target = editing.draft?.target ?? activeTarget;
        if (cse && editing.draft?.text.trim().startsWith('=')) {
          const primary = ranges()[0]!;
          const existingCse = findCseAnchorAt(sheet, target);
          const cseRange = primary.rows * primary.columns === 1 && existingCse && isMultiCellCseAnchor(existingCse)
            ? { sheetId: sheet.id, ...cseExtentOf(existingCse)! }
            : primary;
          if (editing.commitCse(cseRange)) finishEditor(target, key, reverse);
          return;
        }
        if (editing.commit()) finishEditor(target, key, reverse);
      },
      onBlur: () => editing.blur(surface),
      onCancel: () => {
        const target = editing.draft?.target ?? activeTarget;
        editing.cancel();
        if (target.sheetId !== sheet.id) finishEditor(target);
      },
      onComposition: editing.compose,
      isComposing: editing.composing,
      direct: surface === 'inline' && !!editing.draft?.direct,
      functionDraft: editing.draft?.surface === surface && editing.draft.functionDraft,
      ...(editing.draft?.surface === surface && editing.draft.selectText && { selectText: editing.draft.selectText }),
      separator,
      textFormat: baseStyle?.numberFormat === '@',
      highlights: formulaHighlights,
      document: snapshot.document,
      targetLocation: editing.draft?.target ?? activeTarget,
      onKeepCaret: editing.keepCaret,
      onPasteName: () => { if (visibleDefinedNames(snapshot.document, sheet.id).length > 0) openPasteNameDialog(); },
      rich: showRich,
      runs: draft?.runs ?? (showRich && cell?.content.kind === 'text' ? cell.richText : undefined),
      baseStyle,
      onEditRich: editing.editRichText,
      onSelection: editing.setEditorSelection,
      onFontKey: key => {
        const style = presented?.style ?? baseStyle;
        const mixed = presented?.mixed;
        runAppearance(key === 'b' ? { bold: mixed?.bold || !style?.bold ? true : undefined } :
          key === 'i' ? { italic: mixed?.italic || !style?.italic ? true : undefined } :
          underlinePatch(mixed?.underline || !style?.underline ? 'Single' : 'None'));
      },
      onFormatFont: () => openStructure('format-cells', undefined, 'Font'),
      onApplyAppearance: runAppearance,
      onAlign: runEditorAlignment,
      onStepFontSize: runStepFontSize,
      ...((presented?.style ?? baseStyle) ? { runStyle: presented?.style ?? baseStyle } : {}),
      ...(presented && { runMixed: {
        fontFamily: presented.mixed.fontFamily,
        fontSize: presented.mixed.fontSize,
        bold: presented.mixed.bold,
        italic: presented.mixed.italic,
      } }),
    };
  }

  const calculationMessage = pythonExecutionState?.running ? pythonExecutionState.message : calculation.error ??
    (calculation.pending ? calculation.pending === 'observe' ? 'Checking calculation status…' : 'Calculating…' :
      calculation.stale.size ? 'Calculation needed' : '');

  async function saveRecoveryBeforeUpdate(): Promise<boolean> {
    if (!session.isDirty) return true;
    if (!preferencesReady || pendingRecovery || workspaceConflict || !python.barrier() || !editing.commit()) return false;
    const captured = session.capture();
    const lease = workspaceLease.current;
    if (!lease || lease.activeId !== captured.document.id) throw new LocalWorkspaceError('The workbook recovery lease is not active.');
    const packageBlob = await saveNativePackage(captured.document, { verify: false });
    if (!session.isCurrent(captured) || !session.isDirty) return false;
    await localStore.writeRecovery({
      id: 'recovery:' + captured.document.id,
      workbookId: captured.document.id,
      name: activeFile.name,
      package: packageBlob,
      savedAt: Date.now(),
      revision: captured.authoredRevision,
    }, lease.owner);
    recoveryEpoch.current++;
    setRecoveryStatus('Local recovery copy updated before the app update.');
    return true;
  }

  const ribbonLatest = useRef({
    onFileBackstage: () => {},
    onAlign: runAlignment,
    onMerge: runMerge,
    onBorderAction: runBorder,
    onBorderStyle: (_style: BorderStyle) => {},
    onBorderColor: (_color?: string) => {},
    onBorderDialog: () => {},
    onNumberFormat: runNumberFormat,
    onAppearance: runAppearance,
    onStepFontSize: (_direction: 1 | -1) => {},
    onAppearanceError: (_error: string, _focus: boolean) => {},
    onFormatDialog: (_tab: FormatTab) => {},
    onPainter: armPainter,
    onView,
    onEdit: run,
    onPasteSpecial: () => openPasteSpecialDialog(),
    onStructure: openStructure,
    onCalculationMode: setCalculationMode,
    onPython: togglePython,
    onCalculate: (_scope: 'sheet' | 'workbook') => {},
    onInsertFunction: (_name: NativeFunction) => {},
    onOpenInsertFunctionDialog: (_category?: InsertFunctionFilter) => {},
    onZoomToSelection: () => {},
    onZoomDialog: () => {},
    onFreeze: runFreeze,
    onTableRename: handleTableRename,
    onTableResize: () => {},
    onTableChangeDesign: handleTableChangeDesign,
    onTableClick: () => {},
    onPivotTableClick: () => {},
    onInsertPivotChart: () => {},
    onInsertChart: (_chartType: ChartType, _comboPreset?: ComboPresetId) => {},
    onInsertPictureFile: (_file: File, _mode: PictureInsertMode) => {},
    onSelectShapeTool: (_item: ShapeGalleryItem) => {},
    onRecommendedCharts: () => {},
    onAllCharts: (_category?: CoreChartCategoryTab) => {},
    onInsertSparkline: (_type: SparklineType) => {},
    onInsertHyperlink: () => {},
    onFind: () => {},
    onReplace: () => {},
    onNameManagerClick: () => {},
    onDefineNameClick: () => {},
    onApplyNamesClick: () => {},
    onUseInFormula: (_name: string) => {},
    onPasteNamesClick: () => {},
    onCreateFromSelectionClick: () => {},
    onSort: requestSort,
    onToggleFilter: toggleFilter,
    onClearFilter: clearFilter,
    onReapplyFilter: reapplyFilter,
    onFillSeries: () => openFillSeriesDialog(),
    onFillJustify: () => runFillJustify(),
    onFlashFill: () => runFlashFill(),
    onRemoveDuplicates: () => requestRemoveDuplicates(),
    onTextToColumns: () => requestTextToColumns(),
    onDataTable: () => requestDataTable(),
    onGoalSeek: () => requestGoalSeek(),
    onScenarioManager: () => requestScenarioManager(),
    onForecastSheet: () => requestForecastSheet(),
    onOutlineGroup: () => requestOutlineGroup('group'),
    onAutoOutline: () => handleAutoOutline(),
    onOutlineUngroup: () => requestOutlineGroup('ungroup'),
    onClearOutline: () => handleClearOutline(),
    onSubtotal: () => requestSubtotal(),
    onShowDetail: () => handleShowHideDetail(true),
    onHideDetail: () => handleShowHideDetail(false),
    onOpenOutlineSettings: () => handleOpenOutlineSettings(),
    onFocusGrid: () => {},
  });
  ribbonLatest.current = {
    onFileBackstage: () => {
      setBackstageInitialPage('home');
      setBackstageOpen(true);
    },
    onAlign: runAlignment,
    onMerge: runMerge,
    onBorderAction: runBorder,
    onBorderStyle: style => { setLineStyle(style); runBorder(borderTool?.mode ?? 'draw'); },
    onBorderColor: color => { setLineColor(color); runBorder(borderTool?.mode ?? 'draw'); },
    onBorderDialog: () => openStructure('format-cells', undefined, 'Border'),
    onNumberFormat: runNumberFormat,
    onAppearance: runAppearance,
    onStepFontSize: runStepFontSize,
    onAppearanceError: (error, focus) => { editing.reject(new Error(error)); if (focus) scheduleFocusGrid(); },
    onFormatDialog: tab => openStructure('format-cells', undefined, tab),
    onPainter: armPainter,
    onView,
    onEdit: run,
    onPasteSpecial: () => openPasteSpecialDialog(),
    onStructure: openStructure,
    onCalculationMode: setCalculationMode,
    onPython: togglePython,
    onCalculate: scope => {
      if (python.barrier() && editing.commit()) scheduler.current?.calculate(scope === 'sheet' ? { sheetId: sheet.id } : 'workbook');
    },
    onInsertFunction: name => {
      if (!editing.commit()) return;
      setPreferences(current => ({
        ...current,
        recentFunctions: recordRecentFunction(sanitizeRecentFunctions(current.recentFunctions), name),
      }));
      setFunctionArgsDialog({
        name,
        target: activeTarget,
        values: initialFunctionArguments(name).map(() => ''),
        activeIndex: 0,
      });
    },
    onOpenInsertFunctionDialog: (category = 'Most Recently Used') => {
      if (!editing.commit()) return;
      setInsertFunctionDialog({ category });
    },
    onZoomToSelection: () => {
      if (!editing.commit()) return;
      const zoom = worksheet.current?.zoomToSelection();
      if (zoom !== undefined) onView({ zoom });
      worksheet.current?.focus();
    },
    onZoomDialog: () => {
      if (!editing.commit()) return;
      setZoomDialog(true);
    },
    onFreeze: runFreeze,
    onTableRename: handleTableRename,
    onTableResize: () => { if (activeTable) openEditDialog(activeTable); },
    onTableChangeDesign: handleTableChangeDesign,
    onTableClick: () => openCreateDialog(true),
    onPivotTableClick: () => openCreatePivotDialog(false),
    onInsertPivotChart: () => handleInsertPivotChart(),
    onInsertChart: (chartType: ChartType, comboPreset?: ComboPresetId) => insertChartWithType(chartType, undefined, undefined, comboPreset),
    onInsertPictureFile: (file: File, mode: PictureInsertMode) => { void handleInsertPictureFile(file, mode); },
    onSelectShapeTool: handleSelectShapeTool,
    onRecommendedCharts: () => openInsertChartDialog('recommended'),
    onAllCharts: (category?: CoreChartCategoryTab) => openInsertChartDialog('all', category),
    onInsertSparkline: (type: SparklineType) => openCreateSparklinesDialog(type),
    onInsertHyperlink: () => handleOpenHyperlinkDialog(),
    onFind: () => openSearch(false),
    onReplace: () => openSearch(true),
    onNameManagerClick: () => { if (editing.commit()) setNameManagerOpen(true); },
    onDefineNameClick: () => openCreateDialog(false),
    onApplyNamesClick: openApplyNames,
    onUseInFormula: handleUseInFormula,
    onPasteNamesClick: openPasteNameDialog,
    onCreateFromSelectionClick: openCreateFromSelection,
    onSort: requestSort,
    onToggleFilter: toggleFilter,
    onClearFilter: clearFilter,
    onReapplyFilter: reapplyFilter,
    onFillSeries: () => openFillSeriesDialog(),
    onFillJustify: () => runFillJustify(),
    onFlashFill: () => runFlashFill(),
    onRemoveDuplicates: () => requestRemoveDuplicates(),
    onTextToColumns: () => requestTextToColumns(),
    onDataTable: () => requestDataTable(),
    onGoalSeek: () => requestGoalSeek(),
    onScenarioManager: () => requestScenarioManager(),
    onForecastSheet: () => requestForecastSheet(),
    onOutlineGroup: () => requestOutlineGroup('group'),
    onAutoOutline: () => handleAutoOutline(),
    onOutlineUngroup: () => requestOutlineGroup('ungroup'),
    onClearOutline: () => handleClearOutline(),
    onSubtotal: () => requestSubtotal(),
    onShowDetail: () => handleShowHideDetail(true),
    onHideDetail: () => handleShowHideDetail(false),
    onOpenOutlineSettings: () => handleOpenOutlineSettings(),
    onFocusGrid: focusGrid,
  };
  const ribbonHandlers = useMemo(() => ({
    onFileBackstage: () => ribbonLatest.current.onFileBackstage(),
    onAlign: (action: AlignmentAction) => ribbonLatest.current.onAlign(action),
    onMerge: (mode: MergeMode) => ribbonLatest.current.onMerge(mode),
    onBorderAction: (action: BorderAction) => ribbonLatest.current.onBorderAction(action),
    onBorderStyle: (style: BorderStyle) => ribbonLatest.current.onBorderStyle(style),
    onBorderColor: (color?: string) => ribbonLatest.current.onBorderColor(color),
    onBorderDialog: () => ribbonLatest.current.onBorderDialog(),
    onNumberFormat: (change: NumberFormatChange) => ribbonLatest.current.onNumberFormat(change),
    onAppearance: (patch: AppearancePatch, focus?: boolean) => ribbonLatest.current.onAppearance(patch, focus),
    onStepFontSize: (direction: 1 | -1) => ribbonLatest.current.onStepFontSize(direction),
    onAppearanceError: (error: string, focus: boolean) => ribbonLatest.current.onAppearanceError(error, focus),
    onFormatDialog: (tab: FormatTab) => ribbonLatest.current.onFormatDialog(tab),
    onPainter: (locked: boolean) => ribbonLatest.current.onPainter(locked),
    onView: (patch: Partial<SheetView>) => ribbonLatest.current.onView(patch),
    onEdit: (action: EditAction) => ribbonLatest.current.onEdit(action),
    onPasteSpecial: () => ribbonLatest.current.onPasteSpecial(),
    onStructure: (action: StructureAction) => ribbonLatest.current.onStructure(action),
    onCalculationMode: (mode: CalculationMode) => ribbonLatest.current.onCalculationMode(mode),
    onPython: () => ribbonLatest.current.onPython(),
    onCalculate: (scope: 'sheet' | 'workbook') => ribbonLatest.current.onCalculate(scope),
    onInsertFunction: (name: NativeFunction) => ribbonLatest.current.onInsertFunction(name),
    onOpenInsertFunctionDialog: (category?: InsertFunctionFilter) => ribbonLatest.current.onOpenInsertFunctionDialog(category),
    onZoomToSelection: () => ribbonLatest.current.onZoomToSelection(),
    onZoomDialog: () => ribbonLatest.current.onZoomDialog(),
    onFreeze: (mode: 'panes' | 'topRow' | 'firstColumn' | 'none') => ribbonLatest.current.onFreeze(mode),
    onTableRename: (name: string) => ribbonLatest.current.onTableRename(name),
    onTableResize: () => ribbonLatest.current.onTableResize(),
    onTableChangeDesign: (patch: Partial<TableDesign>) => ribbonLatest.current.onTableChangeDesign(patch),
    onTableClick: () => ribbonLatest.current.onTableClick(),
    onPivotTableClick: () => ribbonLatest.current.onPivotTableClick(),
    onInsertPivotChart: () => ribbonLatest.current.onInsertPivotChart(),
    onInsertChart: (chartType: ChartType, comboPreset?: ComboPresetId) => ribbonLatest.current.onInsertChart(chartType, comboPreset),
    onInsertPictureFile: (file: File, mode: PictureInsertMode) => ribbonLatest.current.onInsertPictureFile(file, mode),
    onSelectShapeTool: (item: ShapeGalleryItem) => ribbonLatest.current.onSelectShapeTool(item),
    onRecommendedCharts: () => ribbonLatest.current.onRecommendedCharts(),
    onAllCharts: (category?: CoreChartCategoryTab) => ribbonLatest.current.onAllCharts(category),
    onInsertSparkline: (type: SparklineType) => ribbonLatest.current.onInsertSparkline(type),
    onInsertHyperlink: () => ribbonLatest.current.onInsertHyperlink(),
    onFind: () => ribbonLatest.current.onFind(),
    onReplace: () => ribbonLatest.current.onReplace(),
    onNameManagerClick: () => ribbonLatest.current.onNameManagerClick(),
    onDefineNameClick: () => ribbonLatest.current.onDefineNameClick(),
    onApplyNamesClick: () => ribbonLatest.current.onApplyNamesClick(),
    onUseInFormula: (name: string) => ribbonLatest.current.onUseInFormula(name),
    onPasteNamesClick: () => ribbonLatest.current.onPasteNamesClick(),
    onCreateFromSelectionClick: () => ribbonLatest.current.onCreateFromSelectionClick(),
    onSort: (ascending: boolean, dialog: boolean) => ribbonLatest.current.onSort(ascending, dialog),
    onToggleFilter: () => ribbonLatest.current.onToggleFilter(),
    onClearFilter: () => ribbonLatest.current.onClearFilter(),
    onReapplyFilter: () => ribbonLatest.current.onReapplyFilter(),
    onFillSeries: () => ribbonLatest.current.onFillSeries(),
    onFillJustify: () => ribbonLatest.current.onFillJustify(),
    onFlashFill: () => ribbonLatest.current.onFlashFill(),
    onRemoveDuplicates: () => ribbonLatest.current.onRemoveDuplicates(),
    onTextToColumns: () => ribbonLatest.current.onTextToColumns(),
    onDataTable: () => ribbonLatest.current.onDataTable(),
    onGoalSeek: () => ribbonLatest.current.onGoalSeek(),
    onScenarioManager: () => ribbonLatest.current.onScenarioManager(),
    onForecastSheet: () => ribbonLatest.current.onForecastSheet(),
    onOutlineGroup: () => ribbonLatest.current.onOutlineGroup(),
    onAutoOutline: () => ribbonLatest.current.onAutoOutline(),
    onOutlineUngroup: () => ribbonLatest.current.onOutlineUngroup(),
    onClearOutline: () => ribbonLatest.current.onClearOutline(),
    onSubtotal: () => ribbonLatest.current.onSubtotal(),
    onShowDetail: () => ribbonLatest.current.onShowDetail(),
    onHideDetail: () => ribbonLatest.current.onHideDetail(),
    onOpenOutlineSettings: () => ribbonLatest.current.onOpenOutlineSettings(),
    onFocusGrid: () => ribbonLatest.current.onFocusGrid(),
  }), []);
  const pageLayoutCallbacksRef = useRef({
    onView: (_patch: Partial<SheetView>) => {},
    onOrientation: (_orientation: 'portrait' | 'landscape') => {},
    onPaperSize: (_paperSize: Parameters<typeof setPaperSize>[2]) => {},
    onMargins: (_margins: Parameters<typeof setPageMargins>[2]) => {},
    onScaleMode: (_scaleMode: Parameters<typeof setPageScaleMode>[2], _preserveFocus?: boolean) => {},
    onSetPrintArea: () => {},
    onClearPrintArea: () => {},
    onInsertBreak: () => {},
    onRemoveBreak: () => {},
    onResetAllBreaks: () => {},
    onTogglePrintGridlines: (_checked: boolean) => {},
    onTogglePrintHeadings: (_checked: boolean) => {},
    onOpenPageSetup: (_tab: PageSetupDialogTab) => {},
    onFocusGrid: () => {},
    onApplyTheme: (_theme: Parameters<typeof setWorkbookTheme>[1]) => {},
    onApplyThemeColors: (_colors: Parameters<typeof setWorkbookThemeColors>[1]) => {},
    onApplyThemeFonts: (_fonts: Parameters<typeof setWorkbookThemeFonts>[1]) => {},
    onApplyThemeEffects: (_effects: Parameters<typeof setWorkbookThemeEffects>[1], _effectsName?: string) => {},
  });
  pageLayoutCallbacksRef.current = {
    onView: patch => {
      if (patch.workbookView !== undefined) {
        sheetWorkbookViewsRef.current.set(activeSheetIdRef.current, patch.workbookView);
      }
      if (patch.zoom !== undefined && Number.isFinite(patch.zoom)) {
        sheetZoomScalesRef.current.set(activeSheetIdRef.current, Math.max(10, Math.min(400, Math.round(patch.zoom))));
      }
      recordSheetDisplayPatch(activeSheetIdRef.current, patch);
      setView(prev => ({ ...prev, ...patch }));
    },
    onOrientation: orientation => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setPageOrientation(basis, sheet.id, orientation));
      } catch (error) { editing.reject(error); }
    },
    onPaperSize: paperSize => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setPaperSize(basis, sheet.id, paperSize));
      } catch (error) { editing.reject(error); }
    },
    onMargins: margins => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setPageMargins(basis, sheet.id, margins));
      } catch (error) { editing.reject(error); }
    },
    onScaleMode: (scaleMode, preserveFocus = false) => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setPageScaleMode(basis, sheet.id, scaleMode), undefined, preserveFocus);
      } catch (error) { editing.reject(error); }
    },
    onSetPrintArea: () => {
      if (!python.barrier()) return;
      try {
        const sel = ranges()[0]!;
        const basis = session.capture();
        applyStructure(basis, setPrintArea(basis, sheet.id, { row: sel.row, column: sel.column, rows: sel.rows, columns: sel.columns }));
      } catch (error) { editing.reject(error); }
    },
    onClearPrintArea: () => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, clearPrintArea(basis, sheet.id));
      } catch (error) { editing.reject(error); }
    },
    onInsertBreak: () => {
      if (!python.barrier()) return;
      try {
        const sel = ranges()[0]!;
        const fullRow = sel.column === 1 && sel.columns >= worksheetViewport.columns;
        const fullColumn = sel.row === 1 && sel.rows >= worksheetViewport.rows;
        const basis = session.capture();
        applyStructure(basis, insertPageBreak(basis, sheet.id, { row: sel.row, column: sel.column }, { fullRow, fullColumn }));
      } catch (error) { editing.reject(error); }
    },
    onRemoveBreak: () => {
      if (!python.barrier()) return;
      try {
        const sel = ranges()[0]!;
        const basis = session.capture();
        applyStructure(basis, removePageBreak(basis, sheet.id, { row: sel.row, column: sel.column }));
      } catch (error) { editing.reject(error); }
    },
    onResetAllBreaks: () => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, resetAllPageBreaks(basis, sheet.id));
      } catch (error) { editing.reject(error); }
    },
    onTogglePrintGridlines: checked => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setPageSheetOptions(basis, sheet.id, { printGridlines: checked }));
      } catch (error) { editing.reject(error); }
    },
    onTogglePrintHeadings: checked => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setPageSheetOptions(basis, sheet.id, { printHeadings: checked }));
      } catch (error) { editing.reject(error); }
    },
    onOpenPageSetup: tab => {
      setPageSetupDialog({ tab });
    },
    onFocusGrid: focusGrid,
    onApplyTheme: theme => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setWorkbookTheme(basis, theme));
      } catch (error) { editing.reject(error); }
    },
    onApplyThemeColors: colors => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setWorkbookThemeColors(basis, colors));
      } catch (error) { editing.reject(error); }
    },
    onApplyThemeFonts: fonts => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setWorkbookThemeFonts(basis, fonts));
      } catch (error) { editing.reject(error); }
    },
    onApplyThemeEffects: (effects, effectsName) => {
      if (!python.barrier()) return;
      try {
        const basis = session.capture();
        applyStructure(basis, setWorkbookThemeEffects(basis, effects, effectsName));
      } catch (error) { editing.reject(error); }
    },
  };
  const themesRibbonProps: ThemesRibbonGroupProps = useMemo(() => ({
    theme: session.active.theme,
    onApplyTheme: theme => pageLayoutCallbacksRef.current.onApplyTheme(theme),
    onApplyThemeColors: colors => pageLayoutCallbacksRef.current.onApplyThemeColors(colors),
    onApplyThemeFonts: fonts => pageLayoutCallbacksRef.current.onApplyThemeFonts(fonts),
    onApplyThemeEffects: (effects, effectsName) => pageLayoutCallbacksRef.current.onApplyThemeEffects(effects, effectsName),
  }), [session.active.theme]);
  const pageLayoutRibbonProps: PageLayoutRibbonProps = useMemo(() => ({
    pageSetup: sheet.pageSetup,
    locale,
    rulerUnits: preferences.rulerUnits,
    view,
    themes: themesRibbonProps,
    onView: patch => pageLayoutCallbacksRef.current.onView(patch),
    onOrientation: orientation => pageLayoutCallbacksRef.current.onOrientation(orientation),
    onPaperSize: paperSize => pageLayoutCallbacksRef.current.onPaperSize(paperSize),
    onMargins: margins => pageLayoutCallbacksRef.current.onMargins(margins),
    onScaleMode: (scaleMode, preserveFocus) => pageLayoutCallbacksRef.current.onScaleMode(scaleMode, preserveFocus),
    onSetPrintArea: () => pageLayoutCallbacksRef.current.onSetPrintArea(),
    onClearPrintArea: () => pageLayoutCallbacksRef.current.onClearPrintArea(),
    onInsertBreak: () => pageLayoutCallbacksRef.current.onInsertBreak(),
    onRemoveBreak: () => pageLayoutCallbacksRef.current.onRemoveBreak(),
    onResetAllBreaks: () => pageLayoutCallbacksRef.current.onResetAllBreaks(),
    onTogglePrintGridlines: checked => pageLayoutCallbacksRef.current.onTogglePrintGridlines(checked),
    onTogglePrintHeadings: checked => pageLayoutCallbacksRef.current.onTogglePrintHeadings(checked),
    onOpenPageSetup: tab => pageLayoutCallbacksRef.current.onOpenPageSetup(tab),
    onFocusGrid: () => pageLayoutCallbacksRef.current.onFocusGrid(),
  }), [sheet.pageSetup, locale, preferences.rulerUnits, view, themesRibbonProps]);

  const inActiveTable = activeTable !== undefined;
  const inActivePivot = Boolean(activePivot?.extent);
  const outlineRibbonProps = useMemo(() => ({
    subtotalDisabled: inActiveTable,
    onGroup: ribbonHandlers.onOutlineGroup,
    onAutoOutline: ribbonHandlers.onAutoOutline,
    onUngroup: ribbonHandlers.onOutlineUngroup,
    onClearOutline: ribbonHandlers.onClearOutline,
    onSubtotal: ribbonHandlers.onSubtotal,
    onShowDetail: ribbonHandlers.onShowDetail,
    onHideDetail: ribbonHandlers.onHideDetail,
    onOpenSettings: ribbonHandlers.onOpenOutlineSettings,
  }), [inActiveTable, ribbonHandlers]);
  const ribbonBorders = useMemo(() => ({
    action: borderAction, style: lineStyle, color: lineColor, mode: borderTool?.mode,
    onAction: ribbonHandlers.onBorderAction, onStyle: ribbonHandlers.onBorderStyle,
    onColor: ribbonHandlers.onBorderColor, onDialog: ribbonHandlers.onBorderDialog,
  }), [borderAction, lineStyle, lineColor, borderTool?.mode, ribbonHandlers]);
  const pivotLatest = useRef({
    onRename: handlePivotRename,
    onOpenOptions: () => setPivotOptionsOpen(true),
    onOpenFieldSettings: handleOpenPivotFieldSettings,
    onExpandField: () => handlePivotExpandCollapse(true),
    onCollapseField: () => handlePivotExpandCollapse(false),
    onRefresh: handlePivotRefresh,
    onRefreshAll: handlePivotRefreshAll,
    onOpenChangeSource: handleOpenChangePivotSource,
    onClear: handlePivotClear,
    onSelectEntire: handlePivotSelectEntire,
    onOpenMove: handleOpenMovePivot,
    onOpenCalculatedField: () => { if (activePivot) setCalculatedFieldDialogOpen(true); },
    onInsertSlicer: () => { if (activePivot) setInsertSlicersOpen(true); },
    onInsertTimeline: () => { if (activePivot) setInsertTimelinesOpen(true); },
    onOpenFilterConnections: () => { if (activePivot) setFilterConnectionsPivotId(activePivot.id); },
    onInsertPivotChart: () => { if (activePivot) handleInsertPivotChart(activePivot.id); },
    onToggleFieldList: () => setPivotFieldListOpen(open => !open),
    onToggleButtons: () => { if (activePivot) handleUpdatePivotLayout(activePivot.id, { showButtons: activePivot.showButtons === false }); },
    onToggleFieldHeaders: () => { if (activePivot) handleUpdatePivotLayout(activePivot.id, { showFieldHeaders: activePivot.showFieldHeaders === false }); },
    onUpdateLayout: (patch: Partial<Omit<PivotTableDocument, 'id' | 'extent'>>) => {
      if (activePivot) handleUpdatePivotLayout(activePivot.id, patch);
    },
  });
  pivotLatest.current = {
    onRename: handlePivotRename,
    onOpenOptions: () => { if (activePivot) setPivotOptionsOpen(true); },
    onOpenFieldSettings: handleOpenPivotFieldSettings,
    onExpandField: () => handlePivotExpandCollapse(true),
    onCollapseField: () => handlePivotExpandCollapse(false),
    onRefresh: handlePivotRefresh,
    onRefreshAll: handlePivotRefreshAll,
    onOpenChangeSource: handleOpenChangePivotSource,
    onClear: handlePivotClear,
    onSelectEntire: handlePivotSelectEntire,
    onOpenMove: handleOpenMovePivot,
    onOpenCalculatedField: () => { if (activePivot) setCalculatedFieldDialogOpen(true); },
    onInsertSlicer: () => { if (activePivot) setInsertSlicersOpen(true); },
    onInsertTimeline: () => { if (activePivot) setInsertTimelinesOpen(true); },
    onOpenFilterConnections: () => { if (activePivot) setFilterConnectionsPivotId(activePivot.id); },
    onInsertPivotChart: () => { if (activePivot) handleInsertPivotChart(activePivot.id); },
    onToggleFieldList: () => setPivotFieldListOpen(open => !open),
    onToggleButtons: () => { if (activePivot) handleUpdatePivotLayout(activePivot.id, { showButtons: activePivot.showButtons === false }); },
    onToggleFieldHeaders: () => { if (activePivot) handleUpdatePivotLayout(activePivot.id, { showFieldHeaders: activePivot.showFieldHeaders === false }); },
    onUpdateLayout: (patch: Partial<Omit<PivotTableDocument, 'id' | 'extent'>>) => {
      if (activePivot) handleUpdatePivotLayout(activePivot.id, patch);
    },
  };
  const pivotCallbacks = useMemo(() => ({
    onRename: (name: string) => pivotLatest.current.onRename(name),
    onOpenOptions: () => pivotLatest.current.onOpenOptions(),
    onOpenFieldSettings: () => pivotLatest.current.onOpenFieldSettings(),
    onExpandField: () => pivotLatest.current.onExpandField(),
    onCollapseField: () => pivotLatest.current.onCollapseField(),
    onRefresh: () => pivotLatest.current.onRefresh(),
    onRefreshAll: () => pivotLatest.current.onRefreshAll(),
    onOpenChangeSource: () => pivotLatest.current.onOpenChangeSource(),
    onClear: (mode: 'all' | 'filters') => pivotLatest.current.onClear(mode),
    onSelectEntire: () => pivotLatest.current.onSelectEntire(),
    onOpenMove: () => pivotLatest.current.onOpenMove(),
    onOpenCalculatedField: () => pivotLatest.current.onOpenCalculatedField(),
    onInsertSlicer: () => pivotLatest.current.onInsertSlicer(),
    onInsertTimeline: () => pivotLatest.current.onInsertTimeline(),
    onOpenFilterConnections: () => pivotLatest.current.onOpenFilterConnections(),
    onInsertPivotChart: () => pivotLatest.current.onInsertPivotChart(),
    onToggleFieldList: () => pivotLatest.current.onToggleFieldList(),
    onToggleButtons: () => pivotLatest.current.onToggleButtons(),
    onToggleFieldHeaders: () => pivotLatest.current.onToggleFieldHeaders(),
    onUpdateLayout: (patch: Partial<Omit<PivotTableDocument, 'id' | 'extent'>>) => pivotLatest.current.onUpdateLayout(patch),
  }), []);
  const cfCallbacksRef = useRef({
    onOpenQuickDialog: (_kind: QuickConditionalFormatKind) => {},
    onOpenNewRule: (_preset?: EditRuleInitialPreset) => {},
    onOpenManageRules: () => {},
    onApplyRule: (_input: ConditionalFormatRuleInput) => {},
    onPreviewRule: (_input: ConditionalFormatRuleInput | undefined) => {},
    onClearRules: (_scope: 'selection' | 'sheet' | 'table' | 'pivot') => {},
  });
  cfCallbacksRef.current = {
    onOpenQuickDialog: openQuickCfDialog,
    onOpenNewRule: openNewCfRuleDialog,
    onOpenManageRules: openManageCfRulesDialog,
    onApplyRule: handleApplyCfRule,
    onPreviewRule: setPreviewCfInput,
    onClearRules: handleClearCfRules,
  };
  const cfSelectionExtentsRef = useRef(cfSelectionExtents);
  cfSelectionExtentsRef.current = cfSelectionExtents;
  const conditionalFormattingRibbon = useMemo<ConditionalFormattingRibbonProps>(() => ({
    getAreas: () => cfSelectionExtentsRef.current,
    inTable: inActiveTable,
    inPivot: inActivePivot,
    onOpenQuickDialog: kind => cfCallbacksRef.current.onOpenQuickDialog(kind),
    onOpenNewRule: preset => cfCallbacksRef.current.onOpenNewRule(preset),
    onOpenManageRules: () => cfCallbacksRef.current.onOpenManageRules(),
    onApplyRule: input => cfCallbacksRef.current.onApplyRule(input),
    onPreviewRule: input => cfCallbacksRef.current.onPreviewRule(input),
    onClearRules: scope => cfCallbacksRef.current.onClearRules(scope),
  }), [inActiveTable, inActivePivot]);

  const commentCallbacksRef = useRef({
    onNewOrEditComment: () => handleInsertOrEditComment(),
    onDeleteComment: () => handleDeleteComments(),
    onPreviousComment: () => handleNavigateComment('previous'),
    onNextComment: () => handleNavigateComment('next'),
    onToggleCommentVisible: () => handleToggleCommentVisible(),
    onToggleShowAllComments: () => handleToggleShowAllComments(),
  });
  commentCallbacksRef.current = {
    onNewOrEditComment: () => handleInsertOrEditComment(),
    onDeleteComment: () => handleDeleteComments(),
    onPreviousComment: () => handleNavigateComment('previous'),
    onNextComment: () => handleNavigateComment('next'),
    onToggleCommentVisible: () => handleToggleCommentVisible(),
    onToggleShowAllComments: () => handleToggleShowAllComments(),
  };
  useEffect(() => {
    const validIds = new Set(snapshot.document.sheets.map(item => item.id));
    setWatchEntries(current =>
      current.some(entry => !validIds.has(entry.sheetId))
        ? current.filter(entry => validIds.has(entry.sheetId))
        : current,
    );
    setAuditArrows(current =>
      current.some(arrow => !validIds.has(arrow.from.sheetId) || !validIds.has(arrow.to.sheetId))
        ? current.filter(arrow => validIds.has(arrow.from.sheetId) && validIds.has(arrow.to.sheetId))
        : current,
    );
  }, [snapshot.document.sheets]);

  function handleIgnoreError(target: CellReference, formulaSource: string) {
    const key = `${target.sheetId}:${target.row}:${target.column}`;
    setIgnoredErrors(current => {
      const next = new Map(current);
      next.set(key, formulaSource);
      return next;
    });
    scheduleFocusGrid();
  }

  function handleConvertTextToNumber(target: CellReference, value: number) {
    if (!editing.commit()) return;
    const basis = session.capture();
    const targetSheet = basis.document.sheets.find(s => s.id === target.sheetId);
    if (!targetSheet) return;
    const existing = findCell(targetSheet, target);
    const { quotePrefix: _qp, numberFormat, ...restStyle } = existing?.style ?? {};
    const nextStyle: CellStyle = {
      ...restStyle,
      ...(numberFormat && numberFormat !== '@' ? { numberFormat } : {}),
    };
    const hasStyle = Object.keys(nextStyle).length > 0;
    try {
      assertSheetUnlockedForEdit(
        targetSheet,
        { row: target.row, column: target.column, rows: 1, columns: 1 },
        unlockedRangesForSheet(basis, targetSheet.id),
      );
      const outcome = session.execute({
        kind: 'set-cells',
        label: 'Convert to number',
        edits: [{
          target,
          content: { kind: 'number', value },
          preserveStyle: false,
          ...(hasStyle ? { style: nextStyle } : {}),
        }],
      });
      if (outcome.changed) {
        workbookChanged(true);
      }
      scheduleFocusGrid();
    } catch (error) {
      editing.report(error instanceof Error ? error.message : 'Cannot convert cell to number.');
      scheduleFocusGrid();
    }
  }

  function handleDismissCircularWarning() {
    setCircularWarningOpen(false);
    const nextArrows = traceCircularReferenceArrows(snapshot.document);
    if (nextArrows.length > 0) {
      setAuditArrows(current => {
        const preserved = current.filter(arrow => !arrow.id.startsWith('circular:'));
        const seen = new Set(preserved.map(arrow => arrow.id));
        return [...preserved, ...nextArrows.filter(arrow => !seen.has(arrow.id))];
      });
    }
    scheduleFocusGrid();
  }

  function handleResetIgnoredErrors() {
    setIgnoredErrors(new Map());
  }

  function handleOpenOptionsDialog() {
    setErrorCheckingOpen(false);
    requestAnimationFrame(() => {
      if (root.current?.querySelector('dialog[open]')) return;
      void askOptions('formulas').then(options => {
        if (options) {
          applyOptionsPayload(options);
        }
      });
    });
  }

  function handleEditCellInFormulaBar(target: CellReference) {
    setErrorCheckingOpen(false);
    navigateToAuditRange({
      sheetId: target.sheetId,
      top: target.row,
      left: target.column,
      bottom: target.row,
      right: target.column,
    }, false);
    const cellDoc = findReferencedCell(session.capture().document, target);
    const text = editing.editorText(cellDoc);
    requestAnimationFrame(() => {
      editing.begin(target, 'formula', undefined, false, { start: text.length, end: text.length });
    });
  }

  function navigateToAuditRange(
    area: { readonly sheetId: DocumentId; readonly top: number; readonly left: number; readonly bottom: number; readonly right: number },
    focus = true,
  ) {
    const targetSheet = snapshot.document.sheets.find(item => item.id === area.sheetId && !item.hidden);
    if (!targetSheet) return;
    const next: GridSelection = {
      anchor: { row: area.top, column: area.left },
      end: { row: area.bottom, column: area.right },
      kind: 'cells',
      additional: [],
    };
    setSelections(current => new Map(current).set(targetSheet.id, next));
    if (targetSheet.id !== sheet.id) {
      requestedFocus.current = focus;
      setActiveSheetId(targetSheet.id);
    }
    requestAnimationFrame(() => {
      worksheet.current?.reveal(next.anchor);
      if (focus) worksheet.current?.focus();
    });
  }

  function handleTracePrecedents() {
    if (!editing.commit()) return;
    setAuditArrows(current => tracePrecedentsStep(snapshot.document, activeTarget, current));
    scheduleFocusGrid();
  }

  function handleTraceDependents() {
    if (!editing.commit()) return;
    setAuditArrows(current => traceDependentsStep(snapshot.document, activeTarget, current));
    scheduleFocusGrid();
  }

  function handleRemoveArrows(scope: 'all' | 'precedents' | 'dependents') {
    setAuditArrows(current => removeArrows(current, scope));
    scheduleFocusGrid();
  }

  function handleTraceError(target?: CellReference) {
    if (!editing.commit()) return;
    const resolvedTarget = target ?? activeTarget;
    const traced = traceErrorArrows(snapshot.document, resolvedTarget);
    if (traced.length > 0) {
      setAuditArrows(current => {
        const seen = new Set(current.map(item => item.id));
        const additions = traced.filter(item => !seen.has(item.id));
        return additions.length ? [...current, ...additions] : current;
      });
    }
    scheduleFocusGrid();
  }

  function handleErrorChecking() {
    if (!editing.commit()) return;
    setErrorCheckingOpen(true);
  }

  function handleEvaluateFormula(target?: CellReference) {
    if (!editing.commit()) return;
    setEvaluateFormulaTarget(target ?? activeTarget);
  }

  function handleJumpCircular(entry: CircularReferenceEntry) {
    if (!editing.commit()) return;
    navigateToAuditRange({
      sheetId: entry.target.sheetId,
      top: entry.target.row,
      left: entry.target.column,
      bottom: entry.target.row,
      right: entry.target.column,
    }, true);
  }

  function handleAddWatchConfirm(area: AuditArea) {
    setWatchEntries(current => {
      const existingKeys = new Set(current.map(item => `${item.sheetId}:${item.row}:${item.column}`));
      const additions: WatchEntry[] = [];
      for (let row = area.top; row <= area.bottom; row++) {
        for (let column = area.left; column <= area.right; column++) {
          const key = `${area.sheetId}:${row}:${column}`;
          if (existingKeys.has(key)) continue;
          existingKeys.add(key);
          additions.push({ id: makeId(), sheetId: area.sheetId, row, column });
        }
      }
      return additions.length ? [...current, ...additions] : current;
    });
    setAddWatchOpen(false);
    setWatchWindowOpen(true);
    scheduleFocusGrid();
  }

  function handleAuditJump(links: readonly CrossSheetLink[]) {
    if (links.length === 1) {
      navigateToAuditRange(links[0]!, true);
    } else if (links.length > 1) {
      setAuditJumpTargets(links);
    }
  }

  const auditingCallbacksRef = useRef({
    onTracePrecedents: () => handleTracePrecedents(),
    onTraceDependents: () => handleTraceDependents(),
    onRemoveArrows: (scope: 'all' | 'precedents' | 'dependents') => handleRemoveArrows(scope),
    onErrorChecking: () => handleErrorChecking(),
    onTraceError: () => handleTraceError(),
    onJumpCircular: (entry: CircularReferenceEntry) => handleJumpCircular(entry),
    onEvaluateFormula: () => handleEvaluateFormula(),
    onToggleWatchWindow: () => { setWatchWindowOpen(open => !open); scheduleFocusGrid(); },
  });
  auditingCallbacksRef.current = {
    onTracePrecedents: () => handleTracePrecedents(),
    onTraceDependents: () => handleTraceDependents(),
    onRemoveArrows: scope => handleRemoveArrows(scope),
    onErrorChecking: () => handleErrorChecking(),
    onTraceError: () => handleTraceError(),
    onJumpCircular: entry => handleJumpCircular(entry),
    onEvaluateFormula: () => handleEvaluateFormula(),
    onToggleWatchWindow: () => { setWatchWindowOpen(open => !open); scheduleFocusGrid(); },
  };
  const auditingRibbonProps = useMemo<FormulaAuditingRibbonProps>(() => ({
    hasArrows: auditArrows.length > 0,
    circularReferences,
    watchWindowOpen,
    onTracePrecedents: () => auditingCallbacksRef.current.onTracePrecedents(),
    onTraceDependents: () => auditingCallbacksRef.current.onTraceDependents(),
    onRemoveArrows: scope => auditingCallbacksRef.current.onRemoveArrows(scope),
    onErrorChecking: () => auditingCallbacksRef.current.onErrorChecking(),
    onTraceError: () => auditingCallbacksRef.current.onTraceError(),
    onJumpCircular: entry => auditingCallbacksRef.current.onJumpCircular(entry),
    onEvaluateFormula: () => auditingCallbacksRef.current.onEvaluateFormula(),
    onToggleWatchWindow: () => auditingCallbacksRef.current.onToggleWatchWindow(),
  }), [auditArrows.length, circularReferences, watchWindowOpen]);

  const sheetHasComments = Boolean(sheet.comments?.length);
  const activeHasComment = sheetHasComments && Boolean(findCommentAt(sheet, resolveCommentAnchor(sheet, selection.anchor)));
  const selectionHasComment = sheetHasComments && hasCommentInExtents(sheet, selectedCellExtents());
  const commentsRibbonProps = useMemo<ReviewCommentsRibbonProps>(() => ({
    activeHasComment,
    selectionHasComment,
    sheetHasComments,
    showAllComments,
    editDisabled: !hasSheetPermission(sheet, 'objects'),
    onNewOrEditComment: () => commentCallbacksRef.current.onNewOrEditComment(),
    onDeleteComment: () => commentCallbacksRef.current.onDeleteComment(),
    onPreviousComment: () => commentCallbacksRef.current.onPreviousComment(),
    onNextComment: () => commentCallbacksRef.current.onNextComment(),
    onToggleCommentVisible: () => commentCallbacksRef.current.onToggleCommentVisible(),
    onToggleShowAllComments: () => commentCallbacksRef.current.onToggleShowAllComments(),
  }), [activeHasComment, selectionHasComment, sheetHasComments, showAllComments, sheet]);

  const sheetProtected = isSheetProtected(sheet);
  const workbookProtected = isWorkbookStructureProtected(snapshot.document);
  const protectionRibbonProps = useMemo<ReviewProtectRibbonProps>(() => ({
    sheetProtected,
    workbookProtected,
    onProtectSheet: () => {
      if (!editing.commit()) return;
      if (!isSheetProtected(sheet)) {
        setProtectSheetDialog('protect');
        return;
      }
      if (!sheet.protection?.password) {
        try {
          const basis = session.capture();
          applyStructure(basis, unprotectSheet(basis, sheet.id));
          scheduleFocusGrid();
        } catch (error) { editing.reject(error); }
        return;
      }
      setProtectSheetDialog('unprotect');
    },
    onProtectWorkbook: () => {
      if (!editing.commit()) return;
      if (!isWorkbookStructureProtected(session.active)) {
        setProtectWorkbookDialog('protect');
        return;
      }
      if (!session.active.protection?.password) {
        try {
          const basis = session.capture();
          applyStructure(basis, unprotectWorkbook(basis));
          scheduleFocusGrid();
        } catch (error) { editing.reject(error); }
        return;
      }
      setProtectWorkbookDialog('unprotect');
    },
    onAllowEditRanges: () => {
      if (!editing.commit()) return;
      if (isSheetProtected(sheet)) return;
      setPickedAllowRangeRef(undefined);
      setAllowEditRangesOpen(true);
    },
  }), [sheetProtected, workbookProtected, sheet]);

  const sheetHasInk = (sheet.inkStrokes?.length ?? 0) > 0;
  const workbookHasInk = snapshot.document.sheets.some(s => (s.inkStrokes?.length ?? 0) > 0);
  const sheetInkDeleteDisabled = !hasSheetPermission(sheet, 'objects');
  const workbookInkDeleteDisabled = snapshot.document.sheets.some(
    s => (s.inkStrokes?.length ?? 0) > 0 && !hasSheetPermission(s, 'objects'),
  );
  const reviewInkRibbonProps = useMemo<ReviewInkRibbonProps>(() => ({
    inkHidden,
    sheetHasInk,
    workbookHasInk,
    sheetDeleteDisabled: sheetInkDeleteDisabled,
    workbookDeleteDisabled: workbookInkDeleteDisabled,
    onToggleHideInk: () => {
      setInkHidden(prev => {
        const next = !prev;
        if (next) {
          setSelectedInkIds([]);
          setFormatInkPane(undefined);
          setDrawTool('select');
        }
        return next;
      });
      scheduleFocusGrid();
    },
    onDeleteSheetInk: () => {
      try {
        runInkMutation(() => clearSheetInk(session, sheet.id));
        setSelectedInkIds([]);
        setFormatInkPane(undefined);
      } catch (error) { editing.reject(error); }
      scheduleFocusGrid();
    },
    onDeleteWorkbookInk: () => {
      try {
        runInkMutation(() => clearWorkbookInk(session));
        setSelectedInkIds([]);
        setFormatInkPane(undefined);
      } catch (error) { editing.reject(error); }
      scheduleFocusGrid();
    },
  }), [inkHidden, sheetHasInk, workbookHasInk, sheetInkDeleteDisabled, workbookInkDeleteDisabled, sheet.id]);

  function applyExpandedSelection(
    expanded: ReturnType<typeof expandFloatingGroupRefs>,
    primary: { readonly kind: 'slicer' | 'timeline'; readonly id: DocumentId },
    additive: boolean,
  ) {
    if (primary.kind === 'slicer') expanded.slicerIds.add(primary.id);
    if (primary.kind === 'timeline') expanded.timelineIds.add(primary.id);
    if (!additive) {
      const dIds = [...expanded.drawingIds];
      const cIds = [...expanded.chartIds];
      const iIds = [...expanded.inkIds];
      const sIds = [...expanded.slicerIds];
      const tIds = [...expanded.timelineIds];
      setSelectedDrawingIds(dIds);
      setSelectedChartIds(cIds);
      setSelectedInkIds(iIds);
      setSelectedSlicerIds(sIds);
      setSelectedSlicerId(primary.kind === 'slicer' ? primary.id : sIds.at(-1));
      setSelectedTimelineIds(tIds);
      setSelectedTimelineId(primary.kind === 'timeline' ? primary.id : tIds.at(-1));
      setFormatChartPaneOpen(false);
      setFormatPicturePane(undefined);
      setFormatShapePane(undefined);
      setFormatInkPane(undefined);
      setDrawingCropMode(false);
      return;
    }
    const isAlreadySelected = primary.kind === 'slicer'
      ? selectedSlicerIds.includes(primary.id)
      : selectedTimelineIds.includes(primary.id);
    const toggleSet = (cur: readonly DocumentId[], ids: ReadonlySet<DocumentId>) => {
      if (ids.size === 0) return cur;
      if (isAlreadySelected) return cur.filter(x => !ids.has(x));
      const next = [...cur];
      for (const x of ids) {
        if (!next.includes(x)) next.push(x);
      }
      return next;
    };
    const nextD = toggleSet(selectedDrawingIds, expanded.drawingIds);
    const nextC = toggleSet(selectedChartIds, expanded.chartIds);
    const nextI = toggleSet(selectedInkIds, expanded.inkIds);
    const nextS = toggleSet(selectedSlicerIds, expanded.slicerIds);
    const nextT = toggleSet(selectedTimelineIds, expanded.timelineIds);
    setSelectedDrawingIds(nextD);
    setSelectedChartIds(nextC);
    setSelectedInkIds(nextI);
    setSelectedSlicerIds(nextS);
    setSelectedSlicerId(nextS.at(-1));
    setSelectedTimelineIds(nextT);
    setSelectedTimelineId(nextT.at(-1));
  }

  function handleSelectSlicer(id: DocumentId | undefined, additive = false) {
    if (id === undefined) {
      setSelectedSlicerId(undefined);
      setSelectedSlicerIds([]);
      return;
    }
    const expanded = expandFloatingGroupRefs(snapshot.document, sheet.id, [{ kind: 'slicer', id }]);
    applyExpandedSelection(expanded, { kind: 'slicer', id }, additive);
  }
  function handleSelectTimeline(id: DocumentId | undefined, additive = false) {
    if (id === undefined) {
      setSelectedTimelineId(undefined);
      setSelectedTimelineIds([]);
      return;
    }
    const expanded = expandFloatingGroupRefs(snapshot.document, sheet.id, [{ kind: 'timeline', id }]);
    applyExpandedSelection(expanded, { kind: 'timeline', id }, additive);
  }
  const activeSlicer = selectedSlicerId
    ? snapshot.document.slicers?.find(s => s.id === selectedSlicerId && s.sheetId === sheet.id)
    : undefined;
  const activeTimeline = selectedTimelineId
    ? snapshot.document.timelines?.find(t => t.id === selectedTimelineId && t.sheetId === sheet.id)
    : undefined;
  const slicerRibbonProps = useMemo(() => (
    activeSlicer
      ? {
        slicer: activeSlicer,
        customSlicerStyles: snapshot.document.customSlicerStyles,
        defaultSlicerStyle: snapshot.document.defaultSlicerStyle,
        selectionPaneOpen,
        selectedCount: selectedFloatingRefs.length,
        canGroup: canGroupFloating,
        canRegroup: canRegroupFloating,
        canUngroup: canUngroupFloating,
        snapToGrid: drawingSnapToGrid,
        snapToShape: drawingSnapToShape,
        showGridlines: view.gridlines,
        onUpdate: (patch: Parameters<typeof updateSlicer>[2]) => {
          const basis = session.capture();
          applyStructure(basis, updateSlicer(basis, activeSlicer.id, patch, makeId), undefined, false, patch.pivotIds === undefined);
        },
        onOpenSettings: () => setSlicerSettingsId(activeSlicer.id),
        onOpenConnections: () => setReportConnectionsSlicerId(activeSlicer.id),
        onOpenNewSlicerStyle: () => setSlicerStyleModal({ mode: 'new' }),
        onModifyCustomSlicerStyle: (style: CustomSlicerStyle) => setSlicerStyleModal({ mode: 'modify', initialStyle: style }),
        onDuplicateSlicerStyle: (styleId: SlicerStyleId) => {
          const existing = snapshot.document.customSlicerStyles?.find(cs => cs.id === styleId);
          if (existing) {
            setSlicerStyleModal({ mode: 'duplicate', initialStyle: existing });
          } else {
            const spec = resolveSlicerStyle(styleId, snapshot.document.customSlicerStyles);
            const stripHash = (c?: string) => c && c.startsWith('#') && c.length === 7 ? c.slice(1) : undefined;
            const wFill = stripHash(spec.cardBg);
            const hFill = stripHash(spec.headerBg);
            const sFill = stripHash(spec.selectedBg);
            const sBorder = stripHash(spec.selectedBorder);
            const sText = stripHash(spec.selectedText);
            setSlicerStyleModal({
              mode: 'duplicate',
              initialStyle: {
                id: 'CustomSlicerStyle_Copy',
                name: spec.label,
                elements: {
                  ...(wFill ? { wholeSlicer: { fillRgb: wFill } } : {}),
                  ...(hFill ? { header: { fillRgb: hFill, bold: true } } : {}),
                  ...(sFill ? { selectedItemWithData: { fillRgb: sFill, ...(sBorder ? { borderRgb: sBorder } : {}), ...(sText ? { textRgb: sText } : {}) } } : {}),
                },
              },
            });
          }
        },
        onDeleteCustomSlicerStyle: (styleId: CustomSlicerStyleId) => {
          const basis = session.capture();
          applyStructure(basis, deleteCustomSlicerStyle(basis, styleId), undefined, false, true);
        },
        onSetDefaultSlicerStyle: (styleId: SlicerStyleId) => {
          const basis = session.capture();
          applyStructure(basis, setDefaultSlicerStyle(basis, styleId), undefined, false, true);
        },
        onReorder: (action: Parameters<typeof reorderSlicer>[2]) => {
          const basis = session.capture();
          if (selectedFloatingRefs.length > 1) {
            applyStructure(basis, reorderFloatingObjects(basis, sheet.id, selectedFloatingRefs, action), undefined, false, true);
          } else {
            applyStructure(basis, reorderSlicer(basis, activeSlicer.id, action), undefined, false, true);
          }
        },
        onAlign: handleAlignDrawings,
        onGroup: handleGroupFloating,
        onRegroup: handleRegroupFloating,
        onUngroup: handleUngroupFloating,
        onToggleSnapToGrid: () => setDrawingSnapToGrid(v => !v),
        onToggleSnapToShape: () => setDrawingSnapToShape(v => !v),
        onToggleGridlines: () => ribbonHandlers.onView({ gridlines: !view.gridlines }),
        onToggleSelectionPane: () => setSelectionPaneOpen(open => !open),
        onDelete: () => {
          const basis = session.capture();
          applyStructure(basis, deleteSlicer(basis, activeSlicer.id, makeId));
          setSelectedSlicerId(undefined);
          setSelectedSlicerIds([]);
          scheduleFocusGrid();
        },
        onFocusGrid: scheduleFocusGrid,
      }
      : undefined
  // eslint-disable-next-line react-hooks/exhaustive-deps
  ), [activeSlicer, snapshot.document.customSlicerStyles, snapshot.document.defaultSlicerStyle, selectionPaneOpen, selectedFloatingRefs.length, canGroupFloating, canRegroupFloating, canUngroupFloating, drawingSnapToGrid, drawingSnapToShape, view.gridlines]);
  const timelineRibbonProps = useMemo(() => (
    activeTimeline
      ? {
        timeline: activeTimeline,
        customTimelineStyles: snapshot.document.customTimelineStyles,
        defaultTimelineStyle: snapshot.document.defaultTimelineStyle,
        selectionPaneOpen,
        selectedCount: selectedFloatingRefs.length,
        canGroup: canGroupFloating,
        canRegroup: canRegroupFloating,
        canUngroup: canUngroupFloating,
        snapToGrid: drawingSnapToGrid,
        snapToShape: drawingSnapToShape,
        showGridlines: view.gridlines,
        onUpdate: (patch: Parameters<typeof updateTimeline>[2]) => {
          const basis = session.capture();
          applyStructure(basis, updateTimeline(basis, activeTimeline.id, patch, makeId), undefined, false, patch.pivotIds === undefined);
        },
        onOpenConnections: () => setReportConnectionsTimelineId(activeTimeline.id),
        onOpenNewTimelineStyle: () => setTimelineStyleModal({ mode: 'new' }),
        onModifyCustomTimelineStyle: (style: CustomTimelineStyle) => setTimelineStyleModal({ mode: 'modify', initialStyle: style }),
        onDuplicateTimelineStyle: (styleId: TimelineStyleId) => {
          const existing = snapshot.document.customTimelineStyles?.find(cs => cs.id === styleId);
          if (existing) {
            setTimelineStyleModal({ mode: 'duplicate', initialStyle: existing });
          } else {
            const spec = resolveTimelineStyle(styleId, snapshot.document.customTimelineStyles);
            const stripHash = (c?: string) => c && c.startsWith('#') && c.length === 7 ? c.slice(1) : undefined;
            const wFill = stripHash(spec.cardBg);
            const wBorder = stripHash(spec.cardBorder);
            const hText = stripHash(spec.headerText);
            const bFill = stripHash(spec.selectedBlockBg);
            const bBorder = stripHash(spec.selectedBlockBorder);
            setTimelineStyleModal({
              mode: 'duplicate',
              initialStyle: {
                id: 'CustomTimelineStyle_Copy',
                name: spec.label,
                elements: {
                  ...(wFill || wBorder ? { wholeTimeline: { ...(wFill ? { fillRgb: wFill } : {}), ...(wBorder ? { borderRgb: wBorder } : {}) } } : {}),
                  ...(hText ? { header: { textRgb: hText, bold: true } } : {}),
                  ...(bFill ? { selectedTimeBlock: { fillRgb: bFill, ...(bBorder ? { borderRgb: bBorder } : {}) } } : {}),
                },
              },
            });
          }
        },
        onDeleteCustomTimelineStyle: (styleId: CustomTimelineStyleId) => {
          const basis = session.capture();
          applyStructure(basis, deleteCustomTimelineStyle(basis, styleId), undefined, false, true);
        },
        onSetDefaultTimelineStyle: (styleId: TimelineStyleId) => {
          const basis = session.capture();
          applyStructure(basis, setDefaultTimelineStyle(basis, styleId), undefined, false, true);
        },
        onReorder: (action: Parameters<typeof reorderTimeline>[2]) => {
          const basis = session.capture();
          if (selectedFloatingRefs.length > 1) {
            applyStructure(basis, reorderFloatingObjects(basis, sheet.id, selectedFloatingRefs, action), undefined, false, true);
          } else {
            applyStructure(basis, reorderTimeline(basis, activeTimeline.id, action), undefined, false, true);
          }
        },
        onAlign: handleAlignDrawings,
        onGroup: handleGroupFloating,
        onRegroup: handleRegroupFloating,
        onUngroup: handleUngroupFloating,
        onToggleSnapToGrid: () => setDrawingSnapToGrid(v => !v),
        onToggleSnapToShape: () => setDrawingSnapToShape(v => !v),
        onToggleGridlines: () => ribbonHandlers.onView({ gridlines: !view.gridlines }),
        onToggleSelectionPane: () => setSelectionPaneOpen(open => !open),
        onDelete: () => {
          const basis = session.capture();
          applyStructure(basis, deleteTimeline(basis, activeTimeline.id, makeId));
          setSelectedTimelineId(undefined);
          setSelectedTimelineIds([]);
          scheduleFocusGrid();
        },
        onFocusGrid: scheduleFocusGrid,
      }
      : undefined
  // eslint-disable-next-line react-hooks/exhaustive-deps
  ), [activeTimeline, snapshot.document.customTimelineStyles, snapshot.document.defaultTimelineStyle, selectionPaneOpen, selectedFloatingRefs.length, canGroupFloating, canRegroupFloating, canUngroupFloating, drawingSnapToGrid, drawingSnapToShape, view.gridlines]);
  const sheetSlicers = useMemo(
    () => (snapshot.document.slicers ?? []).filter(s => s.sheetId === sheet.id),
    [snapshot.document.slicers, sheet.id],
  );
  const sheetTimelines = useMemo(
    () => (snapshot.document.timelines ?? []).filter(t => t.sheetId === sheet.id),
    [snapshot.document.timelines, sheet.id],
  );
  const pivotRibbonProps = useMemo(() => (
    activePivot
      ? {
        pivot: activePivot,
        activeField: activePivotField,
        fieldListOpen: pivotFieldListOpen,
        ...pivotCallbacks,
      }
      : undefined
  ), [activePivot, activePivotField, pivotFieldListOpen, pivotCallbacks]);

  const sparklineLatest = useRef({
    onUpdateGroup: (_patch: SparklineGroupPatch) => {},
    onOpenEditGroupData: () => {},
    onOpenEditSingleData: () => {},
    onOpenHiddenEmpty: () => {},
    onOpenDateAxis: () => {},
    onOpenCustomAxis: (_bound: 'min' | 'max') => {},
    onGroup: () => {},
    onUngroup: () => {},
    onClear: (_scope: 'selected' | 'groups') => {},
  });
  sparklineLatest.current = {
    onUpdateGroup: patch => { if (activeSparkline) handleUpdateActiveSparklineGroup(activeSparkline.group.id, patch); },
    onOpenEditGroupData: () => openEditSparklineDataDialog('group'),
    onOpenEditSingleData: () => openEditSparklineDataDialog('single'),
    onOpenHiddenEmpty: () => { if (activeSparkline && editing.commit()) setHiddenEmptySparklineGroupId(activeSparkline.group.id); },
    onOpenDateAxis: () => {
      if (activeSparkline && editing.commit()) {
        setDateAxisSparklineDraft({
          groupId: activeSparkline.group.id,
          dateText: activeSparkline.group.dateAxisRange ?? '',
        });
      }
    },
    onOpenCustomAxis: bound => {
      if (activeSparkline && editing.commit()) {
        setCustomAxisSparklineDraft({
          groupId: activeSparkline.group.id,
          bound,
          initialValue: bound === 'min' ? activeSparkline.group.manualMin : activeSparkline.group.manualMax,
        });
      }
    },
    onGroup: () => handleGroupSparklinesAction(),
    onUngroup: () => handleUngroupSparklinesAction(),
    onClear: scope => handleClearSparklinesAction(scope),
  };
  const sparklineCallbacks = useMemo(() => ({
    onUpdateGroup: (patch: SparklineGroupPatch) => sparklineLatest.current.onUpdateGroup(patch),
    onOpenEditGroupData: () => sparklineLatest.current.onOpenEditGroupData(),
    onOpenEditSingleData: () => sparklineLatest.current.onOpenEditSingleData(),
    onOpenHiddenEmpty: () => sparklineLatest.current.onOpenHiddenEmpty(),
    onOpenDateAxis: () => sparklineLatest.current.onOpenDateAxis(),
    onOpenCustomAxis: (bound: 'min' | 'max') => sparklineLatest.current.onOpenCustomAxis(bound),
    onGroup: () => sparklineLatest.current.onGroup(),
    onUngroup: () => sparklineLatest.current.onUngroup(),
    onClear: (scope: 'selected' | 'groups') => sparklineLatest.current.onClear(scope),
  }), []);
  const sparklineSelectionStats = useMemo(
    () => sparklineSelectionFlags(sheet.sparklineGroups, selectedCellExtents(selection)),
    [sheet.sparklineGroups, selection],
  );
  const sparklineRibbonProps = useMemo<SparklineRibbonProps | undefined>(() => (
    activeSparkline
      ? {
        group: activeSparkline.group,
        canGroup: sparklineSelectionStats.canGroup,
        canUngroup: sparklineSelectionStats.canUngroup,
        ...sparklineCallbacks,
      }
      : undefined
  ), [activeSparkline, sparklineSelectionStats, sparklineCallbacks]);
  const selectedChartData = selectedChart
    ? sheetCharts.find(c => c.chart.id === selectedChart.id)?.data
    : undefined;
  const chartLatest = useRef({
    onSelectElement: (_el: ChartSelectedElement) => {},
    onUpdateChart: (_patch: ChartUpdatePatch) => {},
    onMoveResizeChart: (_placement: Partial<ChartPlacement>) => {},
    onReorderChart: (_action: ChartReorderAction) => {},
    onSwitchRowColumn: () => {},
    onOpenSelectData: () => {},
    onOpenChangeChartType: () => {},
    onOpenMoveChart: () => {},
    onOpenFormatPane: (_el?: ChartSelectedElement) => {},
    onResetToStyle: () => {},
  });
  chartLatest.current = {
    onSelectElement: el => setSelectedChartElement(el),
    onUpdateChart: patch => { if (selectedChart) handleUpdateChart(selectedChart.id, patch); },
    onMoveResizeChart: placement => { if (selectedChart) handleChartPlacement(selectedChart.id, placement); },
    onReorderChart: action => { if (selectedChart) handleReorderChart(selectedChart.id, action); },
    onSwitchRowColumn: () => { if (selectedChart) handleSwitchChartRowColumn(selectedChart.id); },
    onOpenSelectData: () => { if (selectedChart) setSelectDataModal({ chartId: selectedChart.id }); },
    onOpenChangeChartType: () => { if (selectedChart) setChangeTypeChartId(selectedChart.id); },
    onOpenMoveChart: () => { if (selectedChart) setMoveChartId(selectedChart.id); },
    onOpenFormatPane: el => {
      if (el) setSelectedChartElement(el);
      setFormatChartPaneOpen(true);
    },
    onResetToStyle: () => { if (selectedChart) handleResetChartToStyle(selectedChart.id); },
  };
  const chartRibbonCallbacks = useMemo(() => ({
    onSelectElement: (el: ChartSelectedElement) => chartLatest.current.onSelectElement(el),
    onUpdateChart: (patch: ChartUpdatePatch) => chartLatest.current.onUpdateChart(patch),
    onMoveResizeChart: (placement: Partial<ChartPlacement>) => chartLatest.current.onMoveResizeChart(placement),
    onReorderChart: (action: ChartReorderAction) => chartLatest.current.onReorderChart(action),
    onSwitchRowColumn: () => chartLatest.current.onSwitchRowColumn(),
    onOpenSelectData: () => chartLatest.current.onOpenSelectData(),
    onOpenChangeChartType: () => chartLatest.current.onOpenChangeChartType(),
    onOpenMoveChart: () => chartLatest.current.onOpenMoveChart(),
    onOpenFormatPane: (el?: ChartSelectedElement) => chartLatest.current.onOpenFormatPane(el),
    onResetToStyle: () => chartLatest.current.onResetToStyle(),
  }), []);
  const distinctSelectedKinds =
    Number(selectedChartsOnSheet.length > 0) +
    Number(selectedPictures.length > 0) +
    Number(selectedShapes.length > 0 || selectedConnectors.length > 0) +
    Number(selectedInkStrokes.length > 0);
  const isMixedSelection = distinctSelectedKinds >= 2 || selectedChartsOnSheet.length >= 2;

  const chartRibbonProps = useMemo(() => (
    selectedChart && selectedChartData && !isMixedSelection
      ? {
        chart: selectedChart,
        data: selectedChartData,
        theme: session.active.theme,
        selectedElement: selectedChartElement,
        ...chartRibbonCallbacks,
      }
      : undefined
  ), [selectedChart, selectedChartData, session.active.theme, selectedChartElement, chartRibbonCallbacks, isMixedSelection]);
  function handleSelectDrawing(id: DocumentId | undefined, additive = false) {
    if (id === undefined) {
      setSelectedDrawingIds([]);
      setDrawingCropMode(false);
      setFormatPicturePane(undefined);
      return;
    }
    setSelectedSlicerId(undefined);
    setSelectedSlicerIds([]);
    setSelectedTimelineId(undefined);
    setSelectedTimelineIds([]);
    const expanded = expandFloatingGroupRefs(snapshot.document, sheet.id, [{ kind: 'drawing', id }]);
    if (additive) {
      const dSet = new Set(selectedDrawingIds);
      const cSet = new Set(selectedChartIds);
      const iSet = new Set(selectedInkIds);
      const allPresent =
        [...expanded.drawingIds].every(did => dSet.has(did)) &&
        [...expanded.chartIds].every(cid => cSet.has(cid)) &&
        [...expanded.inkIds].every(iid => iSet.has(iid));
      const nextDrawings = allPresent
        ? selectedDrawingIds.filter(did => !expanded.drawingIds.has(did))
        : [...selectedDrawingIds, ...[...expanded.drawingIds].filter(did => !dSet.has(did))];
      const nextCharts = allPresent
        ? selectedChartIds.filter(cid => !expanded.chartIds.has(cid))
        : [...selectedChartIds, ...[...expanded.chartIds].filter(cid => !cSet.has(cid))];
      const nextInk = allPresent
        ? selectedInkIds.filter(iid => !expanded.inkIds.has(iid))
        : [...selectedInkIds, ...[...expanded.inkIds].filter(iid => !iSet.has(iid))];
      const sSet = new Set(selectedSlicerIds);
      const tSet = new Set(selectedTimelineIds);
      const nextSlicers = allPresent
        ? selectedSlicerIds.filter(sid => !expanded.slicerIds.has(sid))
        : [...selectedSlicerIds, ...[...expanded.slicerIds].filter(sid => !sSet.has(sid))];
      const nextTimelines = allPresent
        ? selectedTimelineIds.filter(tid => !expanded.timelineIds.has(tid))
        : [...selectedTimelineIds, ...[...expanded.timelineIds].filter(tid => !tSet.has(tid))];
      if (nextDrawings.length + nextCharts.length + nextInk.length + nextSlicers.length + nextTimelines.length === 0) return;
      setSelectedDrawingIds(nextDrawings);
      setSelectedChartIds(nextCharts);
      setSelectedInkIds(nextInk);
      setSelectedSlicerIds(nextSlicers);
      setSelectedSlicerId(nextSlicers.at(-1));
      setSelectedTimelineIds(nextTimelines);
      setSelectedTimelineId(nextTimelines.at(-1));
      setDrawingCropMode(false);
      return;
    }
    setSelectedDrawingIds([...expanded.drawingIds]);
    setSelectedChartIds([...expanded.chartIds]);
    setSelectedInkIds([...expanded.inkIds]);
    setSelectedSlicerIds([...expanded.slicerIds]);
    setSelectedSlicerId([...expanded.slicerIds].at(-1));
    setSelectedTimelineIds([...expanded.timelineIds]);
    setSelectedTimelineId([...expanded.timelineIds].at(-1));
    if (expanded.chartIds.size === 0) setFormatChartPaneOpen(false);
    if (expanded.inkIds.size === 0) setFormatInkPane(undefined);
    if (!selectedDrawingSet.has(id)) setDrawingCropMode(false);
  }

  const pictureLatest = useRef({
    onToggleCrop: () => {},
    onToggleSnapToGrid: () => {},
    onToggleSnapToShape: () => {},
    onToggleGridlines: () => {},
    onAlignPicture: (_alignment: DrawingAlignAction) => {},
    onRotatePictures: (_action: DrawingRotateAction) => {},
    onGroupPictures: () => {},
    onRegroupPictures: () => {},
    onUngroupPictures: () => {},
    onUpdateStyle: (_patch: PictureStylePatch) => {},
    onUpdatePlacement: (_patch: Partial<DrawingPlacement>) => {},
    onResetPicture: (_resetSize?: boolean) => {},
    onReorderPicture: (_action: DrawingReorderAction) => {},
    onOpenAltText: () => {},
    onChangePictureFile: (_file: File) => {},
    onOpenCompressDialog: () => {},
    onOpenFormatPane: (_category: FormatPictureCategory, _section?: FormatPictureSection) => {},
  });
  pictureLatest.current = {
    onToggleCrop: () => { setDrawingCropMode(current => !current); },
    onToggleSnapToGrid: () => { setDrawingSnapToGrid(current => !current); },
    onToggleSnapToShape: () => { setDrawingSnapToShape(current => !current); },
    onToggleGridlines: () => { onView({ gridlines: !view.gridlines }); },
    onAlignPicture: (alignment: DrawingAlignAction) => { handleAlignDrawings(alignment); },
    onRotatePictures: (action: DrawingRotateAction) => { handleRotateDrawings(action); },
    onGroupPictures: () => { handleGroupFloating(); },
    onRegroupPictures: () => { handleRegroupFloating(); },
    onUngroupPictures: () => { handleUngroupFloating(); },
    onUpdateStyle: (patch: PictureStylePatch) => { if (selectedPicture) handleUpdatePictureStyle(selectedPicture.id, patch); },
    onUpdatePlacement: (patch: Partial<DrawingPlacement>) => { if (selectedPicture) handleDrawingPlacement(selectedPicture.id, patch); },
    onResetPicture: (resetSize?: boolean) => { if (selectedPicture) handleResetPicture(selectedPicture.id, resetSize); },
    onReorderPicture: (action: DrawingReorderAction) => { if (selectedPicture) handleReorderDrawing(selectedPicture.id, action); },
    onOpenAltText: () => { if (selectedPicture) handleOpenFormatPicturePane('sizeProps', 'altText'); },
    onChangePictureFile: (file: File) => { if (selectedPicture) void handleChangePictureFile(selectedPicture.id, file); },
    onOpenCompressDialog: () => { if (selectedPicture) setCompressDialogDrawingId(selectedPicture.id); },
    onOpenFormatPane: (category: FormatPictureCategory, section?: FormatPictureSection) => {
      if (selectedPicture) handleOpenFormatPicturePane(category, section);
    },
  };
  const pictureRibbonCallbacks = useMemo(() => ({
    onToggleCrop: () => pictureLatest.current.onToggleCrop(),
    onToggleSnapToGrid: () => pictureLatest.current.onToggleSnapToGrid(),
    onToggleSnapToShape: () => pictureLatest.current.onToggleSnapToShape(),
    onToggleGridlines: () => pictureLatest.current.onToggleGridlines(),
    onAlignPicture: (alignment: DrawingAlignAction) => pictureLatest.current.onAlignPicture(alignment),
    onRotatePictures: (action: DrawingRotateAction) => pictureLatest.current.onRotatePictures(action),
    onGroupPictures: () => pictureLatest.current.onGroupPictures(),
    onRegroupPictures: () => pictureLatest.current.onRegroupPictures(),
    onUngroupPictures: () => pictureLatest.current.onUngroupPictures(),
    onUpdateStyle: (patch: PictureStylePatch) => pictureLatest.current.onUpdateStyle(patch),
    onUpdatePlacement: (patch: Partial<DrawingPlacement>) => pictureLatest.current.onUpdatePlacement(patch),
    onResetPicture: (resetSize?: boolean) => pictureLatest.current.onResetPicture(resetSize),
    onReorderPicture: (action: DrawingReorderAction) => pictureLatest.current.onReorderPicture(action),
    onOpenAltText: () => pictureLatest.current.onOpenAltText(),
    onChangePictureFile: (file: File) => pictureLatest.current.onChangePictureFile(file),
    onOpenCompressDialog: () => pictureLatest.current.onOpenCompressDialog(),
    onOpenFormatPane: (category: FormatPictureCategory, section?: FormatPictureSection) =>
      pictureLatest.current.onOpenFormatPane(category, section),
  }), []);
  const pictureRibbonProps = useMemo<PictureFormatRibbonProps | undefined>(() => (
    selectedPicture && !isMixedSelection
      ? {
        picture: selectedPicture,
        mediaAsset: selectedPictureAsset,
        selectedCount: selectedPictures.length,
        cropMode: drawingCropMode,
        snapToGrid: drawingSnapToGrid,
        snapToShape: drawingSnapToShape,
        showGridlines: view.gridlines,
        canGroup: canGroupFloating,
        canRegroup: canRegroupFloating,
        canUngroup: canUngroupFloating,
        selectionPaneOpen,
        onToggleSelectionPane: handleToggleSelectionPane,
        ...pictureRibbonCallbacks,
      }
      : undefined
  ), [
    selectedPicture,
    isMixedSelection,
    selectedPictureAsset,
    selectedPictures.length,
    drawingCropMode,
    drawingSnapToGrid,
    drawingSnapToShape,
    view.gridlines,
    canGroupFloating,
    canRegroupFloating,
    canUngroupFloating,
    selectionPaneOpen,
    pictureRibbonCallbacks,
  ]);

  useEffect(() => {
    if (editPointsDrawingId && (selectedDrawingIds.length !== 1 || selectedDrawingIds[0] !== editPointsDrawingId)) {
      setEditPointsDrawingId(undefined);
    }
  }, [editPointsDrawingId, selectedDrawingIds]);

  const shapeLatest = useRef({
    onSelectShapeTool: (_item: ShapeGalleryItem) => {},
    onChangeShapePreset: (_preset: ShapePreset) => {},
    onToggleEditPoints: () => {},
    onUpdateShapeStyle: (_patch: ShapeStylePatch) => {},
    onSetShapePictureFill: (_file: File) => {},
    onUpdateConnector: (_patch: ConnectorPatch) => {},
    onUpdatePlacement: (_patch: Partial<DrawingPlacement>) => {},
    onReorderDrawing: (_action: DrawingReorderAction) => {},
    onToggleSelectionPane: () => {},
    onToggleSnapToGrid: () => {},
    onToggleSnapToShape: () => {},
    onToggleGridlines: () => {},
    onAlignDrawings: (_alignment: DrawingAlignAction) => {},
    onRotateDrawings: (_action: DrawingRotateAction) => {},
    onGroupDrawings: () => {},
    onRegroupDrawings: () => {},
    onUngroupDrawings: () => {},
    onOpenAltText: () => {},
  });
  const primaryShapeDrawing = selectedDrawings.length > 0 && !allSelectedArePictures ? selectedDrawings.at(-1) : undefined;
  const activeShapeForRibbon = selectedShapes.at(-1);
  const activeConnectorForRibbon = selectedConnectors.at(-1);
  const formatShapeTarget = activeShapeForRibbon ?? activeConnectorForRibbon;
  useEffect(() => {
    if (!formatShapeTarget) setFormatShapePane(undefined);
  }, [formatShapeTarget]);
  shapeLatest.current = {
    onSelectShapeTool: item => handleSelectShapeTool(item),
    onChangeShapePreset: preset => handleChangeSelectedShapePreset(preset),
    onToggleEditPoints: () => {
      if (activeShapeForRibbon) {
        setEditPointsDrawingId(cur => (cur === activeShapeForRibbon.id ? undefined : activeShapeForRibbon.id));
      }
    },
    onUpdateShapeStyle: patch => handleUpdateSelectedShapesStyle(patch),
    onSetShapePictureFill: file => { void handleSetShapePictureFill(file); },
    onUpdateConnector: patch => { if (activeConnectorForRibbon) handleUpdateConnector(activeConnectorForRibbon.id, patch); },
    onUpdatePlacement: patch => { if (primaryShapeDrawing) handleDrawingPlacement(primaryShapeDrawing.id, patch); },
    onReorderDrawing: action => { if (primaryShapeDrawing) handleReorderDrawing(primaryShapeDrawing.id, action); },
    onToggleSelectionPane: () => handleToggleSelectionPane(),
    onToggleSnapToGrid: () => setDrawingSnapToGrid(c => !c),
    onToggleSnapToShape: () => setDrawingSnapToShape(c => !c),
    onToggleGridlines: () => onView({ gridlines: !view.gridlines }),
    onAlignDrawings: alignment => handleAlignDrawings(alignment),
    onRotateDrawings: action => handleRotateDrawings(action),
    onGroupDrawings: () => handleGroupFloating(),
    onRegroupDrawings: () => handleRegroupFloating(),
    onUngroupDrawings: () => handleUngroupFloating(),
    onOpenAltText: () => { if (primaryShapeDrawing) handleOpenFormatShapePane('sizeProps', 'altText'); },
  };
  const shapeRibbonCallbacks = useMemo(() => ({
    onSelectShapeTool: (item: ShapeGalleryItem) => shapeLatest.current.onSelectShapeTool(item),
    onChangeShapePreset: (preset: ShapePreset) => shapeLatest.current.onChangeShapePreset(preset),
    onToggleEditPoints: () => shapeLatest.current.onToggleEditPoints(),
    onUpdateShapeStyle: (patch: ShapeStylePatch) => shapeLatest.current.onUpdateShapeStyle(patch),
    onSetShapePictureFill: (file: File) => shapeLatest.current.onSetShapePictureFill(file),
    onUpdateConnector: (patch: ConnectorPatch) => shapeLatest.current.onUpdateConnector(patch),
    onUpdatePlacement: (patch: Partial<DrawingPlacement>) => shapeLatest.current.onUpdatePlacement(patch),
    onReorderDrawing: (action: DrawingReorderAction) => shapeLatest.current.onReorderDrawing(action),
    onToggleSelectionPane: () => shapeLatest.current.onToggleSelectionPane(),
    onToggleSnapToGrid: () => shapeLatest.current.onToggleSnapToGrid(),
    onToggleSnapToShape: () => shapeLatest.current.onToggleSnapToShape(),
    onToggleGridlines: () => shapeLatest.current.onToggleGridlines(),
    onAlignDrawings: (alignment: DrawingAlignAction) => shapeLatest.current.onAlignDrawings(alignment),
    onRotateDrawings: (action: DrawingRotateAction) => shapeLatest.current.onRotateDrawings(action),
    onGroupDrawings: () => shapeLatest.current.onGroupDrawings(),
    onRegroupDrawings: () => shapeLatest.current.onRegroupDrawings(),
    onUngroupDrawings: () => shapeLatest.current.onUngroupDrawings(),
    onOpenAltText: () => shapeLatest.current.onOpenAltText(),
    onOpenFormatPane: (category: 'fillLine', section?: 'line') => handleOpenFormatShapePane(category, section),
  }), []);
  const primaryInkForRibbon = selectedInkStrokes.at(-1);
  const primaryInkBounds = useMemo(
    () => (primaryInkForRibbon ? inkSelectionBounds(selectedInkStrokes) : undefined),
    [primaryInkForRibbon, selectedInkStrokes],
  );
  const shapeRibbonProps = useMemo<ShapeFormatRibbonProps | undefined>(() => {
    if (isMixedSelection) {
      const mixedPrimarySize = primaryShapeDrawing
        ? { width: primaryShapeDrawing.placement.width, height: primaryShapeDrawing.placement.height }
        : primaryInkBounds
          ? { width: primaryInkBounds.width, height: primaryInkBounds.height }
          : selectedChartsOnSheet[0]
            ? { width: selectedChartsOnSheet[0].placement.width, height: selectedChartsOnSheet[0].placement.height }
            : { width: 100, height: 100 };
      const mixedId = 'mixed:' + [
        ...selectedChartsOnSheet.map(c => c.id),
        ...selectedDrawings.map(d => d.id),
        ...selectedInkIds,
      ].join(',');
      return {
        primaryId: mixedId,
        primarySize: mixedPrimarySize,
        hasShapeSelected: false,
        hasConnectorSelected: false,
        selectedCount: selectedFloatingRefs.length,
        snapToGrid: drawingSnapToGrid,
        snapToShape: drawingSnapToShape,
        showGridlines: view.gridlines,
        canGroup: canGroupFloating,
        canRegroup: canRegroupFloating,
        canUngroup: canUngroupFloating,
        canRotate: canRotateFloating,
        selectionPaneOpen,
        editPointsActive: false,
        ...(pendingDrawTool && { activeShapeToolId: pendingDrawTool.id }),
        onSelectShapeTool: item => handleSelectShapeTool(item),
        onChangeShapePreset: () => {},
        onToggleEditPoints: () => {},
        onSetShapePictureFill: () => {},
        onUpdateShapeStyle: () => {},
        onUpdateConnector: () => {},
        onUpdatePlacement: patch => {
          if (primaryShapeDrawing) handleDrawingPlacement(primaryShapeDrawing.id, patch);
          else if (primaryInkBounds) handleResizeInkFromRibbon(patch);
          else if (selectedChartsOnSheet[0]) handleChartPlacement(selectedChartsOnSheet[0].id, patch);
        },
        onReorderDrawing: action => handleReorderFloating(action),
        onToggleSelectionPane: handleToggleSelectionPane,
        onToggleSnapToGrid: () => setDrawingSnapToGrid(c => !c),
        onToggleSnapToShape: () => setDrawingSnapToShape(c => !c),
        onToggleGridlines: () => onView({ gridlines: !view.gridlines }),
        onAlignDrawings: alignment => handleAlignDrawings(alignment),
        onRotateDrawings: action => handleRotateDrawings(action),
        onGroupDrawings: () => handleGroupFloating(),
        onRegroupDrawings: () => handleRegroupFloating(),
        onUngroupDrawings: () => handleUngroupFloating(),
        onOpenAltText: () => {
          if (selectedPictures.length > 0 && !activeShapeForRibbon && !activeConnectorForRibbon) {
            handleOpenFormatPicturePane('sizeProps', 'altText');
          } else if (activeShapeForRibbon || activeConnectorForRibbon) {
            handleOpenFormatShapePane('sizeProps', 'altText');
          } else if (primaryInkForRibbon) {
            handleOpenFormatInkPane('sizeProps', 'altText');
          } else if (selectedChartsOnSheet.length > 0) {
            setSelectedChartElement({ kind: 'chartArea' });
            handleOpenFormatChartPane('sizeProps', 'altText');
          }
        },
      };
    }
    if (primaryShapeDrawing) {
      return {
        primaryId: primaryShapeDrawing.id,
        primarySize: {
          width: primaryShapeDrawing.placement.width,
          height: primaryShapeDrawing.placement.height,
        },
        primaryDrawing: primaryShapeDrawing,
        activeShape: activeShapeForRibbon,
        activeConnector: activeConnectorForRibbon,
        hasShapeSelected: selectedShapes.length > 0,
        hasConnectorSelected: selectedConnectors.length > 0,
        selectedCount: selectedDrawings.length,
        snapToGrid: drawingSnapToGrid,
        snapToShape: drawingSnapToShape,
        showGridlines: view.gridlines,
        canGroup: canGroupFloating,
        canRegroup: canRegroupFloating,
        canUngroup: canUngroupFloating,
        canRotate: canRotateFloating,
        selectionPaneOpen,
        editPointsActive: Boolean(editPointsDrawingId && activeShapeForRibbon?.id === editPointsDrawingId),
        ...(pendingDrawTool && { activeShapeToolId: pendingDrawTool.id }),
        onSetDefaultShapeStyle: style => {
          if (!editing.commit()) return;
          const basis = session.capture();
          applyStructure(basis, setDefaultShapeStyle(basis, style), undefined, true);
        },
        ...shapeRibbonCallbacks,
      };
    }
    if (primaryInkForRibbon && primaryInkBounds) {
      return {
        primaryId: primaryInkForRibbon.id,
        primarySize: { width: primaryInkBounds.width, height: primaryInkBounds.height },
        activeInk: primaryInkForRibbon,
        hasShapeSelected: false,
        hasConnectorSelected: false,
        selectedCount: selectedInkStrokes.length,
        snapToGrid: drawingSnapToGrid,
        snapToShape: drawingSnapToShape,
        showGridlines: view.gridlines,
        canGroup: canGroupFloating,
        canRegroup: canRegroupFloating,
        canUngroup: canUngroupFloating,
        canRotate: canRotateFloating,
        selectionPaneOpen,
        editPointsActive: false,
        ...(pendingDrawTool && { activeShapeToolId: pendingDrawTool.id }),
        onSelectShapeTool: item => handleSelectShapeTool(item),
        onChangeShapePreset: () => {},
        onToggleEditPoints: () => {},
        onSetShapePictureFill: () => {},
        onUpdateShapeStyle: () => {},
        onUpdateConnector: () => {},
        onUpdateInkOutline: patch => {
          handleUpdateInkStrokes(
            selectedInkStrokes.map(s => ({
              id: s.id,
              patch: {
                ...(patch.colorRgb !== undefined ? { colorRgb: patch.colorRgb, effect: 'solid' as const } : {}),
                ...(patch.width !== undefined ? { width: patch.width } : {}),
                ...(patch.dash !== undefined ? { dash: patch.dash } : {}),
              },
            })),
            'Format Ink Outline',
          );
        },
        onUpdatePlacement: patch => handleResizeInkFromRibbon(patch),
        onReorderDrawing: action => handleReorderInk(selectedInkIds, action),
        onToggleSelectionPane: handleToggleSelectionPane,
        onToggleSnapToGrid: () => setDrawingSnapToGrid(c => !c),
        onToggleSnapToShape: () => setDrawingSnapToShape(c => !c),
        onToggleGridlines: () => onView({ gridlines: !view.gridlines }),
        onAlignDrawings: alignment => handleAlignInk(alignment),
        onRotateDrawings: action => handleRotateInk(action),
        onGroupDrawings: () => handleGroupFloating(),
        onRegroupDrawings: () => handleRegroupFloating(),
        onUngroupDrawings: () => handleUngroupFloating(),
        onOpenAltText: () => handleOpenFormatInkPane('sizeProps', 'altText'),
      };
    }
    return undefined;
  }, [
    primaryShapeDrawing,
    activeShapeForRibbon,
    activeConnectorForRibbon,
    selectedShapes.length,
    selectedConnectors.length,
    selectedDrawings.length,
    drawingSnapToGrid,
    drawingSnapToShape,
    view.gridlines,
    canGroupFloating,
    canRegroupFloating,
    canUngroupFloating,
    canRotateFloating,
    selectionPaneOpen,
    editPointsDrawingId,
    pendingDrawTool,
    shapeRibbonCallbacks,
    primaryInkForRibbon,
    primaryInkBounds,
    selectedInkStrokes,
    selectedInkIds,
    isMixedSelection,
    selectedChartsOnSheet,
    selectedDrawings,
    selectedFloatingRefs.length,
  ]);
  const drawCallbacksRef = useRef({
    onSelectTool: (_tool: DrawRibbonProps['activeTool']) => {},
    onSelectPenSlot: (_slotId: string) => {},
    onUpdatePenSlot: (_slotId: string, _patch: Parameters<DrawRibbonProps['onUpdatePenSlot']>[1]) => {},
  });
  drawCallbacksRef.current = {
    onSelectTool: tool => {
      setPendingDrawTool(undefined);
      setSelectObjectsMode(false);
      if (tool !== 'select') {
        setInkHidden(false);
        setSelectedInkIds([]);
        setSelectedDrawingIds([]);
        setSelectedChartIds([]);
        setSelectedSlicerId(undefined);
        setSelectedSlicerIds([]);
        setSelectedTimelineId(undefined);
        setSelectedTimelineIds([]);
      }
      setDrawTool(tool);
    },
    onSelectPenSlot: slotId => {
      const slot = penSlots.find(s => s.id === slotId);
      if (!slot) return;
      setPendingDrawTool(undefined);
      setSelectObjectsMode(false);
      setInkHidden(false);
      setSelectedInkIds([]);
      setSelectedDrawingIds([]);
      setSelectedChartIds([]);
      setActivePenSlotId(slotId);
      setDrawTool(slot.tool);
    },
    onUpdatePenSlot: (slotId, patch) => {
      setPenSlots(cur => cur.map(s => (s.id === slotId ? { ...s, ...patch } : s)));
    },
  };
  const drawRibbonProps = useMemo<DrawRibbonProps>(() => ({
    activeTool: drawTool,
    activePenSlotId,
    penSlots,
    onSelectTool: tool => drawCallbacksRef.current.onSelectTool(tool),
    onSelectPenSlot: slotId => drawCallbacksRef.current.onSelectPenSlot(slotId),
    onUpdatePenSlot: (slotId, patch) => drawCallbacksRef.current.onUpdatePenSlot(slotId, patch),
  }), [drawTool, activePenSlotId, penSlots]);

  const dataValidationCallbacksRef = useRef({
    onOpenDialog: () => {},
    onCircleInvalid: () => {},
    onClearCircles: () => {},
  });
  dataValidationCallbacksRef.current = {
    onOpenDialog: openDataValidationDialog,
    onCircleInvalid: handleCircleInvalidData,
    onClearCircles: handleClearValidationCircles,
  };
  const dataValidationCirclesVisible = validationCircleSheets.has(sheet.id);
  const dataValidationRibbonProps = useMemo(() => ({
    circlesVisible: dataValidationCirclesVisible,
    onOpenDialog: () => dataValidationCallbacksRef.current.onOpenDialog(),
    onCircleInvalid: () => dataValidationCallbacksRef.current.onCircleInvalid(),
    onClearCircles: () => dataValidationCallbacksRef.current.onClearCircles(),
  }), [dataValidationCirclesVisible]);

  const handleExitDrawTab = useCallback(() => setDrawTool('select'), []);
  const toggleSelectionPaneRef = useRef(handleToggleSelectionPane);
  toggleSelectionPaneRef.current = handleToggleSelectionPane;
  const stableToggleSelectionPane = useCallback(() => toggleSelectionPaneRef.current(), []);
  const toggleSelectObjectsRef = useRef(handleToggleSelectObjects);
  toggleSelectObjectsRef.current = handleToggleSelectObjects;
  const stableToggleSelectObjects = useCallback(() => toggleSelectObjectsRef.current(), []);
  const activeCell = findCell(sheet, selection.anchor);
  const activeCellRef = useRef(activeCell);
  activeCellRef.current = activeCell;
  const getActiveCell = useCallback(() => activeCellRef.current, []);
  const activeStyle = resolvedCellStyle(sheet, selection.anchor, activeCell);
  const hasRichDraft = Boolean(
    editing.draft && (editing.draft.formatted || editing.draft.runs?.length || editing.draft.typingStyle),
  );
  const runPresentation = useMemo(
    () => (hasRichDraft ? editing.richPresentation() : undefined),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [hasRichDraft, editing.draft],
  );
  const ribbonFontMixed = useMemo(() => {
    const mixed = runPresentation?.mixed;
    if (!mixed) return undefined;
    return mixed.fontFamily || mixed.fontSize || mixed.bold || mixed.italic ||
      mixed.underline || mixed.strikethrough || mixed.textRgb || mixed.script
      ? mixed
      : undefined;
  }, [runPresentation]);
  const ribbonStyle = useMemo(() => {
    if (runPresentation) return { ...activeStyle, ...runPresentation.style };
    const activeShape = selectedShapes.at(-1);
    if (!activeShape) return activeStyle;
    const effective = shapeTextSelection && shapeTextSelection.drawingId === activeShape.id
      ? getEffectiveStyleAtRange(
        shapeTextSelection.text,
        activeShape.textRuns,
        activeShape.textStyle,
        shapeTextSelection.start,
        shapeTextSelection.end,
      )
      : (activeShape.textStyle ?? {});
    const align = effective.align ?? (activeShape.preset === 'textBox' ? 'left' : 'center');
    const vAlign = effective.verticalAlign ?? (activeShape.preset === 'textBox' ? 'top' : 'middle');
    return {
      ...activeStyle,
      ...(effective.fontFamily !== undefined && { fontFamily: effective.fontFamily }),
      ...(effective.fontSize !== undefined && { fontSize: effective.fontSize }),
      ...(effective.bold !== undefined && { bold: effective.bold }),
      ...(effective.italic !== undefined && { italic: effective.italic }),
      ...(effective.underline !== undefined && { underline: effective.underline }),
      ...(effective.colorRgb !== undefined && { textRgb: effective.colorRgb }),
      alignment: align,
      verticalAlignment: vAlign === 'middle' ? 'center' : vAlign,
    };
  }, [activeStyle, selectedShapes, shapeTextSelection, runPresentation]);
  const activeMerged = !!mergeAt(sheet, selection.anchor.row, selection.anchor.column);
  const painterMode = painter ? painter.locked ? 'locked' : 'single' : undefined;
  const sheetFrozen = sheet.frozenPanes.rows > 0 || sheet.frozenPanes.columns > 0;

  return (
    <div className="app-shell" ref={root} onKeyDownCapture={event => {
      if ((event.ctrlKey || event.metaKey) && !event.altKey && !(event.target instanceof Element && event.target.closest('dialog[open]'))) {
        const key = event.key.toLowerCase();
        const action: FileAction | undefined = key === 'n' && !event.shiftKey ? 'new' :
          key === 'o' && !event.shiftKey ? 'open' : key === 's' && event.shiftKey ? 'saveAs' :
          key === 's' ? 'save' : key === 'p' && !event.shiftKey ? 'print' :
          key === 'w' && !event.shiftKey ? 'close' : undefined;
        if (action) {
          event.preventDefault();
          event.stopPropagation();
          void runFileAction(action);
          return;
        }
      }
      if (event.key === 'Escape' && (painter || borderTool) && !(event.target instanceof Element && event.target.closest('dialog, [popover]:popover-open, [role="menu"]'))) {
        event.preventDefault();
        event.stopPropagation();
        setBrush(undefined);
        setBorderTool(undefined);
        editing.clearStatus();
      }
    }}>
      <OfflineStatus dirty={session.isDirty} onSaveRecovery={saveRecoveryBeforeUpdate} showMenu={false} />
      <header className="title-bar" inert={backstageOpen || !!workspaceConflict}>
        <span className="brand-mark" aria-hidden="true"><svg viewBox="0 0 20 20" width="16" height="16" fill="none"
          stroke="currentColor" strokeWidth="1.4"><rect x="3" y="3" width="14" height="14" rx="1" /><path d="M3 8h14M3 12h14M8 3v14" /></svg></span>
        <div className="quick-access" role="group" aria-label="Quick Access">
          <button type="button" className="icon-button" aria-label="Save" title="Save (Ctrl+S)"
            disabled={!preferencesReady || fileBusy || !!workspaceConflict} onClick={() => { void runFileAction('save'); }}>
            <ShellIcon icon="save" />
          </button>
          <button type="button" className="icon-button" aria-label="Undo" title={session.canUndo ? 'Undo' : 'Nothing to undo'}
            disabled={!session.canUndo} onClick={() => moveHistory(true)}><ShellIcon icon="undo" /></button>
          <button type="button" className="icon-button" aria-label="Redo" title={session.canRedo ? 'Redo' : 'Nothing to redo'}
            disabled={!session.canRedo} onClick={() => moveHistory(false)}><ShellIcon icon="redo" /></button>
        </div>
        <span className="workbook-title">{activeFile.name}{session.isDirty ? ' *' : ''}</span>
        <span className="product-title">ExcelLight Web</span>
      </header>

      <Ribbon inert={backstageOpen || !!workspaceConflict} fileBackstageOpen={backstageOpen} onFileBackstage={ribbonHandlers.onFileBackstage} onFocusGrid={ribbonHandlers.onFocusGrid}
        isChartSheet={activeIsChartSheet}
        onAlign={ribbonHandlers.onAlign} onMerge={ribbonHandlers.onMerge} merged={activeMerged} borders={ribbonBorders}
        getCell={getActiveCell} style={ribbonStyle} fontMixed={ribbonFontMixed}
        defaultFontFamily={snapshot.document.defaultFontFamily}
        defaultFontSize={snapshot.document.defaultFontSize}
        onNumberFormat={ribbonHandlers.onNumberFormat} onAppearance={ribbonHandlers.onAppearance}
        onStepFontSize={ribbonHandlers.onStepFontSize} onAppearanceError={ribbonHandlers.onAppearanceError} onFormatDialog={ribbonHandlers.onFormatDialog}
        painter={painterMode} onPainter={ribbonHandlers.onPainter} view={view} onView={ribbonHandlers.onView}
        onEdit={ribbonHandlers.onEdit} hasRichClipboard={editing.clipboardRange !== null || editing.hasExternalHtmlClipboard} isExternalClipboard={editing.clipboardRange === null && editing.hasExternalHtmlClipboard} canPaste={editing.canPaste} onPasteSpecial={ribbonHandlers.onPasteSpecial} onStructure={ribbonHandlers.onStructure}
        selectionLocked={(resolvedCellStyle(sheet, selection.anchor)?.locked) !== false}
        onToggleLockCell={() => {
          const currentlyLocked = resolvedCellStyle(sheet, selection.anchor)?.locked !== false;
          runAppearance({ locked: !currentlyLocked }, true);
        }}
        {...(sheet.tabColor !== undefined && { activeTabColor: sheet.tabColor })}
        onTabColor={color => {
          if (!python.barrier() || !editing.commit()) return;
          try {
            const basis = session.capture();
            applyStructure(basis, setSheetTabColor(basis, sheet.id, color));
          } catch (error) { editing.reject(error); }
          scheduleFocusGrid();
        }}
        onOpenTabColorPicker={() => setTabColorPickerSheetId(sheet.id)}
        hasHiddenSheets={hiddenSheetCount > 0}
        calculationMode={calculation.mode} onCalculationMode={ribbonHandlers.onCalculationMode} pythonOpen={pythonOpen}
        onPython={ribbonHandlers.onPython} onCalculate={ribbonHandlers.onCalculate}
        recentFunctions={recentFunctions} onInsertFunction={ribbonHandlers.onInsertFunction}
        onOpenInsertFunctionDialog={ribbonHandlers.onOpenInsertFunctionDialog}
        onZoomToSelection={ribbonHandlers.onZoomToSelection} onZoomDialog={ribbonHandlers.onZoomDialog}
        frozen={sheetFrozen} onFreeze={ribbonHandlers.onFreeze} activeTable={activeTable}
        onTableRename={ribbonHandlers.onTableRename} onTableResize={ribbonHandlers.onTableResize}
        onTableChangeDesign={ribbonHandlers.onTableChangeDesign}
        customTableStyles={session.active.customTableStyles}
        customCellStyles={session.active.customCellStyles}
        defaultTableStyle={session.active.defaultTableStyle}
        onApplyAndClearStyle={(style: TableStyleId) => {
          if (!activeTable) return;
          try {
            const basis = session.capture();
            applyStructure(basis, applyTableStyleAndClearFormatting(basis, activeTable.id, style));
          } catch (error) {
            editing.reject(error);
          }
        }}
        onOpenNewTableStyle={() => setTableStyleDialog({ mode: 'new' })}
        onOpenNewPivotStyle={() => setPivotStyleDialog({ mode: 'new' })}
        customPivotStyles={snapshot.document.customPivotStyles}
        defaultPivotStyle={snapshot.document.defaultPivotStyle}
        onModifyCustomPivotStyle={(style: CustomPivotStyle) => setPivotStyleDialog({ mode: 'modify', initialStyle: style })}
        onDuplicatePivotStyle={(styleId: PivotStyleId) => {
          const cloned = clonePivotStyleToCustom(
            styleId,
            'CustomPivotStyle_dup' as CustomPivotStyleId,
            styleId.startsWith('CustomPivotStyle_')
              ? (snapshot.document.customPivotStyles?.find(s => s.id === styleId)?.name ?? 'Pivot Style')
              : styleId,
            snapshot.document.theme,
            snapshot.document.customTableStyles,
            snapshot.document.customPivotStyles,
          );
          setPivotStyleDialog({ mode: 'duplicate', initialStyle: cloned });
        }}
        onDeleteCustomPivotStyle={(styleId: CustomPivotStyleId) => {
          try {
            const basis = session.capture();
            applyStructure(basis, deleteCustomPivotStyle(basis, styleId, makeId));
          } catch (error) {
            editing.reject(error);
          }
        }}
        onSetDefaultPivotStyle={(styleId: PivotStyleId) => {
          try {
            const basis = session.capture();
            applyStructure(basis, setDefaultPivotStyle(basis, styleId));
          } catch (error) {
            editing.reject(error);
          }
        }}
        onOpenNewCellStyle={() => setCellStyleDialog({ mode: 'new' })}
        onModifyCustomStyle={(style: CustomTableStyle) => setTableStyleDialog({ mode: 'modify', initialStyle: style })}
        onDuplicateTableStyle={(styleId: TableStyleId) => {
          const elements = builtInStyleToCustomElements(styleId, session.active.theme, session.active.customTableStyles);
          setTableStyleDialog({
            mode: 'duplicate',
            initialStyle: {
              id: 'CustomTableStyle_dup' as CustomTableStyleId,
              name: '',
              elements,
            },
          });
        }}
        onDeleteCustomStyle={(styleId: CustomTableStyleId) => {
          try {
            const basis = session.capture();
            applyStructure(basis, deleteCustomTableStyle(basis, styleId));
          } catch (error) {
            editing.reject(error);
          }
        }}
        onSetDefaultTableStyle={(styleId: TableStyleId) => {
          try {
            const basis = session.capture();
            applyStructure(basis, setDefaultTableStyle(basis, styleId));
          } catch (error) {
            editing.reject(error);
          }
        }}
        onFormatAsTable={(styleId: TableStyleId) => {
          if (activeTable) {
            try {
              const basis = session.capture();
              applyStructure(basis, changeTableDesign(basis, activeTable.id, { style: styleId }, makeId));
              scheduleFocusGrid();
            } catch (error) {
              editing.reject(error);
            }
          } else {
            pendingTableStyleRef.current = styleId;
            openCreateDialog(true);
          }
        }}
        onApplyCellStyle={(preset: CellStylePreset) => {
          try {
            const basis = session.capture();
            const ranges = selectionAreas(selection).map(a => ({
              sheetId: sheet.id,
              row: a.top,
              column: a.left,
              rows: a.bottom - a.top + 1,
              columns: a.right - a.left + 1,
            }));
            if (ranges.length > 0) {
              const cmd = applyCellStylePreset(basis, ranges, preset);
              session.execute(cmd);
              setSnapshot(session.capture());
            }
          } catch (error) {
            editing.reject(error);
          }
        }}
        onModifyCellStyle={(preset: CellStylePreset) => {
          if (preset.customStyle) {
            setCellStyleDialog({ mode: 'modify', initialStyle: preset.customStyle });
          } else {
            const id = `CustomCellStyle_${Date.now().toString(36)}_mod`;
            setCellStyleDialog({
              mode: 'new',
              initialStyle: cellStylePresetToCustomStyle(preset, id, `${preset.label} Custom`),
            });
          }
        }}
        onDuplicateCellStyle={(preset: CellStylePreset) => {
          const nextNum = (session.active.customCellStyles ?? []).length + 1;
          const id = `CustomCellStyle_${Date.now().toString(36)}_dup`;
          setCellStyleDialog({
            mode: 'duplicate',
            initialStyle: cellStylePresetToCustomStyle(preset, id, `Style ${nextNum}`),
          });
        }}
        onDeleteCustomCellStyle={(styleId: string) => {
          try {
            const basis = session.capture();
            applyStructure(basis, deleteCustomCellStyle(basis, styleId));
          } catch (error) {
            editing.reject(error);
          }
        }}
        onTableClick={ribbonHandlers.onTableClick}
        onPivotTableClick={ribbonHandlers.onPivotTableClick}
        onInsertPivotChart={ribbonHandlers.onInsertPivotChart}
        onInsertChart={ribbonHandlers.onInsertChart}
        onInsertPictureFile={ribbonHandlers.onInsertPictureFile}
        onSelectShapeTool={ribbonHandlers.onSelectShapeTool}
        {...(pendingDrawTool && { activeShapeToolId: pendingDrawTool.id })}
        onRecommendedCharts={ribbonHandlers.onRecommendedCharts}
        onAllCharts={ribbonHandlers.onAllCharts}
        onInsertSparkline={ribbonHandlers.onInsertSparkline}
        onInsertHyperlink={ribbonHandlers.onInsertHyperlink}
        {...(sparklineRibbonProps && { sparklineRibbon: sparklineRibbonProps })}
        {...(chartRibbonProps && { chartRibbon: chartRibbonProps })}
        {...(pictureRibbonProps && { pictureRibbon: pictureRibbonProps })}
        {...(shapeRibbonProps && { shapeRibbon: shapeRibbonProps })}
        drawRibbon={drawRibbonProps}
        pageLayout={pageLayoutRibbonProps}
        onExitDrawTab={handleExitDrawTab}
        selectionPaneOpen={selectionPaneOpen}
        onToggleSelectionPane={stableToggleSelectionPane}
        selectObjectsMode={selectObjectsMode}
        onToggleSelectObjects={stableToggleSelectObjects}
        {...(pivotRibbonProps && { pivotRibbon: pivotRibbonProps })}
        {...(slicerRibbonProps && { slicerRibbon: slicerRibbonProps })}
        {...(timelineRibbonProps && { timelineRibbon: timelineRibbonProps })}
        {...(view.workbookView === 'pageLayout' && headerFooterEdit ? {
          headerFooterRibbon: ((): HeaderFooterRibbonProps => {
            const currentHf: PageHeaderFooter = resolvePageSetup(sheet.pageSetup).headerFooter ?? {};
            const applyHf = (nextHf: PageHeaderFooter) => {
              try {
                const basis = session.capture();
                applyStructure(basis, setPageSetup(basis, sheet.id, { ...sheet.pageSetup, headerFooter: nextHf }), undefined, true);
              } catch (error) { editing.reject(error); }
            };
            return {
              activeBand: headerFooterEdit.band,
              sheetName: sheet.name,
              fileName: activeFile.name,
              userName: preferences.userName,
              differentFirst: !!currentHf.differentFirst,
              differentOddEven: !!currentHf.differentOddEven,
              scaleWithDoc: currentHf.scaleWithDoc !== false,
              alignWithMargins: currentHf.alignWithMargins !== false,
              onSelectPreset: (band: 'header' | 'footer', section: HeaderFooterSection | undefined) => {
                const slotKey =
                  currentHf.differentFirst && headerFooterEdit.pageNumber === 1
                    ? (band === 'header' ? 'firstHeader' : 'firstFooter')
                    : currentHf.differentOddEven && headerFooterEdit.pageNumber % 2 === 0
                      ? (band === 'header' ? 'evenHeader' : 'evenFooter')
                      : (band === 'header' ? 'oddHeader' : 'oddFooter');
                applyHf({ ...currentHf, [slotKey]: section });
              },
              onInsertToken: (token: string) => {
                headerFooterInsertSeq.current += 1;
                setHeaderFooterInsertRequest({ id: headerFooterInsertSeq.current, token });
              },
              onGoToBand: (band: 'header' | 'footer') => {
                setHeaderFooterEdit(prev => prev ? { ...prev, band } : undefined);
              },
              onToggleOption: (option, value) => {
                applyHf({ ...currentHf, [option]: value });
              },
            };
          })(),
        } : {})}
        onFind={ribbonHandlers.onFind}
        onReplace={ribbonHandlers.onReplace}
        onGoTo={openGoTo}
        onGoToSpecial={openGoToSpecial}
        onQuickSelectSpecial={(kind: GoToSpecialKind) => handleApplyGoToSpecial({ kind })}
        definedNames={snapshot.document.names}
        activeSheetId={sheet.id}
        onNameManagerClick={ribbonHandlers.onNameManagerClick}
        onDefineNameClick={ribbonHandlers.onDefineNameClick}
        onApplyNamesClick={ribbonHandlers.onApplyNamesClick}
        onUseInFormula={ribbonHandlers.onUseInFormula}
        onPasteNamesClick={ribbonHandlers.onPasteNamesClick}
        onCreateFromSelectionClick={ribbonHandlers.onCreateFromSelectionClick}
        filter={filterCommands} onSort={ribbonHandlers.onSort} onToggleFilter={ribbonHandlers.onToggleFilter}
        onClearFilter={ribbonHandlers.onClearFilter} onReapplyFilter={ribbonHandlers.onReapplyFilter}
        onFillSeries={ribbonHandlers.onFillSeries}
        onFillJustify={ribbonHandlers.onFillJustify}
        onFlashFill={ribbonHandlers.onFlashFill}
        onRemoveDuplicates={ribbonHandlers.onRemoveDuplicates}
        onTextToColumns={ribbonHandlers.onTextToColumns}
        onDataTable={ribbonHandlers.onDataTable}
        onGoalSeek={ribbonHandlers.onGoalSeek}
        onScenarioManager={ribbonHandlers.onScenarioManager}
        onForecastSheet={ribbonHandlers.onForecastSheet}
        outline={outlineRibbonProps}
        conditionalFormatting={conditionalFormattingRibbon}
        dataValidation={dataValidationRibbonProps}
        comments={commentsRibbonProps}
        protection={protectionRibbonProps}
        reviewInk={reviewInkRibbonProps}
        sheetProtection={sheet.protection}
        auditing={auditingRibbonProps}
      />

      <main className="workbook" aria-label="Workbook" inert={(backstageOpen && !rangePicker) || !!workspaceConflict}>
        {(view.formulaBar || (!activeIsChartSheet && editing.draft?.surface === 'formula')) && <div className={'formula-bar' + (activeIsChartSheet ? ' is-disabled' : '')}>
          <NameBox
            selection={selection}
            matchedName={activeIsChartSheet ? undefined : nameBoxMatchForSelection(snapshot.document, sheet.id, selection)}
            names={navigableNameBoxEntries(snapshot.document, sheet.id)}
            disabled={activeIsChartSheet}
            onSubmit={goTo}
            onSelectName={goTo}
            onError={message => editing.report(message)}
            cancel={() => focusGrid()}
          />
          <span className="formula-symbol" aria-hidden="true">ƒx</span>
          {activeIsChartSheet ? (
            <input
              type="text"
              className="formula-input"
              aria-label="Formula bar"
              disabled
              value=""
              readOnly
            />
          ) : (
            <CellEditor {...editorProps('formula')} />
          )}
        </div>}
        <div className="worksheet-row">
          <div className="worksheet-viewport">
            {activeIsChartSheet ? (
              <ChartSheetView
                ref={chartSheetViewRef}
                document={snapshot.document}
                sheet={sheet}
                chart={sheetCharts[0]?.chart}
                zoom={view.zoom}
                selectedElement={selectedChartElement}
                onSelectElement={setSelectedChartElement}
                onUpdateChart={handleUpdateChart}
                onOpenSelectData={id => setSelectDataModal({ chartId: id })}
                onOpenChangeChartType={id => setChangeTypeChartId(id)}
                onOpenMoveChart={id => setMoveChartId(id)}
                onOpenFormatChartPane={(id, el) => {
                  setSelectedChartIds([id]);
                  if (el) setSelectedChartElement(el);
                  handleOpenFormatChartPane(el && el.kind !== 'chartArea' ? undefined : 'fillLine');
                }}
                onCopyChart={handleCopyChart}
                onResetChartToStyle={handleResetChartToStyle}
                onAdjacentSheet={chooseAdjacent}
                onHorizontalScrollChange={handleChartSheetHorizontalScrollChange}
              />
            ) : (
            <Worksheet
            slicers={sheetSlicers}
            selectedSlicerId={selectedSlicerId}
            selectedSlicerIds={selectedSlicerIds}
            onSelectSlicer={handleSelectSlicer}
            timelines={sheetTimelines}
            selectedTimelineId={selectedTimelineId}
            selectedTimelineIds={selectedTimelineIds}
            onSelectTimeline={handleSelectTimeline}
            onSetTimelineRange={(timelineId, startDate, endDate) => {
              const basis = session.capture();
              applyStructure(basis, setTimelineRange(basis, timelineId, startDate, endDate, makeId));
            }}
            onUpdateTimelineAnchor={(timelineId, anchor) => {
              const basis = session.capture();
              applyStructure(basis, updateTimeline(basis, timelineId, { anchor }, makeId), undefined, true, true);
            }}
            onUpdateTimeline={(timelineId, patch) => {
              const basis = session.capture();
              applyStructure(basis, updateTimeline(basis, timelineId, patch, makeId), undefined, false, patch.pivotIds === undefined);
            }}
            onReorderTimeline={(timelineId, action) => {
              const basis = session.capture();
              if (selectedFloatingRefs.length > 1 && selectedTimelineIds.includes(timelineId)) {
                applyStructure(basis, reorderFloatingObjects(basis, sheet.id, selectedFloatingRefs, action), undefined, true, true);
              } else {
                applyStructure(basis, reorderTimeline(basis, timelineId, action), undefined, true, true);
              }
            }}
            onRefreshTimeline={timelineId => {
              const basis = session.capture();
              const target = basis.document.timelines?.find(t => t.id === timelineId);
              if (target) {
                for (const pid of target.pivotIds) {
                  try { applyStructure(session.capture(), refreshPivotTable(session.capture(), pid, makeId)); } catch { /* ignore */ }
                }
              }
            }}
            onDeleteTimeline={timelineId => {
              const basis = session.capture();
              applyStructure(basis, deleteTimeline(basis, timelineId, makeId));
              setSelectedTimelineId(undefined);
              setSelectedTimelineIds([]);
              scheduleFocusGrid();
            }}
            onOpenTimelineReportConnections={timelineId => setReportConnectionsTimelineId(timelineId)}
            onOpenTimelineAltText={timelineId => openFilterObjectPane('timeline', timelineId, 'altText')}
            onOpenTimelineSizeProperties={timelineId => openFilterObjectPane('timeline', timelineId, 'size')}
            onSetSlicerSelection={(slicerId, items) => {
              const basis = session.capture();
              applyStructure(basis, setSlicerSelection(basis, slicerId, items, makeId));
            }}
            onUpdateSlicerAnchor={(slicerId, anchor) => {
              const basis = session.capture();
              applyStructure(basis, updateSlicer(basis, slicerId, { anchor }, makeId), undefined, true, true);
            }}
            onUpdateSlicer={(slicerId, patch) => {
              const basis = session.capture();
              applyStructure(basis, updateSlicer(basis, slicerId, patch, makeId), undefined, false, patch.pivotIds === undefined);
            }}
            onReorderSlicer={(slicerId, action) => {
              const basis = session.capture();
              if (selectedFloatingRefs.length > 1 && selectedSlicerIds.includes(slicerId)) {
                applyStructure(basis, reorderFloatingObjects(basis, sheet.id, selectedFloatingRefs, action), undefined, true, true);
              } else {
                applyStructure(basis, reorderSlicer(basis, slicerId, action), undefined, true, true);
              }
            }}
            onRefreshSlicer={slicerId => {
              const basis = session.capture();
              const target = basis.document.slicers?.find(s => s.id === slicerId);
              if (!target) return;
              applyStructure(basis, setSlicerSelection(basis, slicerId, target.selectedItems, makeId), undefined, true);
            }}
            onDeleteSlicer={slicerId => {
              const basis = session.capture();
              applyStructure(basis, deleteSlicer(basis, slicerId, makeId));
              setSelectedSlicerId(undefined);
              setSelectedSlicerIds([]);
              scheduleFocusGrid();
            }}
            onOpenSlicerReportConnections={slicerId => setReportConnectionsSlicerId(slicerId)}
            onOpenSlicerSettings={slicerId => setSlicerSettingsId(slicerId)}
            onOpenSlicerAltText={slicerId => openFilterObjectPane('slicer', slicerId, 'altText')}
            customSortLists={preferences.customSortLists}
            onOpenSlicerSizeProperties={slicerId => openFilterObjectPane('slicer', slicerId, 'size')} key={sheet.id} ref={handle => {
            worksheet.current = handle;
            if (handle && requestedFocus.current) {
              handle.focus();
              requestedFocus.current = false;
            }
          }} sheet={sheet} selection={selection} onSelection={setSelection} onAdjacentSheet={chooseAdjacent}
            onHorizontalScrollChange={handleHorizontalScrollChange}
            onFillHandleDrag={handleFillHandleDrag}
            previewFillHandle={handlePreviewFillHandle}
            workbookView={view.workbookView}
            workbookTheme={session.active.theme}
            customTableStyles={session.active.customTableStyles}
            defaultFont={snapshot.document.defaultFontFamily !== undefined || snapshot.document.defaultFontSize !== undefined
              ? { fontFamily: snapshot.document.defaultFontFamily, fontSize: snapshot.document.defaultFontSize }
              : undefined}
            onPageBreakDragCommit={(handle: PageBreakHandle, targetIndex: number) => {
              try {
                if (!editing.commit()) return;
                const basis = session.capture();
                const pagination = computeSheetPagination(sheet, { workbook: session.active });
                if (handle.kind === 'printEdge') {
                  const nextExtent = computeDraggedPrintArea(pagination.printableArea, handle.edge, targetIndex);
                  if (nextExtent) applyStructure(basis, setPrintArea(basis, sheet.id, nextExtent));
                } else {
                  const axis = handle.kind === 'rowBreak' ? 'row' : 'col';
                  const start = axis === 'row' ? pagination.printableArea.row : pagination.printableArea.column;
                  const count = axis === 'row' ? pagination.printableArea.rows : pagination.printableArea.columns;
                  const end = start + count - 1;
                  const toIndex = targetIndex > start && targetIndex <= end ? targetIndex : undefined;
                  applyStructure(basis, movePageBreak(basis, sheet.id, axis, handle.index, toIndex));
                }
              } catch (error) { editing.reject(error); }
            }}
            paintActive={!!painter} onPaint={paint}
            borderTool={borderTool?.mode} borderPen={borderPen(lineStyle, lineColor)} onBeginBorder={beginBorderStroke}
            onExitBorder={() => setBorderTool(undefined)}
            referenceArea={pythonPick?.sheetId === sheet.id ? pythonPick.area :
              editing.draft?.pick?.sheetId === sheet.id ? editing.draft.pick.area : undefined}
            copyArea={editing.clipboardRange && editing.clipboardRange.sheetId === sheet.id ? {
              top: editing.clipboardRange.row,
              left: editing.clipboardRange.column,
              bottom: editing.clipboardRange.row + editing.clipboardRange.rows - 1,
              right: editing.clipboardRange.column + editing.clipboardRange.columns - 1,
            } : undefined}
            marqueeAreas={marqueeAreas.length > 0 ? marqueeAreas : undefined}
            formulaHighlights={sheetFormulaHighlights}
            previewConditionalFormatRule={previewCfRule}
            onReferencePick={modifiers => {
              if (python.wantsReference()) {
                let area: Area | undefined;
                return {
                  update: next => { area = next; setPythonPick({ sheetId: sheet.id, area: next }); },
                  finish: () => {
                    if (area && python.insertReference(sheet, area)) {
                      const anchor = python.context;
                      if (anchor && anchor.sheetId !== sheet.id) {
                        setActiveSheetId(anchor.sheetId);
                        setSelections(current => new Map(current).set(anchor.sheetId,
                          singleSelection({ row: anchor.row, column: anchor.column })));
                      }
                    }
                    setPythonPick(undefined);
                  },
                  cancel: () => setPythonPick(undefined),
                };
              }
              const caret = editorSelection();
              return caret && editing.beginReferencePick(caret, sheet, modifiers);
            }}
            onEdit={beginInline} onShortcut={shortcut} onClipboard={clipboardEvent}
            onStructureMenu={openGridMenu}
            figures={worksheetFigures}
            {...(pendingFigure && { pendingFigure })}
            {...(figureStatus && { figureStatus })}
            onFigurePlacement={(ownerId, placement, original) => { void saveFigurePlacement(ownerId, placement, original); }}
            onFigureDelete={deleteFigurePlacement}
            onFigureCancel={() => setPendingFigureOwner(undefined)}
            document={snapshot.document}
            charts={sheetCharts}
            selectedChartIds={selectedChartIds}
            selectedChartElement={selectedChartElement}
            isMixedSelection={isMixedSelection}
            isSingleMixedGroup={isSingleMixedGroup}
            canRotateFloating={canRotateFloating}
            hasClipboardFloating={floatingClipboard !== undefined}
            {...(chartRangeHandle !== undefined && { chartRangeHandle })}
            onSelectChart={handleSelectChart}
            onSelectChartElement={setSelectedChartElement}
            onChartPlacement={handleChartPlacement}
            onUpdateChart={handleUpdateChart}
            onReorderChart={handleReorderChart}
            onCutChart={handleCutChart}
            onCopyChart={handleCopyChart}
            onCutFloating={() => handleCutFloating()}
            onCopyFloating={() => handleCopyFloating()}
            onPasteFloating={handlePasteFloating}
            onGroupFloating={handleGroupFloating}
            onRegroupFloating={handleRegroupFloating}
            onUngroupFloating={handleUngroupFloating}
            onReorderFloating={action => handleReorderFloating(action)}
            onDeleteFloating={() => handleDeleteFloating()}
            onUpdateFloatingPlacements={handleUpdateFloatingPlacements}
            onChartDelete={handleChartDelete}
            onResetChartToStyle={handleResetChartToStyle}
            onOpenSelectData={id => setSelectDataModal({ chartId: id })}
            onOpenChangeChartType={id => setChangeTypeChartId(id)}
            onOpenMoveChart={id => setMoveChartId(id)}
            onOpenChartAltText={id => {
              setSelectedChartIds([id]);
              setSelectedDrawingIds([]);
              setSelectedInkIds([]);
              setDrawingCropMode(false);
              setSelectedChartElement({ kind: 'chartArea' });
              handleOpenFormatChartPane('sizeProps', 'altText');
            }}
            onOpenFormatChartPane={(id, el) => {
              setSelectedChartIds([id]);
              setSelectedDrawingIds([]);
              setSelectedInkIds([]);
              setDrawingCropMode(false);
              if (el) setSelectedChartElement(el);
              handleOpenFormatChartPane(el && el.kind !== 'chartArea' ? undefined : 'fillLine');
            }}
            drawings={sheetDrawings}
            media={snapshot.document.media ?? []}
            selectedDrawingIds={selectedDrawingIds}
            drawingCropMode={drawingCropMode}
            {...(editPointsDrawingId !== undefined && { editPointsDrawingId })}
            onExitEditPoints={() => setEditPointsDrawingId(undefined)}
            {...(autoEditDrawingId !== undefined && { autoEditDrawingId })}
            onConsumedAutoEdit={() => setAutoEditDrawingId(undefined)}
            {...(pendingDrawTool && { pendingDrawTool })}
            selectObjectsMode={selectObjectsMode}
            onSelectDrawings={ids => {
              setSelectedChartIds([]);
              setSelectedSlicerId(undefined);
              setSelectedSlicerIds([]);
              setSelectedTimelineId(undefined);
              setSelectedTimelineIds([]);
              setFormatChartPaneOpen(false);
              setSelectedDrawingIds(ids);
              setSelectObjectsMode(false);
            }}
            onCancelSelectObjects={() => { setSelectObjectsMode(false); focusGrid(); }}
            onCommitDrawTool={handleCommitDrawTool}
            onCancelDrawTool={() => { setPendingDrawTool(undefined); focusGrid(); }}
            drawingSnapToGrid={drawingSnapToGrid}
            drawingSnapToShape={drawingSnapToShape}
            canGroupDrawings={canGroupFloating}
            canRegroupDrawings={canRegroupFloating}
            canUngroupDrawings={canUngroupFloating}
            hasClipboardDrawing={floatingClipboard !== undefined}
            onSelectDrawing={handleSelectDrawing}
            onToggleDrawingCropMode={next => setDrawingCropMode(cur => (next !== undefined ? next : !cur))}
            onDrawingPlacement={handleDrawingPlacement}
            onUpdateDrawingsPlacement={(updates) => handleUpdateFloatingPlacements({ drawings: updates })}
            onUpdatePictureStyle={handleUpdatePictureStyle}
            onUpdateShapeStyle={handleUpdateShapeStyle}
            onUpdateShapeText={handleUpdateShapeText}
            onShapeTextSelectionChange={setShapeTextSelection}
            onUpdateConnector={handleUpdateConnector}
            onResetPicture={handleResetPicture}
            onReorderDrawing={handleReorderDrawing}
            onSetPictureInCell={handleSetPictureInCell}
            onChangePictureFile={(id, file) => { void handleChangePictureFile(id, file); }}
            onGroupDrawings={handleGroupFloating}
            onRegroupDrawings={handleRegroupFloating}
            onUngroupDrawings={handleUngroupFloating}
            onCopyDrawing={handleCopyDrawing}
            onCutDrawing={handleCutDrawing}
            onPasteDrawing={handlePasteFloating}
            onDuplicateDrawing={handleDuplicateDrawing}
            onDeleteDrawing={handleDeleteDrawing}
            onDeleteDrawings={handleDeleteDrawings}
            onOpenPictureAltText={id => {
              const target = (snapshot.document.drawings ?? []).find(item => item.id === id);
              if (!target) return;
              if (!selectedDrawingSet.has(id) || selectedDrawingIds.length !== 1) handleSelectDrawing(id, false);
              if (target.kind === 'picture') handleOpenFormatPicturePane('sizeProps', 'altText');
              else handleOpenFormatShapePane('sizeProps', 'altText');
            }}
            onOpenPictureFormatPane={(id, category, section) => {
              if (!selectedDrawingSet.has(id)) handleSelectDrawing(id, false);
              handleOpenFormatPicturePane(category, section);
            }}
            onEditPoints={id => {
              if (!selectedDrawingSet.has(id) || selectedDrawingIds.length !== 1) handleSelectDrawing(id, false);
              setEditPointsDrawingId(cur => (cur === id ? undefined : id));
            }}
            onOpenDrawingHyperlink={id => {
              if (!editing.commit()) return;
              if (!selectedDrawingSet.has(id)) handleSelectDrawing(id, false);
              setDrawingHyperlinkId(id);
            }}
            onActivateDrawingHyperlink={id => handleActivateDrawingHyperlink(id)}
            onRemoveDrawingHyperlink={id => handleUpdateDrawingMeta(id, { hyperlink: null })}
            onSetDefaultShape={handleSetDefaultShapeFromDrawing}
            onOpenShapeFormatPane={(id, category, section) => {
              if (!selectedDrawingSet.has(id) || selectedDrawingIds.length !== 1) handleSelectDrawing(id, false);
              handleOpenFormatShapePane(category, section);
            }}
            inkStrokes={sheetInkStrokes}
            inkHidden={inkHidden}
            inkActiveTool={drawTool}
            inkActivePenSlot={activePenSlot}
            selectedInkIds={selectedInkIds}
            hasClipboardInk={floatingClipboard !== undefined}
            onSelectInk={handleSelectInk}
            onCommitInkStroke={handleCommitInkStroke}
            onEraseInkStrokes={handleEraseInkStrokes}
            onUpdateInkStrokes={handleUpdateInkStrokes}
            onReorderInk={handleReorderInk}
            onGroupInk={handleGroupInk}
            onUngroupInk={handleUngroupInk}
            onCopyInk={handleCopyInk}
            onCutInk={handleCutInk}
            onPasteInk={handlePasteInk}
            onDuplicateInk={handleDuplicateInk}
            onDeleteInk={handleDeleteInk}
            onOpenFormatInkPane={handleOpenFormatInkPane}
            onExitInkTool={() => { setDrawTool('select'); focusGrid(); }}
            onHeaderFit={(axis, index) => openStructure(`fit-${axis}`, targetHeader(axis, index))}
            onHeaderResize={(axis, index) => {
              if (!hasSheetPermission(sheet, axis === 'row' ? 'formatRows' : 'formatColumns')) return;
              if (!python.barrier() || !editing.commit()) return;
              const captured = session.capture();
              const indexes = indexesFor(targetHeader(axis, index), axis);
              return size => {
                try {
                  const basis = currentAuthoredBasis(captured);
                  applyStructure(basis, changeDimensions(basis, sheet.id, axis, indexes.map(index => ({ index, size }))));
                }
                catch (error) { editing.reject(error); }
              };
            }}
            editor={editing.draft?.surface === 'inline' ? { at: editing.draft.target, input: <CellEditor {...editorProps('inline')} /> } : undefined}
            zoom={view.zoom} headings={view.headings} gridlines={view.gridlines} gridlineColor={view.gridlineColor} showFormulas={view.showFormulas}
            numberSeparatorsKey={numberSeparatorsKey}
            moveAfterEnter={preferences.moveAfterEnter ?? true}
            enterDirection={preferences.enterDirection ?? 'down'}
            staleCells={calculation.stale} calculatingCells={calculatingCells} separator={separator}
            tables={tables}
            rangePicking={rangePicker !== undefined}
            rangePickMode={rangePicker?.axisMode}
            onRangePickFinish={accept => rangePicker?.onDone(accept ? rangePicker.initial : null)}
            onResizeTable={handleTableResize}
            onTotalFunction={handleTotalFunction}
            onFilter={openFilter}
            pivotOverlays={pivotOverlays}
            onPivotToggle={handlePivotToggle}
            onPivotFilter={(pivotId, kind, fieldNames, anchor) => {
              if (!editing.commit()) return;
              setFilterMenu(undefined);
              setPivotFilterMenu({ pivotId, kind, fieldNames, anchor });
            }}
            onPivotDrillDown={handlePivotDrillDown}
            showValidationCircles={validationCircleSheets.has(sheet.id)}
            onCommitValidationValue={handleCommitValidationValue}
            showAllComments={showAllComments}
            previewedComment={previewedComment?.sheetId === sheet.id ? { row: previewedComment.row, column: previewedComment.column } : undefined}
            editingComment={editingComment}
            commentAuthor={(preferences.userName ?? '').trim()}
            onInsertOrEditComment={handleInsertOrEditComment}
            onCommitComment={handleCommitComment}
            onCancelNewComment={handleCancelNewComment}
            onMoveResizeComment={handleMoveResizeComment}
            onActivateHyperlink={handleActivateHyperlink}
            auditArrows={auditArrows}
            onAuditJump={handleAuditJump}
            backgroundErrorChecking={preferences.backgroundErrorChecking ?? true}
            errorIndicatorColor={preferences.errorIndicatorColor ?? '00B050'}
            ignoredErrors={ignoredErrors}
            numberSeparators={editingSeparators}
            onIgnoreError={handleIgnoreError}
            onConvertTextToNumber={handleConvertTextToNumber}
            onEvaluateErrorCell={target => handleEvaluateFormula(target)}
            onEditErrorInFormulaBar={handleEditCellInFormulaBar}
            onOpenErrorOptions={handleOpenOptionsDialog}
            onToggleOutlineGroup={handleToggleOutlineGroup}
            onOutlineLevel={handleOutlineLevel}
          />
            )}
          {!activeIsChartSheet && view.workbookView === 'pageLayout' && (
            <PageLayoutView
              ref={pageLayoutRef}
              workbook={session.active}
              sheet={sheet}
              selection={selection}
              view={{ zoom: view.zoom, headings: view.headings, gridlines: view.gridlines }}
              fileName={activeFile.name}
              userName={preferences.userName}
              locale={locale}
              rulerUnits={preferences.rulerUnits}
              separator={separator}
              inkHidden={inkHidden}
              showAllComments={showAllComments}
              onSelectCell={coord => setSelection(singleSelection(coord))}
              onContextMenuCell={(x, y, coord) => openGridMenu(x, y, undefined, undefined, coord)}
              onFillHandleDrag={handleFillHandleDrag}
              previewFillHandle={handlePreviewFillHandle}
              headerFooterEdit={headerFooterEdit}
              headerFooterInsertRequest={headerFooterInsertRequest}
              onHeaderFooterEditChange={setHeaderFooterEdit}
              onUpdateHeaderFooter={nextHf => {
                try {
                  const basis = session.capture();
                  applyStructure(basis, setPageSetup(basis, sheet.id, { ...sheet.pageSetup, headerFooter: nextHf }), undefined, true);
                } catch (error) { editing.reject(error); }
              }}
              onFocusGrid={scheduleFocusGrid}
              onHorizontalScrollChange={handlePageLayoutHorizontalScrollChange}
            />
          )}
          </div>
          {pythonOpen && <>
            <div className="python-divider" role="separator" aria-label="Resize Python workspace"
              aria-orientation="vertical" aria-valuemin={280} aria-valuemax={720} aria-valuenow={pythonWidth}
              tabIndex={0} onPointerDown={beginPythonResize} onPointerMove={movePythonResize}
              onPointerUp={endPythonResize} onPointerCancel={endPythonResize} onKeyDown={resizePythonKeys} />
            <PythonPanel width={pythonWidth} context={python.context} insertRequest={python.insertRequest}
              status={python.status} pythonInputFresh={pythonInputFresh} {...(pythonBlock && { block: pythonBlock })}
              {...(pythonExecutionState && { execution: pythonExecutionState })}
              {...(pythonResultExecution && { resultExecution: pythonResultExecution })}
              placingFigure={!!pythonBlock && pendingFigureOwner === pythonBlock.id}
              {...(panelFigureStatus && { figureStatus: panelFigureStatus })}
              onDraft={python.receiveDraft} onPickable={python.setPickable}
              automatic={preferences.pythonCalculation === 'automatic'} onHide={hidePython} onRun={requestPythonRun}
              onRunAll={requestPythonRunAll} onStop={pythonExecution.stop}
              onCopy={() => { void copyPythonResult(); }} onInsertValues={insertPythonValues}
              onPlaceFigure={requestFigurePlacement} onSaveImage={() => { void saveFigureImage(); }}
              onRebuildFigure={rebuildFigure} />
          </>}
          {pivotOpen && activePivot && <>
            <div className="python-divider pivot-divider" role="separator" aria-label="Resize PivotTable Fields pane"
              aria-orientation="vertical" aria-valuemin={240} aria-valuemax={560} aria-valuenow={pivotPaneWidth}
              tabIndex={0} onPointerDown={beginPivotResize} onPointerMove={movePivotResize}
              onPointerUp={endPivotResize} onPointerCancel={endPivotResize} onKeyDown={resizePivotKeys} />
            <PivotTableFieldsPane
              width={pivotPaneWidth}
              document={snapshot.document}
              pivot={activePivot}
              makeId={makeId}
              onUpdateLayout={patch => handleUpdatePivotLayout(activePivot.id, patch)}
              onClose={() => { setPivotFieldListOpen(false); scheduleFocusGrid(); }}
              onOpenSettings={request => setFieldSettingsModal({ pivotId: activePivot.id, request })}
            />
          </>}
          {formatChartPaneOpen && selectedChart && selectedChartData && !pivotOpen && <>
            <div className="python-divider pivot-divider" role="separator" aria-label="Resize Format Chart pane"
              aria-orientation="vertical" aria-valuemin={260} aria-valuemax={520} aria-valuenow={formatChartPaneWidth}
              tabIndex={0} onPointerDown={beginFormatChartResize} onPointerMove={moveFormatChartResize}
              onPointerUp={endFormatChartResize} onPointerCancel={endFormatChartResize} onKeyDown={resizeFormatChartKeys} />
            <FormatChartPane
              width={formatChartPaneWidth}
              chart={selectedChart}
              data={selectedChartData}
              selectedElement={selectedChartElement}
              {...(formatChartPaneNav?.tab && { initialTab: formatChartPaneNav.tab })}
              {...(formatChartPaneNav?.section && { initialSection: formatChartPaneNav.section })}
              {...(formatChartPaneNav?.seq !== undefined && { requestSeq: formatChartPaneNav.seq })}
              onSelectElement={setSelectedChartElement}
              onUpdateChart={patch => handleUpdateChart(selectedChart.id, patch)}
              onMoveResizeChart={placement => handleChartPlacement(selectedChart.id, placement)}
              onClose={() => { setFormatChartPaneOpen(false); setFormatChartPaneNav(undefined); scheduleFocusGrid(); }}
            />
          </>}
          {formatPicturePane && selectedPicture && !formatChartPaneOpen && !pivotOpen && <>
            <div className="python-divider pivot-divider" role="separator" aria-label="Resize Format Picture pane"
              aria-orientation="vertical" aria-valuemin={260} aria-valuemax={520} aria-valuenow={formatChartPaneWidth}
              tabIndex={0} onPointerDown={beginFormatChartResize} onPointerMove={moveFormatChartResize}
              onPointerUp={endFormatChartResize} onPointerCancel={endFormatChartResize} onKeyDown={resizeFormatChartKeys} />
            <FormatPicturePane
              width={formatChartPaneWidth}
              picture={selectedPicture}
              initialCategory={formatPicturePane.category}
              {...(formatPicturePane.section && { initialSection: formatPicturePane.section })}
              {...(formatPicturePane.seq !== undefined && { requestSeq: formatPicturePane.seq })}
              onUpdateStyle={patch => handleUpdatePictureStyle(selectedPicture.id, patch)}
              onUpdatePlacement={patch => handleDrawingPlacement(selectedPicture.id, patch)}
              onResetPicture={resetSize => handleResetPicture(selectedPicture.id, resetSize)}
              onClose={() => { setFormatPicturePane(undefined); scheduleFocusGrid(); }}
            />
          </>}
          {formatShapePane && formatShapeTarget && !formatPicturePane && !formatInkPane && !formatChartPaneOpen && !pivotOpen && <>
            <div className="python-divider pivot-divider" role="separator" aria-label="Resize Format Shape pane"
              aria-orientation="vertical" aria-valuemin={260} aria-valuemax={520} aria-valuenow={formatChartPaneWidth}
              tabIndex={0} onPointerDown={beginFormatChartResize} onPointerMove={moveFormatChartResize}
              onPointerUp={endFormatChartResize} onPointerCancel={endFormatChartResize} onKeyDown={resizeFormatChartKeys} />
            <FormatShapePane
              width={formatChartPaneWidth}
              drawing={formatShapeTarget}
              initialCategory={formatShapePane.category}
              {...(formatShapePane.section && { initialSection: formatShapePane.section })}
              {...(formatShapePane.seq !== undefined && { requestSeq: formatShapePane.seq })}
              onUpdateStyle={patch => handleUpdateShapeStyle(formatShapeTarget.id, patch)}
              onUpdateConnector={patch => handleUpdateConnector(formatShapeTarget.id, patch)}
              onUpdatePlacement={patch => handleDrawingPlacement(formatShapeTarget.id, patch)}
              onUpdateMeta={patch => handleUpdateDrawingMeta(formatShapeTarget.id, patch)}
              onClose={() => { setFormatShapePane(undefined); scheduleFocusGrid(); }}
            />
          </>}
          {formatFilterObjectPane && !formatShapePane && !formatPicturePane && !formatChartPaneOpen && !pivotOpen && !selectionPaneOpen && (() => {
            const slicerTarget = formatFilterObjectPane.kind === 'slicer'
              ? snapshot.document.slicers?.find(s => s.id === formatFilterObjectPane.id && s.sheetId === sheet.id)
              : undefined;
            const timelineTarget = formatFilterObjectPane.kind === 'timeline'
              ? snapshot.document.timelines?.find(t => t.id === formatFilterObjectPane.id && t.sheetId === sheet.id)
              : undefined;
            if (!slicerTarget && !timelineTarget) return null;
            return <>
              <div className="python-divider pivot-divider" role="separator"
                aria-label={slicerTarget ? 'Resize Format Slicer pane' : 'Resize Format Timeline pane'}
                aria-orientation="vertical" aria-valuemin={260} aria-valuemax={520} aria-valuenow={formatChartPaneWidth}
                tabIndex={0} onPointerDown={beginFormatChartResize} onPointerMove={moveFormatChartResize}
                onPointerUp={endFormatChartResize} onPointerCancel={endFormatChartResize} onKeyDown={resizeFormatChartKeys} />
              <FormatFilterObjectPane
                width={formatChartPaneWidth}
                kind={formatFilterObjectPane.kind}
                slicer={slicerTarget}
                timeline={timelineTarget}
                initialSection={formatFilterObjectPane.section}
                requestSeq={formatFilterObjectPane.seq}
                onUpdateSlicer={slicerTarget ? (patch => {
                  const basis = session.capture();
                  applyStructure(basis, updateSlicer(basis, slicerTarget.id, patch, makeId), undefined, false, true);
                }) : undefined}
                onUpdateTimeline={timelineTarget ? (patch => {
                  const basis = session.capture();
                  applyStructure(basis, updateTimeline(basis, timelineTarget.id, patch, makeId), undefined, false, true);
                }) : undefined}
                onClose={() => { setFormatFilterObjectPane(undefined); scheduleFocusGrid(); }}
              />
            </>;
          })()}
          {formatInkPane && selectedInkStrokes.length > 0 && !formatShapePane && !formatPicturePane && !formatChartPaneOpen && !pivotOpen && <>
            <div className="python-divider pivot-divider" role="separator" aria-label="Resize Format Ink pane"
              aria-orientation="vertical" aria-valuemin={260} aria-valuemax={520} aria-valuenow={formatChartPaneWidth}
              tabIndex={0} onPointerDown={beginFormatChartResize} onPointerMove={moveFormatChartResize}
              onPointerUp={endFormatChartResize} onPointerCancel={endFormatChartResize} onKeyDown={resizeFormatChartKeys} />
            <FormatInkPane
              width={formatChartPaneWidth}
              strokes={selectedInkStrokes}
              initialCategory={formatInkPane.category}
              {...(formatInkPane.section && { initialSection: formatInkPane.section })}
              {...(formatInkPane.seq !== undefined && { requestSeq: formatInkPane.seq })}
              onUpdateStrokes={handleUpdateInkStrokes}
              onClose={() => { setFormatInkPane(undefined); scheduleFocusGrid(); }}
            />
          </>}
          {selectionPaneOpen && !formatPicturePane && !formatShapePane && !formatInkPane && !formatChartPaneOpen && !pivotOpen && <>
            <div className="python-divider pivot-divider" role="separator" aria-label="Resize Selection pane"
              aria-orientation="vertical" aria-valuemin={260} aria-valuemax={520} aria-valuenow={formatChartPaneWidth}
              tabIndex={0} onPointerDown={beginFormatChartResize} onPointerMove={moveFormatChartResize}
              onPointerUp={endFormatChartResize} onPointerCancel={endFormatChartResize} onKeyDown={resizeFormatChartKeys} />
            <SelectionPane
              width={formatChartPaneWidth}
              drawings={sheetDrawings}
              inkStrokes={sheetInkStrokes}
              charts={sheetCharts.map(item => item.chart)}
              slicers={sheetSlicers}
              timelines={sheetTimelines}
              selectedDrawingIds={selectedDrawingIds}
              selectedInkIds={selectedInkIds}
              selectedChartIds={selectedChartIds}
              selectedSlicerIds={selectedSlicerIds}
              selectedTimelineIds={selectedTimelineIds}
              onSelectDrawing={handleSelectDrawing}
              onSelectInk={(id, additive) => {
                if (additive) {
                  handleSelectInk(
                    selectedInkSet.has(id)
                      ? selectedInkIds.filter(i => i !== id)
                      : [...selectedInkIds, id],
                    true,
                  );
                } else {
                  handleSelectInk([id], false);
                }
              }}
              onSelectChart={handleSelectChart}
              onSelectSlicer={handleSelectSlicer}
              onSelectTimeline={handleSelectTimeline}
              onRenameDrawing={(id, name) => handleUpdateDrawingMeta(id, { name })}
              onRenameInk={(id, name) => handleUpdateInkStrokes([{ id, patch: { name } }], 'Rename Ink')}
              onRenameChart={(id, name) => handleUpdateChart(id, { name })}
              onRenameSlicer={(id, name) => {
                const basis = session.capture();
                applyStructure(basis, updateSlicer(basis, id, { name }, makeId), undefined, false, true);
              }}
              onRenameTimeline={(id, name) => {
                const basis = session.capture();
                applyStructure(basis, updateTimeline(basis, id, { name }, makeId), undefined, false, true);
              }}
              onToggleDrawingHidden={(id, hidden) => handleUpdateDrawingMeta(id, { hidden })}
              onToggleInkHidden={(id, hidden) => {
                handleUpdateInkStrokes([{ id, patch: { hidden: hidden || null } }], hidden ? 'Hide Ink' : 'Show Ink');
                if (hidden) setSelectedInkIds(cur => cur.filter(i => i !== id));
              }}
              onShowAll={() => handleSetAllDrawingsHidden(false)}
              onHideAll={() => handleSetAllDrawingsHidden(true)}
              onReorderDrawing={handleReorderDrawing}
              onReorderInk={(id, action) => handleReorderInk([id], action)}
              onReorderChart={handleReorderChart}
              onReorderSlicer={(id, action) => {
                const basis = session.capture();
                applyStructure(basis, reorderSlicer(basis, id, action), undefined, true, true);
              }}
              onReorderTimeline={(id, action) => {
                const basis = session.capture();
                applyStructure(basis, reorderTimeline(basis, id, action), undefined, true, true);
              }}
              onClose={() => { setSelectionPaneOpen(false); scheduleFocusGrid(); }}
            />
          </>}
        </div>
        {watchWindowOpen && (
          <WatchWindowPane
            workbookName={activeFile.name}
            document={snapshot.document}
            entries={watchEntries}
            onAddWatch={() => setAddWatchOpen(true)}
            onDeleteWatches={ids => {
              const remove = new Set(ids);
              setWatchEntries(current => current.filter(item => !remove.has(item.id)));
            }}
            onNavigate={target => navigateToAuditRange({
              sheetId: target.sheetId,
              top: target.row,
              left: target.column,
              bottom: target.row,
              right: target.column,
            }, true)}
            onClose={() => { setWatchWindowOpen(false); scheduleFocusGrid(); }}
          />
        )}
        <nav ref={sheetStripRef} className="sheet-strip" aria-label="Worksheets">
          <div className="sheet-tabs-pane" style={tabPaneRatio !== null ? { width: `${(tabPaneRatio * 100).toFixed(2)}%` } : undefined}>
            <div className="sheet-navigation">
              <button type="button" className="icon-button" aria-label="Previous sheet" disabled={sheetIndex === 0}
                onMouseDown={keepEditorOnSheetClick} onClick={() => chooseAdjacent(-1)}><ShellIcon icon="previous" /></button>
              <button type="button" className="icon-button" aria-label="Next sheet" disabled={sheetIndex === visibleSheets.length - 1}
                onMouseDown={keepEditorOnSheetClick} onClick={() => chooseAdjacent(1)}><ShellIcon icon="next" /></button>
            </div>
            <div ref={sheetTabsRef} className="sheet-tabs">
            {(() => {
              const dragFromIndex = sheetDrag ? visibleSheets.findIndex(s => s.id === sheetDrag.draggingId) : -1;
              const showIndicator = sheetDrag !== undefined && dragFromIndex >= 0 &&
                sheetDrag.dropIndex !== dragFromIndex && sheetDrag.dropIndex !== dragFromIndex + 1;
              const finishSheetDrag = (itemId: string, pointerId: number, commit: boolean, currentTarget: HTMLElement) => {
                const drag = sheetDragRef.current;
                if (!drag || drag.sheetId !== itemId || drag.pointerId !== pointerId) return;
                const wasActive = drag.active;
                const dropIndex = drag.targetIndex;
                sheetDragRef.current = undefined;
                setSheetDrag(undefined);
                if (currentTarget.hasPointerCapture(pointerId)) currentTarget.releasePointerCapture(pointerId);
                if (!wasActive || !commit) return;
                suppressSheetClickRef.current = true;
                queueMicrotask(() => { suppressSheetClickRef.current = false; });
                const fromIndex = visibleSheets.findIndex(s => s.id === itemId);
                if (fromIndex < 0 || dropIndex === fromIndex || dropIndex === fromIndex + 1) return;
                if (!editing.commit()) return;
                const basis = session.capture();
                const currentSheets = basis.document.sheets.filter(s => !s.hidden);
                const before = dropIndex >= currentSheets.length ? '' : currentSheets[dropIndex]!.id;
                try {
                  const next = changeSheet(basis, itemId, { kind: 'place', before, copy: false }, makeId);
                  applyStructure(basis, next.command, next.active);
                } catch (error) { editing.reject(error); }
              };
              return visibleSheets.map((item, index) => rename?.id === item.id
                ? <input key={item.id} className="sheet-rename" aria-label="Sheet name" defaultValue={item.name} maxLength={31}
                  autoFocus onFocus={event => event.currentTarget.select()} onBlur={event => finishRename(event.currentTarget.value)}
                  onKeyDown={event => {
                    if (event.nativeEvent.isComposing) return;
                    if (event.key === 'Enter' || event.key === 'Escape') {
                      event.preventDefault();
                      finishRename(event.key === 'Enter' ? event.currentTarget.value : undefined);
                    }
                  }} />
                : <button type="button" key={item.id} data-sheet-tab={item.id}
                  data-tab-color={item.tabColor}
                  style={item.tabColor ? ({ '--tab-color': '#' + item.tabColor } as React.CSSProperties) : undefined}
                  aria-current={item.id === sheet.id ? 'true' : undefined}
                  data-dragging={sheetDrag?.draggingId === item.id ? 'true' : undefined}
                  data-drop-before={showIndicator && sheetDrag.dropIndex === index ? 'true' : undefined}
                  data-drop-after={showIndicator && sheetDrag.dropIndex === visibleSheets.length && index === visibleSheets.length - 1 ? 'true' : undefined}
                  onMouseDown={keepEditorOnSheetClick}
                  onPointerDown={event => {
                    if (event.button !== 0 || !event.isPrimary || visibleSheets.length < 2 || workbookProtected) return;
                    sheetDragRef.current = {
                      sheetId: item.id,
                      pointerId: event.pointerId,
                      startX: event.clientX,
                      active: false,
                      targetIndex: index,
                    };
                  }}
                  onPointerMove={event => {
                    const drag = sheetDragRef.current;
                    if (!drag || drag.sheetId !== item.id || drag.pointerId !== event.pointerId) return;
                    if (!drag.active) {
                      if (Math.abs(event.clientX - drag.startX) < 6) return;
                      drag.active = true;
                      event.currentTarget.setPointerCapture(event.pointerId);
                    }
                    const container = event.currentTarget.parentElement;
                    if (!container) return;
                    const tabs = [...container.querySelectorAll<HTMLElement>('[data-sheet-tab]')];
                    let dropIndex = tabs.length;
                    for (let i = 0; i < tabs.length; i++) {
                      const rect = tabs[i]!.getBoundingClientRect();
                      if (event.clientX < rect.left + rect.width / 2) {
                        dropIndex = i;
                        break;
                      }
                    }
                    drag.targetIndex = dropIndex;
                    setSheetDrag(current => current && current.draggingId === item.id && current.dropIndex === dropIndex
                      ? current : { draggingId: item.id, dropIndex });
                  }}
                  onPointerUp={event => finishSheetDrag(item.id, event.pointerId, true, event.currentTarget)}
                  onPointerCancel={event => finishSheetDrag(item.id, event.pointerId, false, event.currentTarget)}
                  onLostPointerCapture={event => finishSheetDrag(item.id, event.pointerId, false, event.currentTarget)}
                  onClick={() => {
                    if (suppressSheetClickRef.current) {
                      suppressSheetClickRef.current = false;
                      return;
                    }
                    chooseSheet(item.id);
                  }}
                  onDoubleClick={() => openStructure('rename-sheet', { id: item.id, ranges: [] })}
                  onContextMenu={event => {
                    event.preventDefault();
                    if (editing.commit()) setMenu({ x: event.clientX, y: event.clientY, target: { id: item.id, ranges: [] },
                      actions: sheetMenuActions });
                  }}
                  onKeyDown={event => {
                    if (event.key === 'ContextMenu' || event.key === 'F10' && event.shiftKey) {
                      event.preventDefault();
                      const bounds = event.currentTarget.getBoundingClientRect();
                      if (editing.commit()) setMenu({ x: bounds.left, y: bounds.bottom, target: { id: item.id, ranges: [] },
                        actions: sheetMenuActions });
                    }
                  }}>{item.name}</button>);
            })()}
            </div>
            {sheetTabsOverflow && (
              <button
                type="button"
                className="sheet-tabs-overflow"
                aria-label="More sheets"
                title="Show more sheets"
                onMouseDown={keepEditorOnSheetClick}
                onClick={() => {
                  const el = sheetTabsRef.current;
                  if (!el) return;
                  const maxLeft = Math.max(0, el.scrollWidth - el.clientWidth);
                  el.scrollLeft = el.scrollLeft >= maxLeft - 2 ? 0 : Math.min(maxLeft, el.scrollLeft + 140);
                }}
              >…</button>
            )}
            <button type="button" className="sheet-add-button" aria-label="New sheet" title="New sheet" disabled={sheets.length >= 10 || workbookProtected}
              onMouseDown={keepEditorOnSheetClick}
              onClick={() => {
              if (!editing.commit()) return;
              const basis = session.capture();
              if (basis.document.sheets.length >= 10) return;
              const currentSheetId = basis.document.sheets.some(item => item.id === activeSheetIdRef.current)
                ? activeSheetIdRef.current
                : sheet.id;
              try {
                const next = changeSheet(basis, currentSheetId, { kind: 'add', after: true, ...(preferences.defaultSheetView ? { viewMode: preferences.defaultSheetView } : {}) }, makeId);
                applyStructure(basis, next.command, next.active);
              } catch (error) { editing.reject(error); }
            }}>
              <svg viewBox="0 0 12 12" width="12" height="12" aria-hidden="true">
                <path d="M6 2v8M2 6h8" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
              </svg>
            </button>
            <div className="sheet-tabs-tail" aria-hidden="true" />
          </div>
          <div
            className="sheet-strip-splitter"
            role="separator"
            aria-orientation="vertical"
            aria-label="Resize sheet tabs and horizontal scrollbar"
            data-manual={tabPaneRatio !== null ? 'true' : undefined}
            title={tabPaneRatio !== null
              ? 'Manual size — drag near tabs end, right-click, or double-click to auto-size'
              : 'Drag to resize; double-click or right-click to auto-size'}
            onMouseDown={event => event.preventDefault()}
            onDoubleClick={() => setTabPaneRatio(null)}
            onContextMenu={event => {
              event.preventDefault();
              setSplitterMenu({ x: event.clientX, y: event.clientY });
            }}
            onPointerDown={event => {
              if (event.button !== 0 || !event.isPrimary) return;
              event.preventDefault();
              event.currentTarget.setPointerCapture(event.pointerId);
              sheetSplitterDragRef.current = { pointerId: event.pointerId };
            }}
            onPointerMove={event => {
              const drag = sheetSplitterDragRef.current;
              if (!drag || drag.pointerId !== event.pointerId) return;
              const strip = sheetStripRef.current;
              if (!strip) return;
              const rect = strip.getBoundingClientRect();
              if (rect.width <= 0) return;
              const pointerX = event.clientX - rect.left;
              const tabsEl = sheetTabsRef.current;
              const navEl = strip.querySelector<HTMLElement>('.sheet-navigation');
              const addEl = strip.querySelector<HTMLElement>('.sheet-add-button');
              const naturalRaw = (navEl?.offsetWidth ?? 0) + (tabsEl?.scrollWidth ?? 0) + (addEl?.offsetWidth ?? 0) + 6;
              const naturalWidth = Math.max(110, Math.min(rect.width - 140, naturalRaw));
              if (Math.abs(pointerX - naturalWidth) <= 12) {
                setTabPaneRatio(null);
                return;
              }
              const nextRatio = Math.max(0.12, Math.min(0.85, pointerX / rect.width));
              setTabPaneRatio(nextRatio);
            }}
            onPointerUp={event => {
              const drag = sheetSplitterDragRef.current;
              if (!drag || drag.pointerId !== event.pointerId) return;
              sheetSplitterDragRef.current = null;
              if (event.currentTarget.hasPointerCapture(event.pointerId)) {
                event.currentTarget.releasePointerCapture(event.pointerId);
              }
            }}
            onPointerCancel={event => {
              const drag = sheetSplitterDragRef.current;
              if (!drag || drag.pointerId !== event.pointerId) return;
              sheetSplitterDragRef.current = null;
              if (event.currentTarget.hasPointerCapture(event.pointerId)) {
                event.currentTarget.releasePointerCapture(event.pointerId);
              }
            }}
          >⋮</div>
          <HorizontalScrollbar
            ref={attachHScrollbarRef}
            onScrollTo={x => (
              activeIsChartSheetRef.current
                ? chartSheetViewRef.current?.scrollHorizontalTo(x)
                : isPageLayoutRef.current
                  ? pageLayoutRef.current?.scrollHorizontalTo(x)
                  : worksheet.current?.scrollHorizontalTo(x)
            )}
            onScrollBy={dx => (
              activeIsChartSheetRef.current
                ? chartSheetViewRef.current?.scrollHorizontalBy(dx)
                : isPageLayoutRef.current
                  ? pageLayoutRef.current?.scrollHorizontalBy(dx)
                  : worksheet.current?.scrollHorizontalBy(dx)
            )}
            onDragChange={dragging => {
              if (!isPageLayoutRef.current && !activeIsChartSheetRef.current) {
                worksheet.current?.setHorizontalScrollDragging(dragging);
              }
            }}
          />
          {splitterMenu && createPortal(
            <div
              className="ribbon-flyout chart-context-menu sheet-splitter-menu"
              role="menu"
              aria-label="Tab strip options"
              style={{
                position: 'fixed',
                left: Math.max(8, Math.min(splitterMenu.x, window.innerWidth - 220)),
                bottom: Math.max(8, window.innerHeight - splitterMenu.y),
                zIndex: 1000,
              }}
            >
              <button
                type="button"
                role="menuitemcheckbox"
                aria-checked={tabPaneRatio === null}
                disabled={tabPaneRatio === null}
                onClick={() => {
                  setTabPaneRatio(null);
                  setSplitterMenu(null);
                  scheduleFocusGrid();
                }}
              >
                {tabPaneRatio === null ? '✓ ' : ''}Auto-size tabs & scrollbar
              </button>
            </div>,
            document.body,
          )}
        </nav>
      </main>

      <footer className="status-bar" aria-label="Worksheet status" inert={backstageOpen || !!workspaceConflict}>
        <span className={editing.status || fileStatus || recoveryStatus || calculationMessage || circularStatus ? 'edit-status' : 'ready'} role="status"
          data-calculating={pythonExecutionState?.running || calculation.pending === 'calculate' ? 'true' : undefined}>
          {[editing.status, fileStatus, recoveryStatus, painter && (painter.locked ? 'Format Painter locked' : 'Format Painter active') +
            ' · Select a destination or press Enter · Esc cancels', borderTool && borderModes[borderTool.mode] + ' · Esc exits', calculationMessage, circularStatus].filter(Boolean).join(' · ') || 'Ready'}
        </span>
        {!editing.status && !fileStatus && !recoveryStatus && !calculationMessage && !circularStatus && <span className="grid-keyboard-hint" aria-hidden="true">F2 to edit · Esc, then Tab to leave</span>}
        <output className="selection-stats" aria-label="Selection statistics" aria-live="off">
          <span>Sum: {customSeparators && customSeparators.decimal !== '.' ? statisticsFormat.format(stats.sum).replace('.', customSeparators.decimal) : statisticsFormat.format(stats.sum)}</span>
          <span>Average: {stats.average === undefined ? '—' : customSeparators && customSeparators.decimal !== '.' ? statisticsFormat.format(stats.average).replace('.', customSeparators.decimal) : statisticsFormat.format(stats.average)}</span>
          <span>Count: {stats.count}</span>
        </output>
        <div className="status-view-controls" role="group" aria-label="Workbook views">
          <button
            type="button"
            className="status-view-button"
            aria-label="Normal"
            title="Normal"
            disabled={activeIsChartSheet}
            aria-pressed={!activeIsChartSheet && view.workbookView === 'normal'}
            onClick={() => { onView({ workbookView: 'normal' }); scheduleFocusGrid(); }}
          >
            <RibbonGlyph name="Normal" size={14} />
          </button>
          <button
            type="button"
            className="status-view-button"
            aria-label="Page Layout"
            title="Page Layout"
            disabled={activeIsChartSheet}
            aria-pressed={!activeIsChartSheet && view.workbookView === 'pageLayout'}
            onClick={() => { onView({ workbookView: 'pageLayout' }); scheduleFocusGrid(); }}
          >
            <RibbonGlyph name="Page Layout" size={14} />
          </button>
          <button
            type="button"
            className="status-view-button"
            aria-label="Page Break Preview"
            title="Page Break Preview"
            disabled={activeIsChartSheet}
            aria-pressed={!activeIsChartSheet && view.workbookView === 'pageBreakPreview'}
            onClick={() => { onView({ workbookView: 'pageBreakPreview' }); scheduleFocusGrid(); }}
          >
            <RibbonGlyph name="Page Break Preview" size={14} />
          </button>
        </div>
        <div className="zoom-controls" role="group" aria-label="Sheet zoom">
          <button type="button" className="icon-button" aria-label="Zoom out" disabled={view.zoom <= 10}
            onClick={() => stepZoom(-10)}>−</button>
          <input type="range" min="10" max="400" value={view.zoom} aria-label="Zoom"
            aria-valuetext={view.zoom + '%'} onChange={event => onView({ zoom: event.currentTarget.valueAsNumber })} />
          <button type="button" className="icon-button" aria-label="Zoom in" disabled={view.zoom >= 400}
            onClick={() => stepZoom(10)}>+</button>
          <button type="button" className="zoom-value" aria-label={'Zoom percentage, ' + view.zoom + '%'} title="Zoom"
            onClick={() => { if (editing.commit()) setZoomDialog(true); }}>{view.zoom}%</button>
        </div>
      </footer>
      <FileBackstage open={backstageOpen && !rangePicker} initialPage={backstageInitialPage} busy={fileBusy || !preferencesReady || !!workspaceConflict}
        recent={recentWorkbooks} activeWorkspaceId={session.active.id}
        offlineSlot={<OfflineStatus dirty={session.isDirty} onSaveRecovery={saveRecoveryBeforeUpdate} showUpdateBanner={false} />}
        userName={preferences.userName ?? ''}
        onUserNameChange={handleUserNameChange}
        onBack={() => {
          if (preferencesReady) {
            void localStore.savePreferences(preferences).catch(() => {});
          }
          setBackstageOpen(false);
          setBackstageInitialPage('home');
          scheduleFocusGrid();
        }}
        onAction={action => { void runFileAction(action); }}
        onRecent={record => { void runFileOperation('Open', () => openRecentWorkbook(record)); }}
        onRemoveRecent={record => setWorkspaceToRemove(record)}
        printProps={{
          workbook: session.active,
          activeSheetId: sheet.id,
          selection: ranges()[0],
          fileName: activeFile.name,
          userName: preferences.userName,
          locale,
          rulerUnits: preferences.rulerUnits,
          separator,
          inkHidden,
          showAllComments,
          onOrientation: orientation => {
            try {
              const basis = session.capture();
              applyStructure(basis, setPageOrientation(basis, sheet.id, orientation), undefined, true);
            } catch (error) { editing.reject(error); }
          },
          onPaperSize: paperSize => {
            try {
              const basis = session.capture();
              applyStructure(basis, setPaperSize(basis, sheet.id, paperSize), undefined, true);
            } catch (error) { editing.reject(error); }
          },
          onMargins: margins => {
            try {
              const basis = session.capture();
              applyStructure(basis, setPageMargins(basis, sheet.id, margins), undefined, true);
            } catch (error) { editing.reject(error); }
          },
          onScaleMode: scaleMode => {
            try {
              const basis = session.capture();
              applyStructure(basis, setPageScaleMode(basis, sheet.id, scaleMode), undefined, true);
            } catch (error) { editing.reject(error); }
          },
          onOpenPageSetup: tab => {
            setBackstageOpen(false);
            setBackstageInitialPage('home');
            setPageSetupDialog({ tab });
          },
        }}
        {...(storageError ? { storageError } : {})} />
      {pendingRecovery && <RecoveryDialog recovery={pendingRecovery} onChoice={choice => { void chooseRecovery(choice); }} />}
      {replacementPrompt && <UnsavedChangesDialog name={activeFile.name} onChoice={chooseReplacement} />}
      {optionsOpen && <OptionsDialog
        preferences={preferences}
        initialCategory={optionsInitialCategory}
        ignoredErrorCount={ignoredErrors.size}
        workbookName={activeFile.name}
        sheets={snapshot.document.sheets.filter(item => !item.hidden).map(item => ({
          id: item.id,
          name: item.name,
          display: item.id === activeSheetId
            ? {
                headings: view.headings,
                gridlines: view.gridlines,
                showFormulas: view.showFormulas,
                gridlineColor: view.gridlineColor,
              }
            : resolveSheetDisplay(item),
        }))}
        activeSheetId={activeSheetId}
        showFormulaBar={view.formulaBar}
        systemSeparators={systemSeparators}
        suspended={customListsModalOpen || rangePicker !== undefined}
        onResetIgnoredErrors={handleResetIgnoredErrors}
        onEditCustomLists={() => {
          const activeRange = ranges()[0];
          if (activeRange) {
            setCustomListsImportRange(rangeLabel(activeRange));
          } else {
            setCustomListsImportRange('');
          }
          setCustomListsModalOpen(true);
        }}
        onApply={finishOptions}
        onCancel={() => finishOptions(null)}
      />}
      {optionsOpen && customListsModalOpen && <CustomListsDialog
        customLists={preferences.customSortLists ?? []}
        importRangeText={customListsImportRange}
        onImportRangeTextChange={setCustomListsImportRange}
        onPickImportRange={() => {
          const trimmed = customListsImportRange.trim();
          setRangePicker({
            initial: trimmed ? (trimmed.startsWith('=') ? trimmed : `=${trimmed}`) : '',
            onDone: picked => {
              setRangePicker(undefined);
              if (picked) {
                setCustomListsImportRange(picked.replace(/^=/u, ''));
              }
            },
          });
        }}
        onImportRange={text => extractCustomListFromRange(snapshot.document, activeSheetId, text)}
        suspended={rangePicker !== undefined}
        onSaveCustomLists={next => setPreferences(current => ({ ...current, customSortLists: next }))}
        onCancel={() => setCustomListsModalOpen(false)}
      />}
      {saveAsOpen && <SaveAsDialog initialName={activeFile.name} purpose={saveNamePurpose}
        onSave={finishSaveAsName} onCancel={() => finishSaveAsName(null)} />}
      {workspaceToRemove && <RemoveWorkspaceDialog name={workspaceToRemove.name}
        onChoice={remove => { void decideWorkspaceRemoval(workspaceToRemove, remove); }} />}
      {pythonTrustPrompt && <PythonTrustDialog {...(pythonTrustPrompt.all !== undefined && { all: pythonTrustPrompt.all })}
        onRunOnce={() => confirmPythonRun(false)}
        onTrustSession={() => confirmPythonRun(true)} onCancel={() => {
          if (pendingFigureResize) {
            setPendingFigureResize(undefined);
            setFigureStatus({ ownerId: pendingFigureResize.ownerId,
              message: 'Resize cancelled; the existing Figure placement was kept.' });
            setFileStatus('Figure resize cancelled. No Python code was run.');
          }
          setPythonTrustPrompt(undefined);
        }} />}
      {openProgress?.visible && (
        <div className="open-progress-backdrop" role="status" aria-live="polite">
          <div className="open-progress-card">
            <div className="open-progress-header">
              <p className="open-progress-title">Opening {openProgress.fileName}</p>
              <span className="open-progress-pct">{Math.round(openProgress.percent)}%</span>
            </div>
            <p className="open-progress-stage">{openProgress.stage}</p>
            <div
              className="open-progress-track"
              role="progressbar"
              aria-label={`Opening ${openProgress.fileName}`}
              aria-valuemin={0}
              aria-valuemax={100}
              aria-valuenow={Math.round(openProgress.percent)}
            >
              <div className="open-progress-fill" style={{ width: `${Math.max(0, Math.min(100, openProgress.percent))}%` }} />
            </div>
          </div>
        </div>
      )}
      {formulaCorrection && <FormulaCorrectionDialog
        proposed={formulaCorrection.proposed}
        onAccept={() => { const p = formulaCorrection; setFormulaCorrection(null); p.accept(); }}
        onReject={() => { const p = formulaCorrection; setFormulaCorrection(null); p.reject(); }}
      />}
      {fileMessage && <FileMessageDialog title={fileMessage.title} message={fileMessage.message} onClose={() => setFileMessage(undefined)} />}
      {xlsxReport && <XlsxReportDialog title={xlsxReport.title} issues={xlsxReport.issues}
        onChoice={finishXlsxReport} />}
      {csvImportRequest && <CsvImportDialog
        fileName={csvImportRequest.fileName}
        bytes={csvImportRequest.bytes}
        onImport={options => finishCsvImport(options)}
        onCancel={() => finishCsvImport(null)}
      />}
      {csvExportRequest && <CsvExportDialog
        sheet={csvExportRequest.sheet}
        sheetCount={csvExportRequest.sheetCount}
        workbookName={csvExportRequest.workbookName}
        onExport={options => finishCsvExport(options)}
        onCancel={() => finishCsvExport(null)}
      />}
      {workspaceConflict && <div className="workspace-conflict-cover" role="alertdialog" aria-modal="true" aria-labelledby="workspace-conflict-title">
        <section>
          <h2 id="workspace-conflict-title">Workbook open in another tab</h2>
          <p>This browser-local workbook is being edited in another tab. Editing here is paused to protect its saved and recovery copies.</p>
          <button type="button" className="file-primary" onClick={() => window.location.reload()}>Reload workbook</button>
        </section>
      </div>}
      {fillSeriesDialog && <FillSeriesDialog
        initial={fillSeriesDialog.initial}
        {...(fillSeriesDialog.dateFormat !== undefined && { dateFormat: fillSeriesDialog.dateFormat })}
        locale={locale}
        error={fillSeriesError}
        onSubmit={submitFillSeries}
        onCancel={() => {
          setFillSeriesDialog(undefined);
          setFillSeriesError('');
          scheduleFocusGrid();
        }}
      />}
      {tabColorPickerSheetId && (() => {
        const targetSheet = snapshot.document.sheets.find(s => s.id === tabColorPickerSheetId);
        return (
          <ColorPickerDialog
            label="Tab Color"
            value={targetSheet?.tabColor}
            automatic={false}
            ribbon={true}
            recentColors={[]}
            customOnly={false}
            onClose={() => { setTabColorPickerSheetId(undefined); scheduleFocusGrid(); }}
            onChange={color => {
              setTabColorPickerSheetId(undefined);
              if (!python.barrier() || !editing.commit()) return;
              try {
                const basis = session.capture();
                applyStructure(basis, setSheetTabColor(basis, tabColorPickerSheetId, color));
              } catch (error) { editing.reject(error); }
              scheduleFocusGrid();
            }}
          />
        );
      })()}
      {pasteSpecialDialog && <PasteSpecialDialog
        hasRichClipboard={editing.clipboardRange !== null || editing.hasExternalHtmlClipboard}
        isExternalClipboard={editing.clipboardRange === null && editing.hasExternalHtmlClipboard}
        error={pasteSpecialError}
        onSubmit={options => { void submitPasteSpecial(options); }}
        onCancel={() => {
          setPasteSpecialDialog(undefined);
          setPasteSpecialError('');
          scheduleFocusGrid();
        }}
      />}
      {editing.manualPaste && <PasteTextDialog mode={editing.manualPaste.options.mode} error={editing.status}
        onSubmit={editing.submitManualPaste} onClose={editing.closeManualPaste} />}
      {menu && <StructureMenu {...menu}
        disabledActions={[
          ...(hiddenSheetCount === 0 ? ['unhide-sheet' as const] : []),
          ...(visibleSheets.length <= 1 ? ['hide-sheet' as const, 'delete-sheet' as const] : []),
          ...(workbookProtected ? sheetMenuActions : []),
          ...(isSheetProtected(sheet) ? ['insert-cells' as const, 'delete-cells' as const] : []),
          ...(!hasSheetPermission(sheet, 'formatCells') ? ['format-cells' as const] : []),
          ...(!hasSheetPermission(sheet, 'insertRows') ? ['insert-row' as const] : []),
          ...(!hasSheetPermission(sheet, 'deleteRows') ? ['delete-row' as const] : []),
          ...(!hasSheetPermission(sheet, 'formatRows') ? ['size-row' as const, 'fit-row' as const, 'hide-row' as const, 'show-row' as const] : []),
          ...(!hasSheetPermission(sheet, 'insertColumns') ? ['insert-column' as const] : []),
          ...(!hasSheetPermission(sheet, 'deleteColumns') ? ['delete-column' as const] : []),
          ...(!hasSheetPermission(sheet, 'formatColumns') ? ['size-column' as const, 'fit-column' as const, 'hide-column' as const, 'show-column' as const] : []),
        ].filter(action => menu.actions.includes(action))}
        pasteSpecialActions={(() => {
          if (menu.target.id !== sheet.id || !menu.target.ranges.length) return undefined;
          if (menu.actions.some(a => a.endsWith('-row') || a.endsWith('-column') || a.endsWith('-sheet'))) return undefined;
          const targetRanges = menu.target.ranges;
          const hasInternal = editing.clipboardRange !== null;
          const hasHtml = editing.hasExternalHtmlClipboard;
          if (!hasInternal && !hasHtml) {
            return [
              { label: 'Paste', icon: 'paste', onSelect: () => run({ kind: 'paste', mode: 'all' }, undefined, targetRanges) },
              { label: 'Paste Values', icon: 'pasteValues', onSelect: () => run({ kind: 'paste', mode: 'values' }, undefined, targetRanges) },
              { label: 'Paste Special...', icon: 'pasteSpecial', divider: true, onSelect: () => openPasteSpecialDialog(targetRanges) },
            ];
          }
          return [
            { label: 'Paste', icon: 'paste', onSelect: () => run({ kind: 'paste', mode: 'all' }, undefined, targetRanges) },
            { label: 'Paste Values', icon: 'pasteValues', onSelect: () => run({ kind: 'paste', mode: 'values' }, undefined, targetRanges) },
            { label: 'Paste Formulas', icon: 'pasteFormulas', onSelect: () => run({ kind: 'paste', mode: 'formulas' }, undefined, targetRanges) },
            { label: 'Transpose', icon: 'pasteTranspose', onSelect: () => run({ kind: 'paste', mode: 'all', transpose: true }, undefined, targetRanges) },
            { label: 'Formatting', icon: 'pasteFormats', onSelect: () => run({ kind: 'paste', mode: 'formats' }, undefined, targetRanges) },
            { label: 'Values & Number Formatting', icon: 'pasteValuesNumberFormats', onSelect: () => run({ kind: 'paste', mode: 'valuesAndNumberFormats' }, undefined, targetRanges) },
            { label: 'Values & Source Formatting', icon: 'pasteValuesSourceFormatting', onSelect: () => run({ kind: 'paste', mode: 'valuesAndSourceFormatting' }, undefined, targetRanges) },
            { label: 'Formulas & Number Formatting', icon: 'pasteFormulasNumberFormats', onSelect: () => run({ kind: 'paste', mode: 'formulasAndNumberFormats' }, undefined, targetRanges) },
            { label: 'Keep Source Column Widths', icon: 'pasteColumnWidths', onSelect: () => run({ kind: 'paste', mode: 'columnWidths' }, undefined, targetRanges) },
            { label: 'No Borders', icon: 'pasteNoBorders', onSelect: () => run({ kind: 'paste', mode: 'allExceptBorders' }, undefined, targetRanges) },
            ...(hasInternal ? [{ label: 'Paste Link', icon: 'pasteLink', onSelect: () => run({ kind: 'paste', mode: 'link' }, undefined, targetRanges) }] : []),
            { label: 'Paste Special...', icon: 'pasteSpecial', divider: true, onSelect: () => openPasteSpecialDialog(targetRanges) },
          ];
        })()}
        sparklineActions={(() => {
          if (menu.target.id !== sheet.id || !menu.target.ranges.length) return undefined;
          if (menu.actions.some(a => a.endsWith('-row') || a.endsWith('-column') || a.endsWith('-sheet'))) return undefined;
          const anchor = menu.target.ranges[0]!;
          const menuExtents = menu.target.ranges;
          const found = findSparklineAt(sheet, anchor) ?? findSparklineInExtents(sheet.sparklineGroups, menuExtents);
          if (!found) return undefined;
          const flags = sparklineSelectionFlags(sheet.sparklineGroups, menuExtents);
          const actions: StructureSubmenuAction[] = [
            {
              label: 'Edit Group Location & Data...',
              onSelect: () => openEditSparklineDataDialog('group', {
                group: found.group,
                location: found.item.location,
                formula: found.item.formula,
              }),
            },
            {
              label: "Edit Single Sparkline's Data...",
              onSelect: () => openEditSparklineDataDialog('single', {
                group: found.group,
                location: found.item.location,
                formula: found.item.formula,
              }),
            },
            {
              label: 'Group',
              disabled: !flags.canGroup,
              onSelect: () => handleGroupSparklinesAction(menuExtents),
            },
            {
              label: 'Ungroup',
              disabled: !flags.canUngroup,
              onSelect: () => handleUngroupSparklinesAction(menuExtents),
            },
            {
              label: 'Clear Selected Sparklines',
              onSelect: () => handleClearSparklinesAction('selected', menuExtents),
            },
            {
              label: 'Clear Selected Sparkline Groups',
              onSelect: () => handleClearSparklinesAction('groups', menuExtents),
            },
          ];
          return actions;
        })()}
        commentActions={(() => {
          if (menu.target.id !== sheet.id || !menu.target.ranges.length) return undefined;
          if (menu.actions.some(a => a.endsWith('-row') || a.endsWith('-column') || a.endsWith('-sheet'))) return undefined;
          const canEditObjects = hasSheetPermission(sheet, 'objects');
          const anchor = resolveCommentAnchor(sheet, { row: menu.target.ranges[0]!.row, column: menu.target.ranges[0]!.column });
          const existing = findCommentAt(sheet, anchor);
          if (!existing) {
            return [{
              label: 'Insert Comment',
              icon: 'New Comment',
              disabled: !canEditObjects,
              onSelect: () => handleInsertOrEditComment(anchor),
            }];
          }
          return [
            {
              label: 'Edit Comment',
              icon: 'Edit Comment',
              disabled: !canEditObjects,
              onSelect: () => handleInsertOrEditComment(anchor),
            },
            {
              label: 'Delete Comment',
              icon: 'Delete Comment',
              disabled: !canEditObjects,
              onSelect: () => handleDeleteComments([{ row: anchor.row, column: anchor.column, rows: 1, columns: 1 }]),
            },
            {
              label: 'Show/Hide Comment',
              icon: 'Show/Hide Comment',
              onSelect: () => handleToggleCommentVisible(anchor),
            },
          ];
        })()}
        hyperlinkActions={(() => {
          if (menu.target.id !== sheet.id || !menu.target.ranges.length) return undefined;
          if (menu.actions.some(a => a.endsWith('-row') || a.endsWith('-column') || a.endsWith('-sheet'))) return undefined;
          const canEditLinks = hasSheetPermission(sheet, 'insertHyperlinks');
          const anchor = resolveHyperlinkAnchor(sheet, { row: menu.target.ranges[0]!.row, column: menu.target.ranges[0]!.column });
          const existing = findHyperlinkAt(sheet, anchor);
          if (!existing) {
            return [{
              label: 'Link...',
              icon: 'Link',
              disabled: !canEditLinks,
              onSelect: () => handleOpenHyperlinkDialog(anchor),
            }];
          }
          return [
            {
              label: 'Edit Hyperlink...',
              icon: 'Edit Hyperlink',
              disabled: !canEditLinks,
              onSelect: () => handleOpenHyperlinkDialog(anchor),
            },
            {
              label: 'Open Hyperlink',
              icon: 'Open Hyperlink',
              onSelect: () => handleActivateHyperlink(anchor),
            },
            {
              label: 'Remove Hyperlink',
              icon: 'Remove Hyperlink',
              disabled: !canEditLinks,
              onSelect: () => handleRemoveHyperlink(menu.target.ranges, sheet.id),
            },
          ];
        })()}
        tabColorSubmenu={menu.actions.includes('rename-sheet') ? (() => {
          const targetSheet = snapshot.document.sheets.find(s => s.id === menu.target.id);
          return {
            current: targetSheet?.tabColor,
            disabled: workbookProtected,
            onSelect: color => {
              if (!python.barrier() || !editing.commit()) return;
              try {
                const basis = session.capture();
                applyStructure(basis, setSheetTabColor(basis, menu.target.id, color));
              } catch (error) { editing.reject(error); }
            },
            onMoreColors: () => setTabColorPickerSheetId(menu.target.id),
          };
        })() : undefined}
        pageBreakActions={(() => {
          if (view.workbookView !== 'pageBreakPreview') return undefined;
          if (menu.target.id !== sheet.id || !menu.target.ranges.length) return undefined;
          if (menu.actions.some(a => a.endsWith('-sheet'))) return undefined;
          const sel = menu.target.ranges[0]!;
          const hasRowBreak = sheet.pageSetup?.rowBreaks?.includes(sel.row) ?? false;
          const hasColBreak = sheet.pageSetup?.colBreaks?.includes(sel.column) ?? false;
          const hasManualBreakHere = hasRowBreak || hasColBreak;
          const hasAnyManualBreaks = Boolean(sheet.pageSetup?.rowBreaks?.length || sheet.pageSetup?.colBreaks?.length);
          const hasPrintArea = Boolean(sheet.pageSetup?.printArea);
          const fullRow = sel.column === 1 && sel.columns >= worksheetViewport.columns;
          const fullColumn = sel.row === 1 && sel.rows >= worksheetViewport.rows;
          return [
            hasManualBreakHere
              ? {
                  label: 'Remove Page Break',
                  icon: 'Remove Page Break',
                  onSelect: () => {
                    try {
                      const basis = session.capture();
                      applyStructure(basis, removePageBreak(basis, sheet.id, { row: sel.row, column: sel.column }));
                    } catch (error) { editing.reject(error); }
                  },
                }
              : {
                  label: 'Insert Page Break',
                  icon: 'Insert Page Break',
                  onSelect: () => {
                    try {
                      const basis = session.capture();
                      applyStructure(basis, insertPageBreak(basis, sheet.id, { row: sel.row, column: sel.column }, { fullRow, fullColumn }));
                    } catch (error) { editing.reject(error); }
                  },
                },
            {
              label: 'Reset All Page Breaks',
              icon: 'Reset All Page Breaks',
              disabled: !hasAnyManualBreaks,
              onSelect: () => {
                try {
                  const basis = session.capture();
                  applyStructure(basis, resetAllPageBreaks(basis, sheet.id));
                } catch (error) { editing.reject(error); }
              },
            },
            {
              label: 'Set Print Area',
              icon: 'Set Print Area',
              onSelect: () => {
                try {
                  const basis = session.capture();
                  applyStructure(basis, setPrintArea(basis, sheet.id, sel));
                } catch (error) { editing.reject(error); }
              },
            },
            {
              label: 'Reset Print Area',
              icon: 'Clear Print Area',
              disabled: !hasPrintArea,
              onSelect: () => {
                try {
                  const basis = session.capture();
                  applyStructure(basis, clearPrintArea(basis, sheet.id));
                } catch (error) { editing.reject(error); }
              },
            },
            {
              label: 'Page Setup...',
              onSelect: () => setPageSetupDialog({ tab: 'Page' }),
            },
          ];
        })()}
        onAction={action => openStructure(action, menu.target)}
        onClose={() => { setMenu(undefined); scheduleFocusGrid(); }} />}
      {formatDraft && (() => {
        const draftSheet = formatDraft.basis.document.sheets.find(item => item.id === formatDraft.cell.sheetId);
        const draftCell = findReferencedCell(snapshot.document, formatDraft.cell);
        const draftStyle = draftSheet ? resolvedCellStyle(draftSheet, formatDraft.cell, draftCell) : draftCell?.style;
        return <FormatCellsDialog cell={draftCell} style={formatDraft.styleOverride ?? draftStyle}
          defaultFontFamily={snapshot.document.defaultFontFamily ?? defaultWorkbookFontFamily}
          defaultFontSize={snapshot.document.defaultFontSize ?? defaultWorkbookFontSize}
          locale={locale}
          usedCodes={usedNumberCodes} initialTab={formatDraft.tab} borderEditor={borderEditor}
          mergeEnabled={formatDraft.ranges.length === 1} merged={formatDraft.ranges.length === 1 ?
            mergeState(draftSheet!, formatDraft.ranges[0]!) : undefined}
          protectionState={draftSheet ? querySelectionProtection(draftSheet, formatDraft.ranges) : undefined}
        onCancel={() => {
          const rich = formatDraft.richEdit;
          const surface = editing.draft?.surface;
          editing.suspendBlur(false);
          setFormatDraft(undefined);
          if (rich && surface) {
            requestAnimationFrame(() => {
              root.current?.querySelector<HTMLElement>(`[data-cell-editor="${surface}"]`)?.focus({ preventScroll: true });
            });
          } else scheduleFocusGrid();
        }}
        onSubmit={(patch, code, borders, alignment, merge, protection) => {
          try {
            const protectionPatch = protection ?? {};
            if (formatDraft.richEdit && editing.draft) {
              const fontPatch: AppearancePatch = {};
              const rest: AppearancePatch = {};
              for (const [key, value] of Object.entries(patch)) {
                if (richFontKeys.has(key)) (fontPatch as Record<string, unknown>)[key] = value;
                else (rest as Record<string, unknown>)[key] = value;
              }
              if (Object.keys(fontPatch).length) editing.applyFontAppearance(fontPatch);
              editing.suspendBlur(false);
              const cellLevel = merge !== undefined || code !== undefined || Object.keys(rest).length > 0 || Object.keys(borders).length > 0 || Object.keys(alignment).length > 0 || Object.keys(protectionPatch).length > 0;
              if (merge !== undefined) {
                requireDocument(session.isCurrentAuthored(formatDraft.basis), 'The workbook changed. Open the command again.');
                if (!editing.commit()) return 'Commit the cell edit before merging.';
                const basis = session.capture();
                requestMerge(basis, formatDraft.ranges[0]!, merge ? 'cells' : 'unmerge', { patch: rest, code, borders, alignment });
                return;
              }
              if (cellLevel) {
                requireDocument(session.isCurrentAuthored(formatDraft.basis), 'The workbook changed. Open the command again.');
                if (!editing.commit()) return 'The cell edit could not be saved.';
                const basis = session.capture();
                applyStyleCommand(formatStyles(basis, formatDraft.ranges, rest, code, borders, alignment, protectionPatch));
                setFormatDraft(undefined);
                scheduleFocusGrid();
                return;
              }
              setFormatDraft(undefined);
              editing.restoreEditor();
              return;
            }
            if (merge !== undefined) {
              requestMerge(formatDraft.basis, formatDraft.ranges[0]!, merge ? 'cells' : 'unmerge', { patch, code, borders, alignment });
              return;
            }
            if (code !== undefined || Object.keys(patch).length || Object.keys(borders).length || Object.keys(alignment).length || Object.keys(protectionPatch).length) {
              const basis = currentAuthoredBasis(formatDraft.basis);
              applyStyleCommand(formatStyles(basis, formatDraft.ranges, patch, code, borders, alignment, protectionPatch));
            }
            setFormatDraft(undefined);
            scheduleFocusGrid();
          } catch (error) { return error instanceof Error ? error.message : 'The number format could not be applied.'; }
        }} />;
      })()}
      {protectSheetDialog && (
        <ProtectSheetDialog
          mode={protectSheetDialog}
          onProtect={(options, password) => {
            try {
              const basis = session.capture();
              const cmd = protectSheet(basis, sheet.id, options, password);
              applyStructure(basis, cmd);
              const nextSheet = cmd.document.sheets.find(s => s.id === sheet.id);
              if (nextSheet?.protection && !nextSheet.protection.objects) {
                setSelectedChartIds([]);
                setSelectedDrawingIds([]);
                setSelectedInkIds([]);
                setSelectObjectsMode(false);
                setPendingDrawTool(undefined);
                setPendingFigureOwner(undefined);
                setDrawTool('select');
              }
              if (nextSheet?.protection && !canSelectCell(nextSheet, selection.anchor)) {
                const first = findFirstSelectableCell(nextSheet);
                if (first) setSelections(current => new Map(current).set(sheet.id, singleSelection(first)));
              }
              setProtectSheetDialog(undefined);
              scheduleFocusGrid();
              return undefined;
            } catch (error) {
              return error instanceof Error ? error.message : String(error);
            }
          }}
          onUnprotect={password => {
            try {
              const basis = session.capture();
              applyStructure(basis, unprotectSheet(basis, sheet.id, password));
              setProtectSheetDialog(undefined);
              scheduleFocusGrid();
              return undefined;
            } catch (error) {
              return error instanceof Error ? error.message : String(error);
            }
          }}
          onCancel={() => {
            setProtectSheetDialog(undefined);
            scheduleFocusGrid();
          }}
        />
      )}
      {allowEditRangesOpen && (
        <AllowEditRangesDialog
          suspended={Boolean(rangePicker)}
          ranges={sheet.protectedRanges ?? []}
          defaultRefText={formatProtectedRangeSqref(ranges())}
          pickedRefText={pickedAllowRangeRef}
          onClearPickedRef={() => setPickedAllowRangeRef(undefined)}
          onPickRange={current => {
            setRangePicker({
              initial: current,
              onDone: picked => {
                setRangePicker(undefined);
                if (picked) setPickedAllowRangeRef(picked);
              },
            });
          }}
          onApplyOps={ops => {
            if (ops.length === 0) {
              setAllowEditRangesOpen(false);
              scheduleFocusGrid();
              return undefined;
            }
            try {
              const basis = session.capture();
              let working = basis;
              const idMap = new Map<string, string>();
              for (const op of ops) {
                if (op.kind === 'add') {
                  const realId = makeId();
                  const cmd = addProtectedRange(working, sheet.id, op, () => realId);
                  idMap.set(op.localId, realId);
                  working = { ...working, document: cmd.document };
                } else if (op.kind === 'update') {
                  const targetId = idMap.get(op.id) ?? op.id;
                  const cmd = updateProtectedRange(working, sheet.id, targetId, {
                    title: op.title,
                    sqref: op.sqref,
                    ...(op.password !== undefined ? { password: op.password } : {}),
                  });
                  working = { ...working, document: cmd.document };
                } else {
                  const targetId = idMap.get(op.id) ?? op.id;
                  const cmd = deleteProtectedRange(working, sheet.id, targetId);
                  working = { ...working, document: cmd.document };
                }
              }
              applyStructure(basis, {
                kind: 'structure',
                label: 'Allow Edit Ranges',
                document: working.document,
              });
              setAllowEditRangesOpen(false);
              scheduleFocusGrid();
              return undefined;
            } catch (error) {
              return error instanceof Error ? error.message : String(error);
            }
          }}
          onProtectSheet={ops => {
            try {
              if (ops.length > 0) {
                const basis = session.capture();
                let working = basis;
                const idMap = new Map<string, string>();
                for (const op of ops) {
                  if (op.kind === 'add') {
                    const realId = makeId();
                    const cmd = addProtectedRange(working, sheet.id, op, () => realId);
                    idMap.set(op.localId, realId);
                    working = { ...working, document: cmd.document };
                  } else if (op.kind === 'update') {
                    const targetId = idMap.get(op.id) ?? op.id;
                    const cmd = updateProtectedRange(working, sheet.id, targetId, {
                      title: op.title,
                      sqref: op.sqref,
                      ...(op.password !== undefined ? { password: op.password } : {}),
                    });
                    working = { ...working, document: cmd.document };
                  } else {
                    const targetId = idMap.get(op.id) ?? op.id;
                    const cmd = deleteProtectedRange(working, sheet.id, targetId);
                    working = { ...working, document: cmd.document };
                  }
                }
                applyStructure(basis, {
                  kind: 'structure',
                  label: 'Allow Edit Ranges',
                  document: working.document,
                });
              }
              setAllowEditRangesOpen(false);
              setProtectSheetDialog('protect');
              return undefined;
            } catch (error) {
              return error instanceof Error ? error.message : String(error);
            }
          }}
          onCancel={() => {
            setAllowEditRangesOpen(false);
            setPickedAllowRangeRef(undefined);
            scheduleFocusGrid();
          }}
        />
      )}
      {unlockRangeDialog && (
        <UnlockRangePasswordDialog
          rangeTitle={unlockRangeDialog.range.title}
          onUnlock={password => {
            try {
              session.unlockProtectedRange(unlockRangeDialog.sheetId, unlockRangeDialog.range.id, password);
              const resume = unlockRangeDialog.resume;
              setUnlockRangeDialog(undefined);
              scheduleFocusGrid();
              requestAnimationFrame(() => resume());
              return undefined;
            } catch (error) {
              return error instanceof Error ? error.message : String(error);
            }
          }}
          onCancel={() => {
            setUnlockRangeDialog(undefined);
            scheduleFocusGrid();
          }}
        />
      )}
      {protectWorkbookDialog && (
        <ProtectWorkbookDialog
          mode={protectWorkbookDialog}
          onProtect={password => {
            try {
              const basis = session.capture();
              applyStructure(basis, protectWorkbook(basis, password));
              setProtectWorkbookDialog(undefined);
              scheduleFocusGrid();
              return undefined;
            } catch (error) {
              return error instanceof Error ? error.message : String(error);
            }
          }}
          onUnprotect={password => {
            try {
              const basis = session.capture();
              applyStructure(basis, unprotectWorkbook(basis, password));
              setProtectWorkbookDialog(undefined);
              scheduleFocusGrid();
              return undefined;
            } catch (error) {
              return error instanceof Error ? error.message : String(error);
            }
          }}
          onCancel={() => {
            setProtectWorkbookDialog(undefined);
            scheduleFocusGrid();
          }}
        />
      )}
      {mergeConfirmation && <MergeConfirmation onConfirm={mergeConfirmation.confirm} onCancel={() => {
        setMergeConfirmation(undefined);
        if (!formatDraft) scheduleFocusGrid();
      }} />}
      {hyperlinkDialog && <HyperlinkDialog
        sheets={snapshot.document.sheets}
        activeSheetId={hyperlinkDialog.sheetId}
        definedNames={snapshot.document.names}
        initialDisplayText={hyperlinkDialog.initialDisplayText}
        displayTextDisabled={hyperlinkDialog.displayTextDisabled}
        {...(hyperlinkDialog.existingLink ? {
          existingLink: hyperlinkDialog.existingLink,
          onRemove: () => handleRemoveHyperlink([{
            row: hyperlinkDialog.anchor.row,
            column: hyperlinkDialog.anchor.column,
            rows: 1,
            columns: 1,
          }], hyperlinkDialog.sheetId),
        } : {})}
        onSubmit={handleCommitHyperlink}
        onCancel={() => { setHyperlinkDialog(undefined); scheduleFocusGrid(); }}
      />}
      {drawingHyperlinkId && (() => {
        const targetDrawing = snapshot.document.drawings?.find(d => d.id === drawingHyperlinkId);
        if (!targetDrawing) return null;
        return (
          <HyperlinkDialog
            sheets={snapshot.document.sheets}
            activeSheetId={targetDrawing.placement.sheetId}
            definedNames={snapshot.document.names}
            initialDisplayText={targetDrawing.name}
            displayTextDisabled
            {...(targetDrawing.hyperlink ? {
              existingLink: {
                row: 0,
                column: 0,
                ...targetDrawing.hyperlink,
              },
              onRemove: () => {
                handleUpdateDrawingMeta(targetDrawing.id, { hyperlink: null });
                setDrawingHyperlinkId(undefined);
              },
            } : {})}
            onSubmit={result => {
              try {
                handleUpdateDrawingMeta(targetDrawing.id, {
                  hyperlink: {
                    ...(result.target ? { target: result.target } : {}),
                    ...(result.location ? { location: result.location } : {}),
                    ...(result.tooltip ? { tooltip: result.tooltip } : {}),
                  },
                });
                setDrawingHyperlinkId(undefined);
                return undefined;
              } catch (err: unknown) {
                return err instanceof Error ? err.message : String(err);
              }
            }}
            onCancel={() => setDrawingHyperlinkId(undefined)}
          />
        );
      })()}
      {openHyperlinkTarget && <OpenHyperlinkDialog
        target={openHyperlinkTarget}
        onConfirm={handleConfirmOpenHyperlink}
        onCancel={() => { setOpenHyperlinkTarget(undefined); scheduleFocusGrid(); }}
      />}
      {structure && <StructureDialog action={structure.action} sheets={structure.basis.document.sheets}
        target={structure.basis.document.sheets.find(item => item.id === structure.target.id)!}
        initialSize={(() => {
          if (structure.action === 'default-width') {
            const item = structure.basis.document.sheets.find(item => item.id === structure.target.id)!;
            return item.defaultColumnWidth ?? 96;
          }
          const axis = structure.action === 'size-row' ? 'row' : 'column';
          const item = structure.basis.document.sheets.find(item => item.id === structure.target.id)!;
          const index = structure.target.header ?? structure.target.ranges[0]?.[axis];
          return item[axis === 'row' ? 'rows' : 'columns'].find(dimension => dimension.index === index)?.size ?? gridMetrics[axis];
        })()}
        onCancel={() => { setStructure(undefined); scheduleFocusGrid(); }}
        onSubmit={input => {
          try { performStructure(structure.action, structure.target, structure.basis, input); setStructure(undefined); }
          catch (error) { return error instanceof Error ? error.message : 'The structural edit failed.'; }
        }} />}
      {cellStyleDialog && (
        <NewCellStyleDialog
          existingCount={(session.active.customCellStyles ?? []).length}
          mode={cellStyleDialog.mode}
          initialStyle={cellStyleDialog.initialStyle}
          onSubmit={(customStyle: CustomCellStyle) => {
            try {
              const basis = session.capture();
              applyStructure(basis, createCustomCellStyle(basis, customStyle));
              const ranges = selectionAreas(selection).map(a => ({
                sheetId: sheet.id,
                row: a.top,
                column: a.left,
                rows: a.bottom - a.top + 1,
                columns: a.right - a.left + 1,
              }));
              if (ranges.length > 0 && cellStyleDialog.mode !== 'modify') {
                const afterSave = session.capture();
                const preset = customCellStyleToPreset(customStyle);
                session.execute(applyCellStylePreset(afterSave, ranges, preset));
                setSnapshot(session.capture());
              }
              setCellStyleDialog(undefined);
              scheduleFocusGrid();
            } catch (error) {
              editing.reject(error);
            }
          }}
          onCancel={() => {
            setCellStyleDialog(undefined);
            scheduleFocusGrid();
          }}
        />
      )}
      {tableStyleDialog && (
        <NewTableStyleDialog
          theme={session.active.theme}
          existingCount={(session.active.customTableStyles ?? []).length}
          mode={tableStyleDialog.mode}
          initialStyle={tableStyleDialog.initialStyle}
          initialSetAsDefault={
            tableStyleDialog.mode === 'modify' &&
            tableStyleDialog.initialStyle !== undefined &&
            session.active.defaultTableStyle === tableStyleDialog.initialStyle.id
          }
          onSubmit={(customStyle, setAsDefault) => {
            try {
              const basis = session.capture();
              const applyToTableId = activeTable?.id;
              applyStructure(
                basis,
                createCustomTableStyle(basis, customStyle, {
                  ...(applyToTableId ? { applyToTableId } : {}),
                  setAsDefault,
                }),
              );
              setTableStyleDialog(undefined);
              scheduleFocusGrid();
            } catch (error) {
              editing.reject(error);
            }
          }}
          onCancel={() => {
            setTableStyleDialog(undefined);
            scheduleFocusGrid();
          }}
        />
      )}
      {pivotStyleDialog && (
        <NewPivotStyleDialog
          theme={session.active.theme}
          existingCount={(session.active.customPivotStyles ?? []).length}
          mode={pivotStyleDialog.mode}
          initialStyle={pivotStyleDialog.initialStyle}
          initialSetAsDefault={
            pivotStyleDialog.mode === 'modify' &&
            pivotStyleDialog.initialStyle !== undefined &&
            session.active.defaultPivotStyle === pivotStyleDialog.initialStyle.id
          }
          onSubmit={(customStyle, setAsDefault) => {
            try {
              const basis = session.capture();
              applyStructure(
                basis,
                saveCustomPivotStyle(basis, customStyle, makeId, {
                  ...(activePivot ? { applyToPivotId: activePivot.id } : {}),
                  setAsDefault,
                }),
              );
              setPivotStyleDialog(undefined);
              scheduleFocusGrid();
            } catch (error) {
              editing.reject(error);
            }
          }}
          onCancel={() => {
            setPivotStyleDialog(undefined);
            scheduleFocusGrid();
          }}
        />
      )}
      {goToDialogOpen && (
        <GoToDialog
          items={[
            ...snapshot.document.names
              .filter(n => !n.area.invalid)
              .map<GoToTargetItem>(n => ({ label: n.name, reference: n.name })),
            ...goToHistory
              .filter(h => !snapshot.document.names.some(n => n.name.toLowerCase() === h.toLowerCase()))
              .map<GoToTargetItem>(h => ({ label: h, reference: h })),
          ]}
          onGoTo={handleGoToReference}
          onOpenSpecial={openGoToSpecial}
          onCancel={() => {
            setGoToDialogOpen(false);
            scheduleFocusGrid();
          }}
        />
      )}
      {goToSpecialDialogOpen && (
        <GoToSpecialDialog
          onApply={handleApplyGoToSpecial}
          onCancel={() => {
            setGoToSpecialDialogOpen(false);
            scheduleFocusGrid();
          }}
        />
      )}
      {definitionDraft && <NameDefinitionDialog definition={definitionDraft}
        sheets={snapshot.document.sheets}
        suspended={rangePicker !== undefined}
        onPickRange={handlePickRangeFromDefinition}
        onPreviewRefersTo={setNamePreviewRefersTo}
        onSubmit={handleDefinitionSubmit}
        onCancel={() => { setDefinitionDraft(undefined); scheduleFocusGrid(); }} />}
      {nameManagerOpen && <NameManagerDialog document={snapshot.document}
        suspended={rangePicker !== undefined || definitionDraft !== undefined}
        pickedExtent={pickedManagerExtent}
        onConsumePick={() => setPickedManagerExtent(undefined)}
        onPreviewRefersTo={setNamePreviewRefersTo}
        onNew={() => openCreateDialog(false)}
        onEdit={entry => openEditDialog(entry, true)}
        onDelete={handleDeleteNames}
        onPickRange={handlePickRangeFromManager}
        onApplyExtent={handleApplyManagerExtent}
        onClose={() => { setNameManagerOpen(false); setPickedManagerExtent(undefined); scheduleFocusGrid(); }} />}
      {applyNamesOpen && <ApplyNamesDialog
        names={visibleDefinedNames(snapshot.document, sheet.id)}
        onSubmit={handleApplyNamesSubmit}
        onCancel={() => { setApplyNamesOpen(false); scheduleFocusGrid(); }} />}
      {createFromSelectionOpen && <CreateFromSelectionDialog
        defaults={createFromSelectionOpen}
        onPlan={handlePlanCreateFromSelection}
        onCommit={handleCommitCreateFromSelection}
        onCancel={() => { setCreateFromSelectionOpen(undefined); scheduleFocusGrid(); }} />}
      {pasteNameState && <PasteNameDialog
        names={visibleDefinedNames(snapshot.document, sheet.id)}
        isEditingFormula={pasteNameState.editingFormula}
        onPasteName={name => {
          const targetSelection = pasteNameState.selection;
          const wasEditing = pasteNameState.editingFormula;
          editing.suspendBlur(false);
          setPasteNameState(undefined);
          if (wasEditing && editing.draft) {
            editing.insertText(name, targetSelection);
          } else {
            const initial = '=' + name;
            editing.begin(activeTarget, 'inline', initial, false, { start: initial.length, end: initial.length });
          }
        }}
        onPasteList={() => {
          try {
            const basis = session.capture();
            const command = pasteNameList(basis, sheet.id, selection.anchor, makeId);
            applyStructure(basis, command);
            setPasteNameState(undefined);
            return undefined;
          } catch (err: unknown) {
            return err instanceof Error ? err.message : String(err);
          }
        }}
        onCancel={() => {
          const wasEditing = pasteNameState.editingFormula;
          const surface = editing.draft?.surface;
          const sel = pasteNameState.selection;
          editing.suspendBlur(false);
          setPasteNameState(undefined);
          if (wasEditing && surface) {
            requestAnimationFrame(() => {
              const el = root.current?.querySelector<HTMLElement>(`[data-cell-editor="${surface}"]`);
              if (!el) return;
              el.focus({ preventScroll: true });
              if (!sel) return;
              if (el instanceof HTMLTextAreaElement) el.setSelectionRange(sel.start, sel.end);
              else restoreEditorSelectionOffsets(el, sel.start, sel.end);
            });
          } else {
            scheduleFocusGrid();
          }
        }} />}
      {insertChartDraft && <InsertChartDialog
        document={snapshot.document}
        sheetId={sheet.id}
        sourceFormula={insertChartDraft.sourceFormula}
        initialTab={insertChartDraft.tab}
        {...(insertChartDraft.category && { initialCategory: insertChartDraft.category })}
        onSubmit={(chartType, seriesBy, comboOverrides) => insertChartWithType(chartType, insertChartDraft.sourceFormula, seriesBy, undefined, comboOverrides)}
        onCancel={() => { setInsertChartDraft(undefined); scheduleFocusGrid(); }}
      />}
      {changeTypeChart && <InsertChartDialog
        document={snapshot.document}
        sheetId={changeTypeChart.placement.sheetId}
        sourceFormula={changeTypeChart.source.kind === 'range'
          ? changeTypeChart.source.formula
          : resolveChartSourceFormula(snapshot.document)}
        initialTab="all"
        mode="change"
        initialChart={changeTypeChart}
        onSubmit={(chartType, seriesBy, comboOverrides) => handleChangeChartTypeSubmit(changeTypeChart.id, chartType, seriesBy, comboOverrides)}
        onCancel={() => { setChangeTypeChartId(undefined); }}
      />}
      {selectDataModal && selectDataChart && <SelectDataDialog
        document={snapshot.document}
        chart={selectDataChart}
        makeId={makeId}
        suspended={rangePicker !== undefined}
        pickedRange={selectDataModal.pickedRange}
        onConsumePickedRange={() => setSelectDataModal(cur => cur ? { chartId: cur.chartId } : undefined)}
        onPickRange={handlePickSelectDataRange}
        onSubmit={patch => {
          handleUpdateChart(selectDataChart.id, patch);
          setSelectDataModal(undefined);
        }}
        onCancel={() => setSelectDataModal(undefined)}
      />}
      {moveChart && <MoveChartDialog
        sheets={sheets}
        chart={moveChart}
        onSubmit={target => handleMoveChartSubmit(moveChart.id, target)}
        onCancel={() => setMoveChartId(undefined)}
      />}
      {compressDialogDrawingId && <CompressPicturesDialog
        onSubmit={payload => { void handleCompressPicturesSubmit(compressDialogDrawingId, payload); }}
        onCancel={() => setCompressDialogDrawingId(undefined)}
      />}
      {createPivotDraft && <CreatePivotTableDialog
        sourceText={createPivotDraft.sourceText}
        placement={createPivotDraft.placement}
        locationText={createPivotDraft.locationText}
        suspended={rangePicker !== undefined}
        onChangeSource={sourceText => setCreatePivotDraft(current => current ? { ...current, sourceText } : undefined)}
        onChangePlacement={placement => setCreatePivotDraft(current => current ? { ...current, placement } : undefined)}
        onChangeLocation={locationText => setCreatePivotDraft(current => current ? { ...current, locationText } : undefined)}
        onPickSource={handlePickPivotSource}
        onPickLocation={handlePickPivotLocation}
        onSubmit={handleCreatePivotSubmit}
        onCancel={() => { setCreatePivotDraft(undefined); scheduleFocusGrid(); }}
      />}
      {createSparklineDraft && <CreateSparklinesDialog
        dataText={createSparklineDraft.dataText}
        locationText={createSparklineDraft.locationText}
        suspended={rangePicker !== undefined}
        onChangeData={dataText => setCreateSparklineDraft(current => current ? { ...current, dataText } : undefined)}
        onChangeLocation={locationText => setCreateSparklineDraft(current => current ? { ...current, locationText } : undefined)}
        onPickData={handlePickSparklineData}
        onPickLocation={handlePickSparklineLocation}
        onSubmit={handleCreateSparklineSubmit}
        onCancel={() => { setCreateSparklineDraft(undefined); scheduleFocusGrid(); }}
      />}
      {editSparklineDraft && <EditSparklineDataDialog
        mode={editSparklineDraft.mode}
        dataText={editSparklineDraft.dataText}
        locationText={editSparklineDraft.locationText}
        suspended={rangePicker !== undefined}
        onChangeData={dataText => setEditSparklineDraft(current => current ? { ...current, dataText } : undefined)}
        onChangeLocation={locationText => setEditSparklineDraft(current => current ? { ...current, locationText } : undefined)}
        onPickData={handlePickEditSparklineData}
        onPickLocation={handlePickEditSparklineLocation}
        onSubmit={handleEditSparklineSubmit}
        onCancel={() => { setEditSparklineDraft(undefined); scheduleFocusGrid(); }}
      />}
      {hiddenEmptySparklineGroupId && (() => {
        const targetGroup = sheet.sparklineGroups?.find(g => g.id === hiddenEmptySparklineGroupId);
        if (!targetGroup) return null;
        return (
          <HiddenEmptyCellsDialog
            sparklineType={targetGroup.type}
            initialEmptyMode={targetGroup.displayEmptyCellsAs ?? 'gap'}
            initialDisplayHidden={targetGroup.displayHidden === true}
            onSubmit={handleHiddenEmptySubmit}
            onCancel={() => { setHiddenEmptySparklineGroupId(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
      {dateAxisSparklineDraft && <SparklineDateAxisDialog
        dateText={dateAxisSparklineDraft.dateText}
        suspended={rangePicker !== undefined}
        onChangeDate={dateText => setDateAxisSparklineDraft(current => current ? { ...current, dateText } : undefined)}
        onPickDate={handlePickSparklineDateAxis}
        onSubmit={handleDateAxisSubmit}
        onCancel={() => { setDateAxisSparklineDraft(undefined); scheduleFocusGrid(); }}
      />}
      {customAxisSparklineDraft && <SparklineCustomAxisDialog
        bound={customAxisSparklineDraft.bound}
        initialValue={customAxisSparklineDraft.initialValue}
        onSubmit={handleCustomAxisSubmit}
        onCancel={() => { setCustomAxisSparklineDraft(undefined); scheduleFocusGrid(); }}
      />}
      {validationDialogDraft && <DataValidationDialog
        draft={validationDialogDraft.draft}
        suspended={rangePicker !== undefined}
        onChange={nextDraft => setValidationDialogDraft(current => current ? { ...current, draft: nextDraft } : undefined)}
        onPickFormula={handlePickValidationFormula}
        onSubmit={handleDataValidationSubmit}
        onCancel={() => { setValidationDialogDraft(undefined); scheduleFocusGrid(); }}
      />}
      {validationViolation && <ValidationErrorDialog
        errorStyle={validationViolation.violation.errorStyle}
        title={validationViolation.violation.title}
        message={validationViolation.violation.message}
        onRetry={() => {
          const handlers = validationViolation;
          setValidationViolation(undefined);
          handlers.retry();
        }}
        onAccept={() => {
          const handlers = validationViolation;
          setValidationViolation(undefined);
          handlers.accept();
        }}
        onCancel={() => {
          const handlers = validationViolation;
          setValidationViolation(undefined);
          handlers.cancel();
        }}
      />}
      {fieldSettingsModal && settingsPivot && <FieldSettingsDialog
        key={`${fieldSettingsModal.pivotId}:${fieldSettingsModal.request.mode}:${fieldSettingsModal.request.mode === 'value' ? fieldSettingsModal.request.field.id : `${fieldSettingsModal.request.area}:${fieldSettingsModal.request.field.fieldName}`}`}
        document={snapshot.document}
        pivot={settingsPivot}
        request={fieldSettingsModal.request}
        locale={locale}
        usedCodes={usedNumberCodes}
        onSaveValueField={handleSaveValueFieldSettings}
        onSaveAxisField={handleSaveAxisFieldSettings}
        onCancel={() => { setFieldSettingsModal(undefined); scheduleFocusGrid(); }}
      />}
      {optionsPivot && <PivotOptionsDialog
        pivot={optionsPivot}
        existingNames={(snapshot.document.pivots ?? [])
          .filter(p => p.id !== optionsPivot.id && p.target.sheetId === optionsPivot.target.sheetId)
          .map(p => p.name)}
        onSave={patch => {
          handleUpdatePivotLayout(optionsPivot.id, patch);
          setPivotOptionsOpen(false);
          scheduleFocusGrid();
        }}
        onCancel={() => { setPivotOptionsOpen(false); scheduleFocusGrid(); }}
      />}
      {pivotGroupModal && (() => {
        const gPivot = snapshot.document.pivots?.find(p => p.id === pivotGroupModal.pivotId);
        if (!gPivot) return null;
        const { records, fieldFormats } = extractPivotRecords(snapshot.document, gPivot.source);
        const fmt = fieldFormats[pivotGroupModal.fieldName] ?? '';
        const isDate = /[dmyhs]/iu.test(fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]/gu, ''));
        let minValue: number | undefined;
        let maxValue: number | undefined;
        for (const rec of records) {
          const val = rec[pivotGroupModal.fieldName];
          if (typeof val === 'number' && Number.isFinite(val)) {
            if (minValue === undefined || val < minValue) minValue = val;
            if (maxValue === undefined || val > maxValue) maxValue = val;
          }
        }
        const existingForBase = (gPivot.fieldGroups ?? []).filter(fg => fg.baseField === pivotGroupModal.fieldName);
        return (
          <PivotGroupDialog
            fieldName={pivotGroupModal.fieldName}
            isDate={isDate}
            minValue={minValue}
            maxValue={maxValue}
            existingGroups={existingForBase}
            onApply={newGroups => {
              const otherGroups = (gPivot.fieldGroups ?? []).filter(fg => fg.baseField !== pivotGroupModal.fieldName);
              const oldVirtual = new Set(existingForBase.filter(fg => fg.name !== pivotGroupModal.fieldName).map(fg => fg.name));
              const newVirtual = newGroups.filter(fg => fg.name !== pivotGroupModal.fieldName).map(fg => fg.name).reverse();
              const inject = (axis: readonly PivotAxisField[]): PivotAxisField[] => {
                const cleaned = axis.filter(f => !oldVirtual.has(f.fieldName));
                const idx = cleaned.findIndex(f => f.fieldName === pivotGroupModal.fieldName);
                if (idx < 0) return cleaned;
                const copy = [...cleaned];
                copy.splice(idx, 0, ...newVirtual.map(name => ({ fieldName: name })));
                return copy;
              };
              handleUpdatePivotLayout(gPivot.id, {
                fieldGroups: [...otherGroups, ...newGroups],
                rows: pivotGroupModal.area === 'rows' ? inject(gPivot.rows) : gPivot.rows,
                columns: pivotGroupModal.area === 'columns' ? inject(gPivot.columns) : gPivot.columns,
              });
              setPivotGroupModal(undefined);
              scheduleFocusGrid();
            }}
            onCancel={() => { setPivotGroupModal(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
      {insertSlicersOpen && activePivot && (
        <InsertSlicersDialog
          fields={extractPivotRecords(snapshot.document, activePivot.source, activePivot.fieldGroups).fields}
          onInsert={selectedFields => {
            const basis = session.capture();
            const res = insertSlicers(basis, activePivot.id, selectedFields, makeId);
            applyStructure(basis, res.command);
            if (res.slicerIds[0]) handleSelectSlicer(res.slicerIds[0]);
            setInsertSlicersOpen(false);
            scheduleFocusGrid();
          }}
          onCancel={() => { setInsertSlicersOpen(false); scheduleFocusGrid(); }}
        />
      )}
      {reportConnectionsSlicerId && (() => {
        const targetSlicer = snapshot.document.slicers?.find(s => s.id === reportConnectionsSlicerId);
        if (!targetSlicer) return null;
        return (
          <ReportConnectionsDialog
            slicer={targetSlicer}
            document={snapshot.document}
            onSave={pivotIds => {
              const basis = session.capture();
              applyStructure(basis, updateSlicer(basis, targetSlicer.id, { pivotIds }, makeId));
              setReportConnectionsSlicerId(undefined);
              scheduleFocusGrid();
            }}
            onCancel={() => { setReportConnectionsSlicerId(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
      {slicerSettingsId && (() => {
        const targetSlicer = snapshot.document.slicers?.find(s => s.id === slicerSettingsId);
        if (!targetSlicer) return null;
        return (
          <SlicerSettingsDialog
            slicer={targetSlicer}
            onSave={patch => {
              const basis = session.capture();
              applyStructure(basis, updateSlicer(basis, targetSlicer.id, patch, makeId), undefined, false, true);
              setSlicerSettingsId(undefined);
              scheduleFocusGrid();
            }}
            onCancel={() => { setSlicerSettingsId(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
      {slicerStyleModal && (
        <NewSlicerStyleDialog
          theme={snapshot.document.theme}
          existingCount={snapshot.document.customSlicerStyles?.length ?? 0}
          mode={slicerStyleModal.mode}
          initialStyle={slicerStyleModal.initialStyle}
          onSubmit={(style, setAsDefault) => {
            const basis = session.capture();
            applyStructure(
              basis,
              saveCustomSlicerStyle(basis, style, setAsDefault, activeSlicer?.id),
              undefined,
              false,
              true,
            );
            setSlicerStyleModal(undefined);
            scheduleFocusGrid();
          }}
          onCancel={() => { setSlicerStyleModal(undefined); scheduleFocusGrid(); }}
        />
      )}
      {insertTimelinesOpen && activePivot && (
        <InsertTimelinesDialog
          fields={detectPivotDateFields(snapshot.document, activePivot)}
          onInsert={selectedFields => {
            const basis = session.capture();
            const res = insertTimelines(basis, activePivot.id, selectedFields, makeId);
            applyStructure(basis, res.command);
            if (res.timelineIds[0]) handleSelectTimeline(res.timelineIds[0]);
            setInsertTimelinesOpen(false);
            scheduleFocusGrid();
          }}
          onCancel={() => { setInsertTimelinesOpen(false); scheduleFocusGrid(); }}
        />
      )}
      {reportConnectionsTimelineId && (() => {
        const targetTimeline = snapshot.document.timelines?.find(t => t.id === reportConnectionsTimelineId);
        if (!targetTimeline) return null;
        return (
          <TimelineReportConnectionsDialog
            timeline={targetTimeline}
            document={snapshot.document}
            onSave={pivotIds => {
              const basis = session.capture();
              applyStructure(basis, updateTimeline(basis, targetTimeline.id, { pivotIds }, makeId));
              setReportConnectionsTimelineId(undefined);
              scheduleFocusGrid();
            }}
            onCancel={() => { setReportConnectionsTimelineId(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
      {filterConnectionsPivotId && (() => {
        const targetPivot = snapshot.document.pivots?.find(p => p.id === filterConnectionsPivotId);
        if (!targetPivot) return null;
        return (
          <FilterConnectionsDialog
            pivotId={targetPivot.id}
            pivotName={targetPivot.name}
            slicers={snapshot.document.slicers ?? []}
            timelines={snapshot.document.timelines ?? []}
            document={snapshot.document}
            onSave={(slicerIds, timelineIds) => {
              const basis = session.capture();
              applyStructure(basis, setPivotFilterConnections(basis, targetPivot.id, slicerIds, timelineIds, makeId));
              setFilterConnectionsPivotId(undefined);
              scheduleFocusGrid();
            }}
            onCancel={() => { setFilterConnectionsPivotId(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
      {timelineStyleModal && (
        <NewTimelineStyleDialog
          theme={snapshot.document.theme}
          existingCount={snapshot.document.customTimelineStyles?.length ?? 0}
          mode={timelineStyleModal.mode}
          initialStyle={timelineStyleModal.initialStyle}
          onSubmit={(style, setAsDefault) => {
            const basis = session.capture();
            applyStructure(
              basis,
              saveCustomTimelineStyle(basis, style, {
                ...(activeTimeline ? { applyToTimelineId: activeTimeline.id } : {}),
                setAsDefault,
              }),
              undefined,
              false,
              true,
            );
            setTimelineStyleModal(undefined);
            scheduleFocusGrid();
          }}
          onCancel={() => { setTimelineStyleModal(undefined); scheduleFocusGrid(); }}
        />
      )}
      {calculatedFieldDialogOpen && activePivot && (
        <CalculatedFieldDialog
          pivot={activePivot}
          sourceFields={extractPivotRecords(snapshot.document, activePivot.source).fields}
          onSave={(field, previousName, keepOpen) => {
            const existing = activePivot.calculatedFields ?? [];
            const nextCalcFields = previousName
              ? existing.map(cf => cf.name === previousName ? field : cf)
              : [...existing, field];
            const hasValue = previousName
              ? activePivot.values.some(v => v.fieldName.toLowerCase() === previousName.toLowerCase())
              : activePivot.values.some(v => v.fieldName.toLowerCase() === field.name.toLowerCase());
            const nextValues = previousName
              ? activePivot.values.map(v => v.fieldName.toLowerCase() === previousName.toLowerCase() ? { ...v, fieldName: field.name } : v)
              : hasValue
                ? activePivot.values
                : [...activePivot.values, { id: makeId(), fieldName: field.name, aggregation: 'sum' as const }];
            handleUpdatePivotLayout(activePivot.id, {
              calculatedFields: nextCalcFields,
              values: nextValues,
            });
            if (!keepOpen) {
              setCalculatedFieldDialogOpen(false);
              scheduleFocusGrid();
            }
          }}
          onDelete={(delName, keepOpen) => {
            const nextCalcFields = (activePivot.calculatedFields ?? []).filter(cf => cf.name !== delName);
            const nextValues = activePivot.values.filter(v => v.fieldName.toLowerCase() !== delName.toLowerCase());
            handleUpdatePivotLayout(activePivot.id, {
              ...(nextCalcFields.length > 0 ? { calculatedFields: nextCalcFields } : { calculatedFields: [] }),
              values: nextValues,
            });
            if (!keepOpen) {
              setCalculatedFieldDialogOpen(false);
              scheduleFocusGrid();
            }
          }}
          onCancel={() => { setCalculatedFieldDialogOpen(false); scheduleFocusGrid(); }}
        />
      )}
      {pivotContextMenu && (() => {
        const menuPivot = snapshot.document.pivots?.find(p => p.id === pivotContextMenu.pivotId);
        if (!menuPivot) return null;
        const targetRef = { sheetId: sheet.id, row: pivotContextMenu.coord.row, column: pivotContextMenu.coord.column };
        const menuActiveField = resolveActivePivotField(snapshot.document, menuPivot, targetRef);
        const menuValueField = menuActiveField?.valueField ?? menuPivot.values[0];
        const isDataCell = Boolean(menuActiveField?.area === 'values' || menuActiveField?.valueField);
        return (
          <PivotContextMenu
            x={pivotContextMenu.x}
            y={pivotContextMenu.y}
            pivot={menuPivot}
            activeField={menuActiveField}
            activeValueField={menuValueField}
            isDataCell={isDataCell}
            fieldListOpen={pivotFieldListOpen}
            onCopy={() => run({ kind: 'copy' })}
            onFormatCells={() => openStructure('format-cells', { id: sheet.id, ranges: ranges() })}
            onNumberFormat={() => openStructure('format-cells', { id: sheet.id, ranges: ranges() }, 'Number')}
            onRefresh={handlePivotRefresh}
            onSort={direction => {
              if (isDataCell) {
                const sortCtx = resolvePivotCellSortContext(snapshot.document, menuPivot, targetRef);
                if (sortCtx) {
                  if (sortCtx.canSortTopToBottom) {
                    const sortRule = {
                      direction,
                      byValueFieldId: sortCtx.valueField.id,
                      ...(sortCtx.colScope.length > 0 ? { byScope: sortCtx.colScope } : {}),
                    };
                    const targetRowField = sortCtx.rowFieldName ?? menuPivot.rows[0]?.fieldName;
                    handleUpdatePivotLayout(menuPivot.id, {
                      rows: menuPivot.rows.map(r => r.fieldName === targetRowField ? { ...r, sort: sortRule } : r),
                    });
                    return;
                  }
                  if (sortCtx.canSortLeftToRight) {
                    const sortRule = {
                      direction,
                      byValueFieldId: sortCtx.valueField.id,
                      ...(sortCtx.rowScope.length > 0 ? { byScope: sortCtx.rowScope } : {}),
                    };
                    const targetColField = sortCtx.colFieldName ?? menuPivot.columns[0]?.fieldName;
                    handleUpdatePivotLayout(menuPivot.id, {
                      columns: menuPivot.columns.map(c => c.fieldName === targetColField ? { ...c, sort: sortRule } : c),
                    });
                    return;
                  }
                }
              }
              const sortRule = menuValueField
                ? { direction, byValueFieldId: menuValueField.id }
                : { direction };
              if (menuActiveField?.area === 'columns' && menuActiveField.axisField) {
                handleUpdatePivotLayout(menuPivot.id, {
                  columns: menuPivot.columns.map(c => c.fieldName === menuActiveField.axisField!.fieldName ? { ...c, sort: sortRule } : c),
                });
              } else if (menuActiveField?.area === 'rows' && menuActiveField.axisField) {
                handleUpdatePivotLayout(menuPivot.id, {
                  rows: menuPivot.rows.map(r => r.fieldName === menuActiveField.axisField!.fieldName ? { ...r, sort: sortRule } : r),
                });
              } else if (menuPivot.rows.length > 0) {
                handleUpdatePivotLayout(menuPivot.id, {
                  rows: menuPivot.rows.map((r, i) => i === 0 ? { ...r, sort: sortRule } : r),
                });
              } else if (menuPivot.columns.length > 0) {
                handleUpdatePivotLayout(menuPivot.id, {
                  columns: menuPivot.columns.map((c, i) => i === 0 ? { ...c, sort: sortRule } : c),
                });
              }
            }}
            onMoreSortOptions={() => {
              if (isDataCell) {
                const sortCtx = resolvePivotCellSortContext(snapshot.document, menuPivot, targetRef);
                if (sortCtx && (sortCtx.canSortTopToBottom || sortCtx.canSortLeftToRight)) {
                  setSortByValueModal({ pivotId: menuPivot.id, context: sortCtx });
                  return;
                }
              }
              const axisField = menuActiveField?.axisField ?? menuPivot.rows[0] ?? menuPivot.columns[0];
              if (!axisField) return;
              const area = menuActiveField?.area === 'columns' || (menuPivot.rows.length === 0 && menuPivot.columns.length > 0)
                ? 'columns' : 'rows';
              setFieldSettingsModal({ pivotId: menuPivot.id, request: { mode: 'axis', area, field: axisField } });
            }}
            onOpenAxisFilter={mode => {
              if (!menuActiveField?.axisField || (menuActiveField.area !== 'rows' && menuActiveField.area !== 'columns')) return;
              setPivotAxisFilterModal({
                pivotId: menuPivot.id,
                area: menuActiveField.area,
                fieldName: menuActiveField.fieldName,
                mode,
              });
            }}
            onClearAxisFilter={() => {
              if (!menuActiveField?.axisField || (menuActiveField.area !== 'rows' && menuActiveField.area !== 'columns')) return;
              const stripFilters = (f: PivotAxisField): PivotAxisField => {
                const { hiddenItems: _h, labelFilter: _l, valueFilter: _v, ...rest } = f;
                return rest;
              };
              if (menuActiveField.area === 'rows') {
                handleUpdatePivotLayout(menuPivot.id, {
                  rows: menuPivot.rows.map(r => r.fieldName === menuActiveField.fieldName ? stripFilters(r) : r),
                });
              } else {
                handleUpdatePivotLayout(menuPivot.id, {
                  columns: menuPivot.columns.map(c => c.fieldName === menuActiveField.fieldName ? stripFilters(c) : c),
                });
              }
            }}
            onOpenGroup={() => {
              if (!menuActiveField?.axisField || (menuActiveField.area !== 'rows' && menuActiveField.area !== 'columns')) return;
              const groups = menuPivot.fieldGroups ?? [];
              const owningGroup = groups.find(fg => fg.name === menuActiveField.fieldName);
              setPivotGroupModal({
                pivotId: menuPivot.id,
                area: menuActiveField.area,
                fieldName: owningGroup ? owningGroup.baseField : menuActiveField.fieldName,
              });
            }}
            onUngroup={() => {
              if (!menuActiveField?.axisField || (menuActiveField.area !== 'rows' && menuActiveField.area !== 'columns')) return;
              const groups = menuPivot.fieldGroups ?? [];
              const owningGroup = groups.find(fg => fg.name === menuActiveField.fieldName || fg.baseField === menuActiveField.fieldName);
              if (!owningGroup) return;
              const base = owningGroup.baseField;
              const removedVirtual = new Set(groups.filter(fg => fg.baseField === base && fg.name !== base).map(fg => fg.name));
              const nextGroups = groups.filter(fg => fg.baseField !== base);
              handleUpdatePivotLayout(menuPivot.id, {
                fieldGroups: nextGroups,
                rows: menuPivot.rows.filter(r => !removedVirtual.has(r.fieldName)),
                columns: menuPivot.columns.filter(c => !removedVirtual.has(c.fieldName)),
              });
            }}
            onRemoveField={() => {
              if (!menuActiveField) return;
              if (menuActiveField.area === 'values' && menuActiveField.valueField) {
                handleUpdatePivotLayout(menuPivot.id, {
                  values: menuPivot.values.filter(v => v.id !== menuActiveField.valueField!.id),
                });
              } else if (menuActiveField.area === 'rows') {
                handleUpdatePivotLayout(menuPivot.id, {
                  rows: menuPivot.rows.filter(r => r.fieldName !== menuActiveField.fieldName),
                });
              } else if (menuActiveField.area === 'columns') {
                handleUpdatePivotLayout(menuPivot.id, {
                  columns: menuPivot.columns.filter(c => c.fieldName !== menuActiveField.fieldName),
                });
              } else if (menuActiveField.area === 'filters') {
                handleUpdatePivotLayout(menuPivot.id, {
                  filters: menuPivot.filters.filter(f => f.fieldName !== menuActiveField.fieldName),
                });
              }
            }}
            onSummarizeBy={aggregation => {
              if (!menuValueField) return;
              handleUpdatePivotLayout(menuPivot.id, {
                values: menuPivot.values.map(v => v.id === menuValueField.id ? { ...v, aggregation } : v),
              });
            }}
            onShowValuesAs={showValuesAs => {
              if (!menuValueField) return;
              handleUpdatePivotLayout(menuPivot.id, {
                values: menuPivot.values.map(v => {
                  if (v.id !== menuValueField.id) return v;
                  const { showValuesAs: _prev, baseField: _bf, baseItem: _bi, ...rest } = v;
                  return showValuesAs === 'none' ? rest : { ...rest, showValuesAs };
                }),
              });
            }}
            onShowDetails={() => { handlePivotDrillDown(targetRef); }}
            onOpenFieldSettings={(mode, initialTab) => {
              if (mode === 'value' && menuValueField) {
                setFieldSettingsModal({
                  pivotId: menuPivot.id,
                  request: { mode: 'value', field: menuValueField, ...(initialTab ? { initialTab } : {}) },
                });
              } else if (mode === 'axis' && menuActiveField?.axisField &&
                (menuActiveField.area === 'rows' || menuActiveField.area === 'columns')) {
                setFieldSettingsModal({
                  pivotId: menuPivot.id,
                  request: { mode: 'axis', area: menuActiveField.area, field: menuActiveField.axisField },
                });
              }
            }}
            onOpenPivotOptions={() => setPivotOptionsOpen(true)}
            onToggleFieldList={() => setPivotFieldListOpen(open => !open)}
            onClose={() => { setPivotContextMenu(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
      {sortByValueModal && (() => {
        const sortPivot = snapshot.document.pivots?.find(p => p.id === sortByValueModal.pivotId);
        if (!sortPivot) return null;
        const { context } = sortByValueModal;
        return (
          <SortByValueDialog
            context={context}
            onApply={({ direction, axis }) => {
              const scope = axis === 'rows' ? context.colScope : context.rowScope;
              const sortRule = {
                direction,
                byValueFieldId: context.valueField.id,
                ...(scope.length > 0 ? { byScope: scope } : {}),
              };
              if (axis === 'rows') {
                const targetRowField = context.rowFieldName ?? sortPivot.rows[0]?.fieldName;
                handleUpdatePivotLayout(sortPivot.id, {
                  rows: sortPivot.rows.map(r => r.fieldName === targetRowField ? { ...r, sort: sortRule } : r),
                });
              } else {
                const targetColField = context.colFieldName ?? sortPivot.columns[0]?.fieldName;
                handleUpdatePivotLayout(sortPivot.id, {
                  columns: sortPivot.columns.map(c => c.fieldName === targetColField ? { ...c, sort: sortRule } : c),
                });
              }
              setSortByValueModal(undefined);
              scheduleFocusGrid();
            }}
            onCancel={() => { setSortByValueModal(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
      {changePivotSourceDraft && <ChangePivotSourceDialog
        sourceText={changePivotSourceDraft.sourceText}
        suspended={rangePicker !== undefined}
        onChangeSource={sourceText => setChangePivotSourceDraft(current => current ? { ...current, sourceText } : undefined)}
        onPickSource={handlePickChangePivotSource}
        onSubmit={handleChangePivotSourceSubmit}
        onCancel={() => { setChangePivotSourceDraft(undefined); scheduleFocusGrid(); }}
      />}
      {movePivotDraft && <MovePivotTableDialog
        placement={movePivotDraft.placement}
        locationText={movePivotDraft.locationText}
        suspended={rangePicker !== undefined}
        onChangePlacement={placement => setMovePivotDraft(current => current ? { ...current, placement } : undefined)}
        onChangeLocation={locationText => setMovePivotDraft(current => current ? { ...current, locationText } : undefined)}
        onPickLocation={handlePickMovePivotLocation}
        onSubmit={handleMovePivotSubmit}
        onCancel={() => { setMovePivotDraft(undefined); scheduleFocusGrid(); }}
      />}
      {rangePicker && <RangePickerWidget initialRange={rangePicker.initial}
        onChange={range => setRangePicker(prev => prev ? { ...prev, initial: range } : undefined)}
        onConfirm={range => rangePicker.onDone(range)}
        onCancel={() => rangePicker.onDone(null)} />}
      {sortDialog && <SortDialog document={sortDialog.basis.document}
        sheet={sortDialog.basis.document.sheets.find(item => item.id === sheet.id)!}
        range={sortDialog.range} draft={sortDialog.draft}
        customLists={preferences.customSortLists ?? []}
        onSaveCustomLists={next => setPreferences(current => ({ ...current, customSortLists: next }))}
        onSubmit={submitSort} onOptions={openSortOptions}
        onCancel={() => { setSortDialog(undefined); scheduleFocusGrid(); }} />}
      {sortOptions && <SortOptionsDialog caseSensitive={sortOptions.draft.caseSensitive}
        onSubmit={finishSortOptions} onCancel={cancelSortOptions} />}
      {sortWarning && <SortWarningDialog selection={sortWarning.selection} region={sortWarning.region}
        onChoose={expand => sortWarning.resume(expand)} onCancel={() => sortWarning.resume(null)} />}
      {subtotalSortWarning && <SubtotalSortWarningDialog
        onConfirm={() => {
          const pending = subtotalSortWarning;
          setSubtotalSortWarning(undefined);
          try {
            requireDocument(session.isCurrentAuthored(pending.basis), 'The workbook changed. Open Sort again.');
            runSort(pending.range, pending.draft, true);
          } catch (error) { editing.reject(error); }
        }}
        onCancel={() => { setSubtotalSortWarning(undefined); scheduleFocusGrid(); }}
      />}
      {removeDuplicatesDialog && <RemoveDuplicatesDialog
        sheet={removeDuplicatesDialog.basis.document.sheets.find(item => item.id === sheet.id)!}
        range={removeDuplicatesDialog.range}
        initialHasHeaders={removeDuplicatesDialog.hasHeaders}
        onSubmit={submitRemoveDuplicates}
        onCancel={() => { setRemoveDuplicatesDialog(undefined); scheduleFocusGrid(); }}
      />}
      {removeDuplicatesWarning && <RemoveDuplicatesWarningDialog
        selection={removeDuplicatesWarning.selection}
        region={removeDuplicatesWarning.region}
        onChoose={expand => removeDuplicatesWarning.resume(expand)}
        onCancel={() => removeDuplicatesWarning.resume(null)}
      />}
      {removeDuplicatesResult && <RemoveDuplicatesResultDialog
        removedCount={removeDuplicatesResult.removedCount}
        uniqueCount={removeDuplicatesResult.uniqueCount}
        onClose={() => { setRemoveDuplicatesResult(undefined); scheduleFocusGrid(); }}
      />}
      {textToColumnsDialog && <TextToColumnsDialog
        document={textToColumnsDialog.basis.document}
        sheetId={sheet.id}
        source={textToColumnsDialog.source}
        destinationText={textToColumnsDialog.destinationText}
        onDestinationTextChange={text =>
          setTextToColumnsDialog(current => (current ? { ...current, destinationText: text } : undefined))
        }
        onPickDestination={handlePickTextToColumnsDestination}
        rangePicking={!!rangePicker}
        onSubmit={submitTextToColumns}
        onCancel={() => { setTextToColumnsDialog(undefined); scheduleFocusGrid(); }}
      />}
      {dataTableDialog && <DataTableDialog
        rowInputText={dataTableDialog.rowInputText}
        columnInputText={dataTableDialog.columnInputText}
        onRowInputChange={text => setDataTableDialog(current => (current ? { ...current, rowInputText: text, error: '' } : undefined))}
        onColumnInputChange={text => setDataTableDialog(current => (current ? { ...current, columnInputText: text, error: '' } : undefined))}
        onPickRowInput={() => handlePickDataTableInput('row')}
        onPickColumnInput={() => handlePickDataTableInput('column')}
        rangePicking={!!rangePicker}
        error={dataTableDialog.error}
        onSubmit={submitDataTable}
        onCancel={() => { setDataTableDialog(undefined); scheduleFocusGrid(); }}
      />}
      {goalSeekDialog && <GoalSeekDialog
        setCellText={goalSeekDialog.setCellText}
        toValueText={goalSeekDialog.toValueText}
        changingCellText={goalSeekDialog.changingCellText}
        onSetCellChange={text => setGoalSeekDialog(current => (current ? { ...current, setCellText: text, error: '' } : undefined))}
        onToValueChange={text => setGoalSeekDialog(current => (current ? { ...current, toValueText: text, error: '' } : undefined))}
        onChangingCellChange={text => setGoalSeekDialog(current => (current ? { ...current, changingCellText: text, error: '' } : undefined))}
        onPickSetCell={() => handlePickGoalSeekCell('set')}
        onPickChangingCell={() => handlePickGoalSeekCell('changing')}
        rangePicking={!!rangePicker}
        error={goalSeekDialog.error}
        onSubmit={submitGoalSeek}
        onCancel={() => { setGoalSeekDialog(undefined); scheduleFocusGrid(); }}
      />}
      {goalSeekStatus && <GoalSeekStatusDialog
        cellAddress={goalSeekStatus.setCellAddress}
        state={goalSeekStatus.session.state}
        paused={goalSeekStatus.paused}
        numberFormat={goalSeekStatus.setCellNumberFormat}
        onStep={() => setGoalSeekStatus(current => (
          current && current.session.state.status === 'running'
            ? { ...current, paused: true, session: stepGoalSeek(current.session) }
            : current
        ))}
        onTogglePause={() => setGoalSeekStatus(current => (
          current ? { ...current, paused: !current.paused } : current
        ))}
        onApply={applyGoalSeekStatus}
        onCancel={() => { setGoalSeekStatus(undefined); scheduleFocusGrid(); }}
      />}
      {scenarioManagerOpen && !scenarioEditDraft && !scenarioValuesDraft && !mergeScenariosOpen && !scenarioSummaryDraft && <ScenarioManagerDialog
        scenarios={sheet.scenarios ?? []}
        sheetProtected={Boolean(sheet.protection?.enabled)}
        initialSelectedId={scenarioManagerSelectedId}
        error={scenarioManagerError}
        onAdd={openAddScenario}
        onEdit={openEditScenario}
        onDelete={handleDeleteScenario}
        onMerge={() => { setMergeScenariosError(''); setMergeScenariosOpen(true); }}
        onSummary={() => {
          const inferred = inferScenarioResultCells(session.capture().document, sheet.id);
          setScenarioSummaryDraft({
            resultCellsText: inferred.length > 0 ? formatChangingCellsRef(inferred) : '',
            error: '',
          });
        }}
        onShow={handleShowScenario}
        onClose={() => { setScenarioManagerOpen(false); setScenarioManagerError(''); scheduleFocusGrid(); }}
      />}
      {mergeScenariosOpen && <MergeScenariosDialog
        books={[
          {
            id: 'this-workbook',
            label: activeFile.name || 'This workbook',
            sheets: snapshot.document.sheets
              .filter(s => s.kind !== 'chartsheet')
              .map(s => ({ id: s.id, name: s.name, scenarios: s.scenarios ?? [] })),
          },
          ...externalScenarioBooks,
        ]}
        error={mergeScenariosError}
        onBrowseFile={file => { void handleBrowseScenarioBook(file); }}
        onMerge={handleMergeScenarios}
        onCancel={() => { setMergeScenariosOpen(false); setMergeScenariosError(''); }}
      />}
      {scenarioSummaryDraft && <ScenarioSummaryDialog
        resultCellsText={scenarioSummaryDraft.resultCellsText}
        rangePicking={!!rangePicker}
        error={scenarioSummaryDraft.error}
        onResultCellsChange={text => setScenarioSummaryDraft(current => (current ? { ...current, resultCellsText: text, error: '' } : undefined))}
        onPickResultCells={handlePickScenarioResultCells}
        onSubmit={handleSubmitScenarioSummary}
        onCancel={() => setScenarioSummaryDraft(undefined)}
      />}
      {forecastSheetDraft && (() => {
        const preview = computeForecastPreview();
        const isDateTimeline = Boolean(
          preview.plan?.timeline.kind === 'calendar'
          || (preview.plan?.timelineNumberFormat && /[dmy]/iu.test(preview.plan.timelineNumberFormat))
          || /^\d{4}-\d{1,2}-\d{1,2}$/u.test(forecastSheetDraft.forecastEndText.trim()),
        );
        return (
          <ForecastSheetDialog
            isDateTimeline={isDateTimeline}
            chartKind={forecastSheetDraft.chartKind}
            forecastStartText={forecastSheetDraft.forecastStartText}
            forecastEndText={forecastSheetDraft.forecastEndText}
            confidenceInterval={forecastSheetDraft.confidenceInterval}
            confidencePercent={forecastSheetDraft.confidencePercent}
            seasonalityMode={forecastSheetDraft.seasonalityMode}
            seasonalityValue={forecastSheetDraft.seasonalityValue}
            includeStats={forecastSheetDraft.includeStats}
            timelineRangeText={forecastSheetDraft.timelineRangeText}
            valuesRangeText={forecastSheetDraft.valuesRangeText}
            fillMissing={forecastSheetDraft.fillMissing}
            aggregation={forecastSheetDraft.aggregation}
            previewPlan={preview.plan}
            previewError={preview.error}
            error={forecastSheetDraft.error}
            rangePicking={!!rangePicker}
            onChartKindChange={chartKind => setForecastSheetDraft(c => (c ? { ...c, chartKind } : undefined))}
            onForecastStartChange={forecastStartText => setForecastSheetDraft(c => (c ? { ...c, forecastStartText, error: '' } : undefined))}
            onForecastEndChange={forecastEndText => setForecastSheetDraft(c => (c ? { ...c, forecastEndText, error: '' } : undefined))}
            onConfidenceIntervalChange={confidenceInterval => setForecastSheetDraft(c => (c ? { ...c, confidenceInterval, error: '' } : undefined))}
            onConfidencePercentChange={confidencePercent => setForecastSheetDraft(c => (c ? { ...c, confidencePercent, error: '' } : undefined))}
            onSeasonalityModeChange={seasonalityMode => setForecastSheetDraft(c => (c ? { ...c, seasonalityMode, error: '' } : undefined))}
            onSeasonalityValueChange={seasonalityValue => setForecastSheetDraft(c => (c ? { ...c, seasonalityValue, error: '' } : undefined))}
            onIncludeStatsChange={includeStats => setForecastSheetDraft(c => (c ? { ...c, includeStats } : undefined))}
            onTimelineRangeChange={timelineRangeText => setForecastSheetDraft(c => (c ? { ...c, timelineRangeText, error: '' } : undefined))}
            onValuesRangeChange={valuesRangeText => setForecastSheetDraft(c => (c ? { ...c, valuesRangeText, error: '' } : undefined))}
            onPickTimelineRange={() => handlePickForecastRange('timelineRangeText')}
            onPickValuesRange={() => handlePickForecastRange('valuesRangeText')}
            onFillMissingChange={fillMissing => setForecastSheetDraft(c => (c ? { ...c, fillMissing, error: '' } : undefined))}
            onAggregationChange={aggregation => setForecastSheetDraft(c => (c ? { ...c, aggregation, error: '' } : undefined))}
            onCreate={handleSubmitForecastSheet}
            onCancel={() => { setForecastSheetDraft(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
      {scenarioEditDraft && <ScenarioEditDialog
        mode={scenarioEditDraft.mode}
        name={scenarioEditDraft.name}
        changingCellsText={scenarioEditDraft.changingCellsText}
        comment={scenarioEditDraft.comment}
        locked={scenarioEditDraft.locked}
        hidden={scenarioEditDraft.hidden}
        rangePicking={!!rangePicker}
        error={scenarioEditDraft.error}
        onNameChange={text => setScenarioEditDraft(current => (current ? { ...current, name: text, error: '' } : undefined))}
        onChangingCellsChange={text => setScenarioEditDraft(current => (current ? { ...current, changingCellsText: text, error: '' } : undefined))}
        onCommentChange={text => setScenarioEditDraft(current => (current ? { ...current, comment: text } : undefined))}
        onLockedChange={checked => setScenarioEditDraft(current => (current ? { ...current, locked: checked } : undefined))}
        onHiddenChange={checked => setScenarioEditDraft(current => (current ? { ...current, hidden: checked } : undefined))}
        onPickChangingCells={handlePickScenarioChangingCells}
        onNext={advanceScenarioEditToValues}
        onCancel={() => setScenarioEditDraft(undefined)}
      />}
      {scenarioValuesDraft && <ScenarioValuesDialog
        values={scenarioValuesDraft.values}
        error={scenarioValuesDraft.error}
        onSave={saveScenarioValues}
        onCancel={() => setScenarioValuesDraft(undefined)}
      />}
      {groupAxisDialog && <GroupAxisDialog
        mode={groupAxisDialog}
        onConfirm={axis => {
          const mode = groupAxisDialog;
          setGroupAxisDialog(undefined);
          executeOutlineAxis(mode, axis);
        }}
        onCancel={() => { setGroupAxisDialog(undefined); scheduleFocusGrid(); }}
      />}
      {pageSetupDialog && (
        <PageSetupDialog
          sheetName={sheet.name}
          fileName={activeFile.name}
          userName={preferences.userName}
          pageSetup={sheet.pageSetup}
          initialTab={pageSetupDialog.tab}
          locale={locale}
          rulerUnits={preferences.rulerUnits}
          rangePicking={Boolean(rangePicker)}
          onPrintPreview={setup => {
            try {
              const basis = session.capture();
              applyStructure(basis, setPageSetup(basis, sheet.id, setup), undefined, true);
              setPageSetupDialog(undefined);
              setBackstageInitialPage('print');
              setBackstageOpen(true);
            } catch (error) { editing.reject(error); }
          }}
          printAreaDraft={pageSetupDialog.printAreaDraft}
          repeatRowsDraft={pageSetupDialog.repeatRowsDraft}
          repeatColsDraft={pageSetupDialog.repeatColsDraft}
          onPickPrintArea={current => {
            setRangePicker({
              initial: current,
              onDone: picked => {
                setRangePicker(undefined);
                if (picked) {
                  setPageSetupDialog(prev => prev && { ...prev, printAreaDraft: picked });
                }
              },
            });
          }}
          onPickRepeatRows={current => {
            setRangePicker({
              initial: current,
              axisMode: 'rows',
              onDone: picked => {
                setRangePicker(undefined);
                if (picked) {
                  setPageSetupDialog(prev => prev && { ...prev, repeatRowsDraft: picked });
                }
              },
            });
          }}
          onPickRepeatCols={current => {
            setRangePicker({
              initial: current,
              axisMode: 'columns',
              onDone: picked => {
                setRangePicker(undefined);
                if (picked) {
                  setPageSetupDialog(prev => prev && { ...prev, repeatColsDraft: picked });
                }
              },
            });
          }}
          onSubmit={setup => {
            if (!python.barrier()) return;
            try {
              const basis = session.capture();
              applyStructure(basis, setPageSetup(basis, sheet.id, setup));
              setPageSetupDialog(undefined);
              scheduleFocusGrid();
            } catch (error) { editing.reject(error); }
          }}
          onCancel={() => { setPageSetupDialog(undefined); scheduleFocusGrid(); }}
        />
      )}
      {outlineSettingsDialog && (() => {
        const currentSettings = effectiveOutlineSettings(sheet);
        return (
          <OutlineSettingsDialog
            summaryBelow={currentSettings.summaryBelow}
            summaryRight={currentSettings.summaryRight}
            onConfirm={submitOutlineSettings}
            onCancel={() => { setOutlineSettingsDialog(false); scheduleFocusGrid(); }}
          />
        );
      })()}
      {subtotalDialog && <SubtotalDialog
        sheet={subtotalDialog.basis.document.sheets.find(item => item.id === sheet.id)!}
        range={subtotalDialog.range}
        initialSummaryBelow={effectiveOutlineSettings(subtotalDialog.basis.document.sheets.find(item => item.id === sheet.id)!).summaryBelow}
        onApply={submitSubtotal}
        onRemoveAll={handleRemoveAllSubtotals}
        onCancel={() => { setSubtotalDialog(undefined); scheduleFocusGrid(); }}
      />}
      {searchDialog && <FindReplaceDialog replace={searchDialog.replace} history={searchHistory}
        initialLookIn={searchLook} onLookIn={setSearchLook}
        onFindAll={runFindAll} onFindNext={runFindNext} onReplace={runReplace} onSelect={showSearchMatch}
        onClose={() => { setSearchDialog(undefined); scheduleFocusGrid(); }} />}
      {zoomDialog && <ZoomDialog current={view.zoom} onApply={applyZoom}
        onCancel={() => { setZoomDialog(false); scheduleFocusGrid(); }} />}
      {insertFunctionDialog && <InsertFunctionDialog
        initialCategory={insertFunctionDialog.category}
        recentFunctions={recentFunctions}
        separator={separator}
        onInsert={name => {
          setInsertFunctionDialog(undefined);
          ribbonHandlers.onInsertFunction(name);
        }}
        onCancel={() => { setInsertFunctionDialog(undefined); scheduleFocusGrid(); }}
      />}
      {functionArgsDialog && <FunctionArgumentsDialog
        functionName={functionArgsDialog.name}
        document={snapshot.document}
        target={functionArgsDialog.target}
        separator={separator}
        locale={locale}
        suspended={rangePicker !== undefined}
        values={functionArgsDialog.values}
        activeIndex={functionArgsDialog.activeIndex}
        onChangeValues={next => setFunctionArgsDialog(current => current ? { ...current, values: next } : undefined)}
        onChangeActiveIndex={index => setFunctionArgsDialog(current => current ? { ...current, activeIndex: index } : undefined)}
        onPickRange={handlePickRangeFromFunctionArgs}
        onConfirm={handleConfirmFunctionArgs}
        onCancel={() => { setFunctionArgsDialog(undefined); scheduleFocusGrid(); }}
      />}
      {evaluateFormulaTarget && <EvaluateFormulaDialog
        document={snapshot.document}
        target={evaluateFormulaTarget}
        separator={separator}
        locale={locale}
        onClose={() => { setEvaluateFormulaTarget(undefined); scheduleFocusGrid(); }}
      />}
      {circularWarningOpen && <CircularReferenceDialog onClose={handleDismissCircularWarning} />}
      {errorCheckingOpen && <ErrorCheckingDialog
        document={snapshot.document}
        activeSheetId={sheet.id}
        ignoredErrors={ignoredErrors}
        onNavigate={target => navigateToAuditRange({
          sheetId: target.sheetId,
          top: target.row,
          left: target.column,
          bottom: target.row,
          right: target.column,
        }, false)}
        onTraceError={target => {
          setErrorCheckingOpen(false);
          navigateToAuditRange({
            sheetId: target.sheetId,
            top: target.row,
            left: target.column,
            bottom: target.row,
            right: target.column,
          }, false);
          handleTraceError(target);
        }}
        onEvaluateFormula={target => {
          setErrorCheckingOpen(false);
          setEvaluateFormulaTarget(target);
        }}
        onIgnoreError={handleIgnoreError}
        onEditInFormulaBar={handleEditCellInFormulaBar}
        onOpenOptions={handleOpenOptionsDialog}
        onClose={() => { setErrorCheckingOpen(false); scheduleFocusGrid(); }}
      />}
      {addWatchOpen && <AddWatchDialog
        document={snapshot.document}
        activeSheetId={sheet.id}
        initialReference={(() => {
          const area = primaryArea(selection);
          return formatAuditAreaLabel({ sheetId: sheet.id, ...area }, sheet.name, false);
        })()}
        onConfirm={handleAddWatchConfirm}
        onCancel={() => { setAddWatchOpen(false); scheduleFocusGrid(); }}
      />}
      {auditJumpTargets && <AuditJumpDialog
        links={auditJumpTargets}
        onSelect={link => {
          setAuditJumpTargets(undefined);
          navigateToAuditRange(link, true);
        }}
        onCancel={() => { setAuditJumpTargets(undefined); scheduleFocusGrid(); }}
      />}
      {filterMenu && <FilterDropdown anchor={filterMenu.anchor} header={filterMenu.header}
        textColumn={filterMenu.textColumn} values={filterMenu.values} colors={filterMenu.colors}
        selected={filterMenu.selected}
        {...(filterMenu.activeCondition !== undefined ? { activeCondition: filterMenu.activeCondition } : {})}
        hasColumnFilter={filterMenu.hasColumnFilter} onApply={applyFilter}
        onApplyCondition={condition => {
          const open = filterMenu;
          setFilterMenu(undefined);
          if (open) applyFilterCondition(open.basis, open.column, open.header, condition);
        }}
        onOpenCustomDialog={(initialFirstOp, initialSecondOp) => {
          const open = filterMenu;
          setFilterMenu(undefined);
          if (!open) return;
          setCustomFilterDialog({
            basis: open.basis,
            column: open.column,
            header: open.header,
            textColumn: open.textColumn,
            ...(open.activeCondition?.kind === 'custom' ? { initialCondition: open.activeCondition } : {}),
            initialFirstOp,
            ...(initialSecondOp !== undefined ? { initialSecondOp } : {}),
          });
        }}
        onOpenTop10Dialog={() => {
          const open = filterMenu;
          setFilterMenu(undefined);
          if (!open) return;
          setTop10FilterDialog({
            basis: open.basis,
            column: open.column,
            header: open.header,
            ...(open.activeCondition?.kind === 'top10' ? { initialCondition: open.activeCondition } : {}),
          });
        }}
        onClearColumn={clearFilterColumn}
        onSort={sortFilterColumn}
        onSortByColor={sortFilterColumnByColor}
        onCancel={() => { setFilterMenu(undefined); scheduleFocusGrid(); }} />}
      {customFilterDialog && <CustomAutoFilterDialog
        header={customFilterDialog.header}
        textColumn={customFilterDialog.textColumn}
        {...(customFilterDialog.initialCondition !== undefined ? { initialCondition: customFilterDialog.initialCondition } : {})}
        initialFirstOp={customFilterDialog.initialFirstOp}
        {...(customFilterDialog.initialSecondOp !== undefined ? { initialSecondOp: customFilterDialog.initialSecondOp } : {})}
        onSubmit={condition => {
          const open = customFilterDialog;
          setCustomFilterDialog(undefined);
          applyFilterCondition(open.basis, open.column, open.header, condition);
        }}
        onCancel={() => { setCustomFilterDialog(undefined); scheduleFocusGrid(); }} />}
      {top10FilterDialog && <Top10AutoFilterDialog
        {...(top10FilterDialog.initialCondition !== undefined ? { initialCondition: top10FilterDialog.initialCondition } : {})}
        onSubmit={condition => {
          const open = top10FilterDialog;
          setTop10FilterDialog(undefined);
          applyFilterCondition(open.basis, open.column, open.header, condition);
        }}
        onCancel={() => { setTop10FilterDialog(undefined); scheduleFocusGrid(); }} />}
      {quickCfDraft && <QuickConditionalFormatDialog
        draft={quickCfDraft}
        suspended={rangePicker !== undefined || cfCustomFormatState !== undefined}
        onChangeDraft={setQuickCfDraft}
        onPickRange={handlePickRangeFromQuickCf}
        onOpenCustomFormat={() => setCfCustomFormatState({
          style: quickCfDraft.customDxf,
          onApplied: dxf => setQuickCfDraft(prev => prev ? { ...prev, stylePresetId: CUSTOM_FORMAT_PRESET_ID, customDxf: dxf } : prev),
        })}
        onPreviewRule={setPreviewCfInput}
        onSubmit={rule => {
          setCfCustomFormatState(undefined);
          setQuickCfDraft(undefined);
          handleApplyCfRule(rule);
          scheduleFocusGrid();
        }}
        onCancel={() => {
          setCfCustomFormatState(undefined);
          setQuickCfDraft(undefined);
          setPreviewCfInput(undefined);
          scheduleFocusGrid();
        }}
      />}
      {manageCfOpen && <ManageRulesDialog
        document={snapshot.document}
        activeSheetId={sheet.id}
        selectionAreas={cfSelectionExtents}
        makeId={makeId}
        suspended={rangePicker !== undefined || editCfRuleState !== undefined}
        onPickRange={pickRangeForSheet}
        onRequestNewRule={(targetSheetId, areas, onCreated) => setEditCfRuleState({
          mode: 'new',
          sheetId: targetSheetId,
          areas,
          onDone: onCreated,
        })}
        onRequestEditRule={(targetSheetId, rule, onUpdated) => setEditCfRuleState({
          mode: 'edit',
          sheetId: targetSheetId,
          areas: rule.appliesTo,
          initialRule: rule,
          onDone: onUpdated,
        })}
        onCommit={handleCommitManageCfRules}
        onClose={() => {
          setManageCfOpen(false);
          setEditCfRuleState(undefined);
          setCfCustomFormatState(undefined);
          scheduleFocusGrid();
        }}
      />}
      {editCfRuleState && <EditRuleDialog
        mode={editCfRuleState.mode}
        {...(editCfRuleState.initialRule ? { initialRule: editCfRuleState.initialRule } : {})}
        {...(editCfRuleState.initialPreset ? { initialPreset: editCfRuleState.initialPreset } : {})}
        areas={editCfRuleState.areas}
        suspended={rangePicker !== undefined || cfCustomFormatState !== undefined}
        onPickRange={(currentValue, onPicked) => pickRangeForSheet(editCfRuleState.sheetId, currentValue, onPicked)}
        onOpenFormatCells={(currentDxf, onApplied) => setCfCustomFormatState({
          style: currentDxf,
          onApplied,
        })}
        onSubmit={input => {
          const done = editCfRuleState.onDone;
          setCfCustomFormatState(undefined);
          setEditCfRuleState(undefined);
          done(input);
          if (!manageCfOpen) scheduleFocusGrid();
        }}
        onCancel={() => {
          setCfCustomFormatState(undefined);
          setEditCfRuleState(undefined);
          if (!manageCfOpen) scheduleFocusGrid();
        }}
      />}
      {cfCustomFormatState && <FormatCellsDialog
        cell={activeCell}
        style={cfCustomFormatState.style}
        locale={locale}
        usedCodes={usedNumberCodes}
        initialTab="Font"
        allowedTabs={['Number', 'Font', 'Border', 'Fill']}
        conditionalFormatMode
        borderEditor={borderEditorForDxf(cfCustomFormatState.style)}
        mergeEnabled={false}
        merged={undefined}
        onSubmit={(patch, code, borders) => {
          try {
            const dxf = applyFormatCellsToDxf(cfCustomFormatState.style, patch, code, borders);
            cfCustomFormatState.onApplied(dxf);
            setCfCustomFormatState(undefined);
            return undefined;
          } catch (error) {
            return error instanceof Error ? error.message : 'The custom format could not be applied.';
          }
        }}
        onCancel={() => setCfCustomFormatState(undefined)}
      />}
      {pivotFilterMenu && menuPivot && <PivotFilterDropdown
        key={`${pivotFilterMenu.pivotId}-${pivotFilterMenu.kind}-${pivotFilterMenu.fieldNames.join('\u0000')}`}
        anchor={pivotFilterMenu.anchor}
        kind={pivotFilterMenu.kind}
        fieldNames={pivotFilterMenu.fieldNames}
        pivot={menuPivot}
        document={snapshot.document}
        onApplyFilter={(fieldName, hidden) => handlePivotFilterApply(menuPivot.id, pivotFilterMenu.kind, fieldName, hidden)}
        onSort={(fieldName, direction) => {
          if (pivotFilterMenu.kind !== 'reportFilter') {
            handlePivotFilterSort(menuPivot.id, pivotFilterMenu.kind, fieldName, direction);
          }
        }}
        onMoreSortOptions={(fieldName) => {
          if (pivotFilterMenu.kind !== 'reportFilter') {
            handlePivotMoreSortOptions(menuPivot.id, pivotFilterMenu.kind, fieldName);
          }
        }}
        onOpenAxisFilter={(fieldName, mode) => {
          if (pivotFilterMenu.kind !== 'reportFilter') {
            const area = pivotFilterMenu.kind === 'colLabel' ? 'columns' : 'rows';
            setPivotFilterMenu(undefined);
            setPivotAxisFilterModal({ pivotId: menuPivot.id, area, fieldName, mode });
          }
        }}
        onCancel={() => { setPivotFilterMenu(undefined); scheduleFocusGrid(); }}
      />}
      {pivotAxisFilterModal && (() => {
        const filterPivot = snapshot.document.pivots?.find(p => p.id === pivotAxisFilterModal.pivotId);
        if (!filterPivot) return null;
        const axisList = pivotAxisFilterModal.area === 'columns' ? filterPivot.columns : filterPivot.rows;
        const axisField = axisList.find(f => f.fieldName === pivotAxisFilterModal.fieldName);
        if (!axisField) return null;
        const updateAxisField = (next: PivotAxisField) => {
          if (pivotAxisFilterModal.area === 'columns') {
            handleUpdatePivotLayout(filterPivot.id, {
              columns: filterPivot.columns.map(c => c.fieldName === axisField.fieldName ? next : c),
            });
          } else {
            handleUpdatePivotLayout(filterPivot.id, {
              rows: filterPivot.rows.map(r => r.fieldName === axisField.fieldName ? next : r),
            });
          }
        };
        return (
          <PivotAxisFilterDialog
            pivot={filterPivot}
            axisField={axisField}
            mode={pivotAxisFilterModal.mode}
            onApply={patch => {
              const { labelFilter: _prevL, valueFilter: _prevV, ...rest } = axisField;
              const next: PivotAxisField = {
                ...rest,
                ...(patch.labelFilter !== undefined ? { labelFilter: patch.labelFilter } : axisField.labelFilter ? { labelFilter: axisField.labelFilter } : {}),
                ...(patch.valueFilter !== undefined ? { valueFilter: patch.valueFilter } : axisField.valueFilter ? { valueFilter: axisField.valueFilter } : {}),
              };
              updateAxisField(next);
              setPivotAxisFilterModal(undefined);
              scheduleFocusGrid();
            }}
            onClear={() => {
              const { labelFilter: _prevL, valueFilter: _prevV, ...rest } = axisField;
              updateAxisField(pivotAxisFilterModal.mode === 'label'
                ? { ...rest, ...(axisField.valueFilter && { valueFilter: axisField.valueFilter }) }
                : { ...rest, ...(axisField.labelFilter && { labelFilter: axisField.labelFilter }) });
              setPivotAxisFilterModal(undefined);
              scheduleFocusGrid();
            }}
            onCancel={() => { setPivotAxisFilterModal(undefined); scheduleFocusGrid(); }}
          />
        );
      })()}
    </div>
  );
}
