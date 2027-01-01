import {
  memo, useEffect, useId, useImperativeHandle, useLayoutEffect, useMemo, useRef, useState,
  type ClipboardEvent, type KeyboardEvent, type PointerEvent, type ReactNode, type Ref,
} from 'react';
import {
  describeFormulaError,
  parseNumberStoredAsText,
  resolveCrossSheetLinksForArrow,
  type AuditArrow,
  type CrossSheetLink,
} from '../calculation/formula-auditing';
import type { NumberSeparators } from '../core/formats/cell-format';
import { CellErrorMenu } from '../features/formulas/CellErrorMenu';
import { evaluateSheetConditionalFormats, type SheetConditionalFormatResult } from '../calculation/conditional-format';
import { evaluateSheetInvalidValidationCells } from '../calculation/data-validation';
import { evaluateSheetSparklines, type SheetSparklineResult } from '../calculation/sparkline';
import type { ConditionalFormatRule } from '../core/conditional-format';
import { findDataValidationAt } from '../core/data-validation';
import type { BorderMode, BorderSegment } from '../core/formats/borders';
import type { CommentGeometry } from '../application/comment-commands';
import type { AutoFillDirection } from '../application/fill-commands';
import { findHyperlinkAt, type CellHyperlink } from '../core/hyperlink';
import { canSelectCell, findNextSelectableCell, hasSheetPermission, isCellFormulaHidden, isSheetProtected } from '../core/protection';
import { mergeAt } from '../application/border-commands';
import { CommentOverlay, type EditingCommentState } from '../features/comments/CommentOverlay';
import { describeConditionalFormat } from './conditional-format-rendering';
import { describeSparkline } from './sparkline-rendering';
import { drawGesture, hitBorder, type BorderHit, type DrawGesture } from './border-geometry';
import { cellKey, findCell, resolvedCellStyle, worksheetViewport, type CellBorder, type CellReference, type Coordinate, type DocumentId, type SheetDocument, type WorkbookDocument, type WorkbookName } from '../core/workbook';
import { ValidationOverlay } from '../features/validation/ValidationOverlay';
import type { PivotInteractiveOverlay, PivotTooltipOverlay } from '../calculation/pivot-engine';
import { extentContains, lastColumn, lastRow, tableDesign } from '../core/workbook-names';
import { filteredRows, headerLabel } from '../application/data-commands';
import { totalFunction } from '../application/table-commands';
import { TotalRowDropdown } from '../features/tables/TotalRowDropdown';
import type { Axis } from '../core/axis-edit';
import { RowMask } from '../core/row-mask';
import type { AfterEditKey } from '../features/editing/useWorksheetEditing';
import { computeCrossSheetBadges, drawWorksheet, type GridViewport } from './draw-worksheet';
import { computeSheetPagination, pageSetupLimits } from '../core/page-setup';
import {
  hitTestPageBreakHandle,
  type PageBreakDragPreview,
  type PageBreakHandle,
  type PageBreakLayoutParams,
  type PageBreakPreviewState,
} from './page-break-preview';
import type { ChartDocument, ChartPlacement } from '../core/chart';
import type { ChartReorderAction, ChartUpdatePatch } from '../application/chart-commands';
import type { ChartSelectedElement } from '../features/charts/chart-chrome';
import type { ConnectorPoint, DrawingObject, DrawingPlacement, MediaAsset } from '../core/drawing';
import {
  flipInkPoints,
  inkSelectionBounds,
  inkStrokeBounds,
  scaleInkPoints,
  translateInkPoints,
  type InkBounds,
  type InkPoint,
  type InkStroke,
} from '../core/ink';
import type { InkReorderAction, InkStrokePatch } from '../application/ink-commands';
import { MixedFloatingContextMenu } from '../features/drawings/FloatingArrangeContext';
import type { ConnectorPatch, DrawingReorderAction, PictureStylePatch, ShapeStylePatch } from '../application/drawing-commands';
import type { DrawPenSlot, DrawToolMode } from '../features/draw/draw-presets';
import type { FormatInkCategory, FormatInkSection } from '../features/draw/FormatInkPane';
import { InkOverlay } from '../features/draw/InkOverlay';
import {
  buildConnectorSvgPath,
  buildShapeSvgPaths,
  normalizeConnectorEndpoints,
  snapConnectorAngle,
  type ShapeGalleryItem,
} from '../core/shape-geometry';
import type { DrawingAlignAction, DrawingRotateAction } from '../features/drawings/PictureFormatRibbon';
import type { FormatPictureCategory, FormatPictureSection } from '../features/drawings/FormatPicturePane';
import type { FormatShapeCategory, FormatShapeSection } from '../features/drawings/FormatShapePane';
import { ConnectorArrowMarker, DrawingOverlay } from '../features/drawings/DrawingOverlay';
import { SlicerOverlayItem } from '../features/pivot/SlicerOverlay';
import type { SlicerAnchor, SlicerDocument } from '../core/slicer';
import { TimelineOverlayItem } from '../features/pivot/TimelineOverlay';
import type { TimelineAnchor, TimelineDocument } from '../core/timeline';
import type { TimelinePatch, TimelineReorderAction } from '../application/timeline-commands';
import type { FigurePlacement, PythonFigure } from '../core/workbook';
import {
  ChartOverlay,
  type ChartRangeHandleConfig,
  type WorksheetChartItem,
} from '../features/charts/ChartOverlay';
import {
  chartLogicalRect, chartPlacementFromRect, chartScreenRect, drawingLogicalRect, drawingPlacementFromRect, drawingScreenRect, figureLogicalRect, figurePlacementFromRect,
  figureScreenRect, logicalPoint, type FigureRect,
} from './figure-geometry';
import drawBorderCursor from './cursors/draw-border.svg';
import eraseBorderCursor from './cursors/erase-border.svg';
import formatPainterCursor from './cursors/format-painter.svg';
import selectColumnCursor from './cursors/select-column.svg';
import selectRowCursor from './cursors/select-row.svg';
import type { OutlineGroup } from '../core/outline';
import { address, capFromScrollport, clamp, contentOffset, GridAxis, gridMetrics, placeScroll, rowHeaderWidth, scrollCap, scrollSpacer, scrollTopFor, sheetUsedBounds, smartAxisExtent, smartScrollDefaults, type UsedBox } from './grid-geometry';
import { OutlineColumnGutter, OutlineCorner, OutlineRowGutter, useOutlineAxisMeta } from './OutlineGutter';
import {
  cellDisplay, enterDirectionDelta, formulaSpillArea, includes, mergeSelection, navigate, primaryArea, select, selectionAreas, singleSelection,
  type Area, type AreaKind, type EnterNavigationOption, type GridSelection,
} from './grid-selection';

export interface HorizontalScrollMetrics {
  readonly scrollLeft: number;
  readonly maxScrollLeft: number;
  readonly clientWidth: number;
  readonly scrollWidth: number;
}

export interface WorksheetHandle {
  focus(): void;
  goTo(point: Coordinate): boolean;
  reveal(point: Coordinate, focus?: boolean): void;
  zoomToSelection(): number;
  scrollHorizontalTo(scrollLeft: number): void;
  scrollHorizontalBy(deltaPx: number): void;
  setHorizontalScrollDragging(dragging: boolean): void;
  moveAfterEdit(point: Coordinate, key: AfterEditKey, reverse: boolean): void;
  alignDrawingsPlacement(
    drawings: readonly DrawingObject[],
    alignment: DrawingAlignAction,
  ): readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[];
  rotateDrawingsPlacement(
    drawings: readonly DrawingObject[],
    action: DrawingRotateAction,
    asGroup: boolean,
  ): readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[];
  alignFloatingObjects(
    drawings: readonly DrawingObject[],
    charts: readonly ChartDocument[],
    inkStrokes: readonly InkStroke[],
    alignment: DrawingAlignAction,
    slicers?: readonly SlicerDocument[],
    timelines?: readonly TimelineDocument[],
  ): {
    readonly drawings: readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[];
    readonly charts: readonly { readonly id: DocumentId; readonly patch: Partial<ChartPlacement> }[];
    readonly ink: readonly { readonly id: DocumentId; readonly points: readonly InkPoint[] }[];
    readonly slicers?: readonly { readonly id: DocumentId; readonly patch: Partial<SlicerAnchor> }[];
    readonly timelines?: readonly { readonly id: DocumentId; readonly patch: Partial<TimelineAnchor> }[];
  };
  rotateFloatingObjects(
    drawings: readonly DrawingObject[],
    inkStrokes: readonly InkStroke[],
    action: DrawingRotateAction,
    asGroup: boolean,
  ): {
    readonly drawings: readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[];
    readonly ink: readonly { readonly id: DocumentId; readonly points: readonly InkPoint[] }[];
  };
}

interface WorksheetProps {
  readonly sheet: SheetDocument;
  readonly selection: GridSelection;
  readonly onSelection: (selection: GridSelection) => boolean;
  readonly borderTool: BorderMode | undefined;
  readonly borderPen: CellBorder | null;
  readonly onBeginBorder: () => ((gesture: DrawGesture) => void) | undefined;
  readonly onExitBorder: () => void;
  readonly paintActive: boolean;
  readonly onPaint: (area: Area) => void;
  readonly onReferencePick: (modifiers: { readonly shift: boolean; readonly ctrl: boolean }) => ReferenceDrag | undefined;
  readonly referenceArea?: Area | undefined;
  readonly copyArea?: Area | undefined;
  readonly marqueeAreas?: readonly Area[] | undefined;
  readonly formulaHighlights?: readonly { readonly area: Area; readonly color: string }[] | undefined;
  readonly previewConditionalFormatRule?: ConditionalFormatRule | undefined;
  readonly onAdjacentSheet: (direction: number) => void;
  readonly onEdit: (replacement?: string) => void;
  readonly onShortcut: (event: KeyboardEvent<HTMLDivElement>) => boolean;
  readonly onClipboard: (event: ClipboardEvent<HTMLDivElement>, kind: 'copy' | 'cut' | 'paste') => void;
  readonly editor?: { readonly at: Coordinate; readonly input: ReactNode } | undefined;
  readonly onHeaderResize: (axis: Axis, index: number) => ((size: number) => void) | undefined;
  readonly onHeaderFit: (axis: Axis, index: number) => void;
  readonly onStructureMenu: (x: number, y: number, axis?: Axis, index?: number, point?: Coordinate) => void;
  readonly zoom: number;
  readonly headings: boolean;
  readonly gridlines: boolean;
  readonly gridlineColor?: string | undefined;
  readonly showFormulas: boolean;
  readonly numberSeparatorsKey?: string | undefined;
  readonly moveAfterEnter?: boolean;
  readonly enterDirection?: 'down' | 'right' | 'up' | 'left';
  readonly staleCells: ReadonlySet<string>;
  readonly calculatingCells: ReadonlySet<string>;
  readonly separator: ',' | ';';
  readonly tables?: readonly WorkbookName[];
  readonly workbookTheme?: WorkbookDocument['theme'] | undefined;
  readonly customTableStyles?: WorkbookDocument['customTableStyles'] | undefined;
  readonly defaultFont?: { readonly fontFamily?: string | undefined; readonly fontSize?: number | undefined } | undefined;
  readonly rangePicking?: boolean;
  readonly rangePickMode?: 'rows' | 'columns' | undefined;
  readonly onRangePickFinish?: (accept: boolean) => void;
  readonly onResizeTable?: (table: WorkbookName, rows: number, columns: number) => void;
  readonly onTotalFunction?: (tableId: string, column: number, code: number) => void;
  readonly onFilter?: (row: number, column: number, x: number, y: number) => void;
  readonly pivotOverlays?: readonly PivotInteractiveOverlay[];
  readonly onPivotToggle?: (pivotId: DocumentId, key: string) => void;
  readonly onPivotFilter?: (
    pivotId: DocumentId,
    kind: 'reportFilter' | 'rowLabel' | 'colLabel',
    fieldNames: readonly string[],
    anchor: { readonly x: number; readonly y: number },
  ) => void;
  readonly onPivotDrillDown?: (target: CellReference) => boolean;
  readonly figures?: readonly WorksheetFigure[];
  readonly document?: WorkbookDocument;
  readonly pendingFigure?: { readonly ownerId: string; readonly figure: PythonFigure };
  readonly figureStatus?: { readonly ownerId: string; readonly message: string };
  readonly onFigurePlacement?: (ownerId: string, placement: FigurePlacement, original?: FigurePlacement) => void;
  readonly onFigureDelete?: (placementId: string) => void;
  readonly onFigureCancel?: () => void;
  readonly charts?: readonly WorksheetChartItem[];
  readonly slicers?: readonly SlicerDocument[];
  readonly customSortLists?: readonly (readonly string[])[] | undefined;
  readonly selectedSlicerId?: string | undefined;
  readonly selectedSlicerIds?: readonly string[];
  readonly onSelectSlicer?: (slicerId: string | undefined, additive?: boolean) => void;
  readonly onSetSlicerSelection?: (slicerId: string, selectedItems: readonly string[] | undefined) => void;
  readonly onUpdateSlicerAnchor?: (slicerId: string, anchor: SlicerAnchor) => void;
  readonly onUpdateSlicer?: (slicerId: string, patch: import('../application/slicer-commands').SlicerPatch) => void;
  readonly onReorderSlicer?: (slicerId: string, action: import('../application/slicer-commands').SlicerReorderAction) => void;
  readonly onRefreshSlicer?: (slicerId: string) => void;
  readonly onDeleteSlicer?: (slicerId: string) => void;
  readonly onOpenSlicerReportConnections?: (slicerId: string) => void;
  readonly onOpenSlicerSettings?: (slicerId: string) => void;
  readonly onOpenSlicerAltText?: (slicerId: string) => void;
  readonly onOpenSlicerSizeProperties?: (slicerId: string) => void;
  readonly timelines?: readonly TimelineDocument[];
  readonly selectedTimelineId?: string | undefined;
  readonly selectedTimelineIds?: readonly string[];
  readonly onSelectTimeline?: (timelineId: string | undefined, additive?: boolean) => void;
  readonly onSetTimelineRange?: (timelineId: string, startDate: string | undefined, endDate: string | undefined) => void;
  readonly onUpdateTimelineAnchor?: (timelineId: string, anchor: TimelineAnchor) => void;
  readonly onUpdateTimeline?: (timelineId: string, patch: TimelinePatch) => void;
  readonly onReorderTimeline?: (timelineId: string, action: TimelineReorderAction) => void;
  readonly onRefreshTimeline?: (timelineId: string) => void;
  readonly onDeleteTimeline?: (timelineId: string) => void;
  readonly onOpenTimelineReportConnections?: (timelineId: string) => void;
  readonly onOpenTimelineAltText?: (timelineId: string) => void;
  readonly onOpenTimelineSizeProperties?: (timelineId: string) => void;
  readonly selectedChartIds?: readonly DocumentId[];
  readonly selectedChartElement?: ChartSelectedElement;
  readonly isMixedSelection?: boolean;
  readonly isSingleMixedGroup?: boolean;
  readonly canRotateFloating?: boolean;
  readonly hasClipboardFloating?: boolean;
  readonly chartRangeHandle?: ChartRangeHandleConfig;
  readonly onSelectChart?: (chartId: DocumentId | undefined, additive?: boolean) => void;
  readonly onSelectChartElement?: (el: ChartSelectedElement) => void;
  readonly onChartPlacement?: (chartId: DocumentId, placement: Partial<ChartPlacement>) => void;
  readonly onUpdateChart?: (chartId: DocumentId, patch: ChartUpdatePatch) => void;
  readonly onReorderChart?: (chartId: DocumentId, action: ChartReorderAction) => void;
  readonly onCutChart?: (chartId: DocumentId) => void;
  readonly onCopyChart?: (chartId: DocumentId) => void;
  readonly onCutFloating?: () => void;
  readonly onCopyFloating?: () => void;
  readonly onPasteFloating?: () => void;
  readonly onGroupFloating?: () => void;
  readonly onRegroupFloating?: () => void;
  readonly onUngroupFloating?: () => void;
  readonly onReorderFloating?: (action: DrawingReorderAction) => void;
  readonly onDeleteFloating?: () => void;
  readonly onUpdateFloatingPlacements?: (
    updates: {
      readonly drawings?: readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[];
      readonly charts?: readonly { readonly id: DocumentId; readonly patch: Partial<ChartPlacement> }[];
      readonly ink?: readonly { readonly id: DocumentId; readonly points: readonly InkPoint[] }[];
      readonly slicers?: readonly { readonly id: DocumentId; readonly patch: Partial<SlicerAnchor> }[];
      readonly timelines?: readonly { readonly id: DocumentId; readonly patch: Partial<TimelineAnchor> }[];
    },
    label?: string,
  ) => void;
  readonly onChartDelete?: (chartId: DocumentId) => void;
  readonly onResetChartToStyle?: (chartId: DocumentId) => void;
  readonly onOpenSelectData?: (chartId: DocumentId) => void;
  readonly onOpenChangeChartType?: (chartId: DocumentId) => void;
  readonly onOpenMoveChart?: (chartId: DocumentId) => void;
  readonly onOpenChartAltText?: (chartId: DocumentId) => void;
  readonly onOpenFormatChartPane?: (chartId: DocumentId, el?: ChartSelectedElement) => void;
  readonly drawings?: readonly DrawingObject[];
  readonly media?: readonly MediaAsset[];
  readonly selectedDrawingIds?: readonly DocumentId[];
  readonly drawingCropMode?: boolean;
  readonly editPointsDrawingId?: DocumentId;
  readonly workbookView?: 'normal' | 'pageBreakPreview' | 'pageLayout';
  readonly onPageBreakDragCommit?: (handle: PageBreakHandle, targetIndex: number) => void;
  readonly autoEditDrawingId?: DocumentId;
  readonly onConsumedAutoEdit?: () => void;
  readonly drawingSnapToGrid?: boolean;
  readonly drawingSnapToShape?: boolean;
  readonly canGroupDrawings?: boolean;
  readonly canRegroupDrawings?: boolean;
  readonly canUngroupDrawings?: boolean;
  readonly hasClipboardDrawing?: boolean;
  readonly pendingDrawTool?: ShapeGalleryItem;
  readonly selectObjectsMode?: boolean;
  readonly onSelectDrawings?: (drawingIds: readonly DocumentId[]) => void;
  readonly onCancelSelectObjects?: () => void;
  readonly onCommitDrawTool?: (
    tool: ShapeGalleryItem,
    placement: Omit<DrawingPlacement, 'sheetId'>,
    connectorPoints?: { readonly startPoint: ConnectorPoint; readonly endPoint: ConnectorPoint },
  ) => void;
  readonly onCancelDrawTool?: () => void;
  readonly onSelectDrawing?: (drawingId: DocumentId | undefined, additive?: boolean) => void;
  readonly onToggleDrawingCropMode?: (next?: boolean) => void;
  readonly onDrawingPlacement?: (drawingId: DocumentId, patch: Partial<DrawingPlacement>) => void;
  readonly onUpdateDrawingsPlacement?: (
    updates: readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[],
  ) => void;
  readonly onUpdatePictureStyle?: (drawingId: DocumentId, patch: PictureStylePatch) => void;
  readonly onUpdateShapeStyle?: (drawingId: DocumentId, patch: ShapeStylePatch) => void;
  readonly onUpdateShapeText?: (drawingId: DocumentId, text: string) => void;
  readonly onShapeTextSelectionChange?: (selection: {
    readonly drawingId: DocumentId;
    readonly text: string;
    readonly start: number;
    readonly end: number;
  } | undefined) => void;
  readonly onExitEditPoints?: () => void;
  readonly onUpdateConnector?: (drawingId: DocumentId, patch: ConnectorPatch) => void;
  readonly onResetPicture?: (drawingId: DocumentId, resetSize?: boolean) => void;
  readonly onReorderDrawing?: (drawingId: DocumentId, action: DrawingReorderAction) => void;
  readonly onSetPictureInCell?: (drawingId: DocumentId, inCell: boolean) => void;
  readonly onChangePictureFile?: (drawingId: DocumentId, file: File) => void;
  readonly onGroupDrawings?: () => void;
  readonly onRegroupDrawings?: () => void;
  readonly onUngroupDrawings?: () => void;
  readonly onCopyDrawing?: (drawingId: DocumentId) => void;
  readonly onCutDrawing?: (drawingId: DocumentId) => void;
  readonly onPasteDrawing?: () => void;
  readonly onDuplicateDrawing?: (drawingId: DocumentId) => void;
  readonly onDeleteDrawing?: (drawingId: DocumentId) => void;
  readonly onDeleteDrawings?: (drawingIds: readonly DocumentId[]) => void;
  readonly onOpenPictureAltText?: (drawingId: DocumentId) => void;
  readonly onOpenPictureFormatPane?: (
    drawingId: DocumentId,
    category: FormatPictureCategory,
    section?: FormatPictureSection,
  ) => void;
  readonly onEditPoints?: (drawingId: DocumentId) => void;
  readonly onOpenDrawingHyperlink?: (drawingId: DocumentId) => void;
  readonly onActivateDrawingHyperlink?: (drawingId: DocumentId) => void;
  readonly onRemoveDrawingHyperlink?: (drawingId: DocumentId) => void;
  readonly onSetDefaultShape?: (drawingId: DocumentId) => void;
  readonly onOpenShapeFormatPane?: (
    drawingId: DocumentId,
    category: FormatShapeCategory,
    section?: FormatShapeSection,
  ) => void;
  readonly inkStrokes?: readonly InkStroke[];
  readonly inkHidden?: boolean;
  readonly inkActiveTool?: DrawToolMode;
  readonly inkActivePenSlot?: DrawPenSlot;
  readonly selectedInkIds?: readonly DocumentId[];
  readonly hasClipboardInk?: boolean;
  readonly onSelectInk?: (inkIds: readonly DocumentId[], additive?: boolean) => void;
  readonly onCommitInkStroke?: (points: readonly InkPoint[]) => void;
  readonly onEraseInkStrokes?: (inkIds: readonly DocumentId[]) => void;
  readonly onUpdateInkStrokes?: (
    updates: readonly { readonly id: DocumentId; readonly patch: InkStrokePatch }[],
    label?: string,
  ) => void;
  readonly onReorderInk?: (inkIds: readonly DocumentId[], action: InkReorderAction) => void;
  readonly onGroupInk?: (inkIds: readonly DocumentId[]) => void;
  readonly onUngroupInk?: (inkIds: readonly DocumentId[]) => void;
  readonly onCopyInk?: (inkIds: readonly DocumentId[]) => void;
  readonly onCutInk?: (inkIds: readonly DocumentId[]) => void;
  readonly onPasteInk?: () => void;
  readonly onDuplicateInk?: (inkIds: readonly DocumentId[]) => void;
  readonly onDeleteInk?: (inkIds: readonly DocumentId[]) => void;
  readonly onOpenFormatInkPane?: (category: FormatInkCategory, section?: FormatInkSection) => void;
  readonly onExitInkTool?: () => void;
  readonly showValidationCircles?: boolean;
  readonly onCommitValidationValue?: (point: Coordinate, value: string) => void;
  readonly showAllComments?: boolean;
  readonly previewedComment?: Coordinate | undefined;
  readonly editingComment?: EditingCommentState | undefined;
  readonly commentAuthor?: string;
  readonly onInsertOrEditComment?: (coord?: Coordinate) => void;
  readonly onCommitComment?: (coord: Coordinate, text: string, geometry?: Partial<CommentGeometry>) => void;
  readonly onCancelNewComment?: () => void;
  readonly onMoveResizeComment?: (coord: Coordinate, geometry: Partial<CommentGeometry>) => void;
  readonly onActivateHyperlink?: (coord: Coordinate) => void;
  readonly auditArrows?: readonly AuditArrow[];
  readonly onAuditJump?: (links: readonly CrossSheetLink[]) => void;
  readonly backgroundErrorChecking?: boolean;
  readonly errorIndicatorColor?: string;
  readonly ignoredErrors?: ReadonlyMap<string, string>;
  readonly numberSeparators?: NumberSeparators | undefined;
  readonly onIgnoreError?: (target: CellReference, formulaSource: string) => void;
  readonly onConvertTextToNumber?: (target: CellReference, value: number) => void;
  readonly onEvaluateErrorCell?: (target: CellReference) => void;
  readonly onEditErrorInFormulaBar?: (target: CellReference) => void;
  readonly onOpenErrorOptions?: () => void;
  readonly onToggleOutlineGroup?: (axis: 'row' | 'column', group: OutlineGroup) => void;
  readonly onOutlineLevel?: (axis: 'row' | 'column', level: number) => void;
  readonly onHorizontalScrollChange?: (metrics: HorizontalScrollMetrics) => void;
  readonly onFillHandleDrag?: (source: Area, target: Area, direction: AutoFillDirection, ctrlKey: boolean) => void;
  readonly previewFillHandle?: (source: Area, target: Area, direction: AutoFillDirection, ctrlKey: boolean) => string | undefined;
  readonly ref: Ref<WorksheetHandle>;
}

export interface WorksheetFigure {
  readonly ownerId: string;
  readonly figure: PythonFigure;
  readonly placement: FigurePlacement;
  readonly label?: string;
}

type FigureEdge = 'left' | 'top' | 'right' | 'bottom' | 'top-left' | 'top-right' | 'bottom-right' | 'bottom-left';
const figureEdges: readonly FigureEdge[] = ['top-left', 'top', 'top-right', 'right', 'bottom-right', 'bottom', 'bottom-left', 'left'];
interface FigureDrag {
  readonly pointerId: number;
  readonly ownerId: string;
  readonly figure: PythonFigure;
  readonly original?: FigurePlacement;
  readonly mode: 'place' | 'move' | 'resize';
  readonly edge?: FigureEdge;
  readonly start: { readonly x: number; readonly y: number };
  readonly initial: FigureRect;
}
interface FigureDraft {
  readonly ownerId: string;
  readonly placementId?: string;
  readonly box: FigureRect;
}

interface Drag {
  readonly id: number;
  readonly kind: AreaKind;
  selection: GridSelection;
  x: number;
  y: number;
  readonly reference?: ReferenceDrag;
  readonly paint?: boolean;
}

interface BorderDrag {
  readonly id: number;
  readonly mode: BorderMode;
  readonly start: BorderHit;
  readonly apply: (gesture: DrawGesture) => void;
  readonly erased: Map<string, BorderSegment>;
  x: number;
  y: number;
  preview?: DrawGesture;
}

interface ReferenceDrag {
  readonly anchor?: Coordinate;
  readonly update: (area: Area, anchor?: Coordinate) => void;
  readonly finish?: () => void;
  readonly cancel: () => void;
}

const initialViewport: GridViewport = { x: 0, y: 0, width: 0, height: 0 };

interface ProjectedRowProps {
  readonly row: number;
  readonly columns: readonly number[];
  readonly sheet: SheetDocument;
  readonly showFormulas: boolean;
  readonly separator: ',' | ';';
  readonly staleCells: ReadonlySet<string>;
  readonly calculatingCells: ReadonlySet<string>;
  readonly conditionalFormats: SheetConditionalFormatResult | undefined;
  readonly sparklines: SheetSparklineResult | undefined;
  readonly invalidValidationCells: ReadonlySet<number> | undefined;
  readonly idPrefix: string;
  /** >= 1 when a single column is selected in this row; -1 when none; -2 when using `areas`. */
  readonly selectedColumn: number;
  readonly areas: readonly Area[] | undefined;
}

const ProjectedRow = memo(function ProjectedRow({
  row, columns, sheet, showFormulas, separator, staleCells, calculatingCells, conditionalFormats, sparklines, invalidValidationCells, idPrefix, selectedColumn, areas,
}: ProjectedRowProps) {
  return (
    <div role="row" aria-rowindex={row}>
      {columns.map(column => {
        const point = { row, column };
        const merge = sheet.merges.length ? mergeAt(sheet, row, column) : undefined;
        if (merge && (merge.row !== row || merge.column !== column)) return null;
        const cell = findCell(sheet, point);
        const cf = conditionalFormats?.get(row, column);
        const cfSummary = describeConditionalFormat(cf);
        const spark = sparklines?.get(row, column);
        const sparkSummary = describeSparkline(spark);
        const dvRule = sheet.dataValidations?.length ? findDataValidationAt(sheet, point) : undefined;
        const dvDesc = invalidValidationCells?.has(cellKey(point))
          ? 'Invalid data'
          : dvRule?.type === 'list' && dvRule.showDropDown !== false
            ? 'List dropdown'
            : undefined;
        const link = sheet.hyperlinks?.length ? findHyperlinkAt(sheet, point) : undefined;
        const linkDesc = link ? `Hyperlink: ${link.tooltip || link.target || link.location || ''}` : undefined;
        const statusDesc = cell && calculatingCells.has(cell.id) ? 'Calculating' :
          cell && staleCells.has(cell.id) ? 'Calculation needed' : undefined;
        const parts = [statusDesc, linkDesc, cfSummary, sparkSummary, dvDesc].filter(Boolean);
        const ariaDesc = parts.length > 0 ? parts.join('; ') : undefined;
        const numberFormat = cf?.dxf?.numberFormat ?? resolvedCellStyle(sheet, point, cell)?.numberFormat;
        const cellShowFormulas = showFormulas && !isCellFormulaHidden(sheet, point, cell);
        const value = cellDisplay(cell, cellShowFormulas, separator, numberFormat);
        const labelAddress = address(point);
        const selected = selectedColumn === -1 ? false :
          selectedColumn > 0 ? column === selectedColumn :
          areas!.some(area => includes(area, point));
        return <div key={column} id={idPrefix + '-' + labelAddress} role="gridcell" aria-colindex={column} aria-rowspan={merge?.rows} aria-colspan={merge?.columns}
          aria-selected={selected}
          aria-readonly={cell?.spillOwner && cell.spillKind !== 'formula' ? 'true' : undefined}
          aria-description={ariaDesc}
          data-cf={cf ? 'true' : undefined}
          data-sparkline={spark ? spark.group.type : undefined}
          aria-label={labelAddress + (value ? ', ' + value : ', blank')} />;
      })}
    </div>
  );
});

export function Worksheet(props: WorksheetProps) {
  const { sheet, selection, onSelection, onAdjacentSheet, zoom, headings, gridlines, gridlineColor, showFormulas,
    staleCells, calculatingCells, separator } = props;
  const enterOption: EnterNavigationOption = {
    move: props.moveAfterEnter ?? true,
    direction: props.enterDirection ?? 'down',
  };
  const objectsLocked = !hasSheetPermission(sheet, 'objects');
  const scroll = useRef<HTMLDivElement>(null);
  const spacerRef = useRef<HTMLDivElement>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const drag = useRef<Drag | null>(null);
  const borderDrag = useRef<BorderDrag | null>(null);
  const [borderPreview, setBorderPreview] = useState<DrawGesture>();
  const [resizePreview, setResizePreview] = useState<Area>();
  const [fillDragState, setFillDragState] = useState<{
    readonly source: Area;
    readonly target: Area;
    readonly direction: AutoFillDirection;
    readonly ctrlKey: boolean;
    readonly tipX: number;
    readonly tipY: number;
    readonly tooltip?: string | undefined;
  }>();
  const resize = useRef<{ id: number; axis: Axis; origin: number; boundOrigin: number; size: number; apply: (size: number) => void } | null>(null);
  const [guide, setGuide] = useState<{ axis: Axis; offset: number }>();
  const guideRef = useRef<HTMLDivElement>(null);
  const exitOnTab = useRef(false);
  const fitStart = useRef<Coordinate | null>(null);
  const frame = useRef(0);
  const scrollRaf = useRef(0);
  const scrollViewTimer = useRef(0);
  const hasScrollTrackedOverlaysRef = useRef(false);
  const shrinkTimer = useRef(0);
  const pointerHeld = useRef(false);
  const arrowHoldRef = useRef<'down' | 'right' | null>(null);
  type DrawArgs = Parameters<typeof drawWorksheet>[1];
  type PaintSceneArgs = Omit<DrawArgs, 'view' | 'rows' | 'columns' | 'selection' | 'areas' | 'copyDashOffset'>;
  const paintSceneRef = useRef<PaintSceneArgs | null>(null);
  const latestSelectionRef = useRef<{ readonly selection: GridSelection; readonly areas: readonly Area[] }>({ selection, areas: selectionAreas(selection) });
  const latestViewportRef = useRef<{ readonly view: GridViewport; readonly rows: DrawArgs['rows']; readonly columns: DrawArgs['columns'] } | null>(null);
  const copyDashOffsetRef = useRef(0);
  const lastPaintedRef = useRef<{ readonly scene: PaintSceneArgs; readonly selection: GridSelection; readonly view: GridViewport } | null>(null);
  const wheelHandlerRef = useRef<(event: globalThis.WheelEvent) => void>(() => {});
  const id = useId();
  const [view, setView] = useState(initialViewport);
  const [projectionView, setProjectionView] = useState(initialViewport);
  const [explored, setExplored] = useState<{ readonly row: number; readonly column: number }>({ row: 1, column: 1 });
  const exploredRef = useRef(explored);
  exploredRef.current = explored;
  const lastScroll = useRef({ left: 0, top: 0 });
  const [palette, setPalette] = useState(0);
  const [selectedFigureId, setSelectedFigureId] = useState<string>();
  const pendingFigureSelection = useRef<string | undefined>(undefined);
  const [figureDraft, setFigureDraft] = useState<FigureDraft>();
  const [figureCursor, setFigureCursor] = useState<{ readonly ownerId: string; readonly x: number; readonly y: number }>();
  const figureDrag = useRef<FigureDrag | null>(null);
  const drawGestureRef = useRef<{
    readonly pointerId: number;
    readonly tool: ShapeGalleryItem;
    readonly startLogical: { readonly x: number; readonly y: number };
    readonly startClient: { readonly x: number; readonly y: number };
  } | null>(null);
  const [drawPreview, setDrawPreview] = useState<{
    readonly tool: ShapeGalleryItem;
    readonly screenRect: FigureRect;
    readonly startPoint?: ConnectorPoint;
    readonly endPoint?: ConnectorPoint;
  } | undefined>(undefined);
  const marqueeRef = useRef<{
    readonly pointerId: number;
    readonly startX: number;
    readonly startY: number;
  } | null>(null);
  const [marqueePreview, setMarqueePreview] = useState<FigureRect | undefined>(undefined);
  const [mixedContextMenu, setMixedContextMenu] = useState<{ readonly x: number; readonly y: number } | undefined>(undefined);
  const floatingLayerRef = useRef<HTMLDivElement>(null);
  const [floatingPreview, setFloatingPreview] = useState<{
    readonly drawingBoxes?: ReadonlyMap<DocumentId, FigureRect>;
    readonly drawingRotations?: ReadonlyMap<DocumentId, number>;
    readonly chartBoxes?: ReadonlyMap<DocumentId, FigureRect>;
    readonly inkPoints?: ReadonlyMap<DocumentId, readonly InkPoint[]>;
    readonly slicerBoxes?: ReadonlyMap<DocumentId, FigureRect>;
    readonly timelineBoxes?: ReadonlyMap<DocumentId, FigureRect>;
    readonly groupAngle?: number;
  } | undefined>(undefined);
  const mixedGroupDragRef = useRef<{
    readonly pointerId: number;
    readonly mode: 'resize' | 'rotate';
    readonly edge?: 'left' | 'top' | 'right' | 'bottom' | 'top-left' | 'top-right' | 'bottom-right' | 'bottom-left';
    readonly startLogical: { readonly x: number; readonly y: number };
    readonly startGroupBox: FigureRect;
    readonly centerClient: { readonly x: number; readonly y: number };
    readonly drawings: readonly { readonly item: DrawingObject; readonly rect: FigureRect; readonly initialRotation: number }[];
    readonly charts: readonly { readonly item: ChartDocument; readonly rect: FigureRect }[];
    readonly slicers: readonly { readonly item: SlicerDocument; readonly rect: FigureRect }[];
    readonly timelines: readonly { readonly item: TimelineDocument; readonly rect: FigureRect }[];
    readonly ink: readonly InkStroke[];
  } | null>(null);
  const [validationOpenSignal, setValidationOpenSignal] = useState(0);
  const [hoveredCommentCoord, setHoveredCommentCoord] = useState<Coordinate | undefined>(undefined);
  const commentKeySet = useMemo(() => {
    if (!sheet.comments?.length) return undefined;
    return new Set(sheet.comments.map(c => cellKey(c)));
  }, [sheet.comments]);
  const [hoveredHyperlinkCoord, setHoveredHyperlinkCoord] = useState<Coordinate | undefined>(undefined);
  const [hoveredPivotCoord, setHoveredPivotCoord] = useState<Coordinate | undefined>(undefined);
  const pivotTooltipMap = useMemo(() => {
    let map: Map<number, PivotTooltipOverlay> | undefined;
    for (const overlay of props.pivotOverlays ?? []) {
      if (!overlay.tooltips?.length) continue;
      if (!map) map = new Map();
      for (const tip of overlay.tooltips) {
        map.set(cellKey({ row: tip.row, column: tip.column }), tip);
      }
    }
    return map;
  }, [props.pivotOverlays]);
  const pendingHyperlinkClick = useRef<{
    readonly pointerId: number;
    readonly coord: Coordinate;
    readonly downX: number;
    readonly downY: number;
    readonly downAt: number;
  } | null>(null);
  const hyperlinkMap = useMemo(() => {
    if (!sheet.hyperlinks?.length) return undefined;
    const map = new Map<number, CellHyperlink>();
    for (const link of sheet.hyperlinks) {
      map.set(cellKey(link), link);
    }
    return map;
  }, [sheet.hyperlinks]);
  const scale = zoom / 100;
  const [fontGeneration, setFontGeneration] = useState(0);
  useEffect(() => {
    const fonts = document.fonts;
    if (!fonts?.ready) return undefined;
    let active = true;
    const refresh = () => { if (active) setFontGeneration(generation => generation + 1); };
    void fonts.ready.then(refresh);
    fonts.addEventListener('loadingdone', refresh);
    return () => {
      active = false;
      fonts.removeEventListener('loadingdone', refresh);
    };
  }, []);
  const rowHeader = useMemo(() => {
    if (typeof document === 'undefined') return gridMetrics.rowHeader * scale;
    const probe = document.createElement('canvas').getContext('2d');
    if (!probe) return gridMetrics.rowHeader * scale;
    probe.font = `${12 * scale}px ${getComputedStyle(document.documentElement).fontFamily}`;
    return rowHeaderWidth(probe.measureText(String(worksheetViewport.rows)).width, scale);
  }, [scale, fontGeneration]);
  const left = headings ? rowHeader : 0;
  const top = headings ? gridMetrics.columnHeader * scale : 0;
  // Filter-hidden rows keep their index but leave the projected axis, like the desktop worksheet.
  const filteredRef = useRef<RowMask>(RowMask.none());
  const filtered = useMemo(() => {
    const next = filteredRows(sheet);
    if (next.equals(filteredRef.current)) return filteredRef.current;
    return (filteredRef.current = next);
  }, [sheet]);
  const isPrintView = props.workbookView === 'pageBreakPreview' || props.workbookView === 'pageLayout';
  const defaultRowSize = sheet.defaultRowHeight ?? (isPrintView ? pageSetupLimits.defaultPrintRowHeightPx : gridMetrics.row);
  const defaultColumnSize = sheet.defaultColumnWidth ?? (isPrintView ? pageSetupLimits.defaultPrintColumnWidthPx : gridMetrics.column);
  const rows = useMemo(() => new GridAxis(worksheetViewport.rows, defaultRowSize, sheet.rows, scale,
    sheet.frozenPanes.rows, filtered.spans()), [defaultRowSize, sheet.rows, scale, sheet.frozenPanes.rows, filtered]);
  const columns = useMemo(() => new GridAxis(worksheetViewport.columns, defaultColumnSize, sheet.columns, scale, sheet.frozenPanes.columns), [defaultColumnSize, sheet.columns, scale, sheet.frozenPanes.columns]);
  useEffect(() => {
    window.clearTimeout(shrinkTimer.current);
    const reset = { row: 1, column: 1 };
    exploredRef.current = reset;
    setExplored(reset);
  }, [sheet.id]);
  const usedBounds = useMemo(() => {
    const boxes: UsedBox[] = [];
    for (const fig of props.figures ?? []) {
      if (fig.placement.sheetId !== sheet.id) continue;
      const rect = figureLogicalRect(fig.placement, rows, columns, scale);
      if (rect) boxes.push({ rightPx: (rect.x + rect.width) * scale, bottomPx: (rect.y + rect.height) * scale });
    }
    for (const item of props.charts ?? []) {
      const rect = chartLogicalRect(item.chart.placement, rows, columns, scale);
      if (rect) boxes.push({ rightPx: (rect.x + rect.width) * scale, bottomPx: (rect.y + rect.height) * scale });
    }
    return sheetUsedBounds(sheet, props.tables, boxes);
  }, [sheet, props.tables, props.figures, props.charts, rows, columns, scale]);
  const selectionMaxRow = Math.max(
    selection.anchor.row,
    selection.kind === 'cells' || selection.kind === 'rows' ? selection.end.row : selection.anchor.row,
  );
  const selectionMaxCol = Math.max(
    selection.anchor.column,
    selection.kind === 'cells' || selection.kind === 'columns' ? selection.end.column : selection.anchor.column,
  );
  const portWidth = Math.max(0, view.width - left);
  const portHeight = Math.max(0, view.height - top);
  const scrollContentWidth = useMemo(() => smartAxisExtent(
    columns, usedBounds.maxColumn, explored.column, selectionMaxCol,
    portWidth, defaultColumnSize * scale, smartScrollDefaults.minColumns, smartScrollDefaults.bufferColumns, usedBounds.extraWidthPx,
  ), [columns, usedBounds.maxColumn, usedBounds.extraWidthPx, explored.column, selectionMaxCol, portWidth, defaultColumnSize, scale]);
  const scrollContentHeight = useMemo(() => smartAxisExtent(
    rows, usedBounds.maxRow, explored.row, selectionMaxRow,
    portHeight, defaultRowSize * scale, smartScrollDefaults.minRows, smartScrollDefaults.bufferRows, usedBounds.extraHeightPx,
  ), [rows, usedBounds.maxRow, usedBounds.extraHeightPx, explored.row, selectionMaxRow, portHeight, defaultRowSize, scale]);
  const baseExtentWidth = useMemo(() => smartAxisExtent(
    columns, usedBounds.maxColumn, 1, selectionMaxCol,
    portWidth, defaultColumnSize * scale, smartScrollDefaults.minColumns, smartScrollDefaults.bufferColumns, usedBounds.extraWidthPx,
  ), [columns, usedBounds.maxColumn, usedBounds.extraWidthPx, selectionMaxCol, portWidth, defaultColumnSize, scale]);
  const baseExtentHeight = useMemo(() => smartAxisExtent(
    rows, usedBounds.maxRow, 1, selectionMaxRow,
    portHeight, defaultRowSize * scale, smartScrollDefaults.minRows, smartScrollDefaults.bufferRows, usedBounds.extraHeightPx,
  ), [rows, usedBounds.maxRow, usedBounds.extraHeightPx, selectionMaxRow, portHeight, defaultRowSize, scale]);
  const extentRef = useRef({ width: scrollContentWidth, height: scrollContentHeight });
  extentRef.current = { width: scrollContentWidth, height: scrollContentHeight };
  const shrinkStateRef = useRef({ baseW: baseExtentWidth, baseH: baseExtentHeight, left, top });
  shrinkStateRef.current = { baseW: baseExtentWidth, baseH: baseExtentHeight, left, top };

  function ensureContentExtent(node: HTMLElement, neededX: number, neededY: number) {
    const prevW = extentRef.current.width;
    const prevH = extentRef.current.height;
    if (neededX <= prevW && neededY <= prevH) return;
    const portX = Math.max(0, node.clientWidth - left);
    const portY = Math.max(0, node.clientHeight - top);
    const originX = neededX > prevW ? contentOffset(node.scrollLeft, prevW, capFromScrollport(node.scrollWidth, left, prevW), portX) : 0;
    const originY = neededY > prevH ? contentOffset(node.scrollTop, prevH, capFromScrollport(node.scrollHeight, top, prevH), portY) : 0;
    const nextCol = neededX > prevW
      ? (neededX >= columns.total ? worksheetViewport.columns : (columns.at(Math.max(0, neededX - 1))?.index ?? worksheetViewport.columns))
      : exploredRef.current.column;
    const nextRow = neededY > prevH
      ? (neededY >= rows.total ? worksheetViewport.rows : (rows.at(Math.max(0, neededY - 1))?.index ?? worksheetViewport.rows))
      : exploredRef.current.row;
    const mergedExplored = {
      row: Math.max(exploredRef.current.row, nextRow),
      column: Math.max(exploredRef.current.column, nextCol),
    };
    const nextW = neededX > prevW
      ? smartAxisExtent(columns, usedBounds.maxColumn, mergedExplored.column, selectionMaxCol, portX, defaultColumnSize * scale, smartScrollDefaults.minColumns, smartScrollDefaults.bufferColumns, usedBounds.extraWidthPx)
      : prevW;
    const nextH = neededY > prevH
      ? smartAxisExtent(rows, usedBounds.maxRow, mergedExplored.row, selectionMaxRow, portY, defaultRowSize * scale, smartScrollDefaults.minRows, smartScrollDefaults.bufferRows, usedBounds.extraHeightPx)
      : prevH;
    extentRef.current = { width: nextW, height: nextH };
    if (spacerRef.current) {
      if (nextW !== prevW) spacerRef.current.style.width = scrollSpacer(nextW, left) + 'px';
      if (nextH !== prevH) spacerRef.current.style.height = scrollSpacer(nextH, top) + 'px';
    }
    if (prevW > scrollCap && nextW > prevW) {
      const nextCapX = capFromScrollport(node.scrollWidth, left, nextW);
      const nextLeft = scrollTopFor(originX, nextW, nextCapX, portX);
      if (nextLeft !== node.scrollLeft) node.scrollLeft = nextLeft;
    }
    if (prevH > scrollCap && nextH > prevH) {
      const nextCapY = capFromScrollport(node.scrollHeight, top, nextH);
      const nextTop = scrollTopFor(originY, nextH, nextCapY, portY);
      if (nextTop !== node.scrollTop) node.scrollTop = nextTop;
    }
    if (mergedExplored.row !== exploredRef.current.row || mergedExplored.column !== exploredRef.current.column) {
      exploredRef.current = mergedExplored;
      setExplored(mergedExplored);
    }
  }

  function performShrink() {
    shrinkTimer.current = 0;
    const node = scroll.current;
    if (!node || pointerHeld.current || drag.current) return;
    if (exploredRef.current.row <= 1 && exploredRef.current.column <= 1) return;
    const { baseW, baseH, left: l, top: t } = shrinkStateRef.current;
    const curW = extentRef.current.width;
    const curH = extentRef.current.height;
    const portX = Math.max(0, node.clientWidth - l);
    const portY = Math.max(0, node.clientHeight - t);
    const ox = contentOffset(node.scrollLeft, curW, capFromScrollport(node.scrollWidth, l, curW), portX);
    const oy = contentOffset(node.scrollTop, curH, capFromScrollport(node.scrollHeight, t, curH), portY);
    const canShrinkX = exploredRef.current.column > 1 && ox + portX <= baseW;
    const canShrinkY = exploredRef.current.row > 1 && oy + portY <= baseH;
    if (!canShrinkX && !canShrinkY) return;
    const nextExplored = {
      row: canShrinkY ? 1 : exploredRef.current.row,
      column: canShrinkX ? 1 : exploredRef.current.column,
    };
    const nextW = canShrinkX ? baseW : curW;
    const nextH = canShrinkY ? baseH : curH;
    extentRef.current = { width: nextW, height: nextH };
    if (spacerRef.current) {
      if (canShrinkX) spacerRef.current.style.width = scrollSpacer(nextW, l) + 'px';
      if (canShrinkY) spacerRef.current.style.height = scrollSpacer(nextH, t) + 'px';
    }
    if (canShrinkX) {
      const nextLeft = scrollTopFor(ox, nextW, capFromScrollport(node.scrollWidth, l, nextW), portX);
      if (nextLeft !== node.scrollLeft) node.scrollLeft = nextLeft;
    }
    if (canShrinkY) {
      const nextTop = scrollTopFor(oy, nextH, capFromScrollport(node.scrollHeight, t, nextH), portY);
      if (nextTop !== node.scrollTop) node.scrollTop = nextTop;
    }
    lastScroll.current = { left: node.scrollLeft, top: node.scrollTop };
    exploredRef.current = nextExplored;
    setExplored(nextExplored);
    emitHorizontalScrollMetrics(node);
  }

  function scheduleShrink() {
    window.clearTimeout(shrinkTimer.current);
    if (exploredRef.current.row <= 1 && exploredRef.current.column <= 1) return;
    shrinkTimer.current = window.setTimeout(performShrink, 250);
  }

  function scrollOrigin(node: HTMLElement) {
    const portX = Math.max(0, node.clientWidth - left);
    const portY = Math.max(0, node.clientHeight - top);
    const extW = extentRef.current.width;
    const extH = extentRef.current.height;
    return {
      x: contentOffset(node.scrollLeft, extW, capFromScrollport(node.scrollWidth, left, extW), portX),
      y: contentOffset(node.scrollTop, extH, capFromScrollport(node.scrollHeight, top, extH), portY),
      portX, portY,
    };
  }
  function placeHorizontal(node: HTMLElement, offset: number) {
    const port = Math.max(0, node.clientWidth - left);
    ensureContentExtent(node, offset + port, extentRef.current.height);
    const extW = extentRef.current.width;
    const next = placeScroll(offset, extW, node.scrollLeft, capFromScrollport(node.scrollWidth, left, extW), port);
    if (next !== node.scrollLeft) node.scrollLeft = next;
  }
  function placeVertical(node: HTMLElement, offset: number) {
    const port = Math.max(0, node.clientHeight - top);
    ensureContentExtent(node, extentRef.current.width, offset + port);
    const extH = extentRef.current.height;
    const next = placeScroll(offset, extH, node.scrollTop, capFromScrollport(node.scrollHeight, top, extH), port);
    if (next !== node.scrollTop) node.scrollTop = next;
  }
  useEffect(() => {
    if (projectionView.width === 0 || projectionView.width !== view.width || projectionView.height !== view.height) {
      setProjectionView(view);
      return undefined;
    }
    if (projectionView.x === view.x && projectionView.y === view.y) return undefined;
    const timer = window.setTimeout(() => setProjectionView(view), 150);
    return () => window.clearTimeout(timer);
  }, [view, projectionView.x, projectionView.y, projectionView.width, projectionView.height]);
  const rowTracks = useMemo(() => rows.projected(view.y, view.height - top), [rows, view.y, view.height, top]);
  const columnTracks = useMemo(() => columns.projected(view.x, view.width - left), [columns, view.x, view.width, left]);
  const projectedRowTracks = useMemo(() => rows.projected(projectionView.y, projectionView.height - top),
    [rows, projectionView.y, projectionView.height, top]);
  const projectedColumnIndexes = useMemo(() => columns.projected(projectionView.x, projectionView.width - left).map(column => column.index),
    [columns, projectionView.x, projectionView.width, left]);
  const areas = selectionAreas(selection);
  const cellId = (point: Coordinate) => id + '-' + address(point);

  function measure() {
    const node = scroll.current;
    if (!node) return;
    if (scrollRaf.current) {
      cancelAnimationFrame(scrollRaf.current);
      scrollRaf.current = 0;
    }
    if (scrollViewTimer.current) {
      window.clearTimeout(scrollViewTimer.current);
      scrollViewTimer.current = 0;
    }
    lastScroll.current = { left: node.scrollLeft, top: node.scrollTop };
    emitHorizontalScrollMetrics(node);
    const origin = scrollOrigin(node);
    const next = { x: origin.x, y: origin.y, width: node.clientWidth, height: node.clientHeight };
    setView(current => current.x === next.x && current.y === next.y &&
      current.width === next.width && current.height === next.height ? current : next);
  }

  function expandForScrollbarArrow(node: HTMLElement, direction: 'down' | 'right') {
    const origin = scrollOrigin(node);
    if (direction === 'down') {
      if (extentRef.current.height < rows.total && origin.y + origin.portY >= extentRef.current.height - 3 * defaultRowSize * scale) {
        ensureContentExtent(node, extentRef.current.width, origin.y + origin.portY + 15 * defaultRowSize * scale);
      }
      return;
    }
    if (extentRef.current.width < columns.total && origin.x + origin.portX >= extentRef.current.width - 2 * defaultColumnSize * scale) {
      ensureContentExtent(node, origin.x + origin.portX + 8 * defaultColumnSize * scale, extentRef.current.height);
    }
  }

  function handleScrollbarArrowDown(event: {
    readonly button: number;
    readonly clientX: number;
    readonly clientY: number;
    readonly currentTarget: HTMLDivElement;
  }) {
    if (event.button !== 0) return;
    const node = event.currentTarget;
    const bounds = node.getBoundingClientRect();
    const x = event.clientX - bounds.left;
    const y = event.clientY - bounds.top;
    const vBar = node.offsetWidth - node.clientWidth;
    const hBar = node.offsetHeight - node.clientHeight;
    if (vBar > 0 && x >= node.clientWidth && x < node.offsetWidth && y >= node.clientHeight - vBar && y < node.clientHeight) {
      arrowHoldRef.current = 'down';
      expandForScrollbarArrow(node, 'down');
    } else if (hBar > 0 && y >= node.clientHeight && y < node.offsetHeight && x >= node.clientWidth - hBar && x < node.clientWidth) {
      arrowHoldRef.current = 'right';
      expandForScrollbarArrow(node, 'right');
    }
  }

  const lastHScrollMetricsRef = useRef<HorizontalScrollMetrics | null>(null);
  const onHScrollChangeRef = useRef(props.onHorizontalScrollChange);
  onHScrollChangeRef.current = props.onHorizontalScrollChange;
  function emitHorizontalScrollMetrics(node: HTMLElement) {
    const cb = onHScrollChangeRef.current;
    if (!cb) return;
    const scrollLeft = node.scrollLeft;
    const clientWidth = node.clientWidth;
    const scrollWidth = node.scrollWidth;
    const maxScrollLeft = Math.max(0, scrollWidth - clientWidth);
    const prev = lastHScrollMetricsRef.current;
    if (prev && prev.scrollLeft === scrollLeft && prev.maxScrollLeft === maxScrollLeft &&
      prev.clientWidth === clientWidth && prev.scrollWidth === scrollWidth) return;
    const next: HorizontalScrollMetrics = { scrollLeft, maxScrollLeft, clientWidth, scrollWidth };
    lastHScrollMetricsRef.current = next;
    cb(next);
  }

  function handleScroll() {
    const node = scroll.current;
    if (!node) return;
    if (arrowHoldRef.current) expandForScrollbarArrow(node, arrowHoldRef.current);
    emitHorizontalScrollMetrics(node);
    if (node.scrollLeft === lastScroll.current.left && node.scrollTop === lastScroll.current.top) return;
    lastScroll.current = { left: node.scrollLeft, top: node.scrollTop };
    const origin = scrollOrigin(node);
    const next = { x: origin.x, y: origin.y, width: node.clientWidth, height: node.clientHeight };
    const scene = paintSceneRef.current;
    const targetCanvas = canvas.current;
    if (scene && targetCanvas) {
      const sel = latestSelectionRef.current;
      const nextRows = rows.projected(next.y, next.height - top);
      const nextCols = columns.projected(next.x, next.width - left);
      drawWorksheet(targetCanvas, {
        ...scene,
        selection: sel.selection,
        areas: sel.areas,
        view: next,
        rows: nextRows,
        columns: nextCols,
      });
      latestViewportRef.current = { view: next, rows: nextRows, columns: nextCols };
      lastPaintedRef.current = { scene, selection: sel.selection, view: next };
    }
    if (hasScrollTrackedOverlaysRef.current) {
      if (scrollViewTimer.current) {
        window.clearTimeout(scrollViewTimer.current);
        scrollViewTimer.current = 0;
      }
      if (!scrollRaf.current) {
        scrollRaf.current = requestAnimationFrame(() => {
          scrollRaf.current = 0;
          const cur = scroll.current;
          if (!cur) return;
          const curOrigin = scrollOrigin(cur);
          const curView = { x: curOrigin.x, y: curOrigin.y, width: cur.clientWidth, height: cur.clientHeight };
          setView(current => current.x === curView.x && current.y === curView.y &&
            current.width === curView.width && current.height === curView.height ? current : curView);
        });
      }
    } else {
      window.clearTimeout(scrollViewTimer.current);
      scrollViewTimer.current = window.setTimeout(() => {
        scrollViewTimer.current = 0;
        const cur = scroll.current;
        if (!cur) return;
        const curOrigin = scrollOrigin(cur);
        const curView = { x: curOrigin.x, y: curOrigin.y, width: cur.clientWidth, height: cur.clientHeight };
        setView(current => current.x === curView.x && current.y === curView.y &&
          current.width === curView.width && current.height === curView.height ? current : curView);
      }, 120);
    }
    scheduleShrink();
  }

  function handleWheel(event: globalThis.WheelEvent) {
    const node = scroll.current;
    if (!node) return;
    const dy = event.deltaMode === 1
      ? event.deltaY * defaultRowSize * scale
      : event.deltaMode === 2
        ? event.deltaY * node.clientHeight
        : event.deltaY;
    const dx = event.deltaMode === 1
      ? event.deltaX * defaultColumnSize * scale
      : event.deltaMode === 2
        ? event.deltaX * node.clientWidth
        : event.deltaX;
    const effectiveDx = dx !== 0 ? dx : (event.shiftKey && dy !== 0 ? dy : 0);
    const origin = scrollOrigin(node);
    const expandY = dy > 0 && !event.shiftKey && extentRef.current.height < rows.total &&
      origin.y + origin.portY + dy >= extentRef.current.height - 2;
    const expandX = effectiveDx > 0 && extentRef.current.width < columns.total &&
      origin.x + origin.portX + effectiveDx >= extentRef.current.width - 2;
    if (expandX || expandY) {
      const neededX = expandX ? origin.x + origin.portX + Math.max(effectiveDx * 2, 8 * defaultColumnSize * scale) : extentRef.current.width;
      const neededY = expandY ? origin.y + origin.portY + Math.max(dy * 2, 15 * defaultRowSize * scale) : extentRef.current.height;
      ensureContentExtent(node, neededX, neededY);
    }
    if (effectiveDx !== 0) {
      const nextLeft = Math.max(0, node.scrollLeft + effectiveDx);
      if (nextLeft !== node.scrollLeft) {
        node.scrollLeft = nextLeft;
        handleScroll();
      }
    }
  }
  wheelHandlerRef.current = handleWheel;

  useEffect(() => {
    if (pendingFigureSelection.current && props.figures?.some(item => item.placement.id === pendingFigureSelection.current)) {
      setSelectedFigureId(pendingFigureSelection.current);
      pendingFigureSelection.current = undefined;
    }
    if (selectedFigureId && !props.figures?.some(item => item.placement.id === selectedFigureId)) setSelectedFigureId(undefined);
  }, [props.figures, selectedFigureId]);

  useEffect(() => {
    const draft = figureDraft;
    if (!draft?.placementId) return;
    const placement = props.figures?.find(item => item.placement.id === draft.placementId)?.placement;
    const message = props.figureStatus?.ownerId === draft.ownerId ? props.figureStatus.message : '';
    if (/cancelled|unchanged|remains|no longer available|could not recalculate|failed|was not applied/iu.test(message)) {
      setFigureDraft(undefined);
      return;
    }
    if (!placement) return;
    const saved = figureLogicalRect(placement, rows, columns, scale);
    if (saved && Math.abs(saved.x - draft.box.x) < 1 && Math.abs(saved.y - draft.box.y) < 1 &&
        Math.abs(saved.width - draft.box.width) < 1 && Math.abs(saved.height - draft.box.height) < 1) {
      setFigureDraft(undefined);
    }
  }, [figureDraft, props.figures, props.figureStatus, rows, columns, scale]);

  function figurePoint(clientX: number, clientY: number) {
    const node = scroll.current;
    if (!node) return { x: 0, y: 0 };
    const bounds = node.getBoundingClientRect();
    const origin = scrollOrigin(node);
    return {
      x: logicalPoint(clientX - bounds.left, left, columns, origin.x, scale),
      y: logicalPoint(clientY - bounds.top, top, rows, origin.y, scale),
    };
  }

  function figureBoxForPoint(active: FigureDrag, point: { readonly x: number; readonly y: number }): FigureRect {
    const dx = point.x - active.start.x, dy = point.y - active.start.y;
    const bounds = { width: columns.total / scale, height: rows.total / scale };
    let box: FigureRect;
    if (active.mode === 'place') {
      box = { x: Math.min(active.start.x, point.x), y: Math.min(active.start.y, point.y),
        width: Math.abs(dx), height: Math.abs(dy) };
    } else if (active.mode === 'move') {
      box = { ...active.initial,
        x: clamp(active.initial.x + dx, 0, Math.max(0, bounds.width - active.initial.width)),
        y: clamp(active.initial.y + dy, 0, Math.max(0, bounds.height - active.initial.height)) };
    } else {
      const edge = active.edge!;
      let x = active.initial.x, y = active.initial.y;
      let right = x + active.initial.width, bottom = y + active.initial.height;
      if (edge.includes('left')) x = clamp(x + dx, 0, right - 80);
      if (edge.includes('right')) right = clamp(right + dx, x + 80, bounds.width);
      if (edge.includes('top')) y = clamp(y + dy, 0, bottom - 60);
      if (edge.includes('bottom')) bottom = clamp(bottom + dy, y + 60, bounds.height);
      box = { x, y, width: right - x, height: bottom - y };
    }
    return box;
  }

  function updateFigureDraft(event: PointerEvent<HTMLDivElement>) {
    const active = figureDrag.current;
    if (!active || active.pointerId !== event.pointerId) return;
    const box = figureBoxForPoint(active, figurePoint(event.clientX, event.clientY));
    setFigureDraft({ ownerId: active.ownerId, ...(active.original && { placementId: active.original.id }), box });
  }

  function beginFigureDrag(event: PointerEvent<HTMLDivElement>, mode: FigureDrag['mode'],
    ownerId: string, figure: PythonFigure, original?: FigurePlacement, edge?: FigureEdge) {
    event.preventDefault();
    event.stopPropagation();
    const point = figurePoint(event.clientX, event.clientY);
    const initial = original ? figureLogicalRect(original, rows, columns, scale) : undefined;
    const sourceAspect = figure.height / Math.max(1, figure.width);
    const box = initial ?? { x: point.x, y: point.y, width: 480, height: 480 * sourceAspect };
    figureDrag.current = { pointerId: event.pointerId, ownerId, figure, ...(original && { original }),
      mode, ...(edge && { edge }), start: point, initial: box };
    setSelectedFigureId(original?.id);
    setFigureDraft({ ownerId, ...(original && { placementId: original.id }), box });
    event.currentTarget.setPointerCapture(event.pointerId);
    scroll.current?.focus({ preventScroll: true });
  }

  function finishFigureDrag(event: PointerEvent<HTMLDivElement>) {
    const active = figureDrag.current;
    if (!active || active.pointerId !== event.pointerId) return;
    const point = figurePoint(event.clientX, event.clientY);
    const latest = figureBoxForPoint(active, point);
    // A click chooses the default aspect-preserving size; a drag uses the live rectangle.
    const box = active.mode === 'place' && Math.hypot(point.x - active.start.x, point.y - active.start.y) < 8 ? active.initial : latest;
    const moved = active.mode !== 'move' || Math.hypot(latest.x - active.initial.x, latest.y - active.initial.y) >= 1;
    const resized = active.mode !== 'resize' || Math.hypot(latest.width - active.initial.width,
      latest.height - active.initial.height) >= 1;
    let keepDraft = false;
    try {
      if (moved && resized) {
        const placementId = active.original?.id ?? crypto.randomUUID();
        const placement = figurePlacementFromRect(placementId, sheet.id, box, rows, columns, scale);
        if (active.original) setSelectedFigureId(placementId);
        else pendingFigureSelection.current = placementId;
        props.onFigurePlacement?.(active.ownerId, placement, active.original);
        keepDraft = !!props.onFigurePlacement && !!active.original;
      }
    } catch { /* An out-of-range pointer leaves the previous workbook placement intact. */ }
    figureDrag.current = null;
    setFigureDraft(keepDraft ? { ownerId: active.ownerId, placementId: active.original!.id, box } : undefined);
    setFigureCursor(undefined);
  }

  function cancelFigureDrag(event?: PointerEvent<HTMLDivElement>) {
    if (event && figureDrag.current?.pointerId !== event.pointerId) return;
    figureDrag.current = null;
    setFigureDraft(undefined);
  }

  function reveal(point: Coordinate) {
    const node = scroll.current;
    if (!node) return;
    const width = node.clientWidth;
    const height = node.clientHeight;
    const portX = Math.max(0, width - left);
    const portY = Math.max(0, height - top);
    const prevW = extentRef.current.width;
    const prevH = extentRef.current.height;
    const prevCapX = capFromScrollport(node.scrollWidth, left, prevW);
    const prevCapY = capFromScrollport(node.scrollHeight, top, prevH);
    const prevOriginX = contentOffset(node.scrollLeft, prevW, prevCapX, portX);
    const prevOriginY = contentOffset(node.scrollTop, prevH, prevCapY, portY);
    const targetX = columns.reveal(point.column, prevOriginX, portX);
    const targetY = rows.reveal(point.row, prevOriginY, portY);
    ensureContentExtent(node, targetX + portX, targetY + portY);
    const extW = extentRef.current.width;
    const extH = extentRef.current.height;
    const capX = capFromScrollport(node.scrollWidth, left, extW);
    const capY = capFromScrollport(node.scrollHeight, top, extH);
    const currentLeft = node.scrollLeft;
    const currentTop = node.scrollTop;
    const originX = contentOffset(currentLeft, extW, capX, portX);
    const originY = contentOffset(currentTop, extH, capY, portY);
    let moved = false;
    if (targetX !== originX) {
      const nextLeft = placeScroll(targetX, extW, currentLeft, capX, portX);
      if (nextLeft !== currentLeft) {
        node.scrollLeft = nextLeft;
        moved = true;
      }
    }
    if (targetY !== originY) {
      const nextTop = placeScroll(targetY, extH, currentTop, capY, portY);
      if (nextTop !== currentTop) {
        node.scrollTop = nextTop;
        moved = true;
      }
    }
    if (!moved && view.x === originX && view.y === originY && view.width === width && view.height === height) {
      scheduleShrink();
      return view;
    }
    const finalLeft = moved ? node.scrollLeft : currentLeft;
    const finalTop = moved ? node.scrollTop : currentTop;
    if (scrollRaf.current) {
      cancelAnimationFrame(scrollRaf.current);
      scrollRaf.current = 0;
    }
    if (scrollViewTimer.current) {
      window.clearTimeout(scrollViewTimer.current);
      scrollViewTimer.current = 0;
    }
    lastScroll.current = { left: finalLeft, top: finalTop };
    const next = {
      x: finalLeft === currentLeft ? originX : contentOffset(finalLeft, extW, capX, portX),
      y: finalTop === currentTop ? originY : contentOffset(finalTop, extH, capY, portY),
      width,
      height,
    };
    setView(current => current.x === next.x && current.y === next.y &&
      current.width === next.width && current.height === next.height ? current : next);
    scheduleShrink();
    return next;
  }

  function focus() {
    scroll.current?.focus({ preventScroll: true });
  }

  useImperativeHandle(props.ref, () => ({
    focus,
    goTo(point) {
      if (!rows.track(point.row) || !columns.track(point.column)) return false;
      if (!onSelection(singleSelection(point))) return false;
      reveal(point);
      focus();
      return true;
    },
    reveal(point, keepFocus = true) {
      reveal(point);
      if (keepFocus) focus();
    },
    moveAfterEdit(point, key, reverse) {
      let next = navigate(sheet, rows, columns, point, key, false, reverse, 1, enterOption) ?? point;
      if (isSheetProtected(sheet) && !canSelectCell(sheet, next)) {
        const enterDelta = key === 'Enter' ? enterDirectionDelta(enterOption, reverse) : undefined;
        const dRow = enterDelta ? enterDelta.dRow : key === 'ArrowDown' ? 1 : key === 'ArrowUp' ? -1 : 0;
        const dCol = enterDelta ? enterDelta.dCol : key === 'ArrowRight' || (key === 'Tab' && !reverse) ? 1 : key === 'ArrowLeft' || (key === 'Tab' && reverse) ? -1 : 0;
        next = (dRow === 0 && dCol === 0 ? point : findNextSelectableCell(sheet, point, dRow, dCol)) ?? point;
      }
      if (onSelection(singleSelection(next))) reveal(next);
    },
    alignDrawingsPlacement(pictures, alignment) {
      const items = pictures
        .filter(p => !(p.kind === 'picture' && p.inCell) && !p.hidden)
        .map(p => ({ picture: p, rect: drawingLogicalRect(p.placement, rows, columns, scale) }))
        .filter((entry): entry is { readonly picture: DrawingObject; readonly rect: FigureRect } => entry.rect !== undefined);
      if (alignment === 'distributeH' || alignment === 'distributeV') {
        if (items.length < 3) return [];
        const sorted = [...items].sort((a, b) =>
          alignment === 'distributeH' ? a.rect.x - b.rect.x : a.rect.y - b.rect.y,
        );
        const first = sorted[0]!;
        const last = sorted[sorted.length - 1]!;
        if (alignment === 'distributeH') {
          const totalSpan = last.rect.x + last.rect.width - first.rect.x;
          const totalWidth = sorted.reduce((sum, entry) => sum + entry.rect.width, 0);
          const gap = (totalSpan - totalWidth) / (sorted.length - 1);
          let cursor = first.rect.x + first.rect.width + gap;
          const updates: { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[] = [];
          for (let i = 1; i < sorted.length - 1; i++) {
            const entry = sorted[i]!;
            updates.push({
              id: entry.picture.id,
              patch: drawingPlacementFromRect({ ...entry.rect, x: cursor }, rows, columns, scale),
            });
            cursor += entry.rect.width + gap;
          }
          return updates;
        }
        const totalSpan = last.rect.y + last.rect.height - first.rect.y;
        const totalHeight = sorted.reduce((sum, entry) => sum + entry.rect.height, 0);
        const gap = (totalSpan - totalHeight) / (sorted.length - 1);
        let cursor = first.rect.y + first.rect.height + gap;
        const updates: { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[] = [];
        for (let i = 1; i < sorted.length - 1; i++) {
          const entry = sorted[i]!;
          updates.push({
            id: entry.picture.id,
            patch: drawingPlacementFromRect({ ...entry.rect, y: cursor }, rows, columns, scale),
          });
          cursor += entry.rect.height + gap;
        }
        return updates;
      }

      if (items.length < 2) return [];
      const minX = Math.min(...items.map(i => i.rect.x));
      const maxRight = Math.max(...items.map(i => i.rect.x + i.rect.width));
      const minY = Math.min(...items.map(i => i.rect.y));
      const maxBottom = Math.max(...items.map(i => i.rect.y + i.rect.height));
      const centerX = (minX + maxRight) / 2;
      const middleY = (minY + maxBottom) / 2;
      return items.map(({ picture, rect }) => {
        let nextX = rect.x;
        let nextY = rect.y;
        if (alignment === 'left') nextX = minX;
        else if (alignment === 'center') nextX = centerX - rect.width / 2;
        else if (alignment === 'right') nextX = maxRight - rect.width;
        else if (alignment === 'top') nextY = minY;
        else if (alignment === 'middle') nextY = middleY - rect.height / 2;
        else if (alignment === 'bottom') nextY = maxBottom - rect.height;
        return {
          id: picture.id,
          patch: drawingPlacementFromRect({ ...rect, x: nextX, y: nextY }, rows, columns, scale),
        };
      });
    },
    rotateDrawingsPlacement(pictures, action, asGroup) {
      const items = pictures
        .filter(p => !(p.kind === 'picture' && p.inCell) && !p.hidden)
        .map(p => ({ picture: p, rect: drawingLogicalRect(p.placement, rows, columns, scale) }))
        .filter((entry): entry is { readonly picture: DrawingObject; readonly rect: FigureRect } => entry.rect !== undefined);
      if (items.length === 0) return [];
      if (!asGroup || items.length < 2) {
        return items.map(({ picture }) => {
          const curRot = picture.placement.rotation ?? 0;
          if (action === 'right90') return { id: picture.id, patch: { rotation: (((curRot + 90) % 360) + 360) % 360 } };
          if (action === 'left90') return { id: picture.id, patch: { rotation: (((curRot + 270) % 360) + 360) % 360 } };
          if (action === 'flipV') return { id: picture.id, patch: { flipV: !(picture.placement.flipV ?? false) } };
          return { id: picture.id, patch: { flipH: !(picture.placement.flipH ?? false) } };
        });
      }

      const minX = Math.min(...items.map(i => i.rect.x));
      const maxRight = Math.max(...items.map(i => i.rect.x + i.rect.width));
      const minY = Math.min(...items.map(i => i.rect.y));
      const maxBottom = Math.max(...items.map(i => i.rect.y + i.rect.height));
      const cx = (minX + maxRight) / 2;
      const cy = (minY + maxBottom) / 2;

      const raw = items.map(({ picture, rect }) => {
        const mx = rect.x + rect.width / 2;
        const my = rect.y + rect.height / 2;
        const curRot = picture.placement.rotation ?? 0;
        let nextMx = mx;
        let nextMy = my;
        let nextRot = curRot;
        let nextFlipH = picture.placement.flipH ?? false;
        let nextFlipV = picture.placement.flipV ?? false;

        if (action === 'right90') {
          nextMx = cx - (my - cy);
          nextMy = cy + (mx - cx);
          nextRot = (((curRot + 90) % 360) + 360) % 360;
        } else if (action === 'left90') {
          nextMx = cx + (my - cy);
          nextMy = cy - (mx - cx);
          nextRot = (((curRot + 270) % 360) + 360) % 360;
        } else if (action === 'flipH') {
          nextMx = 2 * cx - mx;
          nextFlipH = !nextFlipH;
          nextRot = ((360 - curRot) % 360 + 360) % 360;
        } else {
          nextMy = 2 * cy - my;
          nextFlipV = !nextFlipV;
          nextRot = ((360 - curRot) % 360 + 360) % 360;
        }

        return {
          id: picture.id,
          x: nextMx - rect.width / 2,
          y: nextMy - rect.height / 2,
          width: rect.width,
          height: rect.height,
          rotation: nextRot,
          flipH: nextFlipH,
          flipV: nextFlipV,
        };
      });

      const shiftX = Math.max(0, -Math.min(...raw.map(r => r.x)));
      const shiftY = Math.max(0, -Math.min(...raw.map(r => r.y)));
      return raw.map(entry => ({
        id: entry.id,
        patch: {
          ...drawingPlacementFromRect(
            { x: entry.x + shiftX, y: entry.y + shiftY, width: entry.width, height: entry.height },
            rows,
            columns,
            scale,
          ),
          rotation: entry.rotation,
          flipH: entry.flipH,
          flipV: entry.flipV,
        },
      }));
    },
    alignFloatingObjects(drawings, charts, inkStrokes, alignment, slicers = [], timelines = []) {
      const floatingDrawings = drawings
        .filter(d => !(d.kind === 'picture' && d.inCell) && !d.hidden)
        .map(d => ({ kind: 'drawing' as const, id: d.id, groupId: d.groupId, rect: drawingLogicalRect(d.placement, rows, columns, scale) }))
        .filter((entry): entry is { readonly kind: 'drawing'; readonly id: DocumentId; readonly groupId: DocumentId | undefined; readonly rect: FigureRect } => entry.rect !== undefined);
      const floatingCharts = charts
        .map(c => ({ kind: 'chart' as const, id: c.id, groupId: c.groupId, rect: chartLogicalRect(c.placement, rows, columns, scale) }))
        .filter((entry): entry is { readonly kind: 'chart'; readonly id: DocumentId; readonly groupId: DocumentId | undefined; readonly rect: FigureRect } => entry.rect !== undefined);
      const anchorLogicalRect = (anchor: { readonly row: number; readonly column: number; readonly offsetX?: number; readonly offsetY?: number; readonly width: number; readonly height: number }): FigureRect | undefined => {
        const r = rows.trackAtOrAfter(anchor.row);
        const c = columns.trackAtOrAfter(anchor.column);
        if (!r || !c) return undefined;
        const s = scale || 1;
        return {
          x: c.start / s + (anchor.offsetX ?? 0),
          y: r.start / s + (anchor.offsetY ?? 0),
          width: anchor.width,
          height: anchor.height,
        };
      };
      const floatingSlicers = slicers
        .map(sl => ({ kind: 'slicer' as const, id: sl.id, groupId: sl.groupId, anchor: sl.anchor, rect: anchorLogicalRect(sl.anchor) }))
        .filter((entry): entry is { readonly kind: 'slicer'; readonly id: DocumentId; readonly groupId: DocumentId | undefined; readonly anchor: SlicerAnchor; readonly rect: FigureRect } => entry.rect !== undefined);
      const floatingTimelines = timelines
        .map(tl => ({ kind: 'timeline' as const, id: tl.id, groupId: tl.groupId, anchor: tl.anchor, rect: anchorLogicalRect(tl.anchor) }))
        .filter((entry): entry is { readonly kind: 'timeline'; readonly id: DocumentId; readonly groupId: DocumentId | undefined; readonly anchor: TimelineAnchor; readonly rect: FigureRect } => entry.rect !== undefined);
      const visibleInk = inkStrokes.filter(s => !s.hidden);

      interface AlignMember {
        readonly kind: 'drawing' | 'chart' | 'ink' | 'slicer' | 'timeline';
        readonly id: DocumentId;
        readonly rect: FigureRect;
        readonly stroke?: InkStroke;
        readonly anchor?: SlicerAnchor | TimelineAnchor;
      }
      interface AlignUnit {
        readonly rect: FigureRect;
        readonly members: readonly AlignMember[];
      }

      const groupedMembers = new Map<DocumentId, AlignMember[]>();
      const ungroupedUnits: AlignUnit[] = [];

      const pushMember = (groupId: DocumentId | undefined, member: AlignMember) => {
        if (groupId) {
          const list = groupedMembers.get(groupId) ?? [];
          list.push(member);
          groupedMembers.set(groupId, list);
        } else {
          ungroupedUnits.push({ rect: member.rect, members: [member] });
        }
      };

      for (const d of floatingDrawings) pushMember(d.groupId, { kind: 'drawing', id: d.id, rect: d.rect });
      for (const c of floatingCharts) pushMember(c.groupId, { kind: 'chart', id: c.id, rect: c.rect });
      for (const sl of floatingSlicers) pushMember(sl.groupId, { kind: 'slicer', id: sl.id, rect: sl.rect, anchor: sl.anchor });
      for (const tl of floatingTimelines) pushMember(tl.groupId, { kind: 'timeline', id: tl.id, rect: tl.rect, anchor: tl.anchor });
      const ungroupedInk = visibleInk.filter(s => !s.groupId);
      for (const s of visibleInk) {
        if (s.groupId) {
          pushMember(s.groupId, { kind: 'ink', id: s.id, rect: inkStrokeBounds(s), stroke: s });
        }
      }
      if (ungroupedInk.length > 0) {
        const inkBox = inkSelectionBounds(ungroupedInk)!;
        ungroupedUnits.push({
          rect: { x: inkBox.x, y: inkBox.y, width: inkBox.width, height: inkBox.height },
          members: ungroupedInk.map(s => ({ kind: 'ink', id: s.id, rect: inkStrokeBounds(s), stroke: s })),
        });
      }

      const units: AlignUnit[] = [
        ...ungroupedUnits,
        ...[...groupedMembers.values()].map(members => {
          const minX = Math.min(...members.map(m => m.rect.x));
          const minY = Math.min(...members.map(m => m.rect.y));
          const maxR = Math.max(...members.map(m => m.rect.x + m.rect.width));
          const maxB = Math.max(...members.map(m => m.rect.y + m.rect.height));
          return {
            rect: { x: minX, y: minY, width: Math.max(1, maxR - minX), height: Math.max(1, maxB - minY) },
            members,
          };
        }),
      ];

      const drawingUpdates: { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[] = [];
      const chartUpdates: { readonly id: DocumentId; readonly patch: Partial<ChartPlacement> }[] = [];
      const inkUpdates: { readonly id: DocumentId; readonly points: readonly InkPoint[] }[] = [];
      const slicerUpdates: { readonly id: DocumentId; readonly patch: Partial<SlicerAnchor> }[] = [];
      const timelineUpdates: { readonly id: DocumentId; readonly patch: Partial<TimelineAnchor> }[] = [];

      const applyDeltaToUnit = (unit: AlignUnit, dx: number, dy: number) => {
        if (Math.abs(dx) < 0.01 && Math.abs(dy) < 0.01) return;
        for (const m of unit.members) {
          if (m.kind === 'drawing') {
            drawingUpdates.push({
              id: m.id,
              patch: drawingPlacementFromRect({ ...m.rect, x: m.rect.x + dx, y: m.rect.y + dy }, rows, columns, scale),
            });
          } else if (m.kind === 'chart') {
            chartUpdates.push({
              id: m.id,
              patch: chartPlacementFromRect({ ...m.rect, x: m.rect.x + dx, y: m.rect.y + dy }, rows, columns, scale),
            });
          } else if (m.kind === 'slicer' && m.anchor) {
            slicerUpdates.push({
              id: m.id,
              patch: {
                offsetX: Math.round((m.anchor.offsetX ?? 0) + dx),
                offsetY: Math.round((m.anchor.offsetY ?? 0) + dy),
              },
            });
          } else if (m.kind === 'timeline' && m.anchor) {
            timelineUpdates.push({
              id: m.id,
              patch: {
                offsetX: Math.round((m.anchor.offsetX ?? 0) + dx),
                offsetY: Math.round((m.anchor.offsetY ?? 0) + dy),
              },
            });
          } else if (m.stroke) {
            inkUpdates.push({ id: m.id, points: translateInkPoints(m.stroke.points, dx, dy) });
          }
        }
      };

      if (alignment === 'distributeH' || alignment === 'distributeV') {
        if (units.length < 3) return { drawings: [], charts: [], ink: [], slicers: [], timelines: [] };
        const sorted = [...units].sort((a, b) =>
          alignment === 'distributeH' ? a.rect.x - b.rect.x : a.rect.y - b.rect.y,
        );
        const first = sorted[0]!;
        const last = sorted[sorted.length - 1]!;
        if (alignment === 'distributeH') {
          const totalSpan = last.rect.x + last.rect.width - first.rect.x;
          const totalWidth = sorted.reduce((sum, u) => sum + u.rect.width, 0);
          const gap = (totalSpan - totalWidth) / (sorted.length - 1);
          let cursor = first.rect.x + first.rect.width + gap;
          for (let i = 1; i < sorted.length - 1; i += 1) {
            const u = sorted[i]!;
            applyDeltaToUnit(u, cursor - u.rect.x, 0);
            cursor += u.rect.width + gap;
          }
        } else {
          const totalSpan = last.rect.y + last.rect.height - first.rect.y;
          const totalHeight = sorted.reduce((sum, u) => sum + u.rect.height, 0);
          const gap = (totalSpan - totalHeight) / (sorted.length - 1);
          let cursor = first.rect.y + first.rect.height + gap;
          for (let i = 1; i < sorted.length - 1; i += 1) {
            const u = sorted[i]!;
            applyDeltaToUnit(u, 0, cursor - u.rect.y);
            cursor += u.rect.height + gap;
          }
        }
        return { drawings: drawingUpdates, charts: chartUpdates, ink: inkUpdates, slicers: slicerUpdates, timelines: timelineUpdates };
      }

      if (units.length < 2) return { drawings: [], charts: [], ink: [], slicers: [], timelines: [] };
      const minX = Math.min(...units.map(u => u.rect.x));
      const maxRight = Math.max(...units.map(u => u.rect.x + u.rect.width));
      const minY = Math.min(...units.map(u => u.rect.y));
      const maxBottom = Math.max(...units.map(u => u.rect.y + u.rect.height));
      const centerX = (minX + maxRight) / 2;
      const middleY = (minY + maxBottom) / 2;

      for (const u of units) {
        let nextX = u.rect.x;
        let nextY = u.rect.y;
        if (alignment === 'left') nextX = minX;
        else if (alignment === 'center') nextX = centerX - u.rect.width / 2;
        else if (alignment === 'right') nextX = maxRight - u.rect.width;
        else if (alignment === 'top') nextY = minY;
        else if (alignment === 'middle') nextY = middleY - u.rect.height / 2;
        else if (alignment === 'bottom') nextY = maxBottom - u.rect.height;
        applyDeltaToUnit(u, nextX - u.rect.x, nextY - u.rect.y);
      }
      return { drawings: drawingUpdates, charts: chartUpdates, ink: inkUpdates, slicers: slicerUpdates, timelines: timelineUpdates };
    },
    rotateFloatingObjects(drawings, inkStrokes, action, asGroup) {
      const drawingItems = drawings
        .filter(d => !(d.kind === 'picture' && d.inCell) && !d.hidden)
        .map(d => ({ picture: d, rect: drawingLogicalRect(d.placement, rows, columns, scale) }))
        .filter((entry): entry is { readonly picture: DrawingObject; readonly rect: FigureRect } => entry.rect !== undefined);
      const visibleInk = inkStrokes.filter(s => !s.hidden && s.points.length > 0);
      const totalItems = drawingItems.length + visibleInk.length;
      if (totalItems === 0) return { drawings: [], ink: [] };

      if (!asGroup || drawingItems.length + (visibleInk.length > 0 ? 1 : 0) < 2) {
        const drawingUpdates = drawingItems.map(({ picture }) => {
          const curRot = picture.placement.rotation ?? 0;
          if (action === 'right90') return { id: picture.id, patch: { rotation: (((curRot + 90) % 360) + 360) % 360 } };
          if (action === 'left90') return { id: picture.id, patch: { rotation: (((curRot + 270) % 360) + 360) % 360 } };
          if (action === 'flipV') return { id: picture.id, patch: { flipV: !(picture.placement.flipV ?? false) } };
          return { id: picture.id, patch: { flipH: !(picture.placement.flipH ?? false) } };
        });
        const inkBox = inkSelectionBounds(visibleInk);
        const inkUpdates = inkBox
          ? visibleInk.map(s => {
              const cx = inkBox.x + inkBox.width / 2;
              const cy = inkBox.y + inkBox.height / 2;
              if (action === 'flipH' || action === 'flipV') {
                return { id: s.id, points: flipInkPoints(s.points, cx, cy, action === 'flipH' ? 'horizontal' : 'vertical') };
              }
              const deg = action === 'right90' ? 90 : -90;
              const rad = (deg * Math.PI) / 180;
              const cos = Math.cos(rad);
              const sin = Math.sin(rad);
              return {
                id: s.id,
                points: s.points.map(pt => ({
                  x: Math.round((cx + (pt.x - cx) * cos - (pt.y - cy) * sin) * 100) / 100,
                  y: Math.round((cy + (pt.x - cx) * sin + (pt.y - cy) * cos) * 100) / 100,
                  ...(pt.pressure !== undefined ? { pressure: pt.pressure } : {}),
                })),
              };
            })
          : [];
        return { drawings: drawingUpdates, ink: inkUpdates };
      }

      const inkBoundsBox = inkSelectionBounds(visibleInk);
      const minX = Math.min(
        ...drawingItems.map(i => i.rect.x),
        ...(inkBoundsBox ? [inkBoundsBox.x] : []),
      );
      const maxRight = Math.max(
        ...drawingItems.map(i => i.rect.x + i.rect.width),
        ...(inkBoundsBox ? [inkBoundsBox.x + inkBoundsBox.width] : []),
      );
      const minY = Math.min(
        ...drawingItems.map(i => i.rect.y),
        ...(inkBoundsBox ? [inkBoundsBox.y] : []),
      );
      const maxBottom = Math.max(
        ...drawingItems.map(i => i.rect.y + i.rect.height),
        ...(inkBoundsBox ? [inkBoundsBox.y + inkBoundsBox.height] : []),
      );
      const cx = (minX + maxRight) / 2;
      const cy = (minY + maxBottom) / 2;

      const rawDrawings = drawingItems.map(({ picture, rect }) => {
        const mx = rect.x + rect.width / 2;
        const my = rect.y + rect.height / 2;
        const curRot = picture.placement.rotation ?? 0;
        let nextMx = mx;
        let nextMy = my;
        let nextRot = curRot;
        let nextFlipH = picture.placement.flipH ?? false;
        let nextFlipV = picture.placement.flipV ?? false;
        if (action === 'right90') {
          nextMx = cx - (my - cy);
          nextMy = cy + (mx - cx);
          nextRot = (((curRot + 90) % 360) + 360) % 360;
        } else if (action === 'left90') {
          nextMx = cx + (my - cy);
          nextMy = cy - (mx - cx);
          nextRot = (((curRot + 270) % 360) + 360) % 360;
        } else if (action === 'flipH') {
          nextMx = 2 * cx - mx;
          nextFlipH = !nextFlipH;
          nextRot = ((360 - curRot) % 360 + 360) % 360;
        } else {
          nextMy = 2 * cy - my;
          nextFlipV = !nextFlipV;
          nextRot = ((360 - curRot) % 360 + 360) % 360;
        }
        return {
          id: picture.id,
          x: nextMx - rect.width / 2,
          y: nextMy - rect.height / 2,
          width: rect.width,
          height: rect.height,
          rotation: nextRot,
          flipH: nextFlipH,
          flipV: nextFlipV,
        };
      });

      const deg = action === 'right90' ? 90 : action === 'left90' ? -90 : 0;
      const rad = (deg * Math.PI) / 180;
      const cos = Math.cos(rad);
      const sin = Math.sin(rad);
      const rawInk = visibleInk.map(s => ({
        id: s.id,
        points: s.points.map(pt => {
          if (action === 'flipH') return { x: 2 * cx - pt.x, y: pt.y, pressure: pt.pressure };
          if (action === 'flipV') return { x: pt.x, y: 2 * cy - pt.y, pressure: pt.pressure };
          const dx = pt.x - cx;
          const dy = pt.y - cy;
          return { x: cx + dx * cos - dy * sin, y: cy + dx * sin + dy * cos, pressure: pt.pressure };
        }),
      }));

      const allX = [
        ...rawDrawings.map(r => r.x),
        ...rawInk.flatMap(s => s.points.map(p => p.x)),
      ];
      const allY = [
        ...rawDrawings.map(r => r.y),
        ...rawInk.flatMap(s => s.points.map(p => p.y)),
      ];
      const shiftX = allX.length > 0 ? Math.max(0, -Math.min(...allX)) : 0;
      const shiftY = allY.length > 0 ? Math.max(0, -Math.min(...allY)) : 0;

      return {
        drawings: rawDrawings.map(entry => ({
          id: entry.id,
          patch: {
            ...drawingPlacementFromRect(
              { x: entry.x + shiftX, y: entry.y + shiftY, width: entry.width, height: entry.height },
              rows,
              columns,
              scale,
            ),
            rotation: entry.rotation,
            flipH: entry.flipH,
            flipV: entry.flipV,
          },
        })),
        ink: rawInk.map(entry => ({
          id: entry.id,
          points: entry.points.map(pt => ({
            x: Math.round((pt.x + shiftX) * 100) / 100,
            y: Math.round((pt.y + shiftY) * 100) / 100,
            ...(pt.pressure !== undefined ? { pressure: pt.pressure } : {}),
          })),
        })),
      };
    },
    zoomToSelection() {
      const minRow = Math.min(...areas.map(area => area.top));
      const maxRow = Math.max(...areas.map(area => area.bottom));
      const minColumn = Math.min(...areas.map(area => area.left));
      const maxColumn = Math.max(...areas.map(area => area.right));
      const widthAt100 = (columns.span(minColumn, maxColumn) + left) / scale;
      const heightAt100 = (rows.span(minRow, maxRow) + top) / scale;
      const next = clamp(Math.floor(100 * Math.min(view.width / widthAt100, view.height / heightAt100)), 10, 400);
      if (next === zoom) alignTo({ row: minRow, column: minColumn });
      else fitStart.current = { row: minRow, column: minColumn };
      return next;
    },
    scrollHorizontalTo(scrollLeft: number) {
      const node = scroll.current;
      if (!node) return;
      const maxNow = Math.max(0, node.scrollWidth - node.clientWidth);
      const clamped = Math.max(0, Math.min(maxNow, scrollLeft));
      node.scrollLeft = clamped;
      handleScroll();
      emitHorizontalScrollMetrics(node);
    },
    setHorizontalScrollDragging(dragging: boolean) {
      pointerHeld.current = dragging;
      if (!dragging) scheduleShrink();
    },
    scrollHorizontalBy(deltaPx: number) {
      const node = scroll.current;
      if (!node || deltaPx === 0) return;
      if (deltaPx > 0 && extentRef.current.width < columns.total) {
        const origin = scrollOrigin(node);
        if (origin.x + origin.portX + deltaPx >= extentRef.current.width - 2) {
          ensureContentExtent(node, origin.x + origin.portX + Math.max(deltaPx * 2, 8 * defaultColumnSize * scale), extentRef.current.height);
        }
      }
      node.scrollLeft = Math.max(0, node.scrollLeft + deltaPx);
      handleScroll();
      emitHorizontalScrollMetrics(node);
    },
  }));

  useLayoutEffect(() => {
    const node = scroll.current!;
    const observer = new ResizeObserver(measure);
    observer.observe(node);
    const media = matchMedia('(forced-colors: active)');
    const invalidateColors = () => setPalette(version => version + 1);
    const resized = () => { measure(); invalidateColors(); };
    const releasePointer = () => {
      arrowHoldRef.current = null;
      if (!pointerHeld.current) return;
      pointerHeld.current = false;
      scheduleShrink();
    };
    const onWheel = (event: globalThis.WheelEvent) => wheelHandlerRef.current(event);
    node.addEventListener('wheel', onWheel, { passive: true });
    window.addEventListener('resize', resized);
    window.addEventListener('pointerup', releasePointer);
    window.addEventListener('pointercancel', releasePointer);
    window.addEventListener('mouseup', releasePointer);
    window.addEventListener('blur', releasePointer);
    media.addEventListener('change', invalidateColors);
    measure();
    return () => {
      observer.disconnect();
      node.removeEventListener('wheel', onWheel);
      window.removeEventListener('resize', resized);
      window.removeEventListener('pointerup', releasePointer);
      window.removeEventListener('pointercancel', releasePointer);
      window.removeEventListener('mouseup', releasePointer);
      window.removeEventListener('blur', releasePointer);
      media.removeEventListener('change', invalidateColors);
      cancelAnimationFrame(frame.current);
      cancelAnimationFrame(scrollRaf.current);
      window.clearTimeout(scrollViewTimer.current);
      window.clearTimeout(shrinkTimer.current);
    };
  }, []);

  useLayoutEffect(() => {
    if (fitStart.current) {
      alignTo(fitStart.current);
      fitStart.current = null;
    } else reveal(selection.anchor);
  }, [rows, columns, headings]); // Remap the active coordinate when the worksheet geometry changes.

  const editAt = props.editor?.at;
  useLayoutEffect(() => { if (editAt) reveal(editAt); }, [editAt]);

  const conditionalFormats = useMemo(() => {
    const preview = props.previewConditionalFormatRule;
    if (!sheet.conditionalFormats?.length && !preview) return undefined;
    const baseDoc: WorkbookDocument = props.document ?? {
      id: sheet.id,
      formatVersion: 1,
      dateSystem: '1900',
      sheets: [sheet],
      names: [],
    };
    if (!preview) {
      return evaluateSheetConditionalFormats(baseDoc, sheet.id);
    }
    const mergedRules = [preview, ...(sheet.conditionalFormats ?? [])].map((rule, idx) => ({
      ...rule,
      priority: idx + 1,
    }));
    const evalDoc: WorkbookDocument = {
      ...baseDoc,
      sheets: baseDoc.sheets.map(s => (s.id === sheet.id ? { ...s, conditionalFormats: mergedRules } : s)),
    };
    return evaluateSheetConditionalFormats(evalDoc, sheet.id);
  }, [props.document, sheet, props.previewConditionalFormatRule]);

  const sparklines = useMemo(() => {
    if (!sheet.sparklineGroups?.length) return undefined;
    const baseDoc: WorkbookDocument = props.document ?? {
      id: sheet.id,
      formatVersion: 1,
      dateSystem: '1900',
      sheets: [sheet],
      names: [],
    };
    return evaluateSheetSparklines(baseDoc, sheet);
  }, [props.document, sheet]);

  const invalidValidationCells = useMemo(() => {
    if (!props.showValidationCircles || !sheet.dataValidations?.length) return undefined;
    const baseDoc: WorkbookDocument = props.document ?? {
      id: sheet.id,
      formatVersion: 1,
      dateSystem: '1900',
      sheets: [sheet],
      names: [],
    };
    return evaluateSheetInvalidValidationCells(baseDoc, sheet.id);
  }, [props.showValidationCircles, props.document, sheet]);

  const errorIndicatorCells = useMemo(() => {
    if (props.backgroundErrorChecking === false) return undefined;
    const set = new Set<number>();
    for (const cell of sheet.cells) {
      const key = `${sheet.id}:${cell.row}:${cell.column}`;
      if (cell.content.kind === 'formula' && cell.cache?.kind === 'error') {
        if (props.ignoredErrors?.get(key) === cell.content.source) continue;
        set.add(cellKey(cell));
      } else if (cell.content.kind === 'text' && cell.spillKind !== 'pivot' && parseNumberStoredAsText(cell.content.value, props.numberSeparators) !== undefined) {
        if (props.ignoredErrors?.get(key) === 'text:' + cell.content.value) continue;
        set.add(cellKey(cell));
      }
    }
    return set.size ? set : undefined;
  }, [props.backgroundErrorChecking, props.ignoredErrors, props.numberSeparators, sheet.id, sheet.cells]);

  const pageBreakDragRef = useRef<{
    pointerId: number;
    handle: PageBreakHandle;
    initialIndex: number;
    targetIndex: number;
  } | null>(null);
  const [pageBreakDragPreview, setPageBreakDragPreview] = useState<PageBreakDragPreview | undefined>(undefined);

  const pageBreakPreviewState = useMemo<PageBreakPreviewState | undefined>(() => {
    if (props.workbookView !== 'pageBreakPreview' && props.workbookView !== 'pageLayout') return undefined;
    const pagination = computeSheetPagination(sheet, { workbook: props.document });
    const oddHeader = sheet.pageSetup?.headerFooter?.oddHeader;
    const oddFooter = sheet.pageSetup?.headerFooter?.oddFooter;
    const headerText = [oddHeader?.left, oddHeader?.center, oddHeader?.right].filter(Boolean).join('  ');
    const footerText = [oddFooter?.left, oddFooter?.center, oddFooter?.right].filter(Boolean).join('  ');
    return {
      mode: props.workbookView,
      pagination,
      manualRowBreaks: new Set(sheet.pageSetup?.rowBreaks ?? []),
      manualColBreaks: new Set(sheet.pageSetup?.colBreaks ?? []),
      dragPreview: props.workbookView === 'pageBreakPreview' ? pageBreakDragPreview : undefined,
      ...(headerText ? { headerText } : {}),
      ...(footerText ? { footerText } : {}),
    };
  }, [props.workbookView, props.document, sheet, pageBreakDragPreview]);

  function getPageBreakLayoutParams(node: HTMLDivElement): PageBreakLayoutParams | undefined {
    if (!pageBreakPreviewState) return undefined;
    const origin = scrollOrigin(node);
    return {
      preview: pageBreakPreviewState,
      rowAxis: rows,
      columnAxis: columns,
      scrollX: origin.x,
      scrollY: origin.y,
      left,
      top,
      width: node.clientWidth,
      height: node.clientHeight,
      scale,
      forced: false,
      fontFamily: '',
    };
  }

  function snapPageBreakLine(axis: 'row' | 'col', screenCoord: number, node: HTMLDivElement): number {
    const origin = scrollOrigin(node);
    if (axis === 'row') {
      const contentY = Math.max(0, origin.y + (screenCoord - top));
      const track = rows.at(contentY);
      if (!track) return (rows.last?.index ?? 1) + 1;
      const mid = track.start + track.size / 2;
      return contentY >= mid ? track.index + 1 : track.index;
    }
    const contentX = Math.max(0, origin.x + (screenCoord - left));
    const track = columns.at(contentX);
    if (!track) return (columns.last?.index ?? 1) + 1;
    const mid = track.start + track.size / 2;
    return contentX >= mid ? track.index + 1 : track.index;
  }

  const filterButtonCells = useMemo(() => {
    const overlays = props.pivotOverlays;
    if (!overlays?.length) return undefined;
    const set = new Set<number>();
    for (const overlay of overlays) {
      for (const flt of overlay.filters) {
        if (flt.kind === 'reportFilter') {
          set.add(cellKey({ row: flt.row, column: flt.column }));
        }
      }
    }
    return set.size ? set : undefined;
  }, [props.pivotOverlays]);

  const paintSceneArgs = useMemo<PaintSceneArgs>(() => ({
    sheet, rowAxis: rows, columnAxis: columns, scale, headings, gridlines, gridlineColor,
    showFormulas, numberSeparatorsKey: props.numberSeparatorsKey, staleCells, calculatingCells, separator, referenceArea: props.referenceArea, copyArea: props.copyArea, marqueeAreas: props.marqueeAreas,
    formulaHighlights: props.formulaHighlights, tables: props.tables, conditionalFormats, sparklines, invalidValidationCells,
    errorIndicatorCells, filterButtonCells, errorIndicatorColor: props.errorIndicatorColor,
    auditArrows: props.auditArrows,
    pageBreakPreview: pageBreakPreviewState,
    borderPreview: props.borderTool && borderPreview && ('area' in borderPreview ? {
      area: { top: borderPreview.area.row, left: borderPreview.area.column,
        bottom: borderPreview.area.row + borderPreview.area.rows - 1, right: borderPreview.area.column + borderPreview.area.columns - 1 },
    } : { segments: borderPreview.segments, pen: props.borderPen ?? { style: 'dashed' } }),
    frozenRows: rows.frozen, frozenColumns: columns.frozen, frozenHeight: rows.frozenSize, frozenWidth: columns.frozenSize,
    resizePreview, fillPreview: fillDragState?.target, rowHeaderWidth: rowHeader, themeVersion: palette, workbookTheme: props.workbookTheme, customTableStyles: props.customTableStyles, defaultFont: props.defaultFont,
  }), [sheet, rows, columns, scale, headings, gridlines, gridlineColor, showFormulas, props.numberSeparatorsKey, staleCells, calculatingCells,
    separator, props.referenceArea, props.copyArea, props.marqueeAreas, props.formulaHighlights, props.tables, props.workbookTheme, props.customTableStyles, props.defaultFont, conditionalFormats, sparklines, invalidValidationCells,
    errorIndicatorCells, filterButtonCells, props.errorIndicatorColor, props.auditArrows, pageBreakPreviewState, props.borderTool, props.borderPen, borderPreview, resizePreview, fillDragState?.target, rowHeader, palette]);
  paintSceneRef.current = paintSceneArgs;
  hasScrollTrackedOverlaysRef.current = Boolean(
    props.editor ||
    props.figures?.length || figureDraft ||
    props.charts?.length ||
    props.drawings?.length ||
    props.inkStrokes?.length ||
    sheet.comments?.length || props.editingComment ||
    sheet.dataValidations?.length ||
    sheet.filter ||
    props.tables?.length ||
    props.pivotOverlays?.some(o => o.toggles.length > 0 || o.filters.length > 0) ||
    props.slicers?.length ||
    props.timelines?.length ||
    sheet.rows.some(r => (r.outlineLevel ?? 0) > 0) ||
    sheet.columns.some(c => (c.outlineLevel ?? 0) > 0) ||
    props.auditArrows?.length ||
    pageBreakPreviewState ||
    errorIndicatorCells?.size
  );
  latestSelectionRef.current = { selection, areas };
  latestViewportRef.current = { view, rows: rowTracks, columns: columnTracks };

  useLayoutEffect(() => {
    const node = scroll.current;
    const liveView = node
      ? (() => {
        const origin = scrollOrigin(node);
        return { x: origin.x, y: origin.y, width: node.clientWidth, height: node.clientHeight };
      })()
      : view;
    const last = lastPaintedRef.current;
    const sameSel = !!last && (last.selection === selection || (
      last.selection.kind === selection.kind &&
      last.selection.anchor.row === selection.anchor.row && last.selection.anchor.column === selection.anchor.column &&
      last.selection.end.row === selection.end.row && last.selection.end.column === selection.end.column &&
      last.selection.additional.length === 0 && selection.additional.length === 0
    ));
    if (last && last.scene === paintSceneArgs && sameSel && last.view.x === liveView.x && last.view.y === liveView.y &&
        last.view.width === liveView.width && last.view.height === liveView.height) {
      return;
    }
    const viewDiffers = liveView.x !== view.x || liveView.y !== view.y ||
      liveView.width !== view.width || liveView.height !== view.height;
    const paintRows = viewDiffers ? rows.projected(liveView.y, liveView.height - top) : rowTracks;
    const paintCols = viewDiffers ? columns.projected(liveView.x, liveView.width - left) : columnTracks;
    drawWorksheet(canvas.current!, {
      ...paintSceneArgs,
      selection,
      areas,
      view: liveView,
      rows: paintRows,
      columns: paintCols,
      copyDashOffset: copyDashOffsetRef.current,
    });
    latestViewportRef.current = { view: liveView, rows: paintRows, columns: paintCols };
    lastPaintedRef.current = { scene: paintSceneArgs, selection, view: liveView };
  }, [paintSceneArgs, selection, areas, view, rowTracks, columnTracks]);

  const hasMarquee = Boolean(props.copyArea) || Boolean(props.marqueeAreas && props.marqueeAreas.length > 0);
  useEffect(() => {
    if (!hasMarquee) {
      copyDashOffsetRef.current = 0;
      return;
    }
    if (typeof window !== 'undefined' && window.matchMedia?.('(prefers-reduced-motion: reduce)').matches) {
      return;
    }
    let rafId = 0;
    let lastTick = 0;
    const tick = (now: number) => {
      if (now - lastTick >= 70) {
        lastTick = now;
        copyDashOffsetRef.current = (copyDashOffsetRef.current + 1) % 8;
        const targetCanvas = canvas.current;
        const scene = paintSceneRef.current;
        const viewport = latestViewportRef.current;
        if (targetCanvas && scene && viewport) {
          drawWorksheet(targetCanvas, {
            ...scene,
            ...latestSelectionRef.current,
            ...viewport,
            copyDashOffset: copyDashOffsetRef.current,
          });
        }
      }
      rafId = requestAnimationFrame(tick);
    };
    rafId = requestAnimationFrame(tick);
    return () => cancelAnimationFrame(rafId);
  }, [hasMarquee]);

  function alignTo(point: Coordinate) {
    const node = scroll.current!;
    const nextRow = rows.trackAtOrAfter(point.row);
    const nextColumn = columns.trackAtOrAfter(point.column);
    if (nextRow) placeVertical(node, Math.max(0, nextRow.start - rows.frozenSize));
    if (nextColumn) placeHorizontal(node, Math.max(0, nextColumn.start - columns.frozenSize));
    measure();
  }

  function pointAt(x: number, y: number, kind: AreaKind, bounded = false): Coordinate | undefined {
    const node = scroll.current!;
    const locate = (axis: GridAxis, position: number, header: number, offset: number, size: number) => {
      const relative = (bounded ? clamp(position, header, size - 0.01) : position) - header;
      return (axis.atScreen(relative, offset) ?? (bounded && relative >= 0 ? axis.last : undefined))?.index;
    };
    const origin = scrollOrigin(node);
    const row = kind === 'columns' || kind === 'sheet' ? rows.first?.index :
      locate(rows, y, top, origin.y, node.clientHeight);
    const column = kind === 'rows' || kind === 'sheet' ? columns.first?.index :
      locate(columns, x, left, origin.x, node.clientWidth);
    return row !== undefined && column !== undefined ? { row, column } : undefined;
  }

  function headerAt(x: number, y: number, edge: boolean) {
    const node = scroll.current!;
    if (x < 0 || y < 0 || x >= node.clientWidth || y >= node.clientHeight) return;
    const axis: Axis | undefined = x < left && y >= top ? 'row' : y < top && x >= left ? 'column' : undefined;
    if (!axis) return;
    const coord = axis === 'row' ? y - top : x - left;
    const origin = scrollOrigin(node);
    const offset = axis === 'row' ? origin.y : origin.x;
    const tracks = axis === 'row' ? rows : columns;
    const track = tracks.atScreen(edge ? Math.max(0, coord - 4) : coord, offset);
    if (track && (!edge || Math.abs(tracks.screen(track, offset) + track.size - coord) <= 4)) return { axis, track };
  }

  function moveDrag() {
    const active = drag.current;
    if (!active) return;
    const node = scroll.current!;
    const { left: originX, top: originY } = node.getBoundingClientRect();
    const x = active.x - originX;
    const y = active.y - originY;
    const xOverflow = active.kind === 'rows' ? 0 : x - clamp(x, left, node.clientWidth);
    const yOverflow = active.kind === 'columns' ? 0 : y - clamp(y, top, node.clientHeight);
    const origin = scrollOrigin(node);
    placeHorizontal(node, origin.x + clamp(xOverflow, -35, 35));
    placeVertical(node, origin.y + clamp(yOverflow, -30, 30));
    const point = pointAt(x, y, active.kind, true);
    if (point && (point.row !== active.selection.end.row || point.column !== active.selection.end.column)) {
      active.selection = select(active.selection, point, active.kind, true);
      if (active.reference) active.reference.update(primaryArea(mergeSelection(sheet, active.selection)), active.selection.anchor);
      else onSelection(active.selection);
    }
    if ((xOverflow !== 0 || yOverflow !== 0) && drag.current) frame.current = requestAnimationFrame(moveDrag);
  }

  useLayoutEffect(() => {
    const active = borderDrag.current;
    if (active && active.mode !== props.borderTool) {
      borderDrag.current = null;
      setBorderPreview(undefined);
    }
  }, [props.borderTool]);

  useLayoutEffect(() => {
    const node = scroll.current;
    if (!node || resize.current || borderDrag.current || drawGestureRef.current) return;
    if (props.pendingDrawTool && !props.borderTool) {
      node.style.cursor = 'crosshair';
    } else if (props.selectObjectsMode && !props.borderTool) {
      node.style.cursor = 'crosshair';
    } else if (props.paintActive && !props.borderTool) {
      node.style.cursor = `url("${formatPainterCursor}") 6 6, crosshair`;
    } else if (!props.borderTool) {
      node.style.cursor = '';
    }
  }, [props.pendingDrawTool, props.paintActive, props.borderTool]);

  function computeDrawToolGeometry(
    tool: ShapeGalleryItem,
    startLogical: { readonly x: number; readonly y: number },
    currentLogical: { readonly x: number; readonly y: number },
    shiftKey: boolean,
  ): {
    readonly rect: FigureRect;
    readonly connectorPoints?: { readonly startPoint: ConnectorPoint; readonly endPoint: ConnectorPoint };
  } {
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    let dx = currentLogical.x - startLogical.x;
    let dy = currentLogical.y - startLogical.y;
    if (tool.kind === 'connector') {
      if (shiftKey) {
        const snapped = snapConnectorAngle(dx, dy);
        dx = snapped.dx;
        dy = snapped.dy;
      }
      const x1 = clamp(startLogical.x, 0, maxW);
      const y1 = clamp(startLogical.y, 0, maxH);
      const x2 = clamp(startLogical.x + dx, 0, maxW);
      const y2 = clamp(startLogical.y + dy, 0, maxH);
      const normalized = normalizeConnectorEndpoints(x1, y1, x2, y2);
      return {
        rect: normalized.rect,
        connectorPoints: { startPoint: normalized.startPoint, endPoint: normalized.endPoint },
      };
    }
    if (shiftKey) {
      const size = Math.max(Math.abs(dx), Math.abs(dy));
      dx = (dx < 0 ? -1 : 1) * size;
      dy = (dy < 0 ? -1 : 1) * size;
    }
    const x1 = clamp(startLogical.x, 0, maxW);
    const y1 = clamp(startLogical.y, 0, maxH);
    const x2 = clamp(startLogical.x + dx, 0, maxW);
    const y2 = clamp(startLogical.y + dy, 0, maxH);
    const rawW = Math.abs(x2 - x1);
    const rawH = Math.abs(y2 - y1);
    return {
      rect: {
        x: Math.min(x1, x2),
        y: Math.min(y1, y2),
        width: Math.max(24, rawW),
        height: Math.max(24, rawH),
      },
    };
  }

  function borderHit(x: number, y: number, erase: boolean) {
    const node = scroll.current!;
    const origin = scrollOrigin(node);
    return hitBorder(sheet, { rows, columns, scrollX: origin.x, scrollY: origin.y }, x - left, y - top, erase);
  }

  function addErase(active: BorderDrag, hit: BorderHit | undefined) {
    const edge = hit?.segment;
    if (edge && active.erased.size < 26_000) active.erased.set([edge.edge, edge.row, edge.column].join(','), edge);
  }

  function updateBorder(active: BorderDrag, event: PointerEvent<HTMLDivElement>) {
    const node = event.currentTarget;
    const box = node.getBoundingClientRect();
    const rawX = event.clientX - box.left, rawY = event.clientY - box.top;
    const x = clamp(rawX, left, node.clientWidth - .01), y = clamp(rawY, top, node.clientHeight - .01);
    const origin = scrollOrigin(node);
    placeHorizontal(node, origin.x + clamp(rawX - x, -35, 35));
    placeVertical(node, origin.y + clamp(rawY - y, -30, 30));
    if (active.mode === 'erase') {
      const dx = x - active.x, dy = y - active.y;
      const steps = Math.max(1, Math.ceil(Math.hypot(dx, dy) / 4));
      for (let step = 1; step <= steps; step++) addErase(active,
        borderHit(active.x + dx * step / steps, active.y + dy * step / steps, true));
    } else {
      const hit = borderHit(x, y, false);
      if (hit) {
        active.preview = drawGesture(active.mode, active.start, hit);
        setBorderPreview(active.preview);
      }
    }
    active.x = x;
    active.y = y;
  }

  function pointerDown(event: PointerEvent<HTMLDivElement>) {
    if (event.button !== 0 || !event.isPrimary) return;
    setSelectedFigureId(undefined);
    props.onSelectChart?.(undefined, false);
    props.onSelectDrawing?.(undefined, false);
    props.onSelectInk?.([], false);
    const node = event.currentTarget;
    const bounds = node.getBoundingClientRect();
    const x = event.clientX - bounds.left;
    const y = event.clientY - bounds.top;
    if (x >= node.clientWidth || y >= node.clientHeight) return;
    if (
      props.workbookView === 'pageBreakPreview' &&
      !props.pendingDrawTool &&
      !props.selectObjectsMode &&
      !props.borderTool &&
      !props.paintActive &&
      !props.rangePicking &&
      !props.editor &&
      x >= left &&
      y >= top
    ) {
      const pbParams = getPageBreakLayoutParams(node);
      if (pbParams) {
        const handle = hitTestPageBreakHandle(x, y, pbParams);
        if (handle) {
          const area = pbParams.preview.pagination.printableArea;
          const initialIndex = handle.kind === 'rowBreak' || handle.kind === 'colBreak'
            ? handle.index
            : handle.edge === 'top' ? area.row
            : handle.edge === 'bottom' ? area.row + area.rows
            : handle.edge === 'left' ? area.column
            : area.column + area.columns;
          pageBreakDragRef.current = {
            pointerId: event.pointerId,
            handle,
            initialIndex,
            targetIndex: initialIndex,
          };
          setPageBreakDragPreview({ handle, targetIndex: initialIndex });
          event.preventDefault();
          node.setPointerCapture(event.pointerId);
          focus();
          return;
        }
      }
    }
    if (props.pendingDrawTool) {
      if (x >= left && y >= top) {
        const origin = scrollOrigin(node);
        const startLogical = {
          x: logicalPoint(x, left, columns, origin.x, scale),
          y: logicalPoint(y, top, rows, origin.y, scale),
        };
        drawGestureRef.current = {
          pointerId: event.pointerId,
          tool: props.pendingDrawTool,
          startLogical,
          startClient: { x: event.clientX, y: event.clientY },
        };
        setDrawPreview({
          tool: props.pendingDrawTool,
          screenRect: { x, y, width: 1, height: 1 },
          ...(props.pendingDrawTool.kind === 'connector' && {
            startPoint: { x: 0, y: 0 },
            endPoint: { x: 1, y: 1 },
          }),
        });
        event.preventDefault();
        node.setPointerCapture(event.pointerId);
        focus();
        return;
      }
      props.onCancelDrawTool?.();
    }
    if (props.selectObjectsMode && !props.borderTool) {
      if (x >= left && y >= top && event.button === 0) {
        marqueeRef.current = { pointerId: event.pointerId, startX: x, startY: y };
        setMarqueePreview({ x, y, width: 1, height: 1 });
        event.preventDefault();
        node.setPointerCapture(event.pointerId);
        focus();
        return;
      }
      props.onCancelSelectObjects?.();
    }
    if (props.borderTool) {
      if (x >= left && y >= top) {
        const start = borderHit(x, y, props.borderTool === 'erase');
        const apply = start && props.onBeginBorder();
        if (!start || !apply) return;
        const active: BorderDrag = { id: event.pointerId, mode: props.borderTool, start, apply, x, y, erased: new Map() };
        if (active.mode === 'erase') addErase(active, start);
        else {
          active.preview = drawGesture(active.mode, start, start);
          setBorderPreview(active.preview);
        }
        borderDrag.current = active;
        event.preventDefault();
        node.setPointerCapture(event.pointerId);
        focus();
        return;
      }
      props.onExitBorder();
    }
    const header = props.rangePickMode ? undefined : headerAt(x, y, true);
    if (header && event.pointerType !== 'touch') {
      const apply = props.onHeaderResize(header.axis, header.track.index);
      if (!apply) return;
      const origin = header.axis === 'row' ? event.clientY : event.clientX;
      const boundOrigin = header.axis === 'row' ? bounds.top : bounds.left;
      resize.current = { id: event.pointerId, axis: header.axis, origin, boundOrigin, size: header.track.size / scale, apply };
      setGuide({ axis: header.axis, offset: origin - boundOrigin });
      event.preventDefault();
      node.setPointerCapture(event.pointerId);
      return;
    }
    const kind: AreaKind = props.rangePickMode ?? (y < top ? x < left ? 'sheet' : 'columns' : x < left ? 'rows' : 'cells');
    const point = pointAt(x, y, kind);
    if (!point) return;
    const reference = kind === 'cells' && event.pointerType !== 'touch'
      ? props.onReferencePick({ shift: event.shiftKey, ctrl: event.ctrlKey || event.metaKey })
      : undefined;
    if (reference) {
      const anchor = reference.anchor ?? point;
      const selection: GridSelection = { anchor, end: point, kind: 'cells', additional: [] };
      event.preventDefault();
      node.setPointerCapture(event.pointerId);
      drag.current = { id: event.pointerId, kind, selection, x: event.clientX, y: event.clientY, reference };
      reference.update(primaryArea(mergeSelection(sheet, selection)), anchor);
      return;
    }
    const additive = event.ctrlKey || event.metaKey;
    const hitSelected = additive && areas.some(area => includes(area, point));
    const next = select(selection, point, kind, event.shiftKey, additive);
    if (!onSelection(next)) return;
    focus();
    if (kind === 'cells' && !event.shiftKey && !additive && !props.borderTool && !props.paintActive && hyperlinkMap) {
      const anchorPt = mergeAt(sheet, point.row, point.column) ?? point;
      if (hyperlinkMap.has(cellKey(anchorPt))) {
        pendingHyperlinkClick.current = {
          pointerId: event.pointerId,
          coord: { row: anchorPt.row, column: anchorPt.column },
          downX: event.clientX,
          downY: event.clientY,
          downAt: performance.now(),
        };
      } else {
        pendingHyperlinkClick.current = null;
      }
    } else {
      pendingHyperlinkClick.current = null;
    }
    const paint = props.paintActive && !next.additional.length && !additive;
    if (paint && kind === 'sheet') {
      event.preventDefault();
      props.onPaint(primaryArea(next));
      return;
    }
    if (event.pointerType === 'touch' && !paint || kind === 'sheet' || hitSelected) return;
    event.preventDefault();
    node.setPointerCapture(event.pointerId);
    drag.current = { id: event.pointerId, kind, selection: next, x: event.clientX, y: event.clientY, paint };
  }

  function pointerMove(event: PointerEvent<HTMLDivElement>) {
    const sizing = resize.current;
    if (sizing?.id === event.pointerId) {
      const offset = (sizing.axis === 'row' ? event.clientY : event.clientX) - sizing.boundOrigin;
      if (guideRef.current) {
        guideRef.current.style.transform = sizing.axis === 'row'
          ? `translate3d(0, ${offset}px, 0)`
          : `translate3d(${offset}px, 0, 0)`;
      }
      return;
    }
    const node = event.currentTarget;
    const bounds = node.getBoundingClientRect();
    const activePb = pageBreakDragRef.current;
    if (activePb && activePb.pointerId === event.pointerId) {
      const isHorizontal =
        activePb.handle.kind === 'rowBreak' ||
        (activePb.handle.kind === 'printEdge' && (activePb.handle.edge === 'top' || activePb.handle.edge === 'bottom'));
      node.style.cursor = isHorizontal ? 'ns-resize' : 'ew-resize';
      const coord = isHorizontal ? event.clientY - bounds.top : event.clientX - bounds.left;
      const targetIndex = snapPageBreakLine(isHorizontal ? 'row' : 'col', coord, node);
      if (targetIndex !== activePb.targetIndex) {
        activePb.targetIndex = targetIndex;
        setPageBreakDragPreview({ handle: activePb.handle, targetIndex });
      }
      return;
    }
    const activeDraw = drawGestureRef.current;
    if (activeDraw && activeDraw.pointerId === event.pointerId) {
      node.style.cursor = 'crosshair';
      const origin = scrollOrigin(node);
      const currentLogical = {
        x: logicalPoint(event.clientX - bounds.left, left, columns, origin.x, scale),
        y: logicalPoint(event.clientY - bounds.top, top, rows, origin.y, scale),
      };
      const geom = computeDrawToolGeometry(activeDraw.tool, activeDraw.startLogical, currentLogical, event.shiftKey);
      const minSize = activeDraw.tool.kind === 'connector' ? 16 : 24;
      const placement = drawingPlacementFromRect(geom.rect, rows, columns, scale, minSize);
      const screenRect = drawingScreenRect(
        { sheetId: sheet.id, ...placement },
        rows,
        columns,
        scale,
        origin.x,
        origin.y,
        left,
        top,
      );
      if (screenRect) {
        setDrawPreview({
          tool: activeDraw.tool,
          screenRect,
          ...(geom.connectorPoints && {
            startPoint: geom.connectorPoints.startPoint,
            endPoint: geom.connectorPoints.endPoint,
          }),
        });
      }
      return;
    }
    const activeMarquee = marqueeRef.current;
    if (activeMarquee && activeMarquee.pointerId === event.pointerId) {
      node.style.cursor = 'crosshair';
      const curX = event.clientX - bounds.left;
      const curY = event.clientY - bounds.top;
      setMarqueePreview({
        x: Math.min(activeMarquee.startX, curX),
        y: Math.min(activeMarquee.startY, curY),
        width: Math.max(1, Math.abs(curX - activeMarquee.startX)),
        height: Math.max(1, Math.abs(curY - activeMarquee.startY)),
      });
      return;
    }
    const header = headerAt(event.clientX - bounds.left, event.clientY - bounds.top, true);
    const axis = header?.axis;
    const heading = header ?? headerAt(event.clientX - bounds.left, event.clientY - bounds.top, false);
    const baseCursor =
      props.rangePickMode === 'rows' ? `url("${selectRowCursor}") 14 8, default` :
      props.rangePickMode === 'columns' ? `url("${selectColumnCursor}") 8 14, default` :
      axis === 'row' ? 'row-resize' : axis === 'column' ? 'col-resize' :
      heading?.axis === 'row' ? `url("${selectRowCursor}") 14 8, default` :
      heading?.axis === 'column' ? `url("${selectColumnCursor}") 8 14, default` : props.borderTool === 'erase' ? `url("${eraseBorderCursor}") 7 17, cell` :
      props.borderTool ? `url("${drawBorderCursor}") 2 18, crosshair` :
      props.pendingDrawTool || props.selectObjectsMode ? 'crosshair' :
      props.paintActive ? `url("${formatPainterCursor}") 6 6, crosshair` : '';
    const stroke = borderDrag.current;
    if (stroke?.id === event.pointerId) {
      node.style.cursor = baseCursor;
      if (stroke.mode === props.borderTool) updateBorder(stroke, event);
      return;
    }
    const active = drag.current;
    if (active && active.id === event.pointerId) {
      node.style.cursor = baseCursor;
      if (hoveredCommentCoord) setHoveredCommentCoord(undefined);
      if (hoveredHyperlinkCoord) setHoveredHyperlinkCoord(undefined);
      active.x = event.clientX;
      active.y = event.clientY;
      cancelAnimationFrame(frame.current);
      moveDrag();
      return;
    }
    let hoverCursor = baseCursor;
    if (
      !hoverCursor &&
      props.workbookView === 'pageBreakPreview' &&
      !props.rangePicking &&
      !props.editor &&
      !props.editingComment &&
      !props.borderTool &&
      !props.paintActive &&
      !header &&
      !heading
    ) {
      const localX = event.clientX - bounds.left;
      const localY = event.clientY - bounds.top;
      if (localX >= left && localY >= top && localX < node.clientWidth && localY < node.clientHeight) {
        const pbParams = getPageBreakLayoutParams(node);
        if (pbParams) {
          const hit = hitTestPageBreakHandle(localX, localY, pbParams);
          if (hit) {
            hoverCursor =
              hit.kind === 'rowBreak' || (hit.kind === 'printEdge' && (hit.edge === 'top' || hit.edge === 'bottom'))
                ? 'ns-resize'
                : 'ew-resize';
          }
        }
      }
    }
    const canHoverCell = !props.rangePicking && !props.editor && !props.editingComment && !props.borderTool && !header && !heading;
    if (canHoverCell && (commentKeySet || hyperlinkMap || pivotTooltipMap)) {
      const localX = event.clientX - bounds.left;
      const localY = event.clientY - bounds.top;
      if (localX >= left && localY >= top && localX < node.clientWidth && localY < node.clientHeight) {
        const pt = pointAt(localX, localY, 'cells');
        const anchorPt = pt ? (mergeAt(sheet, pt.row, pt.column) ?? pt) : undefined;
        const anchorKey = anchorPt ? cellKey(anchorPt) : undefined;
        const nextCommentHover = anchorKey !== undefined && commentKeySet?.has(anchorKey)
          ? { row: anchorPt!.row, column: anchorPt!.column }
          : undefined;
        setHoveredCommentCoord(prev =>
          prev?.row === nextCommentHover?.row && prev?.column === nextCommentHover?.column ? prev : nextCommentHover);
        const nextLinkHover = !props.paintActive && anchorKey !== undefined && hyperlinkMap?.has(anchorKey)
          ? { row: anchorPt!.row, column: anchorPt!.column }
          : undefined;
        if (nextLinkHover && !hoverCursor) hoverCursor = 'pointer';
        setHoveredHyperlinkCoord(prev =>
          prev?.row === nextLinkHover?.row && prev?.column === nextLinkHover?.column ? prev : nextLinkHover);
        const nextPivotHover = !props.paintActive && anchorKey !== undefined && pivotTooltipMap?.has(anchorKey)
          ? { row: anchorPt!.row, column: anchorPt!.column }
          : undefined;
        setHoveredPivotCoord(prev =>
          prev?.row === nextPivotHover?.row && prev?.column === nextPivotHover?.column ? prev : nextPivotHover);
      } else {
        if (hoveredCommentCoord) setHoveredCommentCoord(undefined);
        if (hoveredHyperlinkCoord) setHoveredHyperlinkCoord(undefined);
        if (hoveredPivotCoord) setHoveredPivotCoord(undefined);
      }
    } else {
      if (hoveredCommentCoord) setHoveredCommentCoord(undefined);
      if (hoveredHyperlinkCoord) setHoveredHyperlinkCoord(undefined);
      if (hoveredPivotCoord) setHoveredPivotCoord(undefined);
    }
    node.style.cursor = hoverCursor;
  }

  function endDrag(event: PointerEvent<HTMLDivElement>) {
    const activePb = pageBreakDragRef.current;
    if (activePb?.pointerId === event.pointerId) {
      pageBreakDragRef.current = null;
      setPageBreakDragPreview(undefined);
      if (event.type === 'pointerup' && activePb.targetIndex !== activePb.initialIndex) {
        props.onPageBreakDragCommit?.(activePb.handle, activePb.targetIndex);
      }
      return;
    }
    const pendingLink = pendingHyperlinkClick.current;
    pendingHyperlinkClick.current = null;
    const activeDraw = drawGestureRef.current;
    if (activeDraw?.pointerId === event.pointerId) {
      drawGestureRef.current = null;
      setDrawPreview(undefined);
      if (event.type === 'pointerup') {
        const node = event.currentTarget;
        const bounds = node.getBoundingClientRect();
        const origin = scrollOrigin(node);
        const dragDist = Math.hypot(event.clientX - activeDraw.startClient.x, event.clientY - activeDraw.startClient.y);
        if (dragDist < 6) {
          const defaultW = activeDraw.tool.preset === 'textBox' ? 160 : 120;
          const defaultH = activeDraw.tool.preset === 'textBox' ? 80 : activeDraw.tool.kind === 'connector' ? 60 : 72;
          const minSize = activeDraw.tool.kind === 'connector' ? 16 : 24;
          const placement = drawingPlacementFromRect(
            { x: activeDraw.startLogical.x, y: activeDraw.startLogical.y, width: defaultW, height: defaultH },
            rows,
            columns,
            scale,
            minSize,
          );
          props.onCommitDrawTool?.(
            activeDraw.tool,
            placement,
            activeDraw.tool.kind === 'connector'
              ? { startPoint: { x: 0, y: 0 }, endPoint: { x: 1, y: 1 } }
              : undefined,
          );
        } else {
          const currentLogical = {
            x: logicalPoint(event.clientX - bounds.left, left, columns, origin.x, scale),
            y: logicalPoint(event.clientY - bounds.top, top, rows, origin.y, scale),
          };
          const geom = computeDrawToolGeometry(activeDraw.tool, activeDraw.startLogical, currentLogical, event.shiftKey);
          const minSize = activeDraw.tool.kind === 'connector' ? 16 : 24;
          const placement = drawingPlacementFromRect(geom.rect, rows, columns, scale, minSize);
          props.onCommitDrawTool?.(activeDraw.tool, placement, geom.connectorPoints);
        }
      }
      return;
    }
    const activeMarquee = marqueeRef.current;
    if (activeMarquee?.pointerId === event.pointerId) {
      marqueeRef.current = null;
      setMarqueePreview(undefined);
      if (event.type === 'pointerup') {
        const node = event.currentTarget;
        const bounds = node.getBoundingClientRect();
        const origin = scrollOrigin(node);
        const curX = event.clientX - bounds.left;
        const curY = event.clientY - bounds.top;
        const marquee = {
          x: Math.min(activeMarquee.startX, curX),
          y: Math.min(activeMarquee.startY, curY),
          width: Math.max(1, Math.abs(curX - activeMarquee.startX)),
          height: Math.max(1, Math.abs(curY - activeMarquee.startY)),
        };
        const hitIds: DocumentId[] = [];
        for (const d of props.drawings ?? []) {
          if (d.hidden || (d.kind === 'picture' && d.inCell === true)) continue;
          const rect = drawingScreenRect(d.placement, rows, columns, scale, origin.x, origin.y, left, top);
          if (!rect) continue;
          if (
            rect.x < marquee.x + marquee.width &&
            rect.x + rect.width > marquee.x &&
            rect.y < marquee.y + marquee.height &&
            rect.y + rect.height > marquee.y
          ) {
            hitIds.push(d.id);
          }
        }
        if (!objectsLocked) props.onSelectDrawings?.(hitIds);
      }
      return;
    }
    const stroke = borderDrag.current;
    if (stroke?.id === event.pointerId) {
      borderDrag.current = null;
      if (event.type === 'pointerup' && stroke.mode === props.borderTool) {
        updateBorder(stroke, event);
        if (stroke.mode === 'erase') stroke.apply({ segments: [...stroke.erased.values()] });
        else if (stroke.preview) stroke.apply(stroke.preview);
      }
      setBorderPreview(undefined);
      return;
    }
    const sizing = resize.current;
    if (sizing?.id === event.pointerId) {
      resize.current = null;
      setGuide(undefined);
      const end = sizing.axis === 'row' ? event.clientY : event.clientX;
      if (event.type === 'pointerup' && Math.abs(end - sizing.origin) >= 2) {
        sizing.apply(clamp(Math.round(sizing.size + (end - sizing.origin) / scale), 4, 4096));
      }
      return;
    }
    const active = drag.current;
    if (active?.id !== event.pointerId) return;
    if ((active.reference || active.paint) && event.type === 'pointerup') {
      active.x = event.clientX;
      active.y = event.clientY;
      cancelAnimationFrame(frame.current);
      moveDrag();
      active.reference?.finish?.();
    } else active.reference?.cancel();
    drag.current = null;
    cancelAnimationFrame(frame.current);
    if (active.paint && event.type === 'pointerup') {
      props.onPaint(primaryArea(mergeSelection(sheet, active.selection)));
      return;
    }
    if (
      pendingLink &&
      pendingLink.pointerId === event.pointerId &&
      event.type === 'pointerup' &&
      event.detail <= 1 &&
      !active.reference &&
      Math.hypot(event.clientX - pendingLink.downX, event.clientY - pendingLink.downY) < 4 &&
      performance.now() - pendingLink.downAt < 450
    ) {
      props.onActivateHyperlink?.(pendingLink.coord);
    }
  }

  function keyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (props.pendingDrawTool && event.key === 'Escape') {
      event.preventDefault();
      drawGestureRef.current = null;
      setDrawPreview(undefined);
      props.onCancelDrawTool?.();
      return;
    }
    if (props.selectObjectsMode && event.key === 'Escape') {
      event.preventDefault();
      marqueeRef.current = null;
      setMarqueePreview(undefined);
      props.onCancelSelectObjects?.();
      return;
    }
    if (props.pendingFigure && event.key === 'Escape') {
      event.preventDefault();
      props.onFigureCancel?.();
      setFigureCursor(undefined);
      setFigureDraft(undefined);
      return;
    }
    if (selectedFigureId && (event.key === 'Delete' || event.key === 'Backspace')) {
      event.preventDefault();
      props.onFigureDelete?.(selectedFigureId);
      setSelectedFigureId(undefined);
      return;
    }
    if (selectedFigureId && event.key === 'Escape') {
      event.preventDefault();
      setSelectedFigureId(undefined);
      return;
    }
    if (props.selectedDrawingIds && props.selectedDrawingIds.length > 0 && event.key === 'Escape') {
      event.preventDefault();
      props.onSelectDrawing?.(undefined);
      return;
    }
    if (event.key === 'Escape' && ((props.inkActiveTool && props.inkActiveTool !== 'select') || (props.selectedInkIds && props.selectedInkIds.length > 0))) {
      event.preventDefault();
      if (props.inkActiveTool && props.inkActiveTool !== 'select') {
        props.onExitInkTool?.();
      } else {
        props.onSelectInk?.([]);
      }
      return;
    }
    if (props.rangePicking) {
      if (event.key === 'Enter' || event.key === 'Escape') {
        event.preventDefault();
        props.onRangePickFinish?.(event.key === 'Enter');
        return;
      }
      if (event.key === 'Tab') return;
      if (!['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Home', 'End', 'PageUp', 'PageDown'].includes(event.key)) {
        event.preventDefault();
        return;
      }
    } else if (props.onShortcut(event)) return;
    if (!event.nativeEvent.isComposing && event.altKey && !event.ctrlKey && !event.metaKey && event.key === 'ArrowDown') {
      const rule = findDataValidationAt(sheet, selection.anchor);
      if (rule?.type === 'list' && rule.showDropDown !== false && !props.rangePicking && !props.editor) {
        event.preventDefault();
        setValidationOpenSignal(n => n + 1);
      }
      return;
    }
    if (!event.nativeEvent.isComposing && event.shiftKey && !event.ctrlKey && !event.metaKey && !event.altKey && event.key === 'F2') {
      if (!props.rangePicking && !props.editor) {
        event.preventDefault();
        props.onInsertOrEditComment?.(selection.anchor);
      }
      return;
    }
    if (event.nativeEvent.isComposing || event.altKey) return;
    const control = event.ctrlKey || event.metaKey;
    const { key, shiftKey } = event;
    const anchor = selection.anchor;
    if (key === 'Tab' && (exitOnTab.current || control)) {
      exitOnTab.current = false;
      return;
    }
    if (key !== 'Escape') exitOnTab.current = false;
    if (control && (key === 'PageUp' || key === 'PageDown')) {
      event.preventDefault();
      onAdjacentSheet(key === 'PageUp' ? -1 : 1);
      return;
    }
    if (control && key.toLowerCase() === 'a' || key === ' ' && (control || shiftKey)) {
      event.preventDefault();
      const kind = key !== ' ' || control && shiftKey ? 'sheet' : control ? 'columns' : 'rows';
      const point = key.toLowerCase() === 'a' ? {
        row: rows.first?.index ?? anchor.row, column: columns.first?.index ?? anchor.column,
      } : anchor;
      if (onSelection(select(selection, point, kind)) && point !== anchor) reveal(point);
      return;
    }
    if (key === 'Escape') {
      event.preventDefault();
      exitOnTab.current = true;
      if (onSelection(singleSelection(anchor))) reveal(anchor);
      return;
    }
    if (control && key === 'Enter') return;
    const extend = shiftKey && key !== 'Enter' && key !== 'Tab';
    const origin = extend ? selection.end : anchor;
    let point = navigate(sheet, rows, columns, origin, key, control, shiftKey,
      Math.max(1, rowTracks.length - 1), enterOption);
    if (point && isSheetProtected(sheet) && !canSelectCell(sheet, point)) {
      const enterDelta = key === 'Enter' ? enterDirectionDelta(enterOption, shiftKey) : undefined;
      const dRow = enterDelta ? enterDelta.dRow : key === 'ArrowDown' ? 1 : key === 'ArrowUp' ? -1 : 0;
      const dCol = enterDelta ? enterDelta.dCol : key === 'ArrowRight' || (key === 'Tab' && !shiftKey) ? 1 : key === 'ArrowLeft' || (key === 'Tab' && shiftKey) ? -1 : 0;
      point = dRow === 0 && dCol === 0 ? origin : findNextSelectableCell(sheet, origin, dRow, dCol);
    }
    if (!point) {
      if (props.rangePicking || isSheetProtected(sheet)) event.preventDefault();
      return;
    }
    event.preventDefault();
    const candidateSelection = select(selection, point, extend ? selection.kind : 'cells', extend);
    if (onSelection(candidateSelection)) {
      const revealedView = reveal(point) ?? view;
      const nextSelection = mergeSelection(sheet, candidateSelection);
      const targetCanvas = canvas.current;
      const scene = paintSceneRef.current;
      if (targetCanvas && scene) {
        drawWorksheet(targetCanvas, {
          ...scene,
          selection: nextSelection,
          areas: selectionAreas(nextSelection),
          view: revealedView,
          rows: rows.projected(revealedView.y, revealedView.height - top),
          columns: columns.projected(revealedView.x, revealedView.width - left),
          copyDashOffset: copyDashOffsetRef.current,
        });
        lastPaintedRef.current = { scene, selection: nextSelection, view: revealedView };
      }
    }
  }

  // Keep the active descendant mounted even when native scrolling moves it outside the viewport.
  const projected = new Map<number, readonly number[]>(projectedRowTracks.slice(0, 64).map(row => [row.index, projectedColumnIndexes]));
  let sortProjectedRows = false;
  function mountCell(row: number, column: number) {
    const indexes = projected.get(row);
    if (!indexes) {
      projected.set(row, [column]);
      sortProjectedRows = true;
    } else if (!indexes.includes(column)) {
      projected.set(row, [...indexes, column].sort((a, b) => a - b));
    }
  }
  if (sheet.merges.length) {
    for (const [row, indexes] of [...projected]) {
      for (const column of indexes) {
        const merge = mergeAt(sheet, row, column);
        if (merge) mountCell(merge.row, merge.column);
      }
    }
  }
  mountCell(selection.anchor.row, selection.anchor.column);
  if (selection.end.row !== selection.anchor.row || selection.end.column !== selection.anchor.column) {
    mountCell(selection.end.row, selection.end.column);
  }
  const editMerge = editAt && mergeAt(sheet, editAt.row, editAt.column);
  const editRowTrack = editAt && rows.trackAtOrAfter(editAt.row);
  const editColumnTrack = editAt && columns.trackAtOrAfter(editAt.column);
  const editRow = editAt && (rows.track(editAt.row) ?? (editMerge && editRowTrack &&
    editRowTrack.index < editAt.row + editMerge.rows ? editRowTrack : undefined));
  const editColumn = editAt && (columns.track(editAt.column) ?? (editMerge && editColumnTrack &&
    editColumnTrack.index < editAt.column + editMerge.columns ? editColumnTrack : undefined));
  const bodyWidth = Math.max(0, view.width - left);
  const bodyHeight = Math.max(0, view.height - top);
  const editorWidth = Math.min(bodyWidth, Math.max(80, editMerge ? columns.span(editMerge.column, editMerge.column + editMerge.columns - 1) : editColumn?.size ?? 0));
  const editorHeight = Math.min(bodyHeight, Math.max(24, editMerge ? rows.span(editMerge.row, editMerge.row + editMerge.rows - 1) : editRow?.size ?? 0));
  const editorLeft = editColumn ? columns.screen(editColumn, view.x) : 0;
  const editorTop = editRow ? rows.screen(editRow, view.y) : 0;

  function cellBounds(row: number, column: number) {
    const rTrack = rows.track(row);
    const cTrack = columns.track(column);
    if (!rTrack || !cTrack) return undefined;
    const screenX = left + columns.screen(cTrack, view.x);
    const screenY = top + rows.screen(rTrack, view.y);
    return {
      left: screenX,
      top: screenY,
      right: screenX + cTrack.size,
      bottom: screenY + rTrack.size,
      width: cTrack.size,
      height: rTrack.size,
    };
  }

  function onStartResizeHandle(event: PointerEvent<HTMLButtonElement>, table: WorkbookName) {
    event.stopPropagation();
    event.preventDefault();
    const button = event.currentTarget;
    button.setPointerCapture(event.pointerId);
    const initialTable = table;
    let latestRows = table.area.rows;
    let latestCols = table.area.columns;

    function handlePointerMove(e: globalThis.PointerEvent) {
      const node = scroll.current;
      if (!node) return;
      const rect = node.getBoundingClientRect();
      const x = e.clientX - rect.left;
      const y = e.clientY - rect.top;
      const pt = pointAt(x, y, 'cells', true);
      if (!pt) return;
      latestRows = Math.max(1, pt.row - initialTable.area.row + 1);
      latestCols = Math.max(1, pt.column - initialTable.area.column + 1);
      setResizePreview({
        top: initialTable.area.row,
        left: initialTable.area.column,
        bottom: initialTable.area.row + latestRows - 1,
        right: initialTable.area.column + latestCols - 1,
      });
    }

    function handlePointerUp(e: globalThis.PointerEvent) {
      button.releasePointerCapture(e.pointerId);
      button.removeEventListener('pointermove', handlePointerMove);
      button.removeEventListener('pointerup', handlePointerUp);
      button.removeEventListener('pointercancel', handlePointerUp);
      setResizePreview(undefined);
      if (latestRows !== initialTable.area.rows || latestCols !== initialTable.area.columns) {
        props.onResizeTable?.(initialTable, latestRows, latestCols);
      }
    }

    button.addEventListener('pointermove', handlePointerMove);
    button.addEventListener('pointerup', handlePointerUp);
    button.addEventListener('pointercancel', handlePointerUp);
  }

  function onStartFillHandle(event: PointerEvent<HTMLDivElement>, source: Area) {
    if (event.button !== 0 || !props.onFillHandleDrag) return;
    event.stopPropagation();
    event.preventDefault();
    const handleEl = event.currentTarget;
    handleEl.setPointerCapture(event.pointerId);
    const pointerId = event.pointerId;
    const node = scroll.current;
    if (!node) return;

    let currentTarget: Area = source;
    let currentDir: AutoFillDirection = 'down';
    let currentCtrl = event.ctrlKey || event.metaKey;
    let lastClientX = event.clientX;
    let lastClientY = event.clientY;
    let autoScrollRaf = 0;
    let cancelled = false;

    const sameArea = (a: Area, b: Area) =>
      a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;

    const computeAndPublish = (clientX: number, clientY: number, ctrl: boolean) => {
      const rect = node.getBoundingClientRect();
      const x = clientX - rect.left;
      const y = clientY - rect.top;
      const pt = pointAt(x, y, 'cells', true);
      if (!pt) return;

      let nextTarget: Area = source;
      let nextDir: AutoFillDirection = 'down';

      if (pt.row >= source.top && pt.row <= source.bottom && pt.column >= source.left && pt.column <= source.right) {
        nextTarget = source;
      } else {
        const srcTopBounds = cellBounds(source.top, source.left);
        const srcBotBounds = cellBounds(source.bottom, source.right);
        const dUp = pt.row < source.top ? Math.max(1, (srcTopBounds ? srcTopBounds.top - y : (source.top - pt.row) * 26)) : 0;
        const dDown = pt.row > source.bottom ? Math.max(1, (srcBotBounds ? y - srcBotBounds.bottom : (pt.row - source.bottom) * 26)) : 0;
        const dLeft = pt.column < source.left ? Math.max(1, (srcTopBounds ? srcTopBounds.left - x : (source.left - pt.column) * 96)) : 0;
        const dRight = pt.column > source.right ? Math.max(1, (srcBotBounds ? x - srcBotBounds.right : (pt.column - source.right) * 96)) : 0;
        const maxV = Math.max(dUp, dDown);
        const maxH = Math.max(dLeft, dRight);
        if (maxV >= maxH && maxV > 0) {
          if (dDown >= dUp) {
            nextDir = 'down';
            nextTarget = { ...source, bottom: pt.row };
          } else {
            nextDir = 'up';
            nextTarget = { ...source, top: pt.row };
          }
        } else if (maxH > 0) {
          if (dRight >= dLeft) {
            nextDir = 'right';
            nextTarget = { ...source, right: pt.column };
          } else {
            nextDir = 'left';
            nextTarget = { ...source, left: pt.column };
          }
        }
      }

      currentTarget = nextTarget;
      currentDir = nextDir;
      currentCtrl = ctrl;

      const tooltip = !sameArea(source, nextTarget)
        ? props.previewFillHandle?.(source, nextTarget, nextDir, ctrl)
        : undefined;
      setFillDragState({
        source,
        target: nextTarget,
        direction: nextDir,
        ctrlKey: ctrl,
        tipX: clientX,
        tipY: clientY,
        tooltip,
      });
    };

    const stopAutoScroll = () => {
      if (autoScrollRaf) {
        cancelAnimationFrame(autoScrollRaf);
        autoScrollRaf = 0;
      }
    };

    const tickAutoScroll = () => {
      autoScrollRaf = 0;
      if (cancelled) return;
      const rect = node.getBoundingClientRect();
      const edge = 24;
      let dx = 0;
      let dy = 0;
      if (lastClientY > rect.bottom - edge) dy = Math.min(28, (lastClientY - (rect.bottom - edge)) * 0.8 + 4);
      else if (lastClientY < rect.top + top + edge) dy = -Math.min(28, ((rect.top + top + edge) - lastClientY) * 0.8 + 4);
      if (lastClientX > rect.right - edge) dx = Math.min(40, (lastClientX - (rect.right - edge)) * 0.8 + 6);
      else if (lastClientX < rect.left + left + edge) dx = -Math.min(40, ((rect.left + left + edge) - lastClientX) * 0.8 + 6);
      if (dx !== 0 || dy !== 0) {
        const curOrigin = scrollOrigin(node);
        ensureContentExtent(
          node,
          curOrigin.x + curOrigin.portX + Math.max(0, dx * 2),
          curOrigin.y + curOrigin.portY + Math.max(0, dy * 2),
        );
        node.scrollTop = Math.max(0, node.scrollTop + dy);
        node.scrollLeft = Math.max(0, node.scrollLeft + dx);
        handleScroll();
        computeAndPublish(lastClientX, lastClientY, currentCtrl);
        autoScrollRaf = requestAnimationFrame(tickAutoScroll);
      }
    };

    const handleMove = (e: globalThis.PointerEvent) => {
      if (e.pointerId !== pointerId || cancelled) return;
      lastClientX = e.clientX;
      lastClientY = e.clientY;
      computeAndPublish(e.clientX, e.clientY, e.ctrlKey || e.metaKey);
      if (!autoScrollRaf) autoScrollRaf = requestAnimationFrame(tickAutoScroll);
    };

    const handleKey = (e: globalThis.KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        cancelled = true;
        cleanup();
        setFillDragState(undefined);
        focus();
      } else if (e.key === 'Control' || e.key === 'Meta') {
        computeAndPublish(lastClientX, lastClientY, e.ctrlKey || e.metaKey);
      }
    };

    const cleanup = () => {
      stopAutoScroll();
      handleEl.removeEventListener('pointermove', handleMove);
      handleEl.removeEventListener('pointerup', handleUp);
      handleEl.removeEventListener('pointercancel', handleCancel);
      window.removeEventListener('keydown', handleKey, true);
      window.removeEventListener('keyup', handleKey, true);
      if (handleEl.hasPointerCapture(pointerId)) {
        handleEl.releasePointerCapture(pointerId);
      }
    };

    const handleCancel = (e: globalThis.PointerEvent) => {
      if (e.pointerId !== pointerId) return;
      cancelled = true;
      cleanup();
      setFillDragState(undefined);
      focus();
    };

    const handleUp = (e: globalThis.PointerEvent) => {
      if (e.pointerId !== pointerId) return;
      const finalCtrl = e.ctrlKey || e.metaKey;
      if (!cancelled) {
        computeAndPublish(e.clientX, e.clientY, finalCtrl);
      }
      const didCancel = cancelled;
      const commitTarget = currentTarget;
      const commitDir = currentDir;
      cleanup();
      setFillDragState(undefined);
      if (!didCancel && !sameArea(source, commitTarget)) {
        props.onFillHandleDrag?.(source, commitTarget, commitDir, finalCtrl);
      }
      focus();
    };

    handleEl.addEventListener('pointermove', handleMove);
    handleEl.addEventListener('pointerup', handleUp);
    handleEl.addEventListener('pointercancel', handleCancel);
    window.addEventListener('keydown', handleKey, true);
    window.addEventListener('keyup', handleKey, true);
  }

  function onHandleKeyDown(event: KeyboardEvent<HTMLButtonElement>, table: WorkbookName) {
    let dr = 0, dc = 0;
    switch (event.key) {
      case 'ArrowUp': dr = -1; break;
      case 'ArrowDown': dr = 1; break;
      case 'ArrowLeft': dc = -1; break;
      case 'ArrowRight': dc = 1; break;
      default: return;
    }
    event.preventDefault();
    event.stopPropagation();
    const newR = Math.max(1, table.area.rows + dr);
    const newC = Math.max(1, table.area.columns + dc);
    if (newR !== table.area.rows || newC !== table.area.columns) {
      props.onResizeTable?.(table, newR, newC);
    }
  }

  function filterControls() {
    const filter = sheet.filter;
    const tables = (props.tables ?? []).filter(table => !table.area.invalid && table.area.sheetId === sheet.id);
    if (!filter && !tables.length) return [];
    const headers = new Set<number>();
    if (filter) headers.add(filter.row);
    for (const table of tables) {
      const design = tableDesign(table);
      if (design.headerRow && design.filterButton) headers.add(table.area.row);
    }
    function owns(row: number, column: number) {
      return !!filter && filter.row === row && column >= filter.column && column < filter.column + filter.columns ||
        tables.some(table => table.area.row === row && extentContains(table.area, { row, column }) &&
          tableDesign(table).headerRow && tableDesign(table).filterButton);
    }
    const controls: { row: number; column: number; label: string; active: boolean;
      sort: { readonly ascending: boolean } | undefined; left: number; top: number; width: number; height: number }[] = [];
    const dividerThickness = Math.max(1, 2 * scale);
    const splitX = left + columns.frozenSize;
    const splitY = top + rows.frozenSize;
    for (const row of rowTracks) {
      if (!headers.has(row.index)) continue;
      for (const column of columnTracks) {
        if (!owns(row.index, column.index)) continue;
        const bounds = cellBounds(row.index, column.index);
        if (!bounds) continue;
        const sortEntry = filter && filter.row === row.index
          ? (filter.sortLevels?.find(level => level.column === column.index)
              ?? (filter.sort?.column === column.index ? filter.sort : undefined))
          : undefined;
        const sort = sortEntry ? { ascending: sortEntry.ascending } : undefined;
        const intendedWidth = Math.min(bounds.width, (sort ? 27.5 : 18) * scale);
        const controlLeft = bounds.right - intendedWidth;
        const overlapsFrozenColumn = columns.frozen > 0 && bounds.left < splitX && bounds.right >= splitX - dividerThickness;
        const overlapsFrozenRow = rows.frozen > 0 && bounds.top < splitY && bounds.bottom >= splitY - dividerThickness;
        const controlRight = overlapsFrozenColumn ? Math.min(bounds.right, splitX - dividerThickness) : bounds.right;
        const controlBottom = overlapsFrozenRow ? Math.min(bounds.bottom, splitY - dividerThickness) : bounds.bottom;
        const width = controlRight - controlLeft;
        const height = controlBottom - bounds.top;
        if (width < 8 || height < 8) continue;
        if (controlLeft < left || controlRight > view.width || bounds.top < top || controlBottom > view.height) continue;
        controls.push({ row: row.index, column: column.index, label: headerLabel(sheet, row.index, column.index),
          active: !!filter && filter.row === row.index && filter.criteria.some(item => item.column === column.index),
          sort, left: controlLeft, top: bounds.top, width, height });
      }
    }
    return controls;
  }

  const activeSpill = formulaSpillArea(sheet, selection.anchor);
  const activeSpillRange = activeSpill
    ? `${address({ row: activeSpill.top, column: activeSpill.left })}:${address({ row: activeSpill.bottom, column: activeSpill.right })}`
    : undefined;
  const copyRangeLabel = props.copyArea
    ? `${address({ row: props.copyArea.top, column: props.copyArea.left })}:${address({ row: props.copyArea.bottom, column: props.copyArea.right })}`
    : undefined;

  const outlineMeta = useOutlineAxisMeta(sheet);
  const handleToggleOutline = (axis: 'row' | 'column', group: OutlineGroup) => {
    props.onToggleOutlineGroup?.(axis, group);
    scroll.current?.focus({ preventScroll: true });
  };
  const handleOutlineLevel = (axis: 'row' | 'column', level: number) => {
    props.onOutlineLevel?.(axis, level);
    scroll.current?.focus({ preventScroll: true });
  };

  const selectedChartIds = props.selectedChartIds ?? [];
  const selectedChartSet = new Set(selectedChartIds);
  const selectedDrawingSet = new Set(props.selectedDrawingIds ?? []);
  const selectedInkSet = new Set(props.selectedInkIds ?? []);
  const selectedChartsOnSheet = (props.charts ?? []).filter(c => selectedChartSet.has(c.chart.id)).map(c => c.chart);
  const selectedDrawingsOnSheet = (props.drawings ?? []).filter(
    d => selectedDrawingSet.has(d.id) && !(d.kind === 'picture' && d.inCell) && !d.hidden,
  );
  const selectedInkOnSheet = (props.inkStrokes ?? []).filter(s => selectedInkSet.has(s.id) && !s.hidden);
  const selectedSlicerSet = new Set(
    props.selectedSlicerIds?.length ? props.selectedSlicerIds : (props.selectedSlicerId ? [props.selectedSlicerId] : []),
  );
  const selectedTimelineSet = new Set(
    props.selectedTimelineIds?.length ? props.selectedTimelineIds : (props.selectedTimelineId ? [props.selectedTimelineId] : []),
  );
  const selectedSlicersOnSheet = (props.slicers ?? []).filter(s => selectedSlicerSet.has(s.id));
  const selectedTimelinesOnSheet = (props.timelines ?? []).filter(t => selectedTimelineSet.has(t.id));
  const totalSelectedFloating =
    selectedChartsOnSheet.length +
    selectedDrawingsOnSheet.length +
    selectedInkOnSheet.length +
    selectedSlicersOnSheet.length +
    selectedTimelinesOnSheet.length;
  const multiFloatingSelected = totalSelectedFloating >= 2;

  function anchorToLogicalRect(anchor: { readonly row: number; readonly column: number; readonly offsetX?: number; readonly offsetY?: number; readonly width: number; readonly height: number }): FigureRect | undefined {
    const r = rows.trackAtOrAfter(anchor.row);
    const c = columns.trackAtOrAfter(anchor.column);
    if (!r || !c) return undefined;
    const s = scale || 1;
    return {
      x: c.start / s + (anchor.offsetX ?? 0),
      y: r.start / s + (anchor.offsetY ?? 0),
      width: anchor.width,
      height: anchor.height,
    };
  }

  function toFloatingScreenX(lx: number): number {
    const track = columns.at(clamp(lx * scale, 0, Math.max(0, columns.total - 0.001))) ?? columns.last;
    return left + (track ? columns.screen(track, view.x) + (lx * scale - track.start) : lx * scale - view.x);
  }

  function toFloatingScreenY(ly: number): number {
    const track = rows.at(clamp(ly * scale, 0, Math.max(0, rows.total - 0.001))) ?? rows.last;
    return top + (track ? rows.screen(track, view.y) + (ly * scale - track.start) : ly * scale - view.y);
  }

  function clearFloatingDragVars() {
    const el = floatingLayerRef.current;
    if (!el) return;
    el.removeAttribute('data-floating-dragging');
    el.style.removeProperty('--floating-drag-x');
    el.style.removeProperty('--floating-drag-y');
  }

  function handleDragFloatingMove(dx: number, dy: number, commit: boolean) {
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    const baseDrawings = selectedDrawingsOnSheet
      .map(d => ({ id: d.id, rect: drawingLogicalRect(d.placement, rows, columns, scale) }))
      .filter((e): e is { readonly id: DocumentId; readonly rect: FigureRect } => e.rect !== undefined);
    const baseCharts = selectedChartsOnSheet
      .map(c => ({ id: c.id, rect: chartLogicalRect(c.placement, rows, columns, scale) }))
      .filter((e): e is { readonly id: DocumentId; readonly rect: FigureRect } => e.rect !== undefined);
    const baseSlicers = selectedSlicersOnSheet
      .map(s => ({ item: s, rect: anchorToLogicalRect(s.anchor) }))
      .filter((e): e is { readonly item: SlicerDocument; readonly rect: FigureRect } => e.rect !== undefined);
    const baseTimelines = selectedTimelinesOnSheet
      .map(t => ({ item: t, rect: anchorToLogicalRect(t.anchor) }))
      .filter((e): e is { readonly item: TimelineDocument; readonly rect: FigureRect } => e.rect !== undefined);
    const baseInkBox = inkSelectionBounds(selectedInkOnSheet);
    const allRects: FigureRect[] = [
      ...baseDrawings.map(d => d.rect),
      ...baseCharts.map(c => c.rect),
      ...baseSlicers.map(s => s.rect),
      ...baseTimelines.map(t => t.rect),
      ...(baseInkBox ? [baseInkBox] : []),
    ];
    if (allRects.length === 0) return;

    const minDx = Math.max(...allRects.map(r => -r.x));
    const maxDx = Math.min(...allRects.map(r => Math.max(0, maxW - r.width) - r.x));
    const minDy = Math.max(...allRects.map(r => -r.y));
    const maxDy = Math.min(...allRects.map(r => Math.max(0, maxH - r.height) - r.y));
    const cx = clamp(dx, minDx, Math.max(minDx, maxDx));
    const cy = clamp(dy, minDy, Math.max(minDy, maxDy));

    if (!commit) {
      if (dx === 0 && dy === 0) {
        clearFloatingDragVars();
        setFloatingPreview(undefined);
        return;
      }
      const el = floatingLayerRef.current;
      if (el) {
        el.setAttribute('data-floating-dragging', 'true');
        el.style.setProperty('--floating-drag-x', `${cx * scale}px`);
        el.style.setProperty('--floating-drag-y', `${cy * scale}px`);
        return;
      }
      const drawingBoxes = new Map<DocumentId, FigureRect>();
      for (const d of baseDrawings) drawingBoxes.set(d.id, { ...d.rect, x: d.rect.x + cx, y: d.rect.y + cy });
      const chartBoxes = new Map<DocumentId, FigureRect>();
      for (const c of baseCharts) chartBoxes.set(c.id, { ...c.rect, x: c.rect.x + cx, y: c.rect.y + cy });
      const slicerBoxes = new Map<DocumentId, FigureRect>();
      for (const s of baseSlicers) slicerBoxes.set(s.item.id, { ...s.rect, x: s.rect.x + cx, y: s.rect.y + cy });
      const timelineBoxes = new Map<DocumentId, FigureRect>();
      for (const t of baseTimelines) timelineBoxes.set(t.item.id, { ...t.rect, x: t.rect.x + cx, y: t.rect.y + cy });
      const inkPoints = new Map<DocumentId, readonly InkPoint[]>();
      for (const s of selectedInkOnSheet) inkPoints.set(s.id, translateInkPoints(s.points, cx, cy));
      setFloatingPreview({ drawingBoxes, chartBoxes, slicerBoxes, timelineBoxes, inkPoints });
      return;
    }

    clearFloatingDragVars();
    setFloatingPreview(undefined);
    props.onUpdateFloatingPlacements?.({
      drawings: baseDrawings.map(d => ({
        id: d.id,
        patch: drawingPlacementFromRect({ ...d.rect, x: d.rect.x + cx, y: d.rect.y + cy }, rows, columns, scale),
      })),
      charts: baseCharts.map(c => ({
        id: c.id,
        patch: chartPlacementFromRect({ ...c.rect, x: c.rect.x + cx, y: c.rect.y + cy }, rows, columns, scale),
      })),
      slicers: baseSlicers.map(s => ({
        id: s.item.id,
        patch: {
          offsetX: Math.round((s.item.anchor.offsetX ?? 0) + cx),
          offsetY: Math.round((s.item.anchor.offsetY ?? 0) + cy),
        },
      })),
      timelines: baseTimelines.map(t => ({
        id: t.item.id,
        patch: {
          offsetX: Math.round((t.item.anchor.offsetX ?? 0) + cx),
          offsetY: Math.round((t.item.anchor.offsetY ?? 0) + cy),
        },
      })),
      ink: selectedInkOnSheet.map(s => ({
        id: s.id,
        points: translateInkPoints(s.points, cx, cy),
      })),
    }, 'Move Objects');
  }

  function computeMixedGroupPreview(
    sess: NonNullable<typeof mixedGroupDragRef.current>,
    clientX: number,
    clientY: number,
    shiftKey: boolean,
  ) {
    if (sess.mode === 'rotate') {
      const degRaw = ((Math.atan2(clientY - sess.centerClient.y, clientX - sess.centerClient.x) * 180) / Math.PI + 90 + 360) % 360;
      const deg = shiftKey ? Math.round(degRaw / 15) * 15 : Math.round(degRaw);
      const rad = (deg * Math.PI) / 180;
      const cos = Math.cos(rad);
      const sin = Math.sin(rad);
      const cx = sess.startGroupBox.x + sess.startGroupBox.width / 2;
      const cy = sess.startGroupBox.y + sess.startGroupBox.height / 2;
      const drawingBoxes = new Map<DocumentId, FigureRect>();
      const drawingRotations = new Map<DocumentId, number>();
      for (const d of sess.drawings) {
        const mx = d.rect.x + d.rect.width / 2 - cx;
        const my = d.rect.y + d.rect.height / 2 - cy;
        const ncx = cx + mx * cos - my * sin;
        const ncy = cy + mx * sin + my * cos;
        drawingBoxes.set(d.item.id, {
          x: ncx - d.rect.width / 2,
          y: ncy - d.rect.height / 2,
          width: d.rect.width,
          height: d.rect.height,
        });
        drawingRotations.set(d.item.id, (((d.initialRotation + deg) % 360) + 360) % 360);
      }
      const inkPoints = new Map<DocumentId, readonly InkPoint[]>();
      for (const s of sess.ink) {
        inkPoints.set(
          s.id,
          s.points.map(pt => {
            const dx = pt.x - cx;
            const dy = pt.y - cy;
            return {
              x: Math.round(Math.max(0, cx + dx * cos - dy * sin) * 100) / 100,
              y: Math.round(Math.max(0, cy + dx * sin + dy * cos) * 100) / 100,
              ...(pt.pressure !== undefined ? { pressure: pt.pressure } : {}),
            };
          }),
        );
      }
      return { deg, drawingBoxes, drawingRotations, chartBoxes: new Map<DocumentId, FigureRect>(), inkPoints };
    }

    const node = scroll.current;
    const nodeBounds = node?.getBoundingClientRect();
    const origin = node ? scrollOrigin(node) : { x: view.x, y: view.y };
    const pt = nodeBounds
      ? {
          x: logicalPoint(clientX - nodeBounds.left, left, columns, origin.x, scale),
          y: logicalPoint(clientY - nodeBounds.top, top, rows, origin.y, scale),
        }
      : sess.startLogical;
    const dx = pt.x - sess.startLogical.x;
    const dy = pt.y - sess.startLogical.y;
    const edge = sess.edge ?? 'bottom-right';
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    let x = sess.startGroupBox.x;
    let y = sess.startGroupBox.y;
    let right = x + sess.startGroupBox.width;
    let bottom = y + sess.startGroupBox.height;
    if (edge.includes('left')) x = clamp(x + dx, 0, right - 24);
    if (edge.includes('right')) right = clamp(right + dx, x + 24, maxW);
    if (edge.includes('top')) y = clamp(y + dy, 0, bottom - 24);
    if (edge.includes('bottom')) bottom = clamp(bottom + dy, y + 24, maxH);
    let nextW = Math.max(24, right - x);
    let nextH = Math.max(24, bottom - y);
    if (edge.includes('-') && shiftKey) {
      const ratio = sess.startGroupBox.width / Math.max(1, sess.startGroupBox.height);
      const sw = nextW / Math.max(1, sess.startGroupBox.width);
      const sh = nextH / Math.max(1, sess.startGroupBox.height);
      if (Math.abs(sw - 1) >= Math.abs(sh - 1)) nextH = Math.max(24, nextW / ratio);
      else nextW = Math.max(24, nextH * ratio);
      if (edge.includes('left')) x = Math.max(0, right - nextW);
      if (edge.includes('top')) y = Math.max(0, bottom - nextH);
    }

    const sx = nextW / Math.max(1, sess.startGroupBox.width);
    const sy = nextH / Math.max(1, sess.startGroupBox.height);
    const drawingBoxes = new Map<DocumentId, FigureRect>();
    for (const d of sess.drawings) {
      drawingBoxes.set(d.item.id, {
        x: clamp(x + (d.rect.x - sess.startGroupBox.x) * sx, 0, maxW - 24),
        y: clamp(y + (d.rect.y - sess.startGroupBox.y) * sy, 0, maxH - 24),
        width: clamp(d.rect.width * sx, 24, 4096),
        height: clamp(d.rect.height * sy, 24, 4096),
      });
    }
    const chartBoxes = new Map<DocumentId, FigureRect>();
    for (const c of sess.charts) {
      chartBoxes.set(c.item.id, {
        x: clamp(x + (c.rect.x - sess.startGroupBox.x) * sx, 0, Math.max(0, maxW - 120)),
        y: clamp(y + (c.rect.y - sess.startGroupBox.y) * sy, 0, Math.max(0, maxH - 90)),
        width: clamp(c.rect.width * sx, 120, 4096),
        height: clamp(c.rect.height * sy, 90, 4096),
      });
    }
    const slicerBoxes = new Map<DocumentId, FigureRect>();
    for (const s of sess.slicers) {
      slicerBoxes.set(s.item.id, {
        x: clamp(x + (s.rect.x - sess.startGroupBox.x) * sx, 0, Math.max(0, maxW - 120)),
        y: clamp(y + (s.rect.y - sess.startGroupBox.y) * sy, 0, Math.max(0, maxH - 110)),
        width: clamp(s.rect.width * sx, 120, 4096),
        height: clamp(s.rect.height * sy, 110, 4096),
      });
    }
    const timelineBoxes = new Map<DocumentId, FigureRect>();
    for (const t of sess.timelines) {
      timelineBoxes.set(t.item.id, {
        x: clamp(x + (t.rect.x - sess.startGroupBox.x) * sx, 0, Math.max(0, maxW - 220)),
        y: clamp(y + (t.rect.y - sess.startGroupBox.y) * sy, 0, Math.max(0, maxH - 96)),
        width: clamp(t.rect.width * sx, 220, 4096),
        height: clamp(t.rect.height * sy, 96, 4096),
      });
    }
    const nextGroupBounds: InkBounds = { x, y, width: nextW, height: nextH };
    const prevGroupBounds: InkBounds = {
      x: sess.startGroupBox.x,
      y: sess.startGroupBox.y,
      width: sess.startGroupBox.width,
      height: sess.startGroupBox.height,
    };
    const inkPoints = new Map<DocumentId, readonly InkPoint[]>();
    for (const s of sess.ink) {
      inkPoints.set(s.id, scaleInkPoints(s.points, prevGroupBounds, nextGroupBounds, 0));
    }
    return { deg: 0, drawingBoxes, drawingRotations: undefined, chartBoxes, slicerBoxes, timelineBoxes, inkPoints };
  }

  function handleMixedGroupPointerMove(event: PointerEvent<HTMLElement>) {
    const sess = mixedGroupDragRef.current;
    if (!sess || sess.pointerId !== event.pointerId) return;
    event.preventDefault();
    const res = computeMixedGroupPreview(sess, event.clientX, event.clientY, event.shiftKey);
    setFloatingPreview({
      drawingBoxes: res.drawingBoxes,
      ...(res.drawingRotations ? { drawingRotations: res.drawingRotations } : {}),
      chartBoxes: res.chartBoxes,
      ...('slicerBoxes' in res && res.slicerBoxes ? { slicerBoxes: res.slicerBoxes } : {}),
      ...('timelineBoxes' in res && res.timelineBoxes ? { timelineBoxes: res.timelineBoxes } : {}),
      inkPoints: res.inkPoints,
      ...(sess.mode === 'rotate' ? { groupAngle: res.deg } : {}),
    });
  }

  function handleMixedGroupPointerUp(event: PointerEvent<HTMLElement>) {
    const sess = mixedGroupDragRef.current;
    if (!sess || sess.pointerId !== event.pointerId) return;
    mixedGroupDragRef.current = null;
    try {
      if (event.currentTarget.hasPointerCapture(event.pointerId)) {
        event.currentTarget.releasePointerCapture(event.pointerId);
      }
    } catch {
      // Ignore synthetic events.
    }
    const res = computeMixedGroupPreview(sess, event.clientX, event.clientY, event.shiftKey);
    setFloatingPreview(undefined);
    const slicerBoxes = 'slicerBoxes' in res ? res.slicerBoxes : undefined;
    const timelineBoxes = 'timelineBoxes' in res ? res.timelineBoxes : undefined;
    props.onUpdateFloatingPlacements?.({
      drawings: sess.drawings.map(d => {
        const box = res.drawingBoxes.get(d.item.id) ?? d.rect;
        const rot = res.drawingRotations?.get(d.item.id);
        return {
          id: d.item.id,
          patch: {
            ...drawingPlacementFromRect(box, rows, columns, scale),
            ...(rot !== undefined ? { rotation: rot } : {}),
          },
        };
      }),
      charts: sess.charts.map(c => ({
        id: c.item.id,
        patch: chartPlacementFromRect(res.chartBoxes.get(c.item.id) ?? c.rect, rows, columns, scale),
      })),
      slicers: sess.slicers.map(s => {
        const box = slicerBoxes?.get(s.item.id) ?? s.rect;
        return {
          id: s.item.id,
          patch: {
            offsetX: Math.round((s.item.anchor.offsetX ?? 0) + (box.x - s.rect.x)),
            offsetY: Math.round((s.item.anchor.offsetY ?? 0) + (box.y - s.rect.y)),
            width: Math.round(box.width),
            height: Math.round(box.height),
          },
        };
      }),
      timelines: sess.timelines.map(t => {
        const box = timelineBoxes?.get(t.item.id) ?? t.rect;
        return {
          id: t.item.id,
          patch: {
            offsetX: Math.round((t.item.anchor.offsetX ?? 0) + (box.x - t.rect.x)),
            offsetY: Math.round((t.item.anchor.offsetY ?? 0) + (box.y - t.rect.y)),
            width: Math.round(box.width),
            height: Math.round(box.height),
          },
        };
      }),
      ink: sess.ink.map(s => ({
        id: s.id,
        points: res.inkPoints.get(s.id) ?? s.points,
      })),
    }, sess.mode === 'rotate' ? 'Rotate Objects' : 'Resize Objects');
  }

  const worksheetNode = (
    <div
      className="worksheet"
      style={outlineMeta.hasOutline ? {
        gridColumn: outlineMeta.row.maxLevel > 0 ? 2 : 1,
        gridRow: outlineMeta.column.maxLevel > 0 ? 2 : 1,
      } : undefined}
    >
      <div ref={scroll} className="worksheet-scroll" role="grid" aria-label={sheet.name} data-row-header={left}
        data-spill-range={activeSpillRange}
        data-copy-range={copyRangeLabel}
        data-paint-active={props.paintActive ? 'true' : undefined}
        data-formula-highlights={props.formulaHighlights?.length || undefined}
        aria-rowcount={worksheetViewport.rows} aria-colcount={worksheetViewport.columns}
        aria-multiselectable="true" aria-activedescendant={cellId(selection.anchor)} tabIndex={0}
        aria-describedby={id + '-help'} onBlur={() => { exitOnTab.current = false; }}
        onScroll={handleScroll} onKeyDown={keyDown}
        onMouseDown={event => { handleScrollbarArrowDown(event); }}
        onPointerDown={event => { if (event.button === 0) pointerHeld.current = true; handleScrollbarArrowDown(event); pointerDown(event); }} onPointerMove={pointerMove}
        onPointerLeave={event => {
          if (!resize.current) event.currentTarget.style.cursor = '';
          setHoveredCommentCoord(undefined);
          setHoveredHyperlinkCoord(undefined);
          setHoveredPivotCoord(undefined);
        }}
        onCopy={event => props.onClipboard(event, 'copy')} onCut={event => props.onClipboard(event, 'cut')}
        onPaste={event => props.onClipboard(event, 'paste')}
        onContextMenu={event => {
          const bounds = event.currentTarget.getBoundingClientRect();
          const x = event.clientX - bounds.left, y = event.clientY - bounds.top;
          const header = headerAt(x, y, false);
          const point = !header && x >= left && y >= top && pointAt(x, y, 'cells');
          if (!header && !point) return;
          event.preventDefault();
          if (point && !areas.some(area => includes(area, point)) && !onSelection(singleSelection(point))) return;
          props.onStructureMenu(event.clientX, event.clientY, header?.axis, header?.track.index, point || undefined);
        }}
        onDoubleClick={event => {
          const node = event.currentTarget;
          const bounds = node.getBoundingClientRect();
          const x = event.clientX - bounds.left, y = event.clientY - bounds.top;
          const header = headerAt(x, y, true);
          if (header) {
            props.onHeaderFit(header.axis, header.track.index);
            return;
          }
          if (!props.referenceArea && !props.borderTool && x >= left && y >= top && x < node.clientWidth && y < node.clientHeight) {
            if (props.auditArrows?.length && props.onAuditJump && props.document) {
              const badges = computeCrossSheetBadges({
                sheetId: sheet.id,
                arrows: props.auditArrows,
                rowAxis: rows,
                columnAxis: columns,
                view,
                scale,
                left,
                top,
              });
              const hit = badges.find(badge =>
                x >= badge.x - 4 && x <= badge.x + badge.width + 4 &&
                y >= badge.y - 4 && y <= badge.y + badge.height + 4,
              );
              if (hit) {
                const links: CrossSheetLink[] = [];
                const seen = new Set<string>();
                for (const arrow of hit.arrows) {
                  for (const link of resolveCrossSheetLinksForArrow(props.document, arrow)) {
                    const key = `${link.sheetId}:${link.top}:${link.left}:${link.bottom}:${link.right}`;
                    if (!seen.has(key)) {
                      seen.add(key);
                      links.push(link);
                    }
                  }
                }
                if (links.length > 0) {
                  props.onAuditJump(links);
                  return;
                }
              }
            }
            const point = pointAt(x, y, 'cells');
            if (point) {
              if (props.onPivotDrillDown?.({ sheetId: sheet.id, row: point.row, column: point.column })) return;
              props.onEdit();
            }
          }
        }}
        onPointerUp={event => { pointerHeld.current = false; endDrag(event); scheduleShrink(); }}
        onPointerCancel={event => { pointerHeld.current = false; endDrag(event); scheduleShrink(); }}
        onLostPointerCapture={event => { pointerHeld.current = false; endDrag(event); scheduleShrink(); }}>
        <div ref={spacerRef} aria-hidden="true" className="worksheet-spacer" style={{ width: scrollSpacer(scrollContentWidth, left), height: scrollSpacer(scrollContentHeight, top) }} />
        <div className="worksheet-projection">
          {(sortProjectedRows ? [...projected].sort(([a], [b]) => a - b) : [...projected]).filter(([, indexes]) => indexes.length > 0).map(([row, indexes]) => {
            let selectedColumn = -1;
            let rowAreas: readonly Area[] | undefined;
            if (areas.length === 1) {
              const area = areas[0]!;
              if (row >= area.top && row <= area.bottom) {
                selectedColumn = area.left === area.right ? area.left : -2;
                if (selectedColumn === -2) rowAreas = areas;
              }
            } else if (areas.some(area => row >= area.top && row <= area.bottom)) {
              selectedColumn = -2;
              rowAreas = areas;
            }
            return <ProjectedRow key={row} row={row} columns={indexes} sheet={sheet} showFormulas={showFormulas}
              separator={separator} staleCells={staleCells} calculatingCells={calculatingCells}
              conditionalFormats={conditionalFormats} sparklines={sparklines}
              invalidValidationCells={invalidValidationCells} idPrefix={id}
              selectedColumn={selectedColumn} areas={rowAreas} />;
          })}
        </div>
      </div>
      <p className="worksheet-projection" id={id + '-help'}>
        Use arrow keys or Tab to move between cells. Press F2 to edit. Press Escape then Tab to leave the worksheet.
      </p>
      <canvas ref={canvas} aria-hidden="true" className="worksheet-canvas" style={{ width: view.width, height: view.height }} />
      <div
        className="worksheet-figure-layer"
        role="group"
        aria-label="Python Figure placements"
        style={top > 0 || left > 0 ? { clipPath: `inset(${top}px 0px 0px ${left}px)` } : undefined}
      >
        {(props.figures ?? []).map((item, index) => {
          const isDraft = figureDraft?.placementId === item.placement.id;
          const displayPlacement = isDraft
            ? figurePlacementFromRect(item.placement.id, sheet.id, figureDraft.box, rows, columns, scale)
            : item.placement;
          const bounds = figureScreenRect(displayPlacement, rows, columns, scale, view.x, view.y, left, top);
          if (!bounds) return null;
          const image = item.placement.renderedFigure && item.placement.renderedSourceId
            ? item.placement.renderedFigure : item.figure;
          const selected = selectedFigureId === item.placement.id;
          const label = item.label ?? `Figure placement ${index + 1}`;
          return <div key={item.placement.id} className={'figure-placement' + (selected ? ' selected' : '') +
            (props.rangePicking ? ' range-picking' : '')} role="group" aria-label={label}
            style={{ transform: `translate3d(${bounds.x}px, ${bounds.y}px, 0)`, width: bounds.width, height: bounds.height }}
            onPointerDown={event => {
              if (props.rangePicking || (event.target as HTMLElement).closest('[data-figure-delete]')) return;
              const edge = (event.target as HTMLElement).closest<HTMLElement>('[data-figure-edge]')?.dataset.figureEdge as FigureEdge | undefined;
              beginFigureDrag(event, edge ? 'resize' : 'move', item.ownerId, item.figure, item.placement, edge);
            }}
            onPointerMove={updateFigureDraft} onPointerUp={finishFigureDrag}
            onPointerCancel={cancelFigureDrag} onLostPointerCapture={cancelFigureDrag}>
            <img src={`data:image/png;base64,${image.pngBase64}`} alt={label} draggable={false} />
            {selected && !props.rangePicking && <>
              <button type="button" className="figure-delete" data-figure-delete="true"
                aria-label="Delete figure placement" title="Delete figure placement"
                onPointerDown={event => event.stopPropagation()}
                onClick={event => { event.stopPropagation(); props.onFigureDelete?.(item.placement.id); setSelectedFigureId(undefined); }}>×</button>
              {figureEdges.map(edge => <button key={edge} type="button" className={'figure-handle ' + edge}
                data-figure-edge={edge} aria-label={'Resize figure ' + edge.replace('-', ' ')}
                title={'Resize figure ' + edge.replace('-', ' ')} />)}
            </>}
          </div>;
        })}
        {(() => {
          const pending = props.pendingFigure;
          if (!pending) return null;
          const cursorBox = figureCursor?.ownerId === pending.ownerId
            ? { x: figureCursor.x, y: figureCursor.y, width: 480,
              height: 480 * pending.figure.height / Math.max(1, pending.figure.width) }
            : undefined;
          const activeBox = figureDraft?.ownerId === pending.ownerId && !figureDraft.placementId
            ? figureDraft.box : cursorBox;
          const draftPlacement = activeBox && figurePlacementFromRect('figure-preview', sheet.id, activeBox, rows, columns, scale);
          const preview = draftPlacement && figureScreenRect(draftPlacement, rows, columns, scale, view.x, view.y, left, top);
          return <>
            {preview && <div aria-hidden="true" className="figure-placement-preview" style={{
              transform: `translate3d(${preview.x}px, ${preview.y}px, 0)`, width: preview.width, height: preview.height,
            }}><img src={`data:image/png;base64,${pending.figure.pngBase64}`} alt="" /></div>}
            <div className="figure-placement-capture" aria-label="Place Python Figure on worksheet"
              style={{ left, top, width: bodyWidth, height: bodyHeight }}
              onPointerDown={event => {
                if (event.button !== 0 || !event.isPrimary) return;
                beginFigureDrag(event, 'place', pending.ownerId, pending.figure);
              }}
              onPointerMove={event => {
                if (figureDrag.current) updateFigureDraft(event);
                else setFigureCursor({ ownerId: pending.ownerId, ...figurePoint(event.clientX, event.clientY) });
              }}
              onPointerUp={finishFigureDrag} onPointerCancel={cancelFigureDrag}
              onLostPointerCapture={cancelFigureDrag} onPointerLeave={() => { if (!figureDrag.current) setFigureCursor(undefined); }} />
          </>;
        })()}
      </div>
      {((props.charts && props.charts.length > 0) || props.chartRangeHandle || (props.drawings && props.drawings.length > 0) || (props.slicers && props.slicers.length > 0) || (props.timelines && props.timelines.length > 0) || drawPreview || marqueePreview || (props.inkActiveTool !== undefined && props.inkActiveTool !== 'select') || (props.inkStrokes !== undefined && props.inkStrokes.length > 0)) && (
        <div
          ref={floatingLayerRef}
          className="worksheet-floating-layer"
          style={{
            ...(objectsLocked ? { pointerEvents: 'none' } : {}),
            ...(view.width > 0 && view.height > 0
              ? { right: 'auto', bottom: 'auto', width: view.width, height: view.height }
              : {}),
            ...(top > 0 || left > 0 ? { clipPath: `inset(${top}px 0px 0px ${left}px)` } : {}),
          }}
        >
          {props.document && props.slicers && props.slicers.length > 0 && props.slicers.map(slicer => {
            const trackRow = rows.trackAtOrAfter(slicer.anchor.row);
            const trackCol = columns.trackAtOrAfter(slicer.anchor.column);
            if (!trackRow || !trackCol) return null;
            const sBox = floatingPreview?.slicerBoxes?.get(slicer.id);
            const sLeft = sBox ? toFloatingScreenX(sBox.x) : left + (trackCol.start - view.x) + (slicer.anchor.offsetX ?? 0) * scale;
            const sTop = sBox ? toFloatingScreenY(sBox.y) : top + (trackRow.start - view.y) + (slicer.anchor.offsetY ?? 0) * scale;
            return (
              <SlicerOverlayItem
                key={slicer.id}
                slicer={slicer}
                document={props.document!}
                customSortLists={props.customSortLists}
                left={sLeft}
                top={sTop}
                scale={scale}
                selected={selectedSlicerSet.has(slicer.id)}
                boxOverride={sBox ? { width: sBox.width, height: sBox.height } : undefined}
                suppressSelectionChrome={Boolean(props.isSingleMixedGroup)}
                canGroup={Boolean(props.canGroupDrawings)}
                canRegroup={Boolean(props.canRegroupDrawings)}
                canUngroup={Boolean(props.canUngroupDrawings)}
                hasClipboardFloating={Boolean(props.hasClipboardFloating)}
                onGroup={props.onGroupFloating}
                onRegroup={props.onRegroupFloating}
                onUngroup={props.onUngroupFloating}
                onCut={props.onCutFloating}
                onCopy={props.onCopyFloating}
                onPaste={props.onPasteFloating}
                onDragFloatingMove={multiFloatingSelected ? handleDragFloatingMove : undefined}
                onSelect={(id, additive) => props.onSelectSlicer?.(id, additive)}
                onSetSelection={(id, items) => props.onSetSlicerSelection?.(id, items)}
                onUpdateAnchor={(id, anchor) => props.onUpdateSlicerAnchor?.(id, anchor)}
                {...(props.onUpdateSlicer && { onUpdateSlicer: props.onUpdateSlicer })}
                {...(props.onReorderSlicer && { onReorderSlicer: props.onReorderSlicer })}
                {...(props.onRefreshSlicer && { onRefreshSlicer: props.onRefreshSlicer })}
                onDelete={id => props.onDeleteSlicer?.(id)}
                {...(props.onOpenSlicerReportConnections && { onOpenReportConnections: props.onOpenSlicerReportConnections })}
                {...(props.onOpenSlicerSettings && { onOpenSettings: props.onOpenSlicerSettings })}
                {...(props.onOpenSlicerAltText && { onOpenAltText: props.onOpenSlicerAltText })}
                {...(props.onOpenSlicerSizeProperties && { onOpenSizeProperties: props.onOpenSlicerSizeProperties })}
              />
            );
          })}
          {props.document && props.timelines && props.timelines.length > 0 && props.timelines.map(timeline => {
            const trackRow = rows.trackAtOrAfter(timeline.anchor.row);
            const trackCol = columns.trackAtOrAfter(timeline.anchor.column);
            if (!trackRow || !trackCol) return null;
            const tBox = floatingPreview?.timelineBoxes?.get(timeline.id);
            const tLeft = tBox ? toFloatingScreenX(tBox.x) : left + (trackCol.start - view.x) + (timeline.anchor.offsetX ?? 0) * scale;
            const tTop = tBox ? toFloatingScreenY(tBox.y) : top + (trackRow.start - view.y) + (timeline.anchor.offsetY ?? 0) * scale;
            return (
              <TimelineOverlayItem
                key={timeline.id}
                timeline={timeline}
                document={props.document!}
                left={tLeft}
                top={tTop}
                scale={scale}
                selected={selectedTimelineSet.has(timeline.id)}
                boxOverride={tBox ? { width: tBox.width, height: tBox.height } : undefined}
                suppressSelectionChrome={Boolean(props.isSingleMixedGroup)}
                canGroup={Boolean(props.canGroupDrawings)}
                canRegroup={Boolean(props.canRegroupDrawings)}
                canUngroup={Boolean(props.canUngroupDrawings)}
                hasClipboardFloating={Boolean(props.hasClipboardFloating)}
                onGroup={props.onGroupFloating}
                onRegroup={props.onRegroupFloating}
                onUngroup={props.onUngroupFloating}
                onCut={props.onCutFloating}
                onCopy={props.onCopyFloating}
                onPaste={props.onPasteFloating}
                onDragFloatingMove={multiFloatingSelected ? handleDragFloatingMove : undefined}
                onSelect={(id, additive) => props.onSelectTimeline?.(id, additive)}
                onSetRange={(id, start, end) => props.onSetTimelineRange?.(id, start, end)}
                onUpdateAnchor={(id, anchor) => props.onUpdateTimelineAnchor?.(id, anchor)}
                {...(props.onUpdateTimeline && { onUpdateTimeline: props.onUpdateTimeline })}
                {...(props.onReorderTimeline && { onReorderTimeline: props.onReorderTimeline })}
                {...(props.onRefreshTimeline && { onRefreshTimeline: props.onRefreshTimeline })}
                onDelete={id => props.onDeleteTimeline?.(id)}
                {...(props.onOpenTimelineReportConnections && { onOpenReportConnections: props.onOpenTimelineReportConnections })}
                {...(props.onOpenTimelineAltText && { onOpenAltText: props.onOpenTimelineAltText })}
                {...(props.onOpenTimelineSizeProperties && { onOpenSizeProperties: props.onOpenTimelineSizeProperties })}
              />
            );
          })}
          {((props.charts && props.charts.length > 0) || props.chartRangeHandle) && (
            <ChartOverlay
              workbook={props.document}
              charts={props.charts ?? []}
              selectedChartIds={selectedChartIds}
              selectedElement={props.selectedChartElement}
              rangePicking={!!props.rangePicking || !!props.pendingDrawTool || objectsLocked}
              canGroup={!!props.canGroupDrawings}
              canRegroup={!!props.canRegroupDrawings}
              canUngroup={!!props.canUngroupDrawings}
              hasClipboardFloating={!!props.hasClipboardFloating}
              suppressSelectionChrome={Boolean(props.isMixedSelection || selectedChartIds.length > 1)}
              chartBoxOverrides={floatingPreview?.chartBoxes}
              rows={rows}
              columns={columns}
              scale={scale}
              scrollX={view.x}
              scrollY={view.y}
              headerLeft={left}
              headerTop={top}
              scrollContainer={() => scroll.current}
              scrollOrigin={scrollOrigin}
              cellBounds={cellBounds}
              pointAt={(x, y) => pointAt(x, y, 'cells')}
              chartRangeHandle={props.chartRangeHandle}
              onSelectChart={props.onSelectChart}
              onSelectElement={props.onSelectChartElement}
              onChartPlacement={props.onChartPlacement}
              onUpdateChart={props.onUpdateChart}
              onReorderChart={props.onReorderChart}
              onGroup={props.onGroupFloating ?? props.onGroupDrawings}
              onRegroup={props.onRegroupFloating ?? props.onRegroupDrawings}
              onUngroup={props.onUngroupFloating ?? props.onUngroupDrawings}
              onCutChart={props.onCutChart}
              onCopyChart={props.onCopyChart}
              onPasteFloating={props.onPasteFloating}
              onMixedContextMenu={props.isMixedSelection ? (x, y) => setMixedContextMenu({ x, y }) : undefined}
              onDragFloatingMove={multiFloatingSelected ? handleDragFloatingMove : undefined}
              onChartDelete={props.onChartDelete}
              onResetToStyle={props.onResetChartToStyle}
              onOpenSelectData={props.onOpenSelectData}
              onOpenChangeChartType={props.onOpenChangeChartType}
              onOpenMoveChart={props.onOpenMoveChart}
              onOpenAltText={props.onOpenChartAltText}
              onOpenFormatPane={props.onOpenFormatChartPane}
              onPivotFilter={props.onPivotFilter}
              onFocusGrid={focus}
            />
          )}
          {props.drawings && props.drawings.length > 0 && (
            <DrawingOverlay
              drawings={props.drawings}
              media={props.media ?? []}
              merges={sheet.merges}
              activeCell={selection.anchor}
              selectedDrawingIds={props.selectedDrawingIds ?? []}
              cropMode={!!props.drawingCropMode}
              {...(props.editPointsDrawingId !== undefined && { editPointsDrawingId: props.editPointsDrawingId })}
              {...(props.onExitEditPoints && { onExitEditPoints: props.onExitEditPoints })}
              {...(props.autoEditDrawingId !== undefined && { autoEditDrawingId: props.autoEditDrawingId })}
              {...(props.onConsumedAutoEdit && { onConsumedAutoEdit: props.onConsumedAutoEdit })}
              snapToGrid={!!props.drawingSnapToGrid}
              snapToShape={!!props.drawingSnapToShape}
              canGroup={!!props.canGroupDrawings}
              canRegroup={!!props.canRegroupDrawings}
              canUngroup={!!props.canUngroupDrawings}
              hasClipboardDrawing={!!(props.hasClipboardFloating ?? props.hasClipboardDrawing)}
              suppressGroupFrame={Boolean(props.isSingleMixedGroup)}
              drawingBoxOverrides={floatingPreview?.drawingBoxes}
              drawingRotationOverrides={floatingPreview?.drawingRotations}
              rangePicking={!!props.rangePicking || !!props.pendingDrawTool || objectsLocked}
              rows={rows}
              columns={columns}
              scale={scale}
              scrollX={view.x}
              scrollY={view.y}
              headerLeft={left}
              headerTop={top}
              scrollContainer={() => scroll.current}
              scrollOrigin={scrollOrigin}
              onSelectDrawing={(id, additive) => props.onSelectDrawing?.(id, additive)}
              onToggleCropMode={next => props.onToggleDrawingCropMode?.(next)}
              onUpdatePlacement={(id, patch) => props.onDrawingPlacement?.(id, patch)}
              onUpdateDrawingsPlacement={updates => props.onUpdateDrawingsPlacement?.(updates)}
              onUpdateStyle={(id, patch) => props.onUpdatePictureStyle?.(id, patch)}
              onUpdateShapeStyle={(id, patch) => props.onUpdateShapeStyle?.(id, patch)}
              onUpdateShapeText={(id, text) => props.onUpdateShapeText?.(id, text)}
              {...(props.onShapeTextSelectionChange && { onShapeTextSelectionChange: props.onShapeTextSelectionChange })}
              onUpdateConnector={(id, patch) => props.onUpdateConnector?.(id, patch)}
              onResetPicture={(id, resetSize) => props.onResetPicture?.(id, resetSize)}
              onReorderDrawing={(id, action) => props.onReorderDrawing?.(id, action)}
              onSetPictureInCell={(id, inCell) => props.onSetPictureInCell?.(id, inCell)}
              onChangePictureFile={(id, file) => props.onChangePictureFile?.(id, file)}
              onGroupDrawings={() => (props.onGroupFloating ?? props.onGroupDrawings)?.()}
              onRegroupDrawings={() => (props.onRegroupFloating ?? props.onRegroupDrawings)?.()}
              onUngroupDrawings={() => (props.onUngroupFloating ?? props.onUngroupDrawings)?.()}
              onCopyDrawing={id => props.onCopyDrawing?.(id)}
              onCutDrawing={id => props.onCutDrawing?.(id)}
              onPasteDrawing={() => (props.onPasteFloating ?? props.onPasteDrawing)?.()}
              onDuplicateDrawing={id => props.onDuplicateDrawing?.(id)}
              onDeleteDrawing={id => props.onDeleteDrawing?.(id)}
              onDeleteDrawings={ids => props.onDeleteDrawings?.(ids)}
              onOpenAltText={id => props.onOpenPictureAltText?.(id)}
              onOpenFormatPane={(id, category, section) => props.onOpenPictureFormatPane?.(id, category, section)}
              onEditPoints={id => props.onEditPoints?.(id)}
              onOpenDrawingHyperlink={id => props.onOpenDrawingHyperlink?.(id)}
              onActivateDrawingHyperlink={id => props.onActivateDrawingHyperlink?.(id)}
              onRemoveDrawingHyperlink={id => props.onRemoveDrawingHyperlink?.(id)}
              onSetDefaultShape={props.onSetDefaultShape}
              onOpenFormatShapePane={(id, category, section) => props.onOpenShapeFormatPane?.(id, category, section)}
              onMixedContextMenu={props.isMixedSelection ? (x, y) => setMixedContextMenu({ x, y }) : undefined}
              onDragFloatingMove={multiFloatingSelected ? handleDragFloatingMove : undefined}
              onFocusGrid={focus}
            />
          )}
          {!props.inkHidden && ((props.inkActiveTool && props.inkActiveTool !== 'select') || (props.inkStrokes && props.inkStrokes.length > 0)) && props.inkActivePenSlot && (
            <InkOverlay
              strokes={props.inkStrokes ?? []}
              activeTool={props.inkActiveTool ?? 'select'}
              activePenSlot={props.inkActivePenSlot}
              selectedInkIds={props.selectedInkIds ?? []}
              hasClipboardInk={!!(props.hasClipboardFloating ?? props.hasClipboardInk)}
              inkPointsOverrides={floatingPreview?.inkPoints}
              suppressSelectionBox={Boolean(props.isSingleMixedGroup)}
              rangePicking={!!props.rangePicking || !!props.pendingDrawTool || objectsLocked}
              rows={rows}
              columns={columns}
              scale={scale}
              scrollX={view.x}
              scrollY={view.y}
              headerLeft={left}
              headerTop={top}
              bodyWidth={bodyWidth}
              bodyHeight={bodyHeight}
              scrollContainer={() => scroll.current}
              scrollOrigin={scrollOrigin}
              onSelectInk={(ids, additive) => props.onSelectInk?.(ids, additive)}
              onCommitStroke={pts => props.onCommitInkStroke?.(pts)}
              onEraseStrokes={ids => props.onEraseInkStrokes?.(ids)}
              onUpdateStrokes={(updates, label) => props.onUpdateInkStrokes?.(updates, label)}
              onReorderInk={(ids, action) => props.onReorderInk?.(ids, action)}
              onGroupInk={ids => props.onGroupInk?.(ids)}
              onUngroupInk={ids => props.onUngroupInk?.(ids)}
              onCopyInk={ids => props.onCopyInk?.(ids)}
              onCutInk={ids => props.onCutInk?.(ids)}
              onPasteInk={() => (props.onPasteFloating ?? props.onPasteInk)?.()}
              onDuplicateInk={ids => props.onDuplicateInk?.(ids)}
              onDeleteInk={ids => props.onDeleteInk?.(ids)}
              onOpenFormatInkPane={(cat, sec) => props.onOpenFormatInkPane?.(cat, sec)}
              onExitDrawTool={() => props.onExitInkTool?.()}
              onMixedContextMenu={props.isMixedSelection ? (x, y) => setMixedContextMenu({ x, y }) : undefined}
              onDragFloatingMove={multiFloatingSelected ? handleDragFloatingMove : undefined}
              onFocusGrid={focus}
            />
          )}
          {props.isSingleMixedGroup && !props.rangePicking && !props.pendingDrawTool && (() => {
            const screenRects: FigureRect[] = [];
            for (const c of selectedChartsOnSheet) {
              const box = floatingPreview?.chartBoxes?.get(c.id);
              const pl = box ? { ...c.placement, ...chartPlacementFromRect(box, rows, columns, scale) } : c.placement;
              const sr = chartScreenRect(pl, rows, columns, scale, view.x, view.y, left, top);
              if (sr) screenRects.push(sr);
            }
            for (const d of selectedDrawingsOnSheet) {
              const box = floatingPreview?.drawingBoxes?.get(d.id);
              const pl = box ? { ...d.placement, ...drawingPlacementFromRect(box, rows, columns, scale) } : d.placement;
              const sr = drawingScreenRect(pl, rows, columns, scale, view.x, view.y, left, top);
              if (sr) screenRects.push(sr);
            }
            const renderedInkList = selectedInkOnSheet.map(s => {
              const pts = floatingPreview?.inkPoints?.get(s.id);
              return pts ? { ...s, points: pts } : s;
            });
            const inkBox = inkSelectionBounds(renderedInkList);
            if (inkBox) {
              const x1 = toFloatingScreenX(inkBox.x);
              const y1 = toFloatingScreenY(inkBox.y);
              const x2 = toFloatingScreenX(inkBox.x + inkBox.width);
              const y2 = toFloatingScreenY(inkBox.y + inkBox.height);
              screenRects.push({ x: x1, y: y1, width: Math.max(8, x2 - x1), height: Math.max(8, y2 - y1) });
            }
            for (const sl of selectedSlicersOnSheet) {
              const box = floatingPreview?.slicerBoxes?.get(sl.id) ?? anchorToLogicalRect(sl.anchor);
              if (box) {
                const x1 = toFloatingScreenX(box.x);
                const y1 = toFloatingScreenY(box.y);
                screenRects.push({ x: x1, y: y1, width: Math.max(8, box.width * scale), height: Math.max(8, box.height * scale) });
              }
            }
            for (const tl of selectedTimelinesOnSheet) {
              const box = floatingPreview?.timelineBoxes?.get(tl.id) ?? anchorToLogicalRect(tl.anchor);
              if (box) {
                const x1 = toFloatingScreenX(box.x);
                const y1 = toFloatingScreenY(box.y);
                screenRects.push({ x: x1, y: y1, width: Math.max(8, box.width * scale), height: Math.max(8, box.height * scale) });
              }
            }
            if (screenRects.length < 2) return null;
            const minX = Math.min(...screenRects.map(r => r.x));
            const minY = Math.min(...screenRects.map(r => r.y));
            const maxR = Math.max(...screenRects.map(r => r.x + r.width));
            const maxB = Math.max(...screenRects.map(r => r.y + r.height));
            const groupScreen: FigureRect = { x: minX, y: minY, width: maxR - minX, height: maxB - minY };
            const maxZ = Math.max(
              ...selectedChartsOnSheet.map(c => 10 + (c.placement.zIndex ?? 0)),
              ...selectedDrawingsOnSheet.map(d => 10 + (d.placement.zIndex ?? 0)),
              ...selectedInkOnSheet.map(s => 10 + (s.zIndex ?? 0)),
              ...selectedSlicersOnSheet.map(s => 10 + (s.zIndex ?? 0)),
              ...selectedTimelinesOnSheet.map(t => 10 + (t.zIndex ?? 0)),
            );
            const beginGroupHandle = (
              event: PointerEvent<HTMLButtonElement>,
              mode: 'resize' | 'rotate',
              edge?: 'left' | 'top' | 'right' | 'bottom' | 'top-left' | 'top-right' | 'bottom-right' | 'bottom-left',
            ) => {
              if (event.button !== 0 || !event.isPrimary) return;
              event.preventDefault();
              event.stopPropagation();
              const dLogical = selectedDrawingsOnSheet
                .map(item => ({ item, rect: drawingLogicalRect(item.placement, rows, columns, scale), initialRotation: item.placement.rotation ?? 0 }))
                .filter((e): e is { readonly item: DrawingObject; readonly rect: FigureRect; readonly initialRotation: number } => e.rect !== undefined);
              const cLogical = selectedChartsOnSheet
                .map(item => ({ item, rect: chartLogicalRect(item.placement, rows, columns, scale) }))
                .filter((e): e is { readonly item: ChartDocument; readonly rect: FigureRect } => e.rect !== undefined);
              const sLogical = selectedSlicersOnSheet
                .map(item => ({ item, rect: anchorToLogicalRect(item.anchor) }))
                .filter((e): e is { readonly item: SlicerDocument; readonly rect: FigureRect } => e.rect !== undefined);
              const tLogical = selectedTimelinesOnSheet
                .map(item => ({ item, rect: anchorToLogicalRect(item.anchor) }))
                .filter((e): e is { readonly item: TimelineDocument; readonly rect: FigureRect } => e.rect !== undefined);
              const iLogical = inkSelectionBounds(selectedInkOnSheet);
              const lRects: FigureRect[] = [
                ...dLogical.map(e => e.rect),
                ...cLogical.map(e => e.rect),
                ...sLogical.map(e => e.rect),
                ...tLogical.map(e => e.rect),
                ...(iLogical ? [iLogical] : []),
              ];
              if (lRects.length === 0) return;
              const lMinX = Math.min(...lRects.map(r => r.x));
              const lMinY = Math.min(...lRects.map(r => r.y));
              const lMaxR = Math.max(...lRects.map(r => r.x + r.width));
              const lMaxB = Math.max(...lRects.map(r => r.y + r.height));
              const node = scroll.current;
              const nodeBounds = node?.getBoundingClientRect();
              const origin = node ? scrollOrigin(node) : { x: view.x, y: view.y };
              const startLogical = nodeBounds
                ? {
                    x: logicalPoint(event.clientX - nodeBounds.left, left, columns, origin.x, scale),
                    y: logicalPoint(event.clientY - nodeBounds.top, top, rows, origin.y, scale),
                  }
                : { x: lMinX, y: lMinY };
              const frameEl = event.currentTarget.parentElement;
              const frameBounds = frameEl?.getBoundingClientRect();
              const centerClient = frameBounds
                ? { x: frameBounds.left + frameBounds.width / 2, y: frameBounds.top + frameBounds.height / 2 }
                : { x: event.clientX, y: event.clientY };
              mixedGroupDragRef.current = {
                pointerId: event.pointerId,
                mode,
                ...(edge && { edge }),
                startLogical,
                startGroupBox: { x: lMinX, y: lMinY, width: Math.max(24, lMaxR - lMinX), height: Math.max(24, lMaxB - lMinY) },
                centerClient,
                drawings: dLogical,
                charts: cLogical,
                slicers: sLogical,
                timelines: tLogical,
                ink: selectedInkOnSheet,
              };
              event.currentTarget.setPointerCapture(event.pointerId);
            };
            const groupEdges: readonly ('top-left' | 'top' | 'top-right' | 'right' | 'bottom-right' | 'bottom' | 'bottom-left' | 'left')[] = [
              'top-left', 'top', 'top-right', 'right', 'bottom-right', 'bottom', 'bottom-left', 'left',
            ];
            return (
              <div
                className="drawing-group-frame"
                aria-label="Grouped objects frame"
                style={{
                  transform: `translate3d(${groupScreen.x}px, ${groupScreen.y}px, 0)${floatingPreview?.groupAngle ? ` rotate(${floatingPreview.groupAngle}deg)` : ''}`,
                  width: groupScreen.width,
                  height: groupScreen.height,
                  zIndex: maxZ + 1,
                }}
              >
                {groupEdges.map(edge => (
                  <button
                    key={edge}
                    type="button"
                    className={'figure-handle ' + edge}
                    aria-label={`Resize group ${edge.replace('-', ' ')}`}
                    title={`Resize group ${edge.replace('-', ' ')}`}
                    onPointerDown={event => beginGroupHandle(event, 'resize', edge)}
                    onPointerMove={handleMixedGroupPointerMove}
                    onPointerUp={handleMixedGroupPointerUp}
                    onPointerCancel={handleMixedGroupPointerUp}
                  />
                ))}
                {props.canRotateFloating && (
                  <>
                    <span className="drawing-rotate-stem" aria-hidden="true" />
                    <button
                      type="button"
                      className="drawing-rotate-handle"
                      data-drawing-group-rotate="true"
                      aria-label="Rotate Group"
                      title="Rotate Group (hold Shift for 15° steps)"
                      onPointerDown={event => beginGroupHandle(event, 'rotate')}
                      onPointerMove={handleMixedGroupPointerMove}
                      onPointerUp={handleMixedGroupPointerUp}
                      onPointerCancel={handleMixedGroupPointerUp}
                    >
                      <svg width="12" height="12" viewBox="0 0 16 16" aria-hidden="true">
                        <path
                          d="M12.5 5.5 A5 5 0 1 0 13 9 M10.5 5.5 H13.2 V2.8"
                          fill="none"
                          stroke="currentColor"
                          strokeWidth="1.5"
                          strokeLinecap="round"
                          strokeLinejoin="round"
                        />
                      </svg>
                    </button>
                  </>
                )}
              </div>
            );
          })()}
          {mixedContextMenu && (
            <MixedFloatingContextMenu
              x={mixedContextMenu.x}
              y={mixedContextMenu.y}
              canGroup={!!props.canGroupDrawings}
              canRegroup={!!props.canRegroupDrawings}
              canUngroup={!!props.canUngroupDrawings}
              hasClipboard={!!props.hasClipboardFloating}
              onCut={() => props.onCutFloating?.()}
              onCopy={() => props.onCopyFloating?.()}
              onPaste={() => props.onPasteFloating?.()}
              onGroup={() => (props.onGroupFloating ?? props.onGroupDrawings)?.()}
              onRegroup={() => (props.onRegroupFloating ?? props.onRegroupDrawings)?.()}
              onUngroup={() => (props.onUngroupFloating ?? props.onUngroupDrawings)?.()}
              onReorder={action => props.onReorderFloating?.(action)}
              onDelete={() => props.onDeleteFloating?.()}
              onClose={() => setMixedContextMenu(undefined)}
            />
          )}
          {drawPreview && (
            <div
              className="worksheet-draw-preview"
              aria-hidden="true"
              style={{
                transform: `translate3d(${drawPreview.screenRect.x}px, ${drawPreview.screenRect.y}px, 0)`,
                width: Math.max(1, drawPreview.screenRect.width),
                height: Math.max(1, drawPreview.screenRect.height),
              }}
            >
              <svg
                width="100%"
                height="100%"
                viewBox={`0 0 ${Math.max(1, drawPreview.screenRect.width)} ${Math.max(1, drawPreview.screenRect.height)}`}
                style={{ overflow: 'visible' }}
              >
                {drawPreview.tool.kind === 'connector' ? (
                  <>
                    <defs>
                      <ConnectorArrowMarker id="preview-conn-start" kind={drawPreview.tool.startArrow} color="#5b9bd5" />
                      <ConnectorArrowMarker id="preview-conn-end" kind={drawPreview.tool.endArrow} color="#5b9bd5" />
                    </defs>
                    <path
                      d={buildConnectorSvgPath(
                        drawPreview.tool.routing ?? 'straight',
                        (drawPreview.startPoint?.x ?? 0) * Math.max(1, drawPreview.screenRect.width),
                        (drawPreview.startPoint?.y ?? 0) * Math.max(1, drawPreview.screenRect.height),
                        (drawPreview.endPoint?.x ?? 1) * Math.max(1, drawPreview.screenRect.width),
                        (drawPreview.endPoint?.y ?? 1) * Math.max(1, drawPreview.screenRect.height),
                      )}
                      fill="none"
                      stroke="#5b9bd5"
                      strokeWidth={2}
                      strokeDasharray="4 3"
                      markerStart={drawPreview.tool.startArrow && drawPreview.tool.startArrow !== 'none' ? 'url(#preview-conn-start)' : undefined}
                      markerEnd={drawPreview.tool.endArrow && drawPreview.tool.endArrow !== 'none' ? 'url(#preview-conn-end)' : undefined}
                    />
                  </>
                ) : (
                  buildShapeSvgPaths(
                    drawPreview.tool.preset ?? 'rect',
                    Math.max(1, drawPreview.screenRect.width),
                    Math.max(1, drawPreview.screenRect.height),
                  ).paths.map((seg, idx) => (
                    <path
                      key={idx}
                      d={seg.d}
                      fill={seg.noFill ? 'none' : 'rgba(68, 114, 196, 0.25)'}
                      fillRule={seg.fillRule}
                      stroke="#5b9bd5"
                      strokeWidth={1.5}
                      strokeDasharray="4 3"
                    />
                  ))
                )}
              </svg>
            </div>
          )}
          {marqueePreview && (
            <div
              className="worksheet-marquee-box"
              aria-hidden="true"
              style={{
                transform: `translate3d(${marqueePreview.x}px, ${marqueePreview.y}px, 0)`,
                width: Math.max(1, marqueePreview.width),
                height: Math.max(1, marqueePreview.height),
              }}
            />
          )}
        </div>
      )}
      {guide && <div ref={guideRef} aria-hidden="true" className={'dimension-guide ' + guide.axis}
        style={{ transform: guide.axis === 'row' ? `translate3d(0, ${guide.offset}px, 0)` : `translate3d(${guide.offset}px, 0, 0)` }} />}
      {editRow && editColumn && <div className="inline-editor-layer" style={{
        left, top, width: bodyWidth, height: bodyHeight,
      }}>
        {(() => {
          const clampedLeft = editorLeft < bodyWidth ? Math.min(editorLeft, bodyWidth - editorWidth) : editorLeft;
          const editorMaxWidth = Math.max(editorWidth, bodyWidth - clampedLeft);
          return <div className="inline-cell-editor" style={{
            left: clampedLeft,
            top: editorTop < bodyHeight ? Math.min(editorTop, bodyHeight - editorHeight) : editorTop,
            minWidth: editorWidth, maxWidth: editorMaxWidth, height: editorHeight,
            fontSize: Math.max(10, (props.defaultFont?.fontSize ? props.defaultFont.fontSize * 4 / 3 : 14) * scale),
            ...(props.defaultFont?.fontFamily ? { fontFamily: `"${props.defaultFont.fontFamily.replace(/["\\]/gu, '\\$&')}", sans-serif` } : {}),
          }}>{props.editor?.input}</div>;
        })()}
      </div>}
      {!props.rangePicking && filterControls().map(control => <button
        key={control.row + '-' + control.column}
        type="button"
        className={'filter-button' + (control.active ? ' filter-active' : '')}
        aria-label={'Filter ' + control.label}
        title={'Filter ' + control.label}
        data-sort={control.sort ? (control.sort.ascending ? 'asc' : 'desc') : undefined}
        style={{ transform: `translate3d(${control.left}px, ${control.top}px, 0)`, width: control.width, height: control.height }}
        onClick={event => {
          const bounds = event.currentTarget.getBoundingClientRect();
          props.onFilter?.(control.row, control.column, bounds.left, bounds.bottom);
        }}
      >
        <svg width={12 * scale} height={12 * scale} viewBox="0 0 16 16" aria-hidden="true">
          {control.sort && <path d={control.sort.ascending ? 'M2 13 V3 M.5 6 L2 4.5 L3.5 6' : 'M2 3 V13 M.5 10 L2 11.5 L3.5 10'}
            fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />}
          <path d={control.sort ? 'M6 3 H15 V4.5 L11 8 V12.5 H8 V8 L6 4.5 Z' : 'M5 3 H15 V4.5 L11 8 V12.5 H8 V8 L5 4.5 Z'}
            fill={control.active ? 'var(--accent)' : 'currentColor'} stroke="none" />
        </svg>
      </button>)}
      {!props.rangePicking && (props.pivotOverlays ?? []).flatMap(overlay => [
        ...overlay.toggles.map(toggle => {
          const bounds = cellBounds(toggle.row, toggle.column);
          if (!bounds) return null;
          const size = Math.max(11, Math.min(13 * scale, bounds.width - 4, bounds.height - 4));
          const btnLeft = bounds.left + 3 * scale + toggle.level * 19 * scale;
          const btnTop = bounds.top + (bounds.height - size) / 2;
          if (btnLeft < left || btnLeft + size > view.width || btnTop < top || btnTop + size > view.height) return null;
          return (
            <button
              key={`pt-${overlay.pivotId}-${toggle.row}-${toggle.column}-${toggle.key}`}
              type="button"
              className="pivot-toggle-button"
              aria-label={(toggle.collapsed ? 'Expand ' : 'Collapse ') + toggle.label}
              aria-expanded={!toggle.collapsed}
              style={{ transform: `translate3d(${btnLeft}px, ${btnTop}px, 0)`, width: size, height: size }}
              onPointerDown={e => e.stopPropagation()}
              onDoubleClick={e => e.stopPropagation()}
              onClick={() => props.onPivotToggle?.(overlay.pivotId, toggle.key)}
            >
              {toggle.collapsed ? '+' : '−'}
            </button>
          );
        }),
        ...overlay.filters.map(flt => {
          const bounds = cellBounds(flt.row, flt.column);
          if (!bounds) return null;
          const intendedWidth = Math.min(bounds.width, (flt.sort ? 27.5 : 18) * scale);
          const controlLeft = bounds.right - intendedWidth;
          const height = bounds.bottom - bounds.top;
          if (intendedWidth < 8 || height < 8) return null;
          if (controlLeft < left || bounds.right > view.width || bounds.top < top || bounds.bottom > view.height) return null;
          return (
            <button
              key={`pf-${overlay.pivotId}-${flt.row}-${flt.column}-${flt.kind}`}
              type="button"
              className={'filter-button pivot-filter-button' + (flt.active ? ' filter-active' : '')}
              aria-label={'Pivot filter ' + flt.label}
              title={'Pivot filter ' + flt.label}
              style={{ transform: `translate3d(${controlLeft}px, ${bounds.top}px, 0)`, width: intendedWidth, height }}
              onPointerDown={e => e.stopPropagation()}
              onDoubleClick={e => e.stopPropagation()}
              onClick={event => {
                const b = event.currentTarget.getBoundingClientRect();
                props.onPivotFilter?.(overlay.pivotId, flt.kind, flt.fieldNames, { x: b.left, y: b.bottom });
              }}
            >
              <svg width={12 * scale} height={12 * scale} viewBox="0 0 16 16" aria-hidden="true">
                {flt.sort && <path d={flt.sort === 'asc' ? 'M2 13 V3 M.5 6 L2 4.5 L3.5 6' : 'M2 3 V13 M.5 10 L2 11.5 L3.5 10'}
                  fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />}
                <path d={flt.sort ? 'M6 3 H15 V4.5 L11 8 V12.5 H8 V8 L6 4.5 Z' : 'M5 3 H15 V4.5 L11 8 V12.5 H8 V8 L5 4.5 Z'}
                  fill={flt.active ? 'var(--accent)' : 'currentColor'} stroke="none" />
              </svg>
            </button>
          );
        }),
      ])}
      {!props.rangePicking && props.workbookView !== 'pageLayout' && !props.borderTool && !props.paintActive && !props.editor &&
        props.onFillHandleDrag && selection.kind === 'cells' && areas.length === 1 && (() => {
        const hideSel = Boolean(
          sheet.protection?.enabled &&
          !sheet.protection.selectLockedCells &&
          !sheet.protection.selectUnlockedCells,
        );
        if (hideSel) return null;
        const area = areas[0]!;
        const onTableCorner = Boolean(props.tables?.some(t =>
          !t.area.invalid &&
          t.area.sheetId === sheet.id &&
          lastRow(t.area) === area.bottom &&
          lastColumn(t.area) === area.right,
        ));
        if (onTableCorner) return null;
        const bounds = cellBounds(area.bottom, area.right);
        if (!bounds) return null;
        if (bounds.right <= left + 4 || bounds.right > view.width + 4 ||
            bounds.bottom <= top + 4 || bounds.bottom > view.height + 4) return null;
        return (
          <div
            className="fill-handle"
            role="presentation"
            data-testid="fill-handle"
            title="Drag to fill (hold Ctrl to toggle copy/series)"
            style={{
              transform: `translate3d(${Math.round(bounds.right - 7)}px, ${Math.round(bounds.bottom - 7)}px, 0)`,
            }}
            onPointerDown={e => onStartFillHandle(e, area)}
          >
            <span className="fill-handle-box" aria-hidden="true" />
          </div>
        );
      })()}
      {fillDragState?.tooltip && (
        <div
          className="fill-handle-tooltip"
          role="status"
          aria-live="off"
          style={{
            left: `${Math.min(Math.max(8, fillDragState.tipX + 14), window.innerWidth - 160)}px`,
            top: `${Math.min(Math.max(8, fillDragState.tipY + 14), window.innerHeight - 32)}px`,
          }}
        >
          {fillDragState.tooltip}
        </div>
      )}
      {!props.rangePicking && props.workbookView !== 'pageLayout' && props.tables?.filter(t => !t.area.invalid && t.area.sheetId === sheet.id).map(table => {
        const lastR = lastRow(table.area);
        const lastC = lastColumn(table.area);
        const bounds = cellBounds(lastR, lastC);
        if (!bounds) return null;
        if (bounds.right <= left + 9 || bounds.right > view.width ||
            bounds.bottom <= top + 9 || bounds.bottom > view.height) return null;
        return (
          <button
            key={table.id}
            type="button"
            className="table-resize-handle"
            aria-label={'Resize table ' + table.name}
            title={'Resize table ' + table.name}
            style={{
              transform: `translate3d(${bounds.right - 9}px, ${bounds.bottom - 9}px, 0)`,
            }}
            onPointerDown={e => onStartResizeHandle(e, table)}
            onKeyDown={e => onHandleKeyDown(e, table)}
          >
            <svg width="9" height="9" viewBox="0 0 9 9">
              <polygon points="0,9 9,0 9,9" fill="var(--accent)" />
            </svg>
          </button>
        );
      })}
      {!props.rangePicking && (() => {
        const activeTable = props.tables?.find(t =>
          !t.area.invalid && t.area.sheetId === sheet.id && tableDesign(t).totalRow &&
          lastRow(t.area) === selection.anchor.row &&
          selection.anchor.column >= t.area.column && selection.anchor.column <= lastColumn(t.area)
        );
        if (!activeTable) return null;
        const bounds = cellBounds(selection.anchor.row, selection.anchor.column);
        if (!bounds) return null;
        const size = Math.min(17 * scale, bounds.height);
        const x = bounds.right + size <= view.width ? bounds.right : bounds.left - size;
        const y = bounds.top + (bounds.height - size) / 2;
        if (x < left || x + size > view.width || y < top || y + size > view.height) return null;
        const cellDoc = findCell(sheet, selection.anchor);
        const currentCode = totalFunction(cellDoc);
        return (
          <TotalRowDropdown
            currentCode={currentCode}
            position={{ x, y, size }}
            onSelect={code => props.onTotalFunction?.(activeTable.id, selection.anchor.column, code)}
          />
        );
      })()}
      {!props.rangePicking && !props.editor && (sheet.comments?.length || props.editingComment?.sheetId === sheet.id) && (
        <CommentOverlay
          sheet={sheet}
          tables={props.tables}
          scale={scale}
          showAllComments={Boolean(props.showAllComments)}
          hoveredCoord={hoveredCommentCoord}
          previewedCoord={props.previewedComment}
          editingComment={props.editingComment}
          defaultAuthor={props.commentAuthor ?? ''}
          cellBounds={cellBounds}
          viewport={{ left, top, width: view.width, height: view.height }}
          onStartEdit={coord => props.onInsertOrEditComment?.(coord)}
          onCommitEdit={(coord, text, geometry) => props.onCommitComment?.(coord, text, geometry)}
          onCancelNewEdit={() => props.onCancelNewComment?.()}
          onMoveResize={(coord, geometry) => props.onMoveResizeComment?.(coord, geometry)}
        />
      )}
      {!props.rangePicking && !props.editor && hoveredHyperlinkCoord && hyperlinkMap && (() => {
        const link = hyperlinkMap.get(cellKey(hoveredHyperlinkCoord));
        if (!link) return null;
        const bounds = cellBounds(hoveredHyperlinkCoord.row, hoveredHyperlinkCoord.column);
        if (!bounds) return null;
        const tooltipLeft = Math.max(left + 4, Math.min(bounds.left, Math.max(left + 4, view.width - 280)));
        const placeAbove = bounds.bottom + 54 > view.height && bounds.top - 54 >= top;
        const tooltipTop = placeAbove ? Math.max(top + 4, bounds.top - 48) : bounds.bottom + 4;
        const tipText = link.tooltip?.trim() ?? '';
        const primaryLine = tipText || link.target || link.location || '';
        return (
          <div
            className="hyperlink-tooltip"
            role="tooltip"
            style={{ left: tooltipLeft, top: tooltipTop }}
          >
            <div className="hyperlink-tooltip-primary">{primaryLine}</div>
            {!tipText && (
              <div className="hyperlink-tooltip-hint">Click once to follow. Click and hold to select this cell.</div>
            )}
          </div>
        );
      })()}
      {!props.rangePicking && !props.editor && !hoveredCommentCoord && !hoveredHyperlinkCoord && hoveredPivotCoord && pivotTooltipMap && (() => {
        const tip = pivotTooltipMap.get(cellKey(hoveredPivotCoord));
        if (!tip) return null;
        const bounds = cellBounds(hoveredPivotCoord.row, hoveredPivotCoord.column);
        if (!bounds) return null;
        const tooltipLeft = Math.max(left + 4, Math.min(bounds.left, Math.max(left + 4, view.width - 260)));
        const estimatedH = 38 + (tip.rowLabel ? 18 : 0) + (tip.colLabel ? 18 : 0);
        const placeAbove = bounds.bottom + estimatedH + 8 > view.height && bounds.top - estimatedH - 8 >= top;
        const tooltipTop = placeAbove ? Math.max(top + 4, bounds.top - estimatedH - 4) : bounds.bottom + 4;
        return (
          <div
            className="pivot-contextual-tooltip"
            role="tooltip"
            style={{ left: tooltipLeft, top: tooltipTop }}
          >
            <div className="pivot-tooltip-title">{tip.title}</div>
            <div>Value: {tip.valueText}</div>
            {tip.rowLabel && <div>Row: {tip.rowLabel}</div>}
            {tip.colLabel && <div>Column: {tip.colLabel}</div>}
          </div>
        );
      })()}
      {!props.rangePicking && !props.editor && (() => {
        const activeRule = findDataValidationAt(sheet, selection.anchor);
        if (!activeRule) return null;
        const activeTotalRow = props.tables?.some(t =>
          !t.area.invalid && t.area.sheetId === sheet.id && tableDesign(t).totalRow &&
          lastRow(t.area) === selection.anchor.row &&
          selection.anchor.column >= t.area.column && selection.anchor.column <= lastColumn(t.area),
        );
        if (activeTotalRow && activeRule.type === 'list') return null;
        const bounds = cellBounds(selection.anchor.row, selection.anchor.column);
        if (!bounds) return null;
        const evalDoc: WorkbookDocument = props.document ?? {
          id: sheet.id,
          formatVersion: 1,
          dateSystem: '1900',
          sheets: [sheet],
          names: [],
        };
        const cellDoc = findCell(sheet, selection.anchor);
        const currentValueText = cellDisplay(
          cellDoc,
          false,
          separator,
          resolvedCellStyle(sheet, selection.anchor, cellDoc)?.numberFormat,
        );
        return (
          <ValidationOverlay
            document={evalDoc}
            sheetId={sheet.id}
            coord={selection.anchor}
            rule={activeRule}
            currentValueText={currentValueText}
            cellRect={{
              left: bounds.left,
              top: bounds.top,
              right: bounds.right,
              bottom: bounds.bottom,
              width: bounds.right - bounds.left,
              height: bounds.bottom - bounds.top,
            }}
            viewport={{ left, top, width: view.width, height: view.height }}
            scale={scale}
            openSignal={validationOpenSignal}
            onSelectValue={value => props.onCommitValidationValue?.(selection.anchor, value)}
            onReturnFocus={() => scroll.current?.focus()}
          />
        );
      })()}
      {!props.rangePicking && !props.editor && props.backgroundErrorChecking !== false && (() => {
        const activeCellDoc = findCell(sheet, selection.anchor);
        if (!activeCellDoc) return null;
        const errKey = `${sheet.id}:${selection.anchor.row}:${selection.anchor.column}`;
        const target = { sheetId: sheet.id, row: selection.anchor.row, column: selection.anchor.column };
        if (activeCellDoc.content.kind === 'formula' && activeCellDoc.cache?.kind === 'error') {
          if (props.ignoredErrors?.get(errKey) === activeCellDoc.content.source) return null;
          const bounds = cellBounds(selection.anchor.row, selection.anchor.column);
          if (!bounds) return null;
          const meta = describeFormulaError(activeCellDoc.cache.value);
          return (
            <CellErrorMenu
              kind="formula"
              target={target}
              formulaSource={activeCellDoc.content.source}
              errorTitle={meta.title}
              anchorBounds={bounds}
              viewport={{ left, top, width: view.width, height: view.height }}
              onShowCalculationSteps={t => props.onEvaluateErrorCell?.(t)}
              onIgnoreError={(t, source) => props.onIgnoreError?.(t, source)}
              onEditInFormulaBar={t => props.onEditErrorInFormulaBar?.(t)}
              onOpenOptions={() => props.onOpenErrorOptions?.()}
            />
          );
        }
        if (activeCellDoc.content.kind === 'text' && activeCellDoc.spillKind !== 'pivot') {
          const parsed = parseNumberStoredAsText(activeCellDoc.content.value, props.numberSeparators);
          if (parsed === undefined) return null;
          const sig = 'text:' + activeCellDoc.content.value;
          if (props.ignoredErrors?.get(errKey) === sig) return null;
          const bounds = cellBounds(selection.anchor.row, selection.anchor.column);
          if (!bounds) return null;
          return (
            <CellErrorMenu
              kind="number-as-text"
              target={target}
              formulaSource={sig}
              errorTitle="Number Stored as Text"
              anchorBounds={bounds}
              viewport={{ left, top, width: view.width, height: view.height }}
              onConvertToNumber={t => props.onConvertTextToNumber?.(t, parsed)}
              onIgnoreError={(t, source) => props.onIgnoreError?.(t, source)}
              onEditInFormulaBar={t => props.onEditErrorInFormulaBar?.(t)}
            />
          );
        }
        return null;
      })()}
    </div>
  );

  if (!outlineMeta.hasOutline) return worksheetNode;

  return (
    <div
      className="worksheet-outline-frame"
      style={{
        gridTemplateColumns: outlineMeta.row.maxLevel > 0
          ? `${outlineMeta.rowGutterWidth}px minmax(0, 1fr)`
          : 'minmax(0, 1fr)',
        gridTemplateRows: outlineMeta.column.maxLevel > 0
          ? `${outlineMeta.colGutterHeight}px minmax(0, 1fr)`
          : 'minmax(0, 1fr)',
      }}
    >
      {outlineMeta.row.maxLevel > 0 && outlineMeta.column.maxLevel > 0 && (
        <OutlineCorner
          rowMaxLevel={outlineMeta.row.maxLevel}
          colMaxLevel={outlineMeta.column.maxLevel}
          rowGutterWidth={outlineMeta.rowGutterWidth}
          colGutterHeight={outlineMeta.colGutterHeight}
          onCollapseToLevel={handleOutlineLevel}
        />
      )}
      {outlineMeta.column.maxLevel > 0 && (
        <div style={{ gridColumn: outlineMeta.row.maxLevel > 0 ? 2 : 1, gridRow: 1, minWidth: 0 }}>
          <OutlineColumnGutter
            meta={outlineMeta.column}
            columnAxis={columns}
            columnTracks={columnTracks}
            left={left}
            bodyWidth={bodyWidth}
            height={outlineMeta.colGutterHeight}
            showLevelButtons={outlineMeta.row.maxLevel === 0}
            onToggleGroup={handleToggleOutline}
            onCollapseToLevel={handleOutlineLevel}
          />
          {marqueePreview && (
            <div
              className="worksheet-marquee-box"
              aria-hidden="true"
              style={{
                transform: `translate3d(${marqueePreview.x}px, ${marqueePreview.y}px, 0)`,
                width: Math.max(1, marqueePreview.width),
                height: Math.max(1, marqueePreview.height),
              }}
            />
          )}
        </div>
      )}
      {outlineMeta.row.maxLevel > 0 && (
        <div style={{ gridColumn: 1, gridRow: outlineMeta.column.maxLevel > 0 ? 2 : 1, minHeight: 0 }}>
          <OutlineRowGutter
            meta={outlineMeta.row}
            rowAxis={rows}
            rowTracks={rowTracks}
            top={top}
            bodyHeight={bodyHeight}
            width={outlineMeta.rowGutterWidth}
            showLevelButtons={outlineMeta.column.maxLevel === 0}
            onToggleGroup={handleToggleOutline}
            onCollapseToLevel={handleOutlineLevel}
          />
          {marqueePreview && (
            <div
              className="worksheet-marquee-box"
              aria-hidden="true"
              style={{
                transform: `translate3d(${marqueePreview.x}px, ${marqueePreview.y}px, 0)`,
                width: Math.max(1, marqueePreview.width),
                height: Math.max(1, marqueePreview.height),
              }}
            />
          )}
        </div>
      )}
      {worksheetNode}
    </div>
  );
}
