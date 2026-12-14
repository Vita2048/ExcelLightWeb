import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type ChangeEvent,
  type CSSProperties,
  type KeyboardEvent,
  type PointerEvent,
} from 'react';
import { createPortal } from 'react-dom';
import type {
  ConnectorObject,
  ConnectorPoint,
  DrawingObject,
  DrawingPlacement,
  MediaAsset,
  PictureCrop,
  PictureObject,
  ShapeObject,
} from '../../core/drawing';
import {
  buildConnectorSvgPath,
  buildShapeSvgPaths,
  getConnectorAdjustmentHandle,
  getShapeAdjustmentHandles,
  normalizeConnectorEndpoints,
  snapConnectorAngle,
  updateConnectorAdjustmentFromPoint,
  updateShapeAdjustmentsFromPoint,
  type ConnectorArrowHead,
  type ShapePreset,
} from '../../core/shape-geometry';
import type { CellExtent, Coordinate, DocumentId } from '../../core/workbook';
import type {
  ConnectorPatch,
  DrawingReorderAction,
  PictureStylePatch,
  ShapeStylePatch,
} from '../../application/drawing-commands';
import {
  drawingLogicalRect,
  drawingPlacementFromRect,
  drawingScreenRect,
  logicalPoint,
  type FigureRect,
} from '../../grid/figure-geometry';
import { clamp, type GridAxis } from '../../grid/grid-geometry';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import { dashArrayFor } from '../charts/chart-chrome';
import {
  BringForwardIcon,
  BringToFrontIcon,
  SendBackwardIcon,
  SendToBackIcon,
} from '../charts/chart-ribbon-icons';
import { buildPictureVisualStyles } from './picture-effects';
import type { FormatPictureCategory, FormatPictureSection } from './FormatPicturePane';

function PictureArtisticSvgFilters() {
  return (
    <svg width="0" height="0" style={{ position: 'absolute', pointerEvents: 'none' }} aria-hidden="true">
      <defs>
        <filter id="pic-fx-sharpen-25">
          <feConvolveMatrix order="3" kernelMatrix="0 -0.5 0 -0.5 3 -0.5 0 -0.5 0" preserveAlpha="true" />
        </filter>
        <filter id="pic-fx-sharpen-50">
          <feConvolveMatrix order="3" kernelMatrix="0 -1 0 -1 5 -1 0 -1 0" preserveAlpha="true" />
        </filter>
        <filter id="pic-fx-pencil-gray">
          <feColorMatrix type="saturate" values="0" />
          <feConvolveMatrix order="3" kernelMatrix="-1 -1 -1 -1 9 -1 -1 -1 -1" preserveAlpha="true" />
        </filter>
        <filter id="pic-fx-paint">
          <feMorphology operator="dilate" radius="1.4" />
        </filter>
        <filter id="pic-fx-mosaic">
          <feFlood x="2" y="2" height="2" width="2" />
          <feComposite width="6" height="6" />
          <feTile result="a" />
          <feComposite in="SourceGraphic" in2="a" operator="in" />
          <feMorphology operator="dilate" radius="2" />
        </filter>
        <filter id="pic-fx-glass">
          <feTurbulence type="fractalNoise" baseFrequency="0.06" numOctaves="2" result="noise" />
          <feDisplacementMap in="SourceGraphic" in2="noise" scale="8" />
        </filter>
        <filter id="pic-fx-cutout">
          <feComponentTransfer>
            <feFuncR type="discrete" tableValues="0 0.35 0.7 1" />
            <feFuncG type="discrete" tableValues="0 0.35 0.7 1" />
            <feFuncB type="discrete" tableValues="0 0.35 0.7 1" />
          </feComponentTransfer>
        </filter>
        <filter id="pic-fx-glow-edges">
          <feConvolveMatrix order="3" kernelMatrix="-1 -1 -1 -1 8 -1 -1 -1 -1" preserveAlpha="true" />
        </filter>
      </defs>
    </svg>
  );
}

type DrawingEdge = 'left' | 'top' | 'right' | 'bottom' | 'top-left' | 'top-right' | 'bottom-right' | 'bottom-left';
const drawingEdges: readonly DrawingEdge[] = [
  'top-left', 'top', 'top-right', 'right', 'bottom-right', 'bottom', 'bottom-left', 'left',
];

type DrawingDragState =
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'move' | 'resize' | 'crop';
      readonly edge?: DrawingEdge;
      readonly start: { readonly x: number; readonly y: number };
      readonly initialRect: FigureRect;
      readonly multiInitialRects?: ReadonlyMap<DocumentId, FigureRect>;
      readonly initialCrop: PictureCrop;
      readonly lockAspect: boolean;
    }
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'rotate';
      readonly center: { readonly x: number; readonly y: number };
      readonly initialRotation: number;
    }
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'connectorEndpoint';
      readonly endpoint: 'start' | 'end';
      readonly fixedLogical: { readonly x: number; readonly y: number };
      readonly initialOther: { readonly x: number; readonly y: number };
    }
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'adjustShape';
      readonly key: 'adj1' | 'adj2';
      readonly preset: ShapePreset;
      readonly centerClient: { readonly x: number; readonly y: number };
      readonly width: number;
      readonly height: number;
      readonly rotation: number;
      readonly initialAdjustments: Readonly<Record<string, number>>;
    }
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'adjustConnector';
      readonly routing: 'straight' | 'elbow' | 'curved';
      readonly x1: number;
      readonly y1: number;
      readonly x2: number;
      readonly y2: number;
      readonly initialAdjustments: Readonly<Record<string, number>>;
    }
  | {
      readonly pointerId: number;
      readonly mode: 'groupRotate';
      readonly centerClient: { readonly x: number; readonly y: number };
      readonly centerLogical: { readonly x: number; readonly y: number };
      readonly members: readonly {
        readonly id: DocumentId;
        readonly rect: FigureRect;
        readonly initialRotation: number;
      }[];
    };

function snapToOtherEdges(
  value: number,
  size: number,
  candidates: readonly { readonly start: number; readonly end: number }[],
  threshold = 6,
): number {
  let bestDist = threshold;
  let snapped = value;
  for (const target of candidates) {
    for (const candidateVal of [target.start, target.end]) {
      const dStart = Math.abs(value - candidateVal);
      if (dStart < bestDist) {
        bestDist = dStart;
        snapped = candidateVal;
      }
      const dEnd = Math.abs(value + size - candidateVal);
      if (dEnd < bestDist) {
        bestDist = dEnd;
        snapped = candidateVal - size;
      }
    }
  }
  return snapped;
}

type DrawingContextIconKind =
  | 'cut'
  | 'copy'
  | 'paste'
  | 'editText'
  | 'inCell'
  | 'change'
  | 'group'
  | 'regroup'
  | 'ungroup'
  | 'bringToFront'
  | 'bringForward'
  | 'sendToBack'
  | 'sendBackward'
  | 'save'
  | 'altText'
  | 'size'
  | 'format'
  | 'delete';

function DrawingContextIcon({ kind }: { readonly kind: DrawingContextIconKind }) {
  if (kind === 'bringToFront') return <BringToFrontIcon size={16} />;
  if (kind === 'bringForward') return <BringForwardIcon size={16} />;
  if (kind === 'sendToBack') return <SendToBackIcon size={16} />;
  if (kind === 'sendBackward') return <SendBackwardIcon size={16} />;

  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      {kind === 'cut' && (
        <path d="M6 6 L18 18 M18 6 L6 18 M6 19 A2 2 0 1 0 6 15 A2 2 0 1 0 6 19 M18 19 A2 2 0 1 0 18 15 A2 2 0 1 0 18 19" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
      )}
      {kind === 'copy' && (
        <>
          <rect x="8" y="8" width="11" height="12" rx="1.2" fill="none" stroke="currentColor" strokeWidth="1.5" />
          <path d="M5 15 V5 H15" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
        </>
      )}
      {kind === 'paste' && (
        <>
          <rect x="5" y="6" width="14" height="15" rx="1.5" fill="none" stroke="currentColor" strokeWidth="1.5" />
          <rect x="9" y="3" width="6" height="4" rx="1" fill="#4ea1ff" />
        </>
      )}
      {kind === 'editText' && (
        <>
          <rect x="3" y="4" width="18" height="16" rx="1.2" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <path d="M8 9 H16 M12 9 V16" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" />
        </>
      )}
      {kind === 'inCell' && (
        <>
          <rect x="3" y="4" width="18" height="16" fill="none" stroke="#9aa3b2" strokeWidth="1.4" />
          <rect x="6" y="7" width="12" height="10" fill="#1b3a5c" stroke="#4ea1ff" strokeWidth="1.3" />
          <path d="M7.5 15.5 L11 11.5 L13.5 14 L16 12 V15.5 Z" fill="#4ea1ff" />
        </>
      )}
      {kind === 'change' && (
        <>
          <rect x="3" y="4" width="14" height="12" rx="1.2" fill="#18202c" stroke="currentColor" strokeWidth="1.4" />
          <path d="M5 14 L9 10 L12 12.5 L15 9.5 V14 Z" fill="#4ea1ff" />
          <path d="M19 14 A4.5 4.5 0 1 1 14 19 M19 11 V14 H16" fill="none" stroke="#6ee7b7" strokeWidth="1.5" strokeLinecap="round" />
        </>
      )}
      {kind === 'group' && (
        <>
          <rect x="4" y="4" width="9" height="9" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <rect x="11" y="11" width="9" height="9" fill="#2c3544" stroke="currentColor" strokeWidth="1.4" />
        </>
      )}
      {kind === 'regroup' && (
        <>
          <rect x="5" y="5" width="8" height="8" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <rect x="11" y="11" width="8" height="8" fill="#2c3544" stroke="currentColor" strokeWidth="1.4" />
          <path d="M3 10 A5 5 0 0 1 8 5" fill="none" stroke="#4ea1ff" strokeWidth="1.5" />
        </>
      )}
      {kind === 'ungroup' && (
        <>
          <rect x="3" y="3" width="8" height="8" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <rect x="13" y="13" width="8" height="8" fill="#2c3544" stroke="#4ea1ff" strokeWidth="1.4" />
        </>
      )}
      {kind === 'save' && (
        <>
          <path d="M4 4 H17 L20 7 V20 H4 Z" fill="none" stroke="currentColor" strokeWidth="1.5" />
          <rect x="7" y="4" width="8" height="5" fill="none" stroke="currentColor" strokeWidth="1.2" />
          <rect x="7" y="13" width="10" height="7" fill="none" stroke="#4ea1ff" strokeWidth="1.2" />
        </>
      )}
      {kind === 'altText' && (
        <>
          <rect x="3" y="5" width="18" height="14" rx="1.5" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <path d="M6.5 10 H17.5 M6.5 14 H13.5" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" />
        </>
      )}
      {kind === 'size' && (
        <>
          <rect x="7" y="7" width="12" height="12" fill="none" stroke="currentColor" strokeWidth="1.5" />
          <path d="M3 7 V19 M2 7 H4 M2 19 H4 M7 3 H19 M7 2 V4 M19 2 V4" stroke="#4ea1ff" strokeWidth="1.4" strokeLinecap="round" />
        </>
      )}
      {kind === 'format' && (
        <>
          <path d="M15 4 L20 9 L10 19 L5 19 L5 14 Z" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round" />
          <path d="M12.5 6.5 L17.5 11.5" stroke="#4ea1ff" strokeWidth="1.5" />
        </>
      )}
      {kind === 'delete' && (
        <path d="M5 7 H19 M9 4 H15 M8 7 V19 H16 V7" fill="none" stroke="#f87171" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
      )}
    </svg>
  );
}

function snapLogicalCoord(coord: number, axis: GridAxis, scaleValue: number): number {
  const track = axis.at(clamp(coord * scaleValue, 0, Math.max(0, axis.total - 1)));
  if (!track) return coord;
  const start = track.start / scaleValue;
  const end = (track.start + track.size) / scaleValue;
  return Math.abs(coord - start) <= Math.abs(coord - end) ? start : end;
}

function rotationAngleForEvent(
  center: { readonly x: number; readonly y: number },
  clientX: number,
  clientY: number,
  shiftKey: boolean,
): number {
  const raw = ((Math.atan2(clientY - center.y, clientX - center.x) * 180) / Math.PI + 90 + 360) % 360;
  const snapped = shiftKey ? Math.round(raw / 15) * 15 : Math.round(raw);
  return ((snapped % 360) + 360) % 360;
}

function savePictureAsFile(drawing: PictureObject, asset: MediaAsset) {
  const binary = atob(asset.dataBase64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  const blob = new Blob([bytes], { type: asset.mimeType });
  const ext = asset.mimeType === 'image/png'
    ? 'png'
    : asset.mimeType === 'image/jpeg'
      ? 'jpg'
      : asset.mimeType === 'image/webp'
        ? 'webp'
        : 'svg';
  const baseName = asset.fileName || `${drawing.name.replace(/[^\w.-]+/g, '_')}.${ext}`;
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = baseName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function CropHandleSvg({ edge }: { readonly edge: DrawingEdge }) {
  if (edge === 'top-left' || edge === 'top-right' || edge === 'bottom-right' || edge === 'bottom-left') {
    const rot = edge === 'top-left' ? 0 : edge === 'top-right' ? 90 : edge === 'bottom-right' ? 180 : 270;
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" style={{ transform: `rotate(${rot}deg)` }} aria-hidden="true">
        <path d="M2 13 V2 H13" fill="none" stroke="#d4d8df" strokeWidth="5.5" strokeLinecap="square" strokeLinejoin="miter" />
        <path d="M2 13 V2 H13" fill="none" stroke="#000000" strokeWidth="3.5" strokeLinecap="square" strokeLinejoin="miter" />
      </svg>
    );
  }
  const horizontal = edge === 'top' || edge === 'bottom';
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      {horizontal ? (
        <rect x="1" y="5.5" width="14" height="5" fill="#000000" stroke="#d4d8df" strokeWidth="1" />
      ) : (
        <rect x="5.5" y="1" width="5" height="14" fill="#000000" stroke="#d4d8df" strokeWidth="1" />
      )}
    </svg>
  );
}

export function ConnectorArrowMarker({
  id,
  kind,
  color,
}: {
  readonly id: string;
  readonly kind: ConnectorArrowHead | undefined;
  readonly color: string;
}) {
  if (!kind || kind === 'none') return null;
  return (
    <marker
      id={id}
      viewBox="0 0 10 10"
      refX="8.5"
      refY="5"
      markerWidth="5.5"
      markerHeight="5.5"
      orient="auto-start-reverse"
      markerUnits="strokeWidth"
    >
      {kind === 'triangle' && <path d="M 1 1.5 L 9 5 L 1 8.5 Z" fill={color} />}
      {kind === 'stealth' && <path d="M 1 1.5 L 9 5 L 1 8.5 L 3 5 Z" fill={color} />}
      {kind === 'diamond' && <path d="M 1 5 L 5 1.5 L 9 5 L 5 8.5 Z" fill={color} />}
      {kind === 'oval' && <circle cx="5" cy="5" r="3.2" fill={color} />}
      {kind === 'open' && <path d="M 1.5 1.5 L 8.5 5 L 1.5 8.5" fill="none" stroke={color} strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />}
    </marker>
  );
}

const emptyCrop: PictureCrop = { top: 0, right: 0, bottom: 0, left: 0 };

function normalizeCrop(crop?: PictureCrop): PictureCrop {
  return crop ?? emptyCrop;
}

function isZeroCrop(crop: PictureCrop): boolean {
  return crop.top < 0.002 && crop.right < 0.002 && crop.bottom < 0.002 && crop.left < 0.002;
}

export function DrawingOverlay({
  drawings,
  media,
  merges = [],
  activeCell,
  selectedDrawingIds = [],
  cropMode,
  autoEditDrawingId,
  onConsumedAutoEdit,
  snapToGrid = false,
  snapToShape = false,
  canGroup = false,
  canRegroup = false,
  canUngroup = false,
  hasClipboardDrawing = false,
  rangePicking = false,
  rows,
  columns,
  scale,
  scrollX,
  scrollY,
  headerLeft,
  headerTop,
  scrollContainer,
  scrollOrigin,
  onSelectDrawing,
  onToggleCropMode,
  onUpdatePlacement,
  onUpdateDrawingsPlacement,
  onUpdateStyle,
  onUpdateShapeStyle,
  onUpdateShapeText,
  onUpdateConnector,
  onResetPicture: _onResetPicture,
  onReorderDrawing,
  onSetPictureInCell,
  onChangePictureFile,
  onGroupDrawings,
  onRegroupDrawings,
  onUngroupDrawings,
  onCopyDrawing,
  onCutDrawing,
  onPasteDrawing,
  onDuplicateDrawing,
  onDeleteDrawing,
  onDeleteDrawings,
  onOpenAltText,
  onOpenFormatPane,
  onFocusGrid,
}: {
  readonly drawings: readonly DrawingObject[];
  readonly media: readonly MediaAsset[];
  readonly merges?: readonly CellExtent[];
  readonly activeCell?: Coordinate;
  readonly selectedDrawingIds?: readonly DocumentId[];
  readonly cropMode: boolean;
  readonly autoEditDrawingId?: DocumentId;
  readonly onConsumedAutoEdit?: () => void;
  readonly snapToGrid?: boolean;
  readonly snapToShape?: boolean;
  readonly canGroup?: boolean;
  readonly canRegroup?: boolean;
  readonly canUngroup?: boolean;
  readonly hasClipboardDrawing?: boolean;
  readonly rangePicking?: boolean;
  readonly rows: GridAxis;
  readonly columns: GridAxis;
  readonly scale: number;
  readonly scrollX: number;
  readonly scrollY: number;
  readonly headerLeft: number;
  readonly headerTop: number;
  readonly scrollContainer: () => HTMLDivElement | null;
  readonly scrollOrigin: (node: HTMLDivElement) => { readonly x: number; readonly y: number };
  readonly onSelectDrawing: (drawingId: DocumentId | undefined, additive?: boolean) => void;
  readonly onToggleCropMode: (next?: boolean) => void;
  readonly onUpdatePlacement: (drawingId: DocumentId, patch: Partial<DrawingPlacement>) => void;
  readonly onUpdateDrawingsPlacement?: (updates: readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[]) => void;
  readonly onUpdateStyle: (drawingId: DocumentId, patch: PictureStylePatch) => void;
  readonly onUpdateShapeStyle?: (drawingId: DocumentId, patch: ShapeStylePatch) => void;
  readonly onUpdateShapeText?: (drawingId: DocumentId, text: string) => void;
  readonly onUpdateConnector?: (drawingId: DocumentId, patch: ConnectorPatch) => void;
  readonly onResetPicture: (drawingId: DocumentId, resetSize?: boolean) => void;
  readonly onReorderDrawing: (drawingId: DocumentId, action: DrawingReorderAction) => void;
  readonly onSetPictureInCell: (drawingId: DocumentId, inCell: boolean) => void;
  readonly onChangePictureFile?: (drawingId: DocumentId, file: File) => void;
  readonly onGroupDrawings?: () => void;
  readonly onRegroupDrawings?: () => void;
  readonly onUngroupDrawings?: () => void;
  readonly onCopyDrawing: (drawingId: DocumentId) => void;
  readonly onCutDrawing: (drawingId: DocumentId) => void;
  readonly onPasteDrawing: () => void;
  readonly onDuplicateDrawing: (drawingId: DocumentId) => void;
  readonly onDeleteDrawing: (drawingId: DocumentId) => void;
  readonly onDeleteDrawings?: (drawingIds: readonly DocumentId[]) => void;
  readonly onOpenAltText: (drawingId: DocumentId) => void;
  readonly onOpenFormatPane?: (drawingId: DocumentId, category: FormatPictureCategory, section?: FormatPictureSection) => void;
  readonly onFocusGrid: () => void;
}) {
  const dragRef = useRef<DrawingDragState | null>(null);
  const contextMenuRef = useRef<HTMLDivElement>(null);
  const contextSubmenuRef = useRef<HTMLDivElement>(null);
  const groupSubTriggerRef = useRef<HTMLButtonElement>(null);
  const bringSubTriggerRef = useRef<HTMLButtonElement>(null);
  const sendSubTriggerRef = useRef<HTMLButtonElement>(null);
  const submenuCloseTimerRef = useRef<number | undefined>(undefined);
  const changeInputRef = useRef<HTMLInputElement>(null);
  const changeTargetIdRef = useRef<DocumentId | undefined>(undefined);
  const shapeEditorRef = useRef<HTMLTextAreaElement>(null);
  const drawingNodeRefs = useRef<Map<DocumentId, HTMLDivElement>>(new Map());
  const [boxDraft, setBoxDraft] = useState<{ readonly drawingId: DocumentId; readonly box: FigureRect } | undefined>(undefined);
  const [connectorDraft, setConnectorDraft] = useState<{
    readonly drawingId: DocumentId;
    readonly rect: FigureRect;
    readonly startPoint: ConnectorPoint;
    readonly endPoint: ConnectorPoint;
  } | undefined>(undefined);
  const [multiBoxDraft, setMultiBoxDraft] = useState<ReadonlyMap<DocumentId, FigureRect> | undefined>(undefined);
  const [multiRotationDraft, setMultiRotationDraft] = useState<ReadonlyMap<DocumentId, number> | undefined>(undefined);
  const [groupFrameAngle, setGroupFrameAngle] = useState<number>(0);
  const [cropDraft, setCropDraft] = useState<{ readonly drawingId: DocumentId; readonly crop: PictureCrop } | undefined>(undefined);
  const [rotationDraft, setRotationDraft] = useState<{ readonly drawingId: DocumentId; readonly rotation: number } | undefined>(undefined);
  const [adjustmentDraft, setAdjustmentDraft] = useState<{
    readonly drawingId: DocumentId;
    readonly adjustments: Readonly<Record<string, number>>;
  } | undefined>(undefined);
  const [editingShapeId, setEditingShapeId] = useState<DocumentId | undefined>(undefined);
  const [editingDraftText, setEditingDraftText] = useState<string>('');
  const [contextSubmenu, setContextSubmenu] = useState<'group' | 'bringToFront' | 'sendToBack' | undefined>(undefined);
  const selectedSet = new Set(selectedDrawingIds);
  const [contextMenu, setContextMenu] = useState<{
    readonly drawing: DrawingObject;
    readonly x: number;
    readonly y: number;
  } | undefined>(undefined);
  const [contextMenuPos, setContextMenuPos] = useState<{
    readonly left: number;
    readonly top: number;
    readonly maxHeight: number;
  } | undefined>(undefined);

  function clearSubmenuCloseTimer() {
    if (submenuCloseTimerRef.current !== undefined) {
      window.clearTimeout(submenuCloseTimerRef.current);
      submenuCloseTimerRef.current = undefined;
    }
  }

  function openContextSubmenu(kind: 'group' | 'bringToFront' | 'sendToBack') {
    clearSubmenuCloseTimer();
    setContextSubmenu(kind);
  }

  function closeContextSubmenuImmediate() {
    clearSubmenuCloseTimer();
    setContextSubmenu(undefined);
  }

  function scheduleSubmenuClose() {
    clearSubmenuCloseTimer();
    submenuCloseTimerRef.current = window.setTimeout(() => {
      submenuCloseTimerRef.current = undefined;
      setContextSubmenu(undefined);
    }, 120);
  }

  useEffect(() => () => clearSubmenuCloseTimer(), []);

  useLayoutEffect(() => {
    if (!contextMenu) {
      clearSubmenuCloseTimer();
      setContextMenuPos(undefined);
      setContextSubmenu(undefined);
      return;
    }
    const node = contextMenuRef.current;
    if (!node) return;
    const margin = 8;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const maxHeight = Math.max(120, vh - margin * 2);
    const rect = node.getBoundingClientRect();
    const width = rect.width;
    const height = Math.min(rect.height, maxHeight);
    const left = contextMenu.x + width <= vw - margin
      ? Math.max(margin, contextMenu.x)
      : Math.max(margin, vw - width - margin);
    let top: number;
    if (contextMenu.y + height <= vh - margin) {
      top = Math.max(margin, contextMenu.y);
    } else if (contextMenu.y - height >= margin) {
      top = contextMenu.y - height;
    } else {
      top = Math.max(margin, vh - height - margin);
    }
    setContextMenuPos({ left, top, maxHeight });
  }, [contextMenu]);

  useLayoutEffect(() => {
    if (!contextMenu || !contextSubmenu || !contextSubmenuRef.current) return;
    const trigger = contextSubmenu === 'group'
      ? groupSubTriggerRef.current
      : contextSubmenu === 'bringToFront'
        ? bringSubTriggerRef.current
        : sendSubTriggerRef.current;
    if (!trigger) return;
    positionRibbonPopup(trigger, contextSubmenuRef.current, true);
  }, [contextMenu, contextSubmenu]);

  useEffect(() => {
    if (!contextMenu) return;
    const dismiss = (event: Event) => {
      const target = event.target as Node;
      if (event.type === 'pointerdown' && (contextMenuRef.current?.contains(target) || contextSubmenuRef.current?.contains(target))) return;
      setContextMenu(undefined);
      setContextSubmenu(undefined);
    };
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        if (contextSubmenu) setContextSubmenu(undefined);
        else setContextMenu(undefined);
      }
    };
    window.addEventListener('pointerdown', dismiss, true);
    window.addEventListener('blur', dismiss);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('pointerdown', dismiss, true);
      window.removeEventListener('blur', dismiss);
      window.removeEventListener('keydown', onKey);
    };
  }, [contextMenu, contextSubmenu]);

  function logicalFromPointer(clientX: number, clientY: number) {
    const node = scrollContainer();
    if (!node) return { x: 0, y: 0 };
    const bounds = node.getBoundingClientRect();
    const origin = scrollOrigin(node);
    return {
      x: logicalPoint(clientX - bounds.left, headerLeft, columns, origin.x, scale),
      y: logicalPoint(clientY - bounds.top, headerTop, rows, origin.y, scale),
    };
  }

  useEffect(() => {
    if (!autoEditDrawingId) return;
    const target = drawings.find(d => d.id === autoEditDrawingId);
    if (target && target.kind === 'shape') {
      setEditingShapeId(target.id);
      setEditingDraftText(target.text ?? '');
    }
    onConsumedAutoEdit?.();
  }, [autoEditDrawingId, drawings, onConsumedAutoEdit]);

  useEffect(() => {
    if (editingShapeId && !selectedSet.has(editingShapeId)) {
      const target = drawings.find(d => d.id === editingShapeId);
      if (target && target.kind === 'shape' && editingDraftText !== (target.text ?? '')) {
        onUpdateShapeText?.(target.id, editingDraftText);
      }
      setEditingShapeId(undefined);
    }
  }, [editingShapeId, selectedSet, drawings, editingDraftText, onUpdateShapeText]);

  useLayoutEffect(() => {
    if (!editingShapeId) return;
    const editor = shapeEditorRef.current;
    if (!editor) return;
    editor.focus({ preventScroll: true });
    const len = editor.value.length;
    editor.setSelectionRange(len, len);
  }, [editingShapeId]);

  function startEditingShape(drawing: ShapeObject) {
    setEditingShapeId(drawing.id);
    setEditingDraftText(drawing.text ?? '');
  }

  function commitEditingShape(drawing: ShapeObject, restoreShapeFocus = false) {
    if (editingDraftText !== (drawing.text ?? '')) {
      onUpdateShapeText?.(drawing.id, editingDraftText);
    }
    setEditingShapeId(undefined);
    if (restoreShapeFocus) {
      window.requestAnimationFrame(() => {
        drawingNodeRefs.current.get(drawing.id)?.focus({ preventScroll: true });
      });
    }
  }

  function shapeSnapCandidates(excludeId: DocumentId) {
    const xs: { readonly start: number; readonly end: number }[] = [];
    const ys: { readonly start: number; readonly end: number }[] = [];
    for (const item of drawings) {
      if (item.id === excludeId || item.hidden || (item.kind === 'picture' && item.inCell)) continue;
      const rect = drawingLogicalRect(item.placement, rows, columns, scale);
      if (!rect) continue;
      xs.push({ start: rect.x, end: rect.x + rect.width });
      ys.push({ start: rect.y, end: rect.y + rect.height });
    }
    return { xs, ys };
  }

  function resizeBoxForPoint(
    active: Extract<DrawingDragState, { mode: 'move' | 'resize' | 'crop' }>,
    pt: { readonly x: number; readonly y: number },
    shiftKey: boolean,
  ): FigureRect {
    const dx = pt.x - active.start.x;
    const dy = pt.y - active.start.y;
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    if (active.mode === 'move') {
      const rawX = active.initialRect.x + dx;
      const rawY = active.initialRect.y + dy;
      let targetX = snapToGrid ? snapLogicalCoord(rawX, columns, scale) : rawX;
      let targetY = snapToGrid ? snapLogicalCoord(rawY, rows, scale) : rawY;
      if (snapToShape) {
        const { xs, ys } = shapeSnapCandidates(active.drawingId);
        targetX = snapToOtherEdges(targetX, active.initialRect.width, xs);
        targetY = snapToOtherEdges(targetY, active.initialRect.height, ys);
      }
      return {
        ...active.initialRect,
        x: clamp(targetX, 0, Math.max(0, maxW - active.initialRect.width)),
        y: clamp(targetY, 0, Math.max(0, maxH - active.initialRect.height)),
      };
    }

    const edge = active.edge!;
    const crop = active.initialCrop;
    const visFracW = Math.max(0.05, 1 - crop.left - crop.right);
    const visFracH = Math.max(0.05, 1 - crop.top - crop.bottom);
    const minVisW = Math.max(12, 24 * visFracW);
    const minVisH = Math.max(12, 24 * visFracH);
    const maxVisW = 4096 * visFracW;
    const maxVisH = 4096 * visFracH;
    const origVisW = active.initialRect.width * visFracW;
    const origVisH = active.initialRect.height * visFracH;
    let x = active.initialRect.x + crop.left * active.initialRect.width;
    let y = active.initialRect.y + crop.top * active.initialRect.height;
    let right = x + origVisW;
    let bottom = y + origVisH;

    if (edge.includes('left')) {
      const nextLeft = snapToGrid ? snapLogicalCoord(x + dx, columns, scale) : x + dx;
      x = clamp(nextLeft, 0, right - minVisW);
    }
    if (edge.includes('right')) {
      const nextRight = snapToGrid ? snapLogicalCoord(right + dx, columns, scale) : right + dx;
      right = clamp(nextRight, x + minVisW, Math.min(maxW, x + maxVisW));
    }
    if (edge.includes('top')) {
      const nextTop = snapToGrid ? snapLogicalCoord(y + dy, rows, scale) : y + dy;
      y = clamp(nextTop, 0, bottom - minVisH);
    }
    if (edge.includes('bottom')) {
      const nextBottom = snapToGrid ? snapLogicalCoord(bottom + dy, rows, scale) : bottom + dy;
      bottom = clamp(nextBottom, y + minVisH, Math.min(maxH, y + maxVisH));
    }

    const keepRatio = edge.includes('-') && (shiftKey ? !active.lockAspect : active.lockAspect);
    if (keepRatio) {
      const ratio = origVisW / Math.max(1, origVisH);
      const rawW = right - x;
      const rawH = bottom - y;
      const dw = Math.abs(rawW - origVisW);
      const dh = Math.abs(rawH - origVisH);
      let nextW = rawW;
      let nextH = rawH;
      if (dw >= dh) {
        nextH = clamp(nextW / ratio, minVisH, maxVisH);
        nextW = clamp(nextH * ratio, minVisW, maxVisW);
      } else {
        nextW = clamp(nextH * ratio, minVisW, maxVisW);
        nextH = clamp(nextW / ratio, minVisH, maxVisH);
      }
      if (edge.includes('left')) x = clamp(right - nextW, 0, right - minVisW);
      else right = clamp(x + nextW, x + minVisW, maxW);
      if (edge.includes('top')) y = clamp(bottom - nextH, 0, bottom - minVisH);
      else bottom = clamp(y + nextH, y + minVisH, maxH);
    }

    const outerW = clamp((right - x) / visFracW, 24, 4096);
    const outerH = clamp((bottom - y) / visFracH, 24, 4096);
    return {
      x: clamp(x - crop.left * outerW, 0, Math.max(0, maxW - outerW)),
      y: clamp(y - crop.top * outerH, 0, Math.max(0, maxH - outerH)),
      width: outerW,
      height: outerH,
    };
  }

  function multiBoxesForPoint(
    initialMap: ReadonlyMap<DocumentId, FigureRect>,
    deltaX: number,
    deltaY: number,
  ): Map<DocumentId, FigureRect> {
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    const rects = [...initialMap.values()];
    const minDx = Math.max(...rects.map(r => -r.x));
    const maxDx = Math.min(...rects.map(r => maxW - r.width - r.x));
    const minDy = Math.max(...rects.map(r => -r.y));
    const maxDy = Math.min(...rects.map(r => maxH - r.height - r.y));
    const clampedDx = clamp(deltaX, minDx, Math.max(minDx, maxDx));
    const clampedDy = clamp(deltaY, minDy, Math.max(minDy, maxDy));
    const next = new Map<DocumentId, FigureRect>();
    for (const [id, rect] of initialMap) {
      next.set(id, { ...rect, x: rect.x + clampedDx, y: rect.y + clampedDy });
    }
    return next;
  }

  function cropForPoint(
    active: Extract<DrawingDragState, { mode: 'move' | 'resize' | 'crop' }>,
    pt: { readonly x: number; readonly y: number },
  ): PictureCrop {
    const dx = pt.x - active.start.x;
    const dy = pt.y - active.start.y;
    const w = Math.max(24, active.initialRect.width);
    const h = Math.max(24, active.initialRect.height);
    const edge = active.edge!;
    let { top, right, bottom, left } = active.initialCrop;
    if (edge.includes('left')) {
      left = clamp(left + dx / w, 0, Math.min(0.9, 0.95 - right));
    }
    if (edge.includes('right')) {
      right = clamp(right - dx / w, 0, Math.min(0.9, 0.95 - left));
    }
    if (edge.includes('top')) {
      top = clamp(top + dy / h, 0, Math.min(0.9, 0.95 - bottom));
    }
    if (edge.includes('bottom')) {
      bottom = clamp(bottom - dy / h, 0, Math.min(0.9, 0.95 - top));
    }
    return {
      top: Math.round(top * 1000) / 1000,
      right: Math.round(right * 1000) / 1000,
      bottom: Math.round(bottom * 1000) / 1000,
      left: Math.round(left * 1000) / 1000,
    };
  }

  function connectorDraftForPoint(
    active: Extract<DrawingDragState, { mode: 'connectorEndpoint' }>,
    pt: { readonly x: number; readonly y: number },
    shiftKey: boolean,
  ) {
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    let dx = pt.x - active.fixedLogical.x;
    let dy = pt.y - active.fixedLogical.y;
    if (shiftKey) {
      const snapped = snapConnectorAngle(dx, dy);
      dx = snapped.dx;
      dy = snapped.dy;
    }
    const movedX = clamp(active.fixedLogical.x + dx, 0, maxW);
    const movedY = clamp(active.fixedLogical.y + dy, 0, maxH);
    const x1 = active.endpoint === 'start' ? movedX : active.fixedLogical.x;
    const y1 = active.endpoint === 'start' ? movedY : active.fixedLogical.y;
    const x2 = active.endpoint === 'end' ? movedX : active.fixedLogical.x;
    const y2 = active.endpoint === 'end' ? movedY : active.fixedLogical.y;
    return normalizeConnectorEndpoints(x1, y1, x2, y2);
  }

  function beginConnectorEndpointDrag(
    event: PointerEvent<HTMLDivElement>,
    drawing: ConnectorObject,
    endpoint: 'start' | 'end',
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const initialRect = drawingLogicalRect(drawing.placement, rows, columns, scale);
    if (!initialRect) return;
    const startX = initialRect.x + drawing.startPoint.x * initialRect.width;
    const startY = initialRect.y + drawing.startPoint.y * initialRect.height;
    const endX = initialRect.x + drawing.endPoint.x * initialRect.width;
    const endY = initialRect.y + drawing.endPoint.y * initialRect.height;
    const fixedLogical = endpoint === 'start' ? { x: endX, y: endY } : { x: startX, y: startY };
    const initialOther = endpoint === 'start' ? { x: startX, y: startY } : { x: endX, y: endY };
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode: 'connectorEndpoint',
      endpoint,
      fixedLogical,
      initialOther,
    };
    if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
    setConnectorDraft({
      drawingId: drawing.id,
      rect: initialRect,
      startPoint: drawing.startPoint,
      endPoint: drawing.endPoint,
    });
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function beginShapeAdjustDrag(
    event: PointerEvent<HTMLDivElement>,
    drawing: ShapeObject,
    key: 'adj1' | 'adj2',
    bounds: FigureRect,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const frameNode = event.currentTarget.querySelector('.drawing-selection-frame') ?? event.currentTarget;
    const frameRect = frameNode.getBoundingClientRect();
    const centerClient = {
      x: frameRect.left + frameRect.width / 2,
      y: frameRect.top + frameRect.height / 2,
    };
    const initialAdjustments = drawing.adjustments ?? {};
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode: 'adjustShape',
      key,
      preset: drawing.preset,
      centerClient,
      width: bounds.width,
      height: bounds.height,
      rotation: drawing.placement.rotation ?? 0,
      initialAdjustments,
    };
    if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
    setAdjustmentDraft({ drawingId: drawing.id, adjustments: initialAdjustments });
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function beginConnectorAdjustDrag(
    event: PointerEvent<HTMLDivElement>,
    drawing: ConnectorObject,
    bounds: FigureRect,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const initialRect = drawingLogicalRect(drawing.placement, rows, columns, scale);
    if (!initialRect) return;
    const initialAdjustments = drawing.adjustments ?? {};
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode: 'adjustConnector',
      routing: drawing.routing,
      x1: initialRect.x + drawing.startPoint.x * initialRect.width,
      y1: initialRect.y + drawing.startPoint.y * initialRect.height,
      x2: initialRect.x + drawing.endPoint.x * initialRect.width,
      y2: initialRect.y + drawing.endPoint.y * initialRect.height,
      initialAdjustments,
    };
    void bounds;
    if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
    setAdjustmentDraft({ drawingId: drawing.id, adjustments: initialAdjustments });
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function shapeLocalPointForAdjust(
    active: Extract<DrawingDragState, { mode: 'adjustShape' }>,
    clientX: number,
    clientY: number,
  ): { readonly x: number; readonly y: number } {
    const dx = clientX - active.centerClient.x;
    const dy = clientY - active.centerClient.y;
    const rad = (-active.rotation * Math.PI) / 180;
    const cos = Math.cos(rad);
    const sin = Math.sin(rad);
    return {
      x: active.width / 2 + dx * cos - dy * sin,
      y: active.height / 2 + dx * sin + dy * cos,
    };
  }

  function beginDrag(
    event: PointerEvent<HTMLDivElement>,
    drawing: DrawingObject,
    mode: 'move' | 'resize' | 'crop',
    edge?: DrawingEdge,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    if (event.ctrlKey || event.metaKey || event.shiftKey) {
      onSelectDrawing(drawing.id, true);
      event.currentTarget.focus({ preventScroll: true });
      return;
    }
    const alreadySelected = selectedSet.has(drawing.id);
    const activeIds = alreadySelected
      ? selectedDrawingIds
      : drawing.groupId
        ? drawings.filter(d => d.groupId === drawing.groupId && !d.hidden && !(d.kind === 'picture' && d.inCell)).map(d => d.id)
        : [drawing.id];
    if (!alreadySelected) {
      onSelectDrawing(drawing.id, false);
    }

    const initialRect = drawingLogicalRect(drawing.placement, rows, columns, scale);
    if (!initialRect) return;
    const start = logicalFromPointer(event.clientX, event.clientY);
    const initialCrop = drawing.kind === 'picture' ? normalizeCrop(drawing.crop) : emptyCrop;

    const multiMap = new Map<DocumentId, FigureRect>();
    if (mode === 'move' && activeIds.length > 1) {
      for (const id of activeIds) {
        const item = drawings.find(d => d.id === id);
        if (!item || (item.kind === 'picture' && item.inCell)) continue;
        const r = drawingLogicalRect(item.placement, rows, columns, scale);
        if (r) multiMap.set(id, r);
      }
    }

    const defaultLockAspect = drawing.kind === 'picture'
      ? drawing.lockAspectRatio !== false
      : drawing.kind === 'shape'
        ? drawing.lockAspectRatio === true
        : false;

    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode,
      ...(edge && { edge }),
      start,
      initialRect,
      ...(multiMap.size > 1 && { multiInitialRects: multiMap }),
      initialCrop,
      lockAspect: defaultLockAspect,
    };
    if (mode === 'crop') {
      setCropDraft({ drawingId: drawing.id, crop: initialCrop });
    } else if (multiMap.size > 1) {
      setMultiBoxDraft(multiMap);
    } else {
      setBoxDraft({ drawingId: drawing.id, box: initialRect });
    }
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function beginRotate(event: PointerEvent<HTMLDivElement>, drawing: DrawingObject) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const targetBox = event.currentTarget.querySelector('.drawing-selection-frame') ?? event.currentTarget;
    const bounds = targetBox.getBoundingClientRect();
    const center = { x: bounds.left + bounds.width / 2, y: bounds.top + bounds.height / 2 };
    const initialRotation = drawing.placement.rotation ?? 0;
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode: 'rotate',
      center,
      initialRotation,
    };
    if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
    setRotationDraft({ drawingId: drawing.id, rotation: initialRotation });
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function groupRotationDraftForAngle(
    active: Extract<DrawingDragState, { mode: 'groupRotate' }>,
    deltaDeg: number,
  ) {
    const rad = (deltaDeg * Math.PI) / 180;
    const cos = Math.cos(rad);
    const sin = Math.sin(rad);
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    const boxes = new Map<DocumentId, FigureRect>();
    const rots = new Map<DocumentId, number>();
    const rawBoxes: { id: DocumentId; x: number; y: number; width: number; height: number }[] = [];
    for (const member of active.members) {
      const mx = member.rect.x + member.rect.width / 2;
      const my = member.rect.y + member.rect.height / 2;
      const dx = mx - active.centerLogical.x;
      const dy = my - active.centerLogical.y;
      const nextMx = active.centerLogical.x + dx * cos - dy * sin;
      const nextMy = active.centerLogical.y + dx * sin + dy * cos;
      rawBoxes.push({
        id: member.id,
        x: nextMx - member.rect.width / 2,
        y: nextMy - member.rect.height / 2,
        width: member.rect.width,
        height: member.rect.height,
      });
      rots.set(member.id, (((member.initialRotation + deltaDeg) % 360) + 360) % 360);
    }
    const shiftX = Math.max(0, -Math.min(...rawBoxes.map(r => r.x)));
    const shiftY = Math.max(0, -Math.min(...rawBoxes.map(r => r.y)));
    for (const r of rawBoxes) {
      boxes.set(r.id, {
        x: clamp(r.x + shiftX, 0, Math.max(0, maxW - r.width)),
        y: clamp(r.y + shiftY, 0, Math.max(0, maxH - r.height)),
        width: r.width,
        height: r.height,
      });
    }
    return { boxes, rots };
  }

  function beginGroupRotate(
    event: PointerEvent<HTMLButtonElement>,
    members: readonly DrawingObject[],
    groupScreen: FigureRect,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const memberStates = members
      .map(m => ({
        id: m.id,
        rect: drawingLogicalRect(m.placement, rows, columns, scale),
        initialRotation: m.placement.rotation ?? 0,
      }))
      .filter((entry): entry is { readonly id: DocumentId; readonly rect: FigureRect; readonly initialRotation: number } => entry.rect !== undefined);
    if (memberStates.length < 2) return;
    const minX = Math.min(...memberStates.map(m => m.rect.x));
    const maxRight = Math.max(...memberStates.map(m => m.rect.x + m.rect.width));
    const minY = Math.min(...memberStates.map(m => m.rect.y));
    const maxBottom = Math.max(...memberStates.map(m => m.rect.y + m.rect.height));
    const parentBounds = event.currentTarget.parentElement?.getBoundingClientRect();
    const centerClient = parentBounds
      ? { x: parentBounds.left + parentBounds.width / 2, y: parentBounds.top + parentBounds.height / 2 }
      : { x: groupScreen.x + groupScreen.width / 2, y: groupScreen.y + groupScreen.height / 2 };
    dragRef.current = {
      pointerId: event.pointerId,
      mode: 'groupRotate',
      centerClient,
      centerLogical: { x: (minX + maxRight) / 2, y: (minY + maxBottom) / 2 },
      members: memberStates,
    };
    setGroupFrameAngle(0);
    event.currentTarget.setPointerCapture(event.pointerId);
  }

  function updateDrag(event: PointerEvent<HTMLElement>) {
    const active = dragRef.current;
    if (!active || active.pointerId !== event.pointerId) return;
    if (active.mode === 'groupRotate') {
      const deltaDeg = rotationAngleForEvent(active.centerClient, event.clientX, event.clientY, event.shiftKey);
      const { boxes, rots } = groupRotationDraftForAngle(active, deltaDeg);
      setMultiBoxDraft(boxes);
      setMultiRotationDraft(rots);
      setGroupFrameAngle(deltaDeg);
      return;
    }
    if (active.mode === 'rotate') {
      setRotationDraft({
        drawingId: active.drawingId,
        rotation: rotationAngleForEvent(active.center, event.clientX, event.clientY, event.shiftKey),
      });
      return;
    }
    if (active.mode === 'adjustShape') {
      const local = shapeLocalPointForAdjust(active, event.clientX, event.clientY);
      const nextAdj = updateShapeAdjustmentsFromPoint(
        active.preset,
        active.key,
        local.x,
        local.y,
        active.width,
        active.height,
        active.initialAdjustments,
      );
      setAdjustmentDraft({ drawingId: active.drawingId, adjustments: nextAdj });
      return;
    }
    const pt = logicalFromPointer(event.clientX, event.clientY);
    if (active.mode === 'adjustConnector') {
      const nextAdj = updateConnectorAdjustmentFromPoint(
        active.routing,
        pt.x,
        pt.y,
        active.x1,
        active.y1,
        active.x2,
        active.y2,
        active.initialAdjustments,
      );
      setAdjustmentDraft({ drawingId: active.drawingId, adjustments: nextAdj });
      return;
    }
    if (active.mode === 'connectorEndpoint') {
      const next = connectorDraftForPoint(active, pt, event.shiftKey);
      setConnectorDraft({ drawingId: active.drawingId, ...next });
      return;
    }
    if (active.mode === 'crop') {
      setCropDraft({ drawingId: active.drawingId, crop: cropForPoint(active, pt) });
    } else if (active.mode === 'move' && active.multiInitialRects && active.multiInitialRects.size > 1) {
      setMultiBoxDraft(multiBoxesForPoint(active.multiInitialRects, pt.x - active.start.x, pt.y - active.start.y));
    } else {
      setBoxDraft({ drawingId: active.drawingId, box: resizeBoxForPoint(active, pt, event.shiftKey) });
    }
  }

  function finishDrag(event: PointerEvent<HTMLElement>) {
    const active = dragRef.current;
    if (!active || active.pointerId !== event.pointerId) return;
    if (active.mode === 'groupRotate') {
      const deltaDeg = rotationAngleForEvent(active.centerClient, event.clientX, event.clientY, event.shiftKey);
      if (deltaDeg !== 0) {
        const { boxes, rots } = groupRotationDraftForAngle(active, deltaDeg);
        try {
          const updates = active.members.map(m => {
            const box = boxes.get(m.id) ?? m.rect;
            const rotation = rots.get(m.id) ?? m.initialRotation;
            return {
              id: m.id,
              patch: {
                ...drawingPlacementFromRect(box, rows, columns, scale),
                rotation,
              },
            };
          });
          if (onUpdateDrawingsPlacement) onUpdateDrawingsPlacement(updates);
          else updates.forEach(u => onUpdatePlacement(u.id, u.patch));
        } catch {
          // Ignore out-of-bounds rotation drop
        }
      }
      setMultiBoxDraft(undefined);
      setMultiRotationDraft(undefined);
      setGroupFrameAngle(0);
      dragRef.current = null;
      return;
    }
    if (active.mode === 'rotate') {
      const finalAngle = rotationAngleForEvent(active.center, event.clientX, event.clientY, event.shiftKey);
      if (finalAngle !== Math.round(active.initialRotation)) {
        onUpdatePlacement(active.drawingId, { rotation: finalAngle });
      }
      setRotationDraft(undefined);
      dragRef.current = null;
      return;
    }
    if (active.mode === 'adjustShape') {
      const local = shapeLocalPointForAdjust(active, event.clientX, event.clientY);
      const nextAdj = updateShapeAdjustmentsFromPoint(
        active.preset,
        active.key,
        local.x,
        local.y,
        active.width,
        active.height,
        active.initialAdjustments,
      );
      if (Object.keys(nextAdj).some(k => nextAdj[k] !== active.initialAdjustments[k]) ||
          Object.keys(active.initialAdjustments).some(k => nextAdj[k] !== active.initialAdjustments[k])) {
        onUpdateShapeStyle?.(active.drawingId, { adjustments: nextAdj });
      }
      setAdjustmentDraft(undefined);
      dragRef.current = null;
      return;
    }
    const pt = logicalFromPointer(event.clientX, event.clientY);
    if (active.mode === 'adjustConnector') {
      const nextAdj = updateConnectorAdjustmentFromPoint(
        active.routing,
        pt.x,
        pt.y,
        active.x1,
        active.y1,
        active.x2,
        active.y2,
        active.initialAdjustments,
      );
      if (Object.keys(nextAdj).some(k => nextAdj[k] !== active.initialAdjustments[k]) ||
          Object.keys(active.initialAdjustments).some(k => nextAdj[k] !== active.initialAdjustments[k])) {
        onUpdateConnector?.(active.drawingId, { adjustments: nextAdj });
      }
      setAdjustmentDraft(undefined);
      dragRef.current = null;
      return;
    }
    if (active.mode === 'connectorEndpoint') {
      const next = connectorDraftForPoint(active, pt, event.shiftKey);
      try {
        const nextPlacement = drawingPlacementFromRect(next.rect, rows, columns, scale, 16);
        onUpdateConnector?.(active.drawingId, {
          placement: nextPlacement,
          startPoint: next.startPoint,
          endPoint: next.endPoint,
        });
      } catch {
        // Ignore out-of-bounds connector endpoint drop
      }
      setConnectorDraft(undefined);
      dragRef.current = null;
      return;
    }
    if (active.mode === 'crop') {
      const nextCrop = cropForPoint(active, pt);
      onUpdateStyle(active.drawingId, { crop: isZeroCrop(nextCrop) ? null : nextCrop });
      setCropDraft(undefined);
    } else if (active.mode === 'move' && active.multiInitialRects && active.multiInitialRects.size > 1) {
      const latestMap = multiBoxesForPoint(active.multiInitialRects, pt.x - active.start.x, pt.y - active.start.y);
      const firstOrig = active.multiInitialRects.get(active.drawingId);
      const firstNext = latestMap.get(active.drawingId);
      if (firstOrig && firstNext && Math.hypot(firstNext.x - firstOrig.x, firstNext.y - firstOrig.y) >= 1) {
        try {
          const updates = [...latestMap.entries()].map(([id, box]) => ({
            id,
            patch: drawingPlacementFromRect(box, rows, columns, scale),
          }));
          if (onUpdateDrawingsPlacement) onUpdateDrawingsPlacement(updates);
          else updates.forEach(u => onUpdatePlacement(u.id, u.patch));
        } catch {
          // Ignore out-of-bounds multi drop
        }
      }
      setMultiBoxDraft(undefined);
    } else {
      const latest = resizeBoxForPoint(active, pt, event.shiftKey);
      const moved = active.mode !== 'move' || Math.hypot(latest.x - active.initialRect.x, latest.y - active.initialRect.y) >= 1;
      const resized = active.mode !== 'resize' || Math.hypot(latest.width - active.initialRect.width, latest.height - active.initialRect.height) >= 1;
      if (moved && resized) {
        try {
          const nextPlacement = drawingPlacementFromRect(latest, rows, columns, scale);
          onUpdatePlacement(active.drawingId, nextPlacement);
        } catch {
          // Ignore out-of-bounds drop
        }
      }
      setBoxDraft(undefined);
    }
    dragRef.current = null;
  }

  function cancelDrag(event?: PointerEvent<HTMLElement>) {
    if (event && dragRef.current?.pointerId !== event.pointerId) return;
    dragRef.current = null;
    setBoxDraft(undefined);
    setConnectorDraft(undefined);
    setMultiBoxDraft(undefined);
    setMultiRotationDraft(undefined);
    setGroupFrameAngle(0);
    setCropDraft(undefined);
    setRotationDraft(undefined);
    setAdjustmentDraft(undefined);
  }

  function handleChangePictureInput(event: ChangeEvent<HTMLInputElement>) {
    const file = event.currentTarget.files?.[0];
    const targetId = changeTargetIdRef.current;
    event.currentTarget.value = '';
    changeTargetIdRef.current = undefined;
    if (file && targetId) onChangePictureFile?.(targetId, file);
  }

  function handleKeyDown(event: KeyboardEvent<HTMLDivElement>, drawing: DrawingObject) {
    if (editingShapeId === drawing.id) return;
    if (drawing.kind === 'shape' && (event.key === 'Enter' || event.key === 'F2')) {
      event.preventDefault();
      event.stopPropagation();
      startEditingShape(drawing);
      return;
    }
    if (event.key === 'Delete' || event.key === 'Backspace') {
      event.preventDefault();
      event.stopPropagation();
      if (selectedSet.size > 1 && selectedSet.has(drawing.id) && onDeleteDrawings) {
        onDeleteDrawings([...selectedSet]);
      } else {
        onDeleteDrawing(drawing.id);
      }
      onFocusGrid();
      return;
    }
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      if (cropMode) {
        onToggleCropMode(false);
        return;
      }
      onSelectDrawing(undefined);
      onFocusGrid();
      return;
    }
    if ((event.ctrlKey || event.metaKey) && !event.altKey) {
      const lower = event.key.toLowerCase();
      if (lower === 'c') {
        event.preventDefault();
        event.stopPropagation();
        onCopyDrawing(drawing.id);
        return;
      }
      if (lower === 'x') {
        event.preventDefault();
        event.stopPropagation();
        onCutDrawing(drawing.id);
        onFocusGrid();
        return;
      }
      if (lower === 'v') {
        event.preventDefault();
        event.stopPropagation();
        onPasteDrawing();
        return;
      }
      if (lower === 'd') {
        event.preventDefault();
        event.stopPropagation();
        onDuplicateDrawing(drawing.id);
        return;
      }
    }

    const step = event.shiftKey ? 10 : 2;
    let dx = 0;
    let dy = 0;
    if (event.key === 'ArrowLeft') dx = -step;
    else if (event.key === 'ArrowRight') dx = step;
    else if (event.key === 'ArrowUp') dy = -step;
    else if (event.key === 'ArrowDown') dy = step;
    if (dx !== 0 || dy !== 0) {
      event.preventDefault();
      event.stopPropagation();
      try {
        if (selectedSet.size > 1 && selectedSet.has(drawing.id) && onUpdateDrawingsPlacement) {
          const updates: { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[] = [];
          for (const id of selectedSet) {
            const target = drawings.find(d => d.id === id);
            if (!target || (target.kind === 'picture' && target.inCell)) continue;
            const rect = drawingLogicalRect(target.placement, rows, columns, scale);
            if (!rect) continue;
            updates.push({
              id,
              patch: drawingPlacementFromRect({ ...rect, x: rect.x + dx, y: rect.y + dy }, rows, columns, scale),
            });
          }
          if (updates.length > 0) onUpdateDrawingsPlacement(updates);
          return;
        }
        const initial = drawingLogicalRect(drawing.placement, rows, columns, scale);
        if (!initial) return;
        const nextPlacement = drawingPlacementFromRect(
          { ...initial, x: initial.x + dx, y: initial.y + dy },
          rows,
          columns,
          scale,
        );
        onUpdatePlacement(drawing.id, nextPlacement);
      } catch {
        // Ignore boundary nudge
      }
    }
  }

  const mediaById = new Map(media.map(asset => [asset.id, asset]));
  const inCellDrawings = drawings.filter(
    (item): item is PictureObject => item.kind === 'picture' && !item.hidden && item.inCell === true,
  );
  const visibleDrawings = [...drawings]
    .filter(item => !item.hidden && !(item.kind === 'picture' && item.inCell === true))
    .sort((a, b) => (a.placement.zIndex ?? 0) - (b.placement.zIndex ?? 0));

  function inCellScreenRect(drawing: PictureObject): FigureRect | undefined {
    const rTrack = rows.track(drawing.placement.row);
    const cTrack = columns.track(drawing.placement.column);
    if (!rTrack || !cTrack) return undefined;
    const merge = merges.find(
      m => m.row === drawing.placement.row && m.column === drawing.placement.column,
    );
    const width = merge
      ? columns.span(merge.column, merge.column + merge.columns - 1)
      : cTrack.size;
    const height = merge
      ? rows.span(merge.row, merge.row + merge.rows - 1)
      : rTrack.size;
    if (width <= 2 || height <= 2) return undefined;
    return {
      x: headerLeft + columns.screen(cTrack, scrollX),
      y: headerTop + rows.screen(rTrack, scrollY),
      width,
      height,
    };
  }

  return (
    <div className="worksheet-drawing-layer" role="group" aria-label="Worksheet pictures and drawings">
      <PictureArtisticSvgFilters />
      {inCellDrawings.map(drawing => {
        const asset = mediaById.get(drawing.mediaId);
        if (!asset) return null;
        const bounds = inCellScreenRect(drawing);
        if (!bounds) return null;
        const isCellActive =
          activeCell !== undefined &&
          activeCell.row === drawing.placement.row &&
          activeCell.column === drawing.placement.column;
        return (
          <div
            key={drawing.id}
            className="drawing-in-cell"
            aria-label={drawing.name}
            data-drawing-id={drawing.id}
            data-in-cell="true"
            style={{
              transform: `translate3d(${bounds.x + 1}px, ${bounds.y + 1}px, 0)`,
              width: Math.max(1, bounds.width - 2),
              height: Math.max(1, bounds.height - 2),
            }}
          >
            <img
              src={`data:${asset.mimeType};base64,${asset.dataBase64}`}
              alt={drawing.decorative ? '' : (drawing.altText ?? drawing.name)}
              aria-hidden={drawing.decorative ? true : undefined}
              draggable={false}
              style={{
                filter: buildPictureVisualStyles(drawing).imgFilter || undefined,
                opacity: drawing.opacity ?? 1,
              }}
            />
            {isCellActive && !rangePicking && (
              <button
                type="button"
                className="drawing-in-cell-popout"
                aria-label="Place over Cells"
                title="Place over Cells"
                onPointerDown={event => {
                  event.preventDefault();
                  event.stopPropagation();
                }}
                onClick={event => {
                  event.stopPropagation();
                  onSetPictureInCell(drawing.id, false);
                }}
              >
                <svg width="11" height="11" viewBox="0 0 12 12" aria-hidden="true">
                  <path d="M2 5 V2 H10 V10 H7 M6 6 L10 2 M6 2 H10 V6" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
                </svg>
              </button>
            )}
          </div>
        );
      })}
      {visibleDrawings.map(drawing => {
        const asset = drawing.kind === 'picture' ? mediaById.get(drawing.mediaId) : undefined;
        if (drawing.kind === 'picture' && !asset) return null;

        const activeConnectorDraft = drawing.kind === 'connector' && connectorDraft?.drawingId === drawing.id
          ? connectorDraft
          : undefined;
        const multiDraftRect = multiBoxDraft?.get(drawing.id);
        const isBoxDraft = boxDraft?.drawingId === drawing.id;
        const displayPlacement: DrawingPlacement = activeConnectorDraft
          ? { ...drawing.placement, ...drawingPlacementFromRect(activeConnectorDraft.rect, rows, columns, scale) }
          : multiDraftRect
            ? { ...drawing.placement, ...drawingPlacementFromRect(multiDraftRect, rows, columns, scale) }
            : isBoxDraft
              ? { ...drawing.placement, ...drawingPlacementFromRect(boxDraft.box, rows, columns, scale) }
              : drawing.placement;
        const bounds = drawingScreenRect(
          displayPlacement,
          rows,
          columns,
          scale,
          scrollX,
          scrollY,
          headerLeft,
          headerTop,
        );
        if (!bounds) return null;

        const selected = selectedSet.has(drawing.id);
        const singleSelected = selected && selectedSet.size === 1;
        const isPicture = drawing.kind === 'picture';
        const isShape = drawing.kind === 'shape';
        const isConnector = drawing.kind === 'connector';
        const isEditingThisShape = isShape && editingShapeId === drawing.id;

        const activeCrop = isPicture && cropDraft?.drawingId === drawing.id
          ? cropDraft.crop
          : isPicture
            ? normalizeCrop(drawing.crop)
            : emptyCrop;
        const visibleW = Math.max(0.05, 1 - activeCrop.left - activeCrop.right);
        const visibleH = Math.max(0.05, 1 - activeCrop.top - activeCrop.bottom);
        const borderWidthPx = isPicture && drawing.border ? Math.max(0, (drawing.border.width ?? 1.5) * scale) : 0;
        const borderColor = isPicture && drawing.border?.colorRgb ? `#${drawing.border.colorRgb}` : '#4ea1ff';
        const borderDash = isPicture ? (drawing.border?.dash ?? 'solid') : 'solid';
        const visual = isPicture ? buildPictureVisualStyles(drawing) : undefined;
        const drawingOpacity = drawing.opacity ?? 1;
        const activeRotation = rotationDraft?.drawingId === drawing.id
          ? rotationDraft.rotation
          : (multiRotationDraft?.get(drawing.id) ?? (drawing.placement.rotation ?? 0));
        const flipParts = [
          ...(drawing.placement.flipH ? ['scaleX(-1)'] : []),
          ...(drawing.placement.flipV ? ['scaleY(-1)'] : []),
          ...(visual?.frameStyle.transform ? [visual.frameStyle.transform] : []),
        ];
        const surfaceStyle: CSSProperties = {
          ...(visual?.frameStyle ?? {}),
          opacity: drawingOpacity,
          ...(flipParts.length > 0 && { transform: flipParts.join(' ') }),
        };
        const softMask = visual && visual.softEdgeBlurPx > 0
          ? `radial-gradient(closest-side, #000 ${Math.max(40, 100 - visual.softEdgeBlurPx * 2)}%, transparent 100%)`
          : undefined;

        const activeAdjustments = adjustmentDraft?.drawingId === drawing.id
          ? adjustmentDraft.adjustments
          : (drawing.kind !== 'picture' ? drawing.adjustments : undefined);
        const shapeGeom = isShape
          ? buildShapeSvgPaths(drawing.preset, bounds.width, bounds.height, activeAdjustments)
          : undefined;
        const shapeAdjustHandles = isShape && singleSelected && !rangePicking
          ? getShapeAdjustmentHandles(drawing.preset, bounds.width, bounds.height, activeAdjustments)
          : [];
        const shapeFill = isShape
          ? (drawing.fill?.kind === 'none' ? 'none' : `#${drawing.fill?.colorRgb ?? '4472C4'}`)
          : 'none';
        const shapeStrokeColor = isShape && drawing.outline?.colorRgb ? `#${drawing.outline.colorRgb}` : 'none';
        const shapeStrokeWidth = isShape && drawing.outline ? (drawing.outline.width ?? 1.5) * scale : 0;
        const shapeStrokeDash = isShape && drawing.outline?.dash ? dashArrayFor(drawing.outline.dash, shapeStrokeWidth) : undefined;
        const shapeInsets = shapeGeom?.textInsets ?? { top: 6, right: 8, bottom: 6, left: 8 };
        const shapePad = isShape && drawing.textStyle?.padding ? drawing.textStyle.padding : undefined;
        const textBoxPaddingStyle: CSSProperties = isShape ? {
          paddingTop: (shapePad ? shapePad.top * scale : shapeInsets.top),
          paddingRight: (shapePad ? shapePad.right * scale : shapeInsets.right),
          paddingBottom: (shapePad ? shapePad.bottom * scale : shapeInsets.bottom),
          paddingLeft: (shapePad ? shapePad.left * scale : shapeInsets.left),
          fontFamily: drawing.textStyle?.fontFamily ?? 'Calibri, Segoe UI, sans-serif',
          fontSize: `${(drawing.textStyle?.fontSize ?? 11) * scale}pt`,
          fontWeight: drawing.textStyle?.bold ? 700 : 400,
          fontStyle: drawing.textStyle?.italic ? 'italic' : 'normal',
          textDecoration: drawing.textStyle?.underline ? 'underline' : 'none',
          color: `#${drawing.textStyle?.colorRgb ?? 'FFFFFF'}`,
          textAlign: drawing.textStyle?.align ?? 'center',
          justifyContent: drawing.textStyle?.verticalAlign === 'top'
            ? 'flex-start'
            : drawing.textStyle?.verticalAlign === 'bottom'
              ? 'flex-end'
              : 'center',
        } : {};

        const startPt = isConnector ? (activeConnectorDraft?.startPoint ?? drawing.startPoint) : undefined;
        const endPt = isConnector ? (activeConnectorDraft?.endPoint ?? drawing.endPoint) : undefined;
        const connStrokeColor = isConnector ? `#${drawing.outline?.colorRgb ?? '5B9BD5'}` : '#5B9BD5';
        const connStrokeWidth = isConnector ? Math.max(1, (drawing.outline?.width ?? 2) * scale) : 2;
        const connStrokeDash = isConnector && drawing.outline?.dash ? dashArrayFor(drawing.outline.dash, connStrokeWidth) : undefined;
        const startMarkerId = `conn-start-${drawing.id}`;
        const endMarkerId = `conn-end-${drawing.id}`;

        return (
          <div
            key={drawing.id}
            ref={node => {
              if (node) drawingNodeRefs.current.set(drawing.id, node);
              else drawingNodeRefs.current.delete(drawing.id);
            }}
            tabIndex={0}
            role="group"
            aria-label={drawing.name}
            data-drawing-id={drawing.id}
            data-drawing-kind={drawing.kind}
            {...(isShape && { 'data-shape-preset': drawing.preset })}
            className={
              'drawing-object' +
              (isShape ? ' drawing-shape' : '') +
              (isConnector ? ' drawing-connector' : '') +
              (selected ? ' selected' : '') +
              (selected && isPicture && cropMode ? ' cropping' : '') +
              (rangePicking ? ' range-picking' : '')
            }
            style={{
              transform: `translate3d(${bounds.x}px, ${bounds.y}px, 0)${activeRotation ? ` rotate(${activeRotation}deg)` : ''}`,
              transformOrigin: `${(activeCrop.left + visibleW / 2) * 100}% ${(activeCrop.top + visibleH / 2) * 100}%`,
              width: bounds.width,
              height: bounds.height,
              zIndex: 10 + (drawing.placement.zIndex ?? 0),
            }}
            onPointerDown={event => {
              if (rangePicking || isEditingThisShape) return;
              const target = event.target as HTMLElement;
              const adjustKey = target.closest<HTMLElement>('[data-drawing-adjust]')?.dataset.drawingAdjust as 'adj1' | 'adj2' | undefined;
              if (adjustKey && isShape) {
                beginShapeAdjustDrag(event, drawing, adjustKey, bounds);
                return;
              }
              if (adjustKey && isConnector) {
                beginConnectorAdjustDrag(event, drawing, bounds);
                return;
              }
              const endpoint = target.closest<HTMLElement>('[data-connector-endpoint]')?.dataset.connectorEndpoint as 'start' | 'end' | undefined;
              if (endpoint && isConnector) {
                beginConnectorEndpointDrag(event as unknown as PointerEvent<HTMLDivElement>, drawing, endpoint);
                return;
              }
              if (target.closest('[data-drawing-rotate]')) {
                beginRotate(event, drawing);
                return;
              }
              const cropEdge = target.closest<HTMLElement>('[data-drawing-crop-edge]')?.dataset.drawingCropEdge as DrawingEdge | undefined;
              if (cropEdge && isPicture) {
                beginDrag(event, drawing, 'crop', cropEdge);
                return;
              }
              const edge = target.closest<HTMLElement>('[data-drawing-edge]')?.dataset.drawingEdge as DrawingEdge | undefined;
              beginDrag(event, drawing, edge ? 'resize' : 'move', edge);
            }}
            onDoubleClick={event => {
              if (rangePicking || !isShape) return;
              event.stopPropagation();
              if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
              startEditingShape(drawing);
            }}
            onPointerMove={updateDrag}
            onPointerUp={finishDrag}
            onPointerCancel={cancelDrag}
            onLostPointerCapture={cancelDrag}
            onKeyDown={event => handleKeyDown(event, drawing)}
            onContextMenu={event => {
              if (rangePicking) return;
              event.preventDefault();
              event.stopPropagation();
              if (!selectedSet.has(drawing.id)) {
                onSelectDrawing(drawing.id, false);
              }
              setContextMenu({ drawing, x: event.clientX, y: event.clientY });
            }}
          >
            {isPicture && asset && singleSelected && !rangePicking && cropMode && visual && (
              <>
                <div className="drawing-crop-ghost" aria-hidden="true">
                  <img
                    src={`data:${asset.mimeType};base64,${asset.dataBase64}`}
                    alt=""
                    draggable={false}
                    style={{ ...(visual.imgFilter && { filter: visual.imgFilter }) }}
                  />
                </div>
                <div
                  className="drawing-crop-box"
                  aria-hidden="true"
                  style={{
                    left: `${activeCrop.left * 100}%`,
                    top: `${activeCrop.top * 100}%`,
                    right: `${activeCrop.right * 100}%`,
                    bottom: `${activeCrop.bottom * 100}%`,
                  }}
                />
              </>
            )}
            <div className="drawing-visual-surface" style={surfaceStyle}>
              {isPicture && asset && visual && (
                <>
                  <div
                    className="drawing-picture-viewport"
                    style={{
                      left: `${activeCrop.left * 100}%`,
                      top: `${activeCrop.top * 100}%`,
                      right: `${activeCrop.right * 100}%`,
                      bottom: `${activeCrop.bottom * 100}%`,
                      ...(visual.borderRadius && { borderRadius: visual.borderRadius }),
                      ...(softMask && { maskImage: softMask, WebkitMaskImage: softMask }),
                    }}
                  >
                    <img
                      src={`data:${asset.mimeType};base64,${asset.dataBase64}`}
                      alt={drawing.decorative ? '' : (drawing.altText ?? drawing.name)}
                      aria-hidden={drawing.decorative ? true : undefined}
                      draggable={false}
                      style={{
                        width: `${(100 / visibleW)}%`,
                        height: `${(100 / visibleH)}%`,
                        transform: `translate(${-activeCrop.left * 100}%, ${-activeCrop.top * 100}%)`,
                        ...(visual.imgFilter && { filter: visual.imgFilter }),
                      }}
                    />
                  </div>

                  {visual.bevelShadow && (
                    <div
                      className="picture-bevel-overlay"
                      aria-hidden="true"
                      style={{
                        left: `${activeCrop.left * 100}%`,
                        top: `${activeCrop.top * 100}%`,
                        right: `${activeCrop.right * 100}%`,
                        bottom: `${activeCrop.bottom * 100}%`,
                        boxShadow: visual.bevelShadow,
                        ...(visual.borderRadius && { borderRadius: visual.borderRadius }),
                      }}
                    />
                  )}

                  {drawing.border && borderWidthPx > 0 && (
                    <svg
                      className="drawing-border-svg"
                      aria-hidden="true"
                      width="100%"
                      height="100%"
                      viewBox={`0 0 ${Math.max(1, bounds.width)} ${Math.max(1, bounds.height)}`}
                      preserveAspectRatio="none"
                    >
                      <rect
                        x={bounds.width * activeCrop.left + borderWidthPx / 2}
                        y={bounds.height * activeCrop.top + borderWidthPx / 2}
                        width={Math.max(1, bounds.width * visibleW - borderWidthPx)}
                        height={Math.max(1, bounds.height * visibleH - borderWidthPx)}
                        rx={visual.borderRadius === '9999px' ? Math.min(bounds.width, bounds.height) / 2 : visual.borderRadius ? 12 : 0}
                        fill="none"
                        stroke={borderColor}
                        strokeWidth={borderWidthPx}
                        strokeDasharray={dashArrayFor(borderDash, borderWidthPx)}
                      />
                    </svg>
                  )}
                </>
              )}

              {isShape && shapeGeom && (
                <>
                  <svg
                    className="drawing-shape-svg"
                    width="100%"
                    height="100%"
                    viewBox={`0 0 ${Math.max(1, bounds.width)} ${Math.max(1, bounds.height)}`}
                    aria-hidden="true"
                  >
                    {shapeGeom.paths.map((seg, idx) => (
                      <path
                        key={idx}
                        d={seg.d}
                        fill={seg.noFill ? 'none' : shapeFill}
                        fillRule={seg.fillRule}
                        stroke={seg.noStroke ? 'none' : shapeStrokeColor}
                        strokeWidth={seg.noStroke ? 0 : shapeStrokeWidth}
                        strokeDasharray={shapeStrokeDash}
                        strokeLinejoin="round"
                        strokeLinecap="round"
                      />
                    ))}
                  </svg>
                  {isEditingThisShape ? (
                    <div className="drawing-shape-text-wrap" style={textBoxPaddingStyle}>
                      <textarea
                        ref={shapeEditorRef}
                        className="drawing-shape-editor"
                        aria-label={`Edit ${drawing.name} text`}
                        rows={Math.max(1, editingDraftText.split('\n').length)}
                        value={editingDraftText}
                        style={{
                          textAlign: drawing.textStyle?.align ?? 'center',
                          color: textBoxPaddingStyle.color,
                          fontFamily: textBoxPaddingStyle.fontFamily,
                          fontSize: textBoxPaddingStyle.fontSize,
                          fontWeight: textBoxPaddingStyle.fontWeight,
                          fontStyle: textBoxPaddingStyle.fontStyle,
                          textDecoration: textBoxPaddingStyle.textDecoration,
                        }}
                        onChange={event => setEditingDraftText(event.currentTarget.value)}
                        onPointerDown={event => event.stopPropagation()}
                        onBlur={() => commitEditingShape(drawing, false)}
                        onKeyDown={event => {
                          event.stopPropagation();
                          if (event.key === 'Escape') {
                            event.preventDefault();
                            commitEditingShape(drawing, true);
                          }
                        }}
                      />
                    </div>
                  ) : drawing.text ? (
                    <div className="drawing-shape-text" style={textBoxPaddingStyle}>
                      {drawing.text}
                    </div>
                  ) : null}
                </>
              )}

              {isConnector && startPt && endPt && (
                <svg
                  className="drawing-connector-svg"
                  width="100%"
                  height="100%"
                  viewBox={`0 0 ${Math.max(1, bounds.width)} ${Math.max(1, bounds.height)}`}
                  style={{ overflow: 'visible' }}
                  aria-hidden="true"
                >
                  <defs>
                    <ConnectorArrowMarker id={startMarkerId} kind={drawing.startArrow} color={connStrokeColor} />
                    <ConnectorArrowMarker id={endMarkerId} kind={drawing.endArrow} color={connStrokeColor} />
                  </defs>
                  {(() => {
                    const sx = startPt.x * bounds.width;
                    const sy = startPt.y * bounds.height;
                    const ex = endPt.x * bounds.width;
                    const ey = endPt.y * bounds.height;
                    const d = buildConnectorSvgPath(drawing.routing, sx, sy, ex, ey, activeAdjustments);
                    return (
                      <>
                        <path d={d} fill="none" stroke="transparent" strokeWidth={14} className="drawing-connector-hit" />
                        <path
                          d={d}
                          fill="none"
                          stroke={connStrokeColor}
                          strokeWidth={connStrokeWidth}
                          strokeDasharray={connStrokeDash}
                          strokeLinecap="round"
                          strokeLinejoin="round"
                          markerStart={drawing.startArrow && drawing.startArrow !== 'none' ? `url(#${startMarkerId})` : undefined}
                          markerEnd={drawing.endArrow && drawing.endArrow !== 'none' ? `url(#${endMarkerId})` : undefined}
                        />
                      </>
                    );
                  })()}
                </svg>
              )}
            </div>

            {isPicture && asset && visual?.reflection && (
              <div
                className="picture-reflection-wrap"
                aria-hidden="true"
                style={{
                  top: `calc(100% + ${visual.reflection.offsetPx * scale}px)`,
                  height: `${visual.reflection.heightPct}%`,
                  opacity: visual.reflection.startOpacity * drawingOpacity,
                }}
              >
                <img
                  src={`data:${asset.mimeType};base64,${asset.dataBase64}`}
                  alt=""
                  draggable={false}
                  style={{ ...(visual.imgFilter && { filter: visual.imgFilter }) }}
                />
              </div>
            )}

            {isConnector && singleSelected && !rangePicking && startPt && endPt && (() => {
              const connAdj = getConnectorAdjustmentHandle(
                drawing.routing,
                startPt.x * bounds.width,
                startPt.y * bounds.height,
                endPt.x * bounds.width,
                endPt.y * bounds.height,
                activeAdjustments,
              );
              return (
                <>
                  <button
                    type="button"
                    className="drawing-connector-endpoint"
                    data-connector-endpoint="start"
                    aria-label={`Move ${drawing.name} start point`}
                    title="Drag to move start point (hold Shift for 45° snap)"
                    style={{ left: `${startPt.x * 100}%`, top: `${startPt.y * 100}%` }}
                  />
                  <button
                    type="button"
                    className="drawing-connector-endpoint"
                    data-connector-endpoint="end"
                    aria-label={`Move ${drawing.name} end point`}
                    title="Drag to move end point (hold Shift for 45° snap)"
                    style={{ left: `${endPt.x * 100}%`, top: `${endPt.y * 100}%` }}
                  />
                  {connAdj && (
                    <button
                      type="button"
                      className="drawing-adjustment-handle"
                      data-drawing-adjust={connAdj.key}
                      aria-label={connAdj.label}
                      title={connAdj.label}
                      style={{ left: `${connAdj.x}px`, top: `${connAdj.y}px` }}
                    />
                  )}
                </>
              );
            })()}

            {!isConnector && selected && !rangePicking && !(isPicture && cropMode) && (
              <div
                className="drawing-selection-frame"
                style={{
                  left: `${activeCrop.left * 100}%`,
                  top: `${activeCrop.top * 100}%`,
                  right: `${activeCrop.right * 100}%`,
                  bottom: `${activeCrop.bottom * 100}%`,
                }}
              >
                {singleSelected && drawingEdges.map(edge => (
                  <button
                    key={edge}
                    type="button"
                    className={'figure-handle ' + edge}
                    data-drawing-edge={edge}
                    aria-label={`Resize ${drawing.name} ${edge.replace('-', ' ')}`}
                    title={`Resize ${edge.replace('-', ' ')}`}
                  />
                ))}
                {singleSelected && shapeAdjustHandles.map(handle => (
                  <button
                    key={handle.key}
                    type="button"
                    className="drawing-adjustment-handle"
                    data-drawing-adjust={handle.key}
                    aria-label={handle.label}
                    title={handle.label}
                    style={{ left: `${handle.x}px`, top: `${handle.y}px` }}
                  />
                ))}
                {singleSelected && (
                  <>
                    <span className="drawing-rotate-stem" aria-hidden="true" />
                    <button
                      type="button"
                      className="drawing-rotate-handle"
                      data-drawing-rotate="true"
                      aria-label={`Rotate ${drawing.name}`}
                      title={`Rotate ${drawing.name} (hold Shift for 15° steps)`}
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
            )}

            {isPicture && singleSelected && !rangePicking && cropMode && drawingEdges.map(edge => {
              const handleLeft = edge.includes('left')
                ? `${activeCrop.left * 100}%`
                : edge.includes('right')
                  ? `${(1 - activeCrop.right) * 100}%`
                  : `${(activeCrop.left + visibleW / 2) * 100}%`;
              const handleTop = edge.includes('top')
                ? `${activeCrop.top * 100}%`
                : edge.includes('bottom')
                  ? `${(1 - activeCrop.bottom) * 100}%`
                  : `${(activeCrop.top + visibleH / 2) * 100}%`;
              return (
                <button
                  key={edge}
                  type="button"
                  className={'drawing-crop-handle ' + edge}
                  data-drawing-crop-edge={edge}
                  aria-label={`Crop ${drawing.name} ${edge.replace('-', ' ')}`}
                  title={`Crop ${edge.replace('-', ' ')}`}
                  style={{ left: handleLeft, top: handleTop }}
                >
                  <CropHandleSvg edge={edge} />
                </button>
              );
            })}
          </div>
        );
      })}

      {(() => {
        const selectedVisible = visibleDrawings.filter(d => selectedSet.has(d.id));
        const isSingleGroup = !rangePicking && selectedVisible.length >= 2 &&
          selectedVisible.every(d => d.groupId !== undefined && d.groupId === selectedVisible[0]?.groupId);
        if (!isSingleGroup) return null;
        const memberRects = selectedVisible
          .map(d => {
            const draftRect = multiBoxDraft?.get(d.id);
            const placement = draftRect
              ? { ...d.placement, ...drawingPlacementFromRect(draftRect, rows, columns, scale) }
              : d.placement;
            const rect = drawingScreenRect(placement, rows, columns, scale, scrollX, scrollY, headerLeft, headerTop);
            if (!rect) return undefined;
            const crop = d.kind === 'picture' ? normalizeCrop(d.crop) : emptyCrop;
            return {
              x: rect.x + crop.left * rect.width,
              y: rect.y + crop.top * rect.height,
              width: rect.width * Math.max(0.05, 1 - crop.left - crop.right),
              height: rect.height * Math.max(0.05, 1 - crop.top - crop.bottom),
            };
          })
          .filter((r): r is FigureRect => r !== undefined);
        if (memberRects.length < 2) return null;
        const minX = Math.min(...memberRects.map(r => r.x));
        const minY = Math.min(...memberRects.map(r => r.y));
        const maxR = Math.max(...memberRects.map(r => r.x + r.width));
        const maxB = Math.max(...memberRects.map(r => r.y + r.height));
        const groupScreen: FigureRect = { x: minX, y: minY, width: maxR - minX, height: maxB - minY };
        const maxZ = Math.max(...selectedVisible.map(d => 10 + (d.placement.zIndex ?? 0)));
        return (
          <div
            className="drawing-group-frame"
            aria-label="Grouped pictures frame"
            style={{
              transform: `translate3d(${groupScreen.x}px, ${groupScreen.y}px, 0)${groupFrameAngle ? ` rotate(${groupFrameAngle}deg)` : ''}`,
              width: groupScreen.width,
              height: groupScreen.height,
              zIndex: maxZ + 1,
            }}
          >
            <span className="drawing-rotate-stem" aria-hidden="true" />
            <button
              type="button"
              className="drawing-rotate-handle"
              data-drawing-group-rotate="true"
              aria-label="Rotate Group"
              title="Rotate Group (hold Shift for 15° steps)"
              onPointerDown={event => beginGroupRotate(event, selectedVisible, groupScreen)}
              onPointerMove={updateDrag}
              onPointerUp={finishDrag}
              onPointerCancel={cancelDrag}
              onLostPointerCapture={cancelDrag}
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
          </div>
        );
      })()}

      <input
        ref={changeInputRef}
        type="file"
        hidden
        style={{ display: 'none' }}
        accept="image/png,image/jpeg,image/webp,image/svg+xml,.png,.jpg,.jpeg,.webp,.svg"
        aria-label="Choose replacement picture from context menu"
        data-testid="context-change-picture-input"
        tabIndex={-1}
        onChange={handleChangePictureInput}
      />

      {contextMenu && createPortal(
        <div
          ref={contextMenuRef}
          className="ribbon-flyout chart-context-menu"
          role="menu"
          aria-label={contextMenu.drawing.kind === 'picture' ? 'Picture context menu' : 'Drawing context menu'}
          style={{
            left: contextMenuPos?.left ?? Math.max(8, Math.min(contextMenu.x, (typeof window !== 'undefined' ? window.innerWidth : 1280) - 220)),
            top: contextMenuPos?.top ?? Math.max(8, Math.min(contextMenu.y, (typeof window !== 'undefined' ? window.innerHeight : 800) - 380)),
            maxHeight: contextMenuPos?.maxHeight ?? (typeof window !== 'undefined' ? Math.max(120, window.innerHeight - 16) : 784),
            overflowY: 'auto',
          }}
          onPointerDown={event => event.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            onMouseEnter={closeContextSubmenuImmediate}
            onClick={() => {
              onCutDrawing(contextMenu.drawing.id);
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="cut" /></span>
            <span className="ribbon-flyout-label">Cut</span>
          </button>
          <button
            type="button"
            role="menuitem"
            onMouseEnter={closeContextSubmenuImmediate}
            onClick={() => {
              onCopyDrawing(contextMenu.drawing.id);
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="copy" /></span>
            <span className="ribbon-flyout-label">Copy</span>
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={!hasClipboardDrawing}
            onMouseEnter={closeContextSubmenuImmediate}
            onClick={() => {
              onPasteDrawing();
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="paste" /></span>
            <span className="ribbon-flyout-label">Paste</span>
          </button>
          {contextMenu.drawing.kind === 'shape' && (
            <div className="ribbon-flyout-divider" role="none">
              <button
                type="button"
                role="menuitem"
                onMouseEnter={closeContextSubmenuImmediate}
                onClick={() => {
                  const targetShape = contextMenu.drawing;
                  setContextMenu(undefined);
                  if (targetShape.kind === 'shape') startEditingShape(targetShape);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="editText" /></span>
                <span className="ribbon-flyout-label">Edit Text</span>
              </button>
            </div>
          )}
          {contextMenu.drawing.kind === 'picture' && (
            <>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onSetPictureInCell(contextMenu.drawing.id, true);
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="inCell" /></span>
                  <span className="ribbon-flyout-label">Place in Cell</span>
                </button>
              </div>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    changeTargetIdRef.current = contextMenu.drawing.id;
                    setContextMenu(undefined);
                    changeInputRef.current?.click();
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="change" /></span>
                  <span className="ribbon-flyout-label">Change Picture</span>
                </button>
              </div>
            </>
          )}
          <div className="ribbon-flyout-divider" role="none">
            <button
              ref={groupSubTriggerRef}
              type="button"
              role="menuitem"
              className="context-menu-submenu-item"
              aria-haspopup="menu"
              aria-expanded={contextSubmenu === 'group'}
              disabled={!canGroup && !canRegroup && !canUngroup}
              onMouseEnter={() => {
                if (canGroup || canRegroup || canUngroup) openContextSubmenu('group');
                else closeContextSubmenuImmediate();
              }}
              onMouseLeave={event => {
                const related = event.relatedTarget;
                if (!(related instanceof Node) || !contextSubmenuRef.current?.contains(related)) {
                  scheduleSubmenuClose();
                }
              }}
              onClick={() => { if (canGroup || canRegroup || canUngroup) openContextSubmenu('group'); }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="group" /></span>
              <span className="ribbon-flyout-label">Group</span>
              <span className="context-menu-arrow-slot" aria-hidden="true">
                <span className="ribbon-submenu-chevron" />
              </span>
            </button>
            <div className="context-menu-split-row" role="none">
              <button
                type="button"
                role="menuitem"
                className="context-menu-split-main"
                onMouseEnter={closeContextSubmenuImmediate}
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'bringToFront');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="bringToFront" /></span>
                <span className="ribbon-flyout-label">Bring to Front</span>
              </button>
              <button
                ref={bringSubTriggerRef}
                type="button"
                role="menuitem"
                className="context-menu-split-arrow"
                aria-label="Bring to Front options"
                aria-haspopup="menu"
                aria-expanded={contextSubmenu === 'bringToFront'}
                onMouseEnter={() => openContextSubmenu('bringToFront')}
                onMouseLeave={event => {
                  const related = event.relatedTarget;
                  if (!(related instanceof Node) || !contextSubmenuRef.current?.contains(related)) {
                    scheduleSubmenuClose();
                  }
                }}
                onClick={() => openContextSubmenu('bringToFront')}
              >
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            </div>
            <div className="context-menu-split-row" role="none">
              <button
                type="button"
                role="menuitem"
                className="context-menu-split-main"
                onMouseEnter={closeContextSubmenuImmediate}
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'sendToBack');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="sendToBack" /></span>
                <span className="ribbon-flyout-label">Send to Back</span>
              </button>
              <button
                ref={sendSubTriggerRef}
                type="button"
                role="menuitem"
                className="context-menu-split-arrow"
                aria-label="Send to Back options"
                aria-haspopup="menu"
                aria-expanded={contextSubmenu === 'sendToBack'}
                onMouseEnter={() => openContextSubmenu('sendToBack')}
                onMouseLeave={event => {
                  const related = event.relatedTarget;
                  if (!(related instanceof Node) || !contextSubmenuRef.current?.contains(related)) {
                    scheduleSubmenuClose();
                  }
                }}
                onClick={() => openContextSubmenu('sendToBack')}
              >
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            </div>
          </div>
          {contextMenu.drawing.kind === 'picture' && (
            <>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    const pic = contextMenu.drawing;
                    const targetAsset = pic.kind === 'picture' ? mediaById.get(pic.mediaId) : undefined;
                    if (pic.kind === 'picture' && targetAsset) savePictureAsFile(pic, targetAsset);
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="save" /></span>
                  <span className="ribbon-flyout-label">Save as Picture...</span>
                </button>
              </div>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onOpenAltText(contextMenu.drawing.id);
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="altText" /></span>
                  <span className="ribbon-flyout-label">View Alt Text...</span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onOpenFormatPane?.(contextMenu.drawing.id, 'sizeProps', 'size');
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="size" /></span>
                  <span className="ribbon-flyout-label">Size and Properties...</span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onOpenFormatPane?.(contextMenu.drawing.id, 'effects', 'shadow');
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="format" /></span>
                  <span className="ribbon-flyout-label">Format Picture...</span>
                </button>
              </div>
            </>
          )}
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onMouseEnter={closeContextSubmenuImmediate}
              onClick={() => {
                if (selectedSet.size > 1 && selectedSet.has(contextMenu.drawing.id) && onDeleteDrawings) {
                  onDeleteDrawings([...selectedSet]);
                } else {
                  onDeleteDrawing(contextMenu.drawing.id);
                }
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="delete" /></span>
              <span className="ribbon-flyout-label">Delete</span>
            </button>
          </div>
        </div>,
        document.body,
      )}
      {contextMenu && contextSubmenu && createPortal(
        <div
          ref={contextSubmenuRef}
          className="ribbon-flyout chart-context-menu context-menu-submenu"
          role="menu"
          aria-label={
            contextSubmenu === 'group'
              ? 'Group submenu'
              : contextSubmenu === 'bringToFront'
                ? 'Bring to Front submenu'
                : 'Send to Back submenu'
          }
          onPointerDown={event => event.stopPropagation()}
          onMouseEnter={clearSubmenuCloseTimer}
          onMouseLeave={event => {
            const activeTrigger = contextSubmenu === 'group'
              ? groupSubTriggerRef.current
              : contextSubmenu === 'bringToFront'
                ? bringSubTriggerRef.current
                : sendSubTriggerRef.current;
            const related = event.relatedTarget;
            if (!(related instanceof Node) || !activeTrigger?.contains(related)) {
              scheduleSubmenuClose();
            }
          }}
        >
          {contextSubmenu === 'group' && (
            <>
              <button
                type="button"
                role="menuitem"
                disabled={!canGroup}
                onClick={() => {
                  onGroupDrawings?.();
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="group" /></span>
                <span className="ribbon-flyout-label">Group</span>
              </button>
              <button
                type="button"
                role="menuitem"
                disabled={!canRegroup}
                onClick={() => {
                  onRegroupDrawings?.();
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="regroup" /></span>
                <span className="ribbon-flyout-label">Regroup</span>
              </button>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  disabled={!canUngroup}
                  onClick={() => {
                    onUngroupDrawings?.();
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="ungroup" /></span>
                  <span className="ribbon-flyout-label">Ungroup</span>
                </button>
              </div>
            </>
          )}
          {contextSubmenu === 'bringToFront' && (
            <>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'bringToFront');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="bringToFront" /></span>
                <span className="ribbon-flyout-label">Bring to Front</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'bringForward');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="bringForward" /></span>
                <span className="ribbon-flyout-label">Bring Forward</span>
              </button>
            </>
          )}
          {contextSubmenu === 'sendToBack' && (
            <>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'sendToBack');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="sendToBack" /></span>
                <span className="ribbon-flyout-label">Send to Back</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'sendBackward');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="sendBackward" /></span>
                <span className="ribbon-flyout-label">Send Backward</span>
              </button>
            </>
          )}
        </div>,
        document.body,
      )}
    </div>
  );
}
