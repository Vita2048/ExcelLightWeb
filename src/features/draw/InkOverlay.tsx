import {
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type KeyboardEvent,
  type PointerEvent,
} from 'react';
import { createPortal } from 'react-dom';
import {
  buildChiselHighlighterPath,
  inkSelectionBounds,
  inkStrokeBounds,
  rotateStrokeAboutCenter,
  scaleInkPoints,
  simplifyInkPoints,
  strokeInLasso,
  strokeIntersectsSegment,
  translateInkPoints,
  type InkBounds,
  type InkPoint,
  type InkStroke,
} from '../../core/ink';
import type { InkReorderAction, InkStrokePatch } from '../../application/ink-commands';
import type { DocumentId } from '../../core/workbook';
import { logicalPoint } from '../../grid/figure-geometry';
import { clamp, type GridAxis } from '../../grid/grid-geometry';
import { dashArrayFor } from '../charts/chart-chrome';
import { DrawingContextIcon } from '../drawings/DrawingOverlay';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import { inkEffectGradientStops, type DrawPenSlot, type DrawToolMode } from './draw-presets';
import type { FormatInkCategory, FormatInkSection } from './FormatInkPane';
import { rotatedResizeCursor } from '../../core/shape-geometry';

type InkResizeEdge =
  | 'top-left'
  | 'top'
  | 'top-right'
  | 'right'
  | 'bottom-right'
  | 'bottom'
  | 'bottom-left'
  | 'left';

const resizeEdges: readonly InkResizeEdge[] = [
  'top-left',
  'top',
  'top-right',
  'right',
  'bottom-right',
  'bottom',
  'bottom-left',
  'left',
];

function buildSmoothSvgPath(points: readonly { readonly x: number; readonly y: number }[]): string {
  if (points.length === 0) return '';
  if (points.length === 1) {
    const p = points[0]!;
    return `M ${p.x.toFixed(2)} ${p.y.toFixed(2)} L ${p.x.toFixed(2)} ${p.y.toFixed(2)}`;
  }
  if (points.length === 2) {
    const p0 = points[0]!;
    const p1 = points[1]!;
    return `M ${p0.x.toFixed(2)} ${p0.y.toFixed(2)} L ${p1.x.toFixed(2)} ${p1.y.toFixed(2)}`;
  }
  let d = `M ${points[0]!.x.toFixed(2)} ${points[0]!.y.toFixed(2)}`;
  for (let i = 1; i < points.length - 1; i++) {
    const curr = points[i]!;
    const next = points[i + 1]!;
    const midX = (curr.x + next.x) / 2;
    const midY = (curr.y + next.y) / 2;
    d += ` Q ${curr.x.toFixed(2)} ${curr.y.toFixed(2)} ${midX.toFixed(2)} ${midY.toFixed(2)}`;
  }
  const last = points[points.length - 1]!;
  d += ` L ${last.x.toFixed(2)} ${last.y.toFixed(2)}`;
  return d;
}

function saveInkAsPicture(strokes: readonly InkStroke[]) {
  const bounds = inkSelectionBounds(strokes);
  if (!bounds) return;
  const padding = 12;
  const exportScale = 2;
  const width = Math.max(24, Math.ceil(bounds.width + padding * 2));
  const height = Math.max(24, Math.ceil(bounds.height + padding * 2));
  const canvas = document.createElement('canvas');
  canvas.width = width * exportScale;
  canvas.height = height * exportScale;
  const ctx = canvas.getContext('2d');
  if (!ctx) return;
  ctx.scale(exportScale, exportScale);
  ctx.translate(padding - bounds.x, padding - bounds.y);

  const ordered = [...strokes].sort((a, b) => (a.zIndex ?? 0) - (b.zIndex ?? 0));
  for (const stroke of ordered) {
    if (stroke.hidden || stroke.points.length === 0) continue;
    ctx.save();
    ctx.globalAlpha = stroke.opacity;
    ctx.lineCap = stroke.tool === 'highlighter' ? 'square' : 'round';
    ctx.lineJoin = 'round';
    ctx.lineWidth = stroke.width;

    const dash = dashArrayFor(stroke.dash, stroke.width);
    if (dash) {
      ctx.setLineDash(dash.split(/\s+/).map(Number).filter(n => Number.isFinite(n) && n > 0));
    }

    const rot = stroke.rotation ?? 0;
    if (rot !== 0) {
      const sb = inkStrokeBounds(stroke);
      const rcx = sb.x + sb.width / 2;
      const rcy = sb.y + sb.height / 2;
      ctx.translate(rcx, rcy);
      ctx.rotate((rot * Math.PI) / 180);
      ctx.translate(-rcx, -rcy);
    }

    const stops = inkEffectGradientStops(stroke.effect);
    if (stops.length > 0) {
      const sb = inkStrokeBounds(stroke);
      const grad = ctx.createLinearGradient(sb.x, sb.y, sb.x + sb.width, sb.y + sb.height);
      for (const s of stops) {
        grad.addColorStop(parseFloat(s.offset) / 100, s.color);
      }
      ctx.strokeStyle = grad;
      ctx.fillStyle = grad;
    } else {
      ctx.strokeStyle = `#${stroke.colorRgb}`;
      ctx.fillStyle = `#${stroke.colorRgb}`;
    }

    if (stroke.tool === 'highlighter' && typeof Path2D !== 'undefined') {
      ctx.fill(new Path2D(buildChiselHighlighterPath(stroke.points, stroke.width)));
    } else if (stroke.points.length === 1) {
      const pt = stroke.points[0]!;
      ctx.beginPath();
      ctx.arc(pt.x, pt.y, stroke.width / 2, 0, Math.PI * 2);
      ctx.fill();
    } else {
      ctx.beginPath();
      ctx.moveTo(stroke.points[0]!.x, stroke.points[0]!.y);
      for (let i = 1; i < stroke.points.length - 1; i++) {
        const curr = stroke.points[i]!;
        const next = stroke.points[i + 1]!;
        ctx.quadraticCurveTo(curr.x, curr.y, (curr.x + next.x) / 2, (curr.y + next.y) / 2);
      }
      const last = stroke.points[stroke.points.length - 1]!;
      ctx.lineTo(last.x, last.y);
      ctx.stroke();
    }
    ctx.restore();
  }

  canvas.toBlob(blob => {
    if (!blob) return;
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    const baseName = (strokes[0]?.name ?? 'Ink').replace(/[^\w.-]+/g, '_');
    link.href = url;
    link.download = `${baseName}.png`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }, 'image/png');
}

export interface InkOverlayProps {
  readonly strokes: readonly InkStroke[];
  readonly activeTool: DrawToolMode;
  readonly activePenSlot: DrawPenSlot;
  readonly selectedInkIds: readonly DocumentId[];
  readonly hasClipboardInk: boolean;
  readonly rangePicking?: boolean;
  readonly rows: GridAxis;
  readonly columns: GridAxis;
  readonly scale: number;
  readonly scrollX: number;
  readonly scrollY: number;
  readonly headerLeft: number;
  readonly headerTop: number;
  readonly bodyWidth: number;
  readonly bodyHeight: number;
  readonly scrollContainer: () => HTMLDivElement | null;
  readonly scrollOrigin: (node: HTMLDivElement) => { readonly x: number; readonly y: number };
  readonly onSelectInk: (inkIds: readonly DocumentId[], additive?: boolean) => void;
  readonly onCommitStroke: (points: readonly InkPoint[]) => void;
  readonly onEraseStrokes: (inkIds: readonly DocumentId[]) => void;
  readonly onUpdateStrokes: (
    updates: readonly { readonly id: DocumentId; readonly patch: InkStrokePatch }[],
    label?: string,
  ) => void;
  readonly onReorderInk: (inkIds: readonly DocumentId[], action: InkReorderAction) => void;
  readonly onGroupInk: (inkIds: readonly DocumentId[]) => void;
  readonly onUngroupInk: (inkIds: readonly DocumentId[]) => void;
  readonly onCopyInk: (inkIds: readonly DocumentId[]) => void;
  readonly onCutInk: (inkIds: readonly DocumentId[]) => void;
  readonly onPasteInk: () => void;
  readonly onDuplicateInk: (inkIds: readonly DocumentId[]) => void;
  readonly onDeleteInk: (inkIds: readonly DocumentId[]) => void;
  readonly onOpenFormatInkPane: (category: FormatInkCategory, section?: FormatInkSection) => void;
  readonly onExitDrawTool: () => void;
  readonly onFocusGrid: () => void;
  readonly inkPointsOverrides?: ReadonlyMap<DocumentId, readonly InkPoint[]> | undefined;
  readonly suppressSelectionBox?: boolean;
  readonly onMixedContextMenu?: ((x: number, y: number) => void) | undefined;
  readonly onDragFloatingMove?: ((dx: number, dy: number, commit: boolean) => void) | undefined;
}

export function InkOverlay({
  strokes,
  activeTool,
  activePenSlot,
  selectedInkIds,
  hasClipboardInk,
  rangePicking = false,
  inkPointsOverrides,
  suppressSelectionBox = false,
  rows,
  columns,
  scale,
  scrollX,
  scrollY,
  headerLeft,
  headerTop,
  bodyWidth,
  bodyHeight,
  scrollContainer,
  scrollOrigin,
  onSelectInk,
  onCommitStroke,
  onEraseStrokes,
  onUpdateStrokes,
  onReorderInk,
  onGroupInk,
  onUngroupInk,
  onCopyInk,
  onCutInk,
  onPasteInk,
  onDuplicateInk,
  onDeleteInk,
  onOpenFormatInkPane,
  onExitDrawTool,
  onMixedContextMenu,
  onDragFloatingMove,
  onFocusGrid,
}: InkOverlayProps) {
  const [draftPoints, setDraftPoints] = useState<readonly InkPoint[] | undefined>(undefined);
  const [lassoPoints, setLassoPoints] = useState<readonly InkPoint[] | undefined>(undefined);
  const [erasingIds, setErasingIds] = useState<ReadonlySet<DocumentId>>(() => new Set());
  const [transformDraft, setTransformDraft] = useState<{
    readonly ids: readonly DocumentId[];
    readonly pointsById: ReadonlyMap<DocumentId, readonly InkPoint[]>;
    readonly rotationById?: ReadonlyMap<DocumentId, number> | undefined;
    readonly boxRotation?: number | undefined;
  } | undefined>(undefined);

  const [contextMenu, setContextMenu] = useState<{
    readonly strokeIds: readonly DocumentId[];
    readonly x: number;
    readonly y: number;
  } | undefined>(undefined);
  const [contextMenuPos, setContextMenuPos] = useState<{
    readonly left: number;
    readonly top: number;
    readonly maxHeight: number;
  } | undefined>(undefined);
  const [contextSubmenu, setContextSubmenu] = useState<'bringToFront' | 'sendToBack' | undefined>(undefined);

  const boxRef = useRef<HTMLDivElement>(null);
  const contextMenuRef = useRef<HTMLDivElement>(null);
  const contextSubmenuRef = useRef<HTMLDivElement>(null);
  const bringSubTriggerRef = useRef<HTMLButtonElement>(null);
  const sendSubTriggerRef = useRef<HTMLButtonElement>(null);
  const submenuCloseTimer = useRef<number | undefined>(undefined);

  const drawSessionRef = useRef<{
    readonly mode: 'draw' | 'erase' | 'lasso';
    readonly pointerId: number;
    points: InkPoint[];
    lastPoint: InkPoint;
    erased: Set<DocumentId>;
  } | undefined>(undefined);

  const manipSessionRef = useRef<{
    readonly kind: 'move' | 'resize' | 'rotate';
    readonly pointerId: number;
    readonly delegated?: boolean;
    readonly edge?: InkResizeEdge;
    readonly startLogical: InkPoint;
    readonly startClient: { readonly x: number; readonly y: number };
    readonly centerClient: { readonly x: number; readonly y: number };
    readonly startBounds: InkBounds;
    readonly baseStrokes: readonly InkStroke[];
    readonly lockAspect: boolean;
  } | undefined>(undefined);

  const visibleStrokes = useMemo(
    () =>
      [...strokes]
        .filter(s => !s.hidden)
        .sort((a, b) => (a.zIndex ?? 0) - (b.zIndex ?? 0)),
    [strokes],
  );

  const selectedSet = useMemo(() => new Set(selectedInkIds), [selectedInkIds]);
  const selectedStrokes = useMemo(
    () => visibleStrokes.filter(s => selectedSet.has(s.id)),
    [visibleStrokes, selectedSet],
  );

  const renderedStrokes = useMemo(() => {
    if (!transformDraft && !inkPointsOverrides) return visibleStrokes;
    return visibleStrokes.map(s => {
      const override = transformDraft?.pointsById.get(s.id) ?? inkPointsOverrides?.get(s.id);
      const rotOverride = transformDraft?.rotationById?.get(s.id);
      if (!override && rotOverride === undefined) return s;
      return {
        ...s,
        ...(override ? { points: override } : {}),
        ...(rotOverride !== undefined ? { rotation: rotOverride } : {}),
      };
    });
  }, [visibleStrokes, transformDraft, inkPointsOverrides]);

  const effectiveSelectedStrokes = useMemo(
    () => renderedStrokes.filter(s => selectedSet.has(s.id)),
    [renderedStrokes, selectedSet],
  );

  const selectionBounds = useMemo(
    () => (activeTool === 'select' && !rangePicking ? inkSelectionBounds(effectiveSelectedStrokes) : undefined),
    [activeTool, rangePicking, effectiveSelectedStrokes],
  );

  function toLogical(clientX: number, clientY: number): InkPoint {
    const node = scrollContainer();
    if (!node) return { x: 0, y: 0 };
    const bounds = node.getBoundingClientRect();
    const origin = scrollOrigin(node);
    return {
      x: logicalPoint(clientX - bounds.left, headerLeft, columns, origin.x, scale),
      y: logicalPoint(clientY - bounds.top, headerTop, rows, origin.y, scale),
    };
  }

  function toOverlayX(lx: number): number {
    const track = columns.at(clamp(lx * scale, 0, Math.max(0, columns.total - 0.001))) ?? columns.last;
    return track ? columns.screen(track, scrollX) + (lx * scale - track.start) : lx * scale - scrollX;
  }

  function toOverlayY(ly: number): number {
    const track = rows.at(clamp(ly * scale, 0, Math.max(0, rows.total - 0.001))) ?? rows.last;
    return track ? rows.screen(track, scrollY) + (ly * scale - track.start) : ly * scale - scrollY;
  }

  function expandGroupIds(ids: readonly DocumentId[]): DocumentId[] {
    const result = new Set<DocumentId>(ids);
    const groupIds = new Set<DocumentId>();
    for (const s of visibleStrokes) {
      if (result.has(s.id) && s.groupId) groupIds.add(s.groupId);
    }
    if (groupIds.size > 0) {
      for (const s of visibleStrokes) {
        if (s.groupId && groupIds.has(s.groupId)) result.add(s.id);
      }
    }
    return [...result];
  }

  useLayoutEffect(() => {
    if (!contextMenu) {
      setContextSubmenu(undefined);
      setContextMenuPos(undefined);
      return;
    }
    const node = contextMenuRef.current;
    if (!node) return;
    const rect = node.getBoundingClientRect();
    const margin = 8;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const maxHeight = Math.max(120, vh - margin * 2);
    const height = Math.min(rect.height, maxHeight);
    const left = contextMenu.x + rect.width <= vw - margin
      ? Math.max(margin, contextMenu.x)
      : Math.max(margin, Math.min(vw - rect.width - margin, contextMenu.x - rect.width));
    const top = contextMenu.y + height <= vh - margin
      ? Math.max(margin, contextMenu.y)
      : Math.max(margin, Math.min(vh - height - margin, contextMenu.y - height));
    setContextMenuPos({ left, top, maxHeight });
  }, [contextMenu]);

  useLayoutEffect(() => {
    if (!contextMenu || !contextSubmenu || !contextSubmenuRef.current) return;
    const trigger = contextSubmenu === 'bringToFront' ? bringSubTriggerRef.current : sendSubTriggerRef.current;
    if (!trigger) return;
    positionRibbonPopup(trigger, contextSubmenuRef.current, true);
  }, [contextMenu, contextSubmenu]);

  useEffect(() => {
    if (!contextMenu) return;
    const handleOutside = (event: Event) => {
      const target = event.target as Node | null;
      if (
        event.type === 'pointerdown' &&
        (contextMenuRef.current?.contains(target) || contextSubmenuRef.current?.contains(target))
      ) {
        return;
      }
      if (event.type === 'keydown' && (event as globalThis.KeyboardEvent).key !== 'Escape') return;
      setContextMenu(undefined);
      setContextSubmenu(undefined);
    };
    window.addEventListener('pointerdown', handleOutside, true);
    window.addEventListener('keydown', handleOutside, true);
    return () => {
      window.removeEventListener('pointerdown', handleOutside, true);
      window.removeEventListener('keydown', handleOutside, true);
    };
  }, [contextMenu]);

  function clearSubmenuTimer() {
    if (submenuCloseTimer.current !== undefined) {
      window.clearTimeout(submenuCloseTimer.current);
      submenuCloseTimer.current = undefined;
    }
  }

  function openSubmenu(kind: 'bringToFront' | 'sendToBack') {
    clearSubmenuTimer();
    setContextSubmenu(kind);
  }

  function scheduleSubmenuClose() {
    clearSubmenuTimer();
    submenuCloseTimer.current = window.setTimeout(() => {
      setContextSubmenu(undefined);
    }, 120);
  }

  function handleDrawSurfacePointerDown(event: PointerEvent<HTMLDivElement>) {
    if (rangePicking || event.button !== 0 || activeTool === 'select') return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const pt = toLogical(event.clientX, event.clientY);
    const pressure = event.pointerType === 'pen' && event.pressure > 0 ? event.pressure : undefined;
    const initialPt: InkPoint = pressure !== undefined ? { ...pt, pressure } : pt;
    try {
      event.currentTarget.setPointerCapture(event.pointerId);
    } catch {
      // Ignore synthetic events without active pointer capture.
    }

    if (activeTool === 'eraser') {
      const hit = visibleStrokes.filter(s => strokeIntersectsSegment(s, pt.x, pt.y, pt.x, pt.y, 10 / scale));
      const erased = new Set(hit.map(s => s.id));
      drawSessionRef.current = {
        mode: 'erase',
        pointerId: event.pointerId,
        points: [pt],
        lastPoint: pt,
        erased,
      };
      setErasingIds(new Set(erased));
      return;
    }

    if (activeTool === 'lasso') {
      drawSessionRef.current = {
        mode: 'lasso',
        pointerId: event.pointerId,
        points: [pt],
        lastPoint: pt,
        erased: new Set(),
      };
      setLassoPoints([pt]);
      return;
    }

    drawSessionRef.current = {
      mode: 'draw',
      pointerId: event.pointerId,
      points: [initialPt],
      lastPoint: initialPt,
      erased: new Set(),
    };
    setDraftPoints([initialPt]);
  }

  function handleDrawSurfacePointerMove(event: PointerEvent<HTMLDivElement>) {
    const sess = drawSessionRef.current;
    if (!sess || sess.pointerId !== event.pointerId) return;
    event.preventDefault();
    const pt = toLogical(event.clientX, event.clientY);
    if (sess.mode === 'erase') {
      for (const s of visibleStrokes) {
        if (!sess.erased.has(s.id) && strokeIntersectsSegment(s, sess.lastPoint.x, sess.lastPoint.y, pt.x, pt.y, 10 / scale)) {
          sess.erased.add(s.id);
        }
      }
      sess.lastPoint = pt;
      setErasingIds(new Set(sess.erased));
      return;
    }

    if (Math.hypot(pt.x - sess.lastPoint.x, pt.y - sess.lastPoint.y) < 1.2) return;
    const pressure = event.pointerType === 'pen' && event.pressure > 0 ? event.pressure : undefined;
    const nextPt: InkPoint = pressure !== undefined ? { ...pt, pressure } : pt;
    sess.points.push(nextPt);
    sess.lastPoint = nextPt;
    if (sess.mode === 'lasso') {
      setLassoPoints([...sess.points]);
    } else {
      setDraftPoints([...sess.points]);
    }
  }

  function handleDrawSurfacePointerUp(event: PointerEvent<HTMLDivElement>) {
    const sess = drawSessionRef.current;
    if (!sess || sess.pointerId !== event.pointerId) return;
    drawSessionRef.current = undefined;
    try {
      if (event.currentTarget.hasPointerCapture(event.pointerId)) {
        event.currentTarget.releasePointerCapture(event.pointerId);
      }
    } catch {
      // Ignore synthetic capture errors.
    }

    if (sess.mode === 'erase') {
      const toErase = [...sess.erased];
      setErasingIds(new Set());
      if (toErase.length > 0) {
        onEraseStrokes(toErase);
      }
      return;
    }

    if (sess.mode === 'lasso') {
      const poly = sess.points;
      setLassoPoints(undefined);
      if (poly.length >= 3) {
        const matched = visibleStrokes.filter(s => strokeInLasso(s, poly)).map(s => s.id);
        onSelectInk(expandGroupIds(matched));
        onExitDrawTool();
      }
      return;
    }

    const finalPts = simplifyInkPoints(sess.points, 1.25);
    setDraftPoints(undefined);
    if (finalPts.length >= 1) {
      onCommitStroke(finalPts);
    }
  }

  function beginManipulation(
    event: PointerEvent<HTMLElement>,
    kind: 'move' | 'resize' | 'rotate',
    edge?: InkResizeEdge,
  ) {
    if (event.button !== 0 || !selectionBounds || selectedStrokes.length === 0) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const startLogical = toLogical(event.clientX, event.clientY);
    const boxRect = boxRef.current?.getBoundingClientRect();
    const centerClient = boxRect
      ? { x: boxRect.left + boxRect.width / 2, y: boxRect.top + boxRect.height / 2 }
      : { x: event.clientX, y: event.clientY };
    const lockAspect = selectedStrokes.some(s => s.lockAspectRatio === true);
    const delegated = kind === 'move' && Boolean(onDragFloatingMove);
    manipSessionRef.current = {
      kind,
      pointerId: event.pointerId,
      ...(delegated ? { delegated: true } : {}),
      ...(edge ? { edge } : {}),
      startLogical,
      startClient: { x: event.clientX, y: event.clientY },
      centerClient,
      startBounds: selectionBounds,
      baseStrokes: selectedStrokes,
      lockAspect,
    };
    try {
      event.currentTarget.setPointerCapture(event.pointerId);
    } catch {
      // Ignore synthetic events.
    }
  }

  function computeTransformedState(
    sess: NonNullable<typeof manipSessionRef.current>,
    clientX: number,
    clientY: number,
    shiftKey: boolean,
  ): {
    readonly pointsById: ReadonlyMap<DocumentId, readonly InkPoint[]>;
    readonly rotationById?: ReadonlyMap<DocumentId, number> | undefined;
    readonly boxRotation?: number | undefined;
  } {
    const pt = toLogical(clientX, clientY);
    const pointsById = new Map<DocumentId, readonly InkPoint[]>();
    if (sess.kind === 'move') {
      const dx = Math.max(-sess.startBounds.x, pt.x - sess.startLogical.x);
      const dy = Math.max(-sess.startBounds.y, pt.y - sess.startLogical.y);
      for (const s of sess.baseStrokes) {
        pointsById.set(s.id, translateInkPoints(s.points, dx, dy));
      }
      return { pointsById };
    }

    if (sess.kind === 'rotate') {
      const cx = sess.startBounds.x + sess.startBounds.width / 2;
      const cy = sess.startBounds.y + sess.startBounds.height / 2;
      const startAng = Math.atan2(sess.startClient.y - sess.centerClient.y, sess.startClient.x - sess.centerClient.x);
      const curAng = Math.atan2(clientY - sess.centerClient.y, clientX - sess.centerClient.x);
      const rawDelta = ((curAng - startAng) * 180) / Math.PI;
      const rotationById = new Map<DocumentId, number>();

      if (sess.baseStrokes.length === 1) {
        const base = sess.baseStrokes[0]!;
        const rawTarget = (base.rotation ?? 0) + rawDelta;
        const snapped = shiftKey ? Math.round(rawTarget / 15) * 15 : Math.round(rawTarget);
        const nextRotation = ((snapped % 360) + 360) % 360;
        rotationById.set(base.id, nextRotation);
        return { pointsById, rotationById, boxRotation: nextRotation };
      }

      const deltaDeg = shiftKey ? Math.round(rawDelta / 15) * 15 : Math.round(rawDelta);
      for (const s of sess.baseStrokes) {
        const res = rotateStrokeAboutCenter(s, cx, cy, deltaDeg);
        pointsById.set(s.id, res.points);
        rotationById.set(s.id, res.rotation);
      }
      return { pointsById, rotationById };
    }

    const rawDx = pt.x - sess.startLogical.x;
    const rawDy = pt.y - sess.startLogical.y;
    const singleRot = sess.baseStrokes.length === 1 ? (sess.baseStrokes[0]!.rotation ?? 0) : 0;
    const rad = (-singleRot * Math.PI) / 180;
    const dx = singleRot !== 0 ? rawDx * Math.cos(rad) - rawDy * Math.sin(rad) : rawDx;
    const dy = singleRot !== 0 ? rawDx * Math.sin(rad) + rawDy * Math.cos(rad) : rawDy;
    let nextX = sess.startBounds.x;
    let nextY = sess.startBounds.y;
    let nextW = sess.startBounds.width;
    let nextH = sess.startBounds.height;
    const edge = sess.edge ?? 'bottom-right';

    if (edge.includes('right')) nextW = Math.max(12, sess.startBounds.width + dx);
    if (edge.includes('bottom')) nextH = Math.max(12, sess.startBounds.height + dy);
    if (edge.includes('left')) {
      const clampedDx = Math.min(dx, sess.startBounds.width - 12);
      nextX = Math.max(0, sess.startBounds.x + clampedDx);
      nextW = sess.startBounds.x + sess.startBounds.width - nextX;
    }
    if (edge.includes('top')) {
      const clampedDy = Math.min(dy, sess.startBounds.height - 12);
      nextY = Math.max(0, sess.startBounds.y + clampedDy);
      nextH = sess.startBounds.y + sess.startBounds.height - nextY;
    }

    const isCorner =
      edge === 'top-left' ||
      edge === 'top-right' ||
      edge === 'bottom-left' ||
      edge === 'bottom-right';
    const preserveAspect = isCorner ? !shiftKey : (shiftKey || sess.lockAspect);
    if (preserveAspect) {
      const ratio = sess.startBounds.width / Math.max(1, sess.startBounds.height);
      if (edge === 'left' || edge === 'right') {
        nextH = Math.max(12, nextW / ratio);
      } else if (edge === 'top' || edge === 'bottom') {
        nextW = Math.max(12, nextH * ratio);
      } else {
        const scaleW = nextW / Math.max(1, sess.startBounds.width);
        const scaleH = nextH / Math.max(1, sess.startBounds.height);
        const uni = Math.abs(scaleW - 1) >= Math.abs(scaleH - 1) ? scaleW : scaleH;
        nextW = Math.max(12, sess.startBounds.width * uni);
        nextH = Math.max(12, sess.startBounds.height * uni);
        if (edge.includes('left')) nextX = Math.max(0, sess.startBounds.x + sess.startBounds.width - nextW);
        if (edge.includes('top')) nextY = Math.max(0, sess.startBounds.y + sess.startBounds.height - nextH);
      }
    }

    const toBounds: InkBounds = { x: nextX, y: nextY, width: nextW, height: nextH };
    for (const s of sess.baseStrokes) {
      pointsById.set(s.id, scaleInkPoints(s.points, sess.startBounds, toBounds, 4));
    }
    return { pointsById };
  }

  function handleManipMove(event: PointerEvent<HTMLElement>) {
    const sess = manipSessionRef.current;
    if (!sess || sess.pointerId !== event.pointerId) return;
    event.preventDefault();
    if (sess.delegated && onDragFloatingMove) {
      const pt = toLogical(event.clientX, event.clientY);
      onDragFloatingMove(pt.x - sess.startLogical.x, pt.y - sess.startLogical.y, false);
      return;
    }
    const next = computeTransformedState(sess, event.clientX, event.clientY, event.shiftKey);
    setTransformDraft({
      ids: sess.baseStrokes.map(s => s.id),
      pointsById: next.pointsById,
      ...(next.rotationById ? { rotationById: next.rotationById } : {}),
      ...(next.boxRotation !== undefined ? { boxRotation: next.boxRotation } : {}),
    });
  }

  function handleManipEnd(event: PointerEvent<HTMLElement>) {
    const sess = manipSessionRef.current;
    if (!sess || sess.pointerId !== event.pointerId) return;
    manipSessionRef.current = undefined;
    try {
      if (event.currentTarget.hasPointerCapture(event.pointerId)) {
        event.currentTarget.releasePointerCapture(event.pointerId);
      }
    } catch {
      // Ignore.
    }
    if (sess.delegated && onDragFloatingMove) {
      const pt = toLogical(event.clientX, event.clientY);
      const dx = pt.x - sess.startLogical.x;
      const dy = pt.y - sess.startLogical.y;
      if (Math.hypot(dx, dy) >= 1) onDragFloatingMove(dx, dy, true);
      else onDragFloatingMove(0, 0, false);
      return;
    }
    const next = computeTransformedState(sess, event.clientX, event.clientY, event.shiftKey);
    setTransformDraft(undefined);
    const updates = sess.baseStrokes.map(s => {
      const pts = next.pointsById.get(s.id);
      const rot = next.rotationById?.get(s.id);
      return {
        id: s.id,
        patch: {
          ...(pts !== undefined ? { points: pts } : {}),
          ...(rot !== undefined ? { rotation: rot } : {}),
        },
      };
    });
    const label = sess.kind === 'move' ? 'Move Ink' : sess.kind === 'resize' ? 'Resize Ink' : 'Rotate Ink';
    onUpdateStrokes(updates, label);
  }

  function handleSelectionKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (selectedInkIds.length === 0) return;
    const mod = event.ctrlKey || event.metaKey;
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      setContextMenu(undefined);
      onSelectInk([]);
      onFocusGrid();
      return;
    }
    if (event.key === 'Delete' || event.key === 'Backspace') {
      event.preventDefault();
      event.stopPropagation();
      onDeleteInk(selectedInkIds);
      onFocusGrid();
      return;
    }
    if (mod && event.key.toLowerCase() === 'c') {
      event.preventDefault();
      event.stopPropagation();
      onCopyInk(selectedInkIds);
      return;
    }
    if (mod && event.key.toLowerCase() === 'x') {
      event.preventDefault();
      event.stopPropagation();
      onCutInk(selectedInkIds);
      return;
    }
    if (mod && event.key.toLowerCase() === 'v') {
      event.preventDefault();
      event.stopPropagation();
      onPasteInk();
      return;
    }
    if (mod && event.key.toLowerCase() === 'd') {
      event.preventDefault();
      event.stopPropagation();
      onDuplicateInk(selectedInkIds);
      return;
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
      const bounds = inkSelectionBounds(selectedStrokes);
      const clampedDx = bounds ? Math.max(-bounds.x, dx) : dx;
      const clampedDy = bounds ? Math.max(-bounds.y, dy) : dy;
      onUpdateStrokes(
        selectedStrokes.map(s => ({
          id: s.id,
          patch: { points: translateInkPoints(s.points, clampedDx, clampedDy) },
        })),
        'Nudge Ink',
      );
    }
  }

  const isDrawingToolActive = !rangePicking && activeTool !== 'select';
  const cursorStyle =
    activeTool === 'eraser'
      ? 'cell'
      : activeTool === 'lasso'
        ? 'crosshair'
        : isDrawingToolActive
          ? 'crosshair'
          : undefined;

  const boxRotation =
    transformDraft?.boxRotation !== undefined
      ? transformDraft.boxRotation
      : effectiveSelectedStrokes.length === 1
        ? (effectiveSelectedStrokes[0]!.rotation ?? 0)
        : 0;

  const boxScreen = selectionBounds
    ? {
        x: toOverlayX(selectionBounds.x),
        y: toOverlayY(selectionBounds.y),
        width: Math.max(12, toOverlayX(selectionBounds.x + selectionBounds.width) - toOverlayX(selectionBounds.x)),
        height: Math.max(12, toOverlayY(selectionBounds.y + selectionBounds.height) - toOverlayY(selectionBounds.y)),
      }
    : undefined;

  const maxSelectedZ = useMemo(
    () => selectedStrokes.reduce((max, s) => Math.max(max, s.zIndex ?? 0), 0),
    [selectedStrokes],
  );

  const contextTargets = useMemo(() => {
    if (!contextMenu) return [];
    const targetSet = new Set(contextMenu.strokeIds);
    return visibleStrokes.filter(s => targetSet.has(s.id));
  }, [contextMenu, visibleStrokes]);
  const canGroupContext = contextTargets.length >= 2 && new Set(contextTargets.map(s => s.groupId ?? s.id)).size > 1;
  const canUngroupContext = contextTargets.some(s => s.groupId !== undefined);

  return (
    <>
      {renderedStrokes.map(stroke => {
        const screenPts = stroke.points.map(pt => ({ x: toOverlayX(pt.x), y: toOverlayY(pt.y) }));
        const pathD = buildSmoothSvgPath(screenPts);
        const isErasing = erasingIds.has(stroke.id);
        const isSelected = selectedSet.has(stroke.id);
        const effectGradId = stroke.effect && stroke.effect !== 'solid' ? `ink-eff-${stroke.effect}-${stroke.id}` : undefined;
        const effectStops = effectGradId ? inkEffectGradientStops(stroke.effect) : [];
        const strokeColor = effectGradId ? `url(#${effectGradId})` : `#${stroke.colorRgb}`;
        const dashArray = dashArrayFor(stroke.dash, stroke.width * scale);
        const hitWidth = Math.max(14, stroke.width * scale + 10);
        const strokeRot = stroke.rotation ?? 0;
        const sb = strokeRot !== 0 ? inkStrokeBounds(stroke) : undefined;
        const rotCenterX = sb ? toOverlayX(sb.x + sb.width / 2) : 0;
        const rotCenterY = sb ? toOverlayY(sb.y + sb.height / 2) : 0;

        return (
          <div
            key={stroke.id}
            className="ink-overlay ink-stroke-layer"
            style={{
              left: headerLeft,
              top: headerTop,
              width: Math.max(0, bodyWidth),
              height: Math.max(0, bodyHeight),
              zIndex: 10 + (stroke.zIndex ?? 0),
              pointerEvents: 'none',
            }}
          >
            <svg
              className="ink-svg-layer"
              width={Math.max(1, bodyWidth)}
              height={Math.max(1, bodyHeight)}
              aria-hidden="true"
            >
              {effectGradId && (
                <defs>
                  <linearGradient id={effectGradId} x1="0%" y1="0%" x2="100%" y2="100%">
                    {effectStops.map(stop => (
                      <stop key={stop.offset} offset={stop.offset} stopColor={stop.color} />
                    ))}
                  </linearGradient>
                </defs>
              )}
              <g
                data-ink-id={stroke.id}
                data-ink-selected={isSelected ? 'true' : undefined}
                transform={strokeRot !== 0 ? `rotate(${strokeRot} ${rotCenterX} ${rotCenterY})` : undefined}
                className={
                  'ink-stroke-group' +
                  (isSelected ? ' selected' : '') +
                  (isErasing ? ' erasing' : '')
                }
                style={{
                  opacity: isErasing ? Math.min(0.25, stroke.opacity) : stroke.opacity,
                  ...(stroke.tool === 'highlighter' ? { mixBlendMode: 'screen' } : {}),
                }}
              >
                {stroke.tool === 'highlighter' ? (
                  <path
                    data-ink-chisel="true"
                    d={buildChiselHighlighterPath(screenPts, Math.max(2, stroke.width * scale))}
                    fill={strokeColor}
                    stroke="none"
                  />
                ) : screenPts.length === 1 ? (
                  <circle
                    cx={screenPts[0]!.x}
                    cy={screenPts[0]!.y}
                    r={Math.max(1.5, (stroke.width * scale) / 2)}
                    fill={strokeColor}
                  />
                ) : (
                  <path
                    d={pathD}
                    fill="none"
                    stroke={strokeColor}
                    strokeWidth={Math.max(0.75, stroke.width * scale)}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    strokeDasharray={dashArray ?? (stroke.tool === 'pencil' ? '0.6 0.4' : undefined)}
                  />
                )}
                {activeTool === 'select' && !rangePicking && (
                  <path
                    d={pathD}
                    fill="none"
                    stroke="transparent"
                    strokeWidth={hitWidth}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                    data-ink-hit={stroke.id}
                    aria-label={stroke.name ?? 'Ink stroke'}
                    style={{ pointerEvents: 'stroke', cursor: 'move' }}
                    onPointerDown={event => {
                      if (event.button !== 0 && event.button !== 2) return;
                      event.stopPropagation();
                      const additive = event.ctrlKey || event.metaKey || event.shiftKey;
                      const expanded = expandGroupIds([stroke.id]);
                      if (additive) {
                        const already = selectedSet.has(stroke.id);
                        const nextIds = already
                          ? selectedInkIds.filter(id => !expanded.includes(id))
                          : [...new Set([...selectedInkIds, ...expanded])];
                        onSelectInk(nextIds, true);
                      } else if (!selectedSet.has(stroke.id) || onMixedContextMenu) {
                        onSelectInk(expanded, false);
                      }
                      if (event.button === 0) {
                        requestAnimationFrame(() => boxRef.current?.focus({ preventScroll: true }));
                      }
                    }}
                    onContextMenu={event => {
                      event.preventDefault();
                      event.stopPropagation();
                      const nextIds = selectedSet.has(stroke.id)
                        ? selectedInkIds
                        : expandGroupIds([stroke.id]);
                      if (!selectedSet.has(stroke.id)) {
                        onSelectInk(nextIds, false);
                      } else if (onMixedContextMenu) {
                        onMixedContextMenu(event.clientX, event.clientY);
                        return;
                      }
                      setContextMenu({ strokeIds: nextIds, x: event.clientX, y: event.clientY });
                    }}
                  />
                )}
              </g>
            </svg>
          </div>
        );
      })}

      <div
        className={'ink-overlay' + (isDrawingToolActive ? ' drawing-active' : '')}
        data-ink-tool={activeTool}
        style={{
          left: headerLeft,
          top: headerTop,
          width: Math.max(0, bodyWidth),
          height: Math.max(0, bodyHeight),
          zIndex: isDrawingToolActive ? 1000 : 9,
          pointerEvents: isDrawingToolActive ? 'auto' : 'none',
          ...(cursorStyle ? { cursor: cursorStyle } : {}),
        }}
        onPointerDown={handleDrawSurfacePointerDown}
        onPointerMove={handleDrawSurfacePointerMove}
        onPointerUp={handleDrawSurfacePointerUp}
        onPointerCancel={handleDrawSurfacePointerUp}
      >
        <svg
          className="ink-svg-layer"
          width={Math.max(1, bodyWidth)}
          height={Math.max(1, bodyHeight)}
          aria-hidden={!draftPoints && !lassoPoints}
        >
          {draftPoints && draftPoints.length >= 1 && (() => {
            const screenPts = draftPoints.map(pt => ({ x: toOverlayX(pt.x), y: toOverlayY(pt.y) }));
            const effectGradId = activePenSlot.effect && activePenSlot.effect !== 'solid'
              ? `ink-draft-eff-${activePenSlot.effect}`
              : undefined;
            const effectStops = effectGradId ? inkEffectGradientStops(activePenSlot.effect) : [];
            const strokeColor = effectGradId ? `url(#${effectGradId})` : `#${activePenSlot.colorRgb}`;
            return (
              <g
                className="ink-draft-stroke"
                style={{
                  opacity: activePenSlot.opacity,
                  ...(activePenSlot.tool === 'highlighter' ? { mixBlendMode: 'screen' } : {}),
                }}
              >
                {effectGradId && (
                  <defs>
                    <linearGradient id={effectGradId} x1="0%" y1="0%" x2="100%" y2="100%">
                      {effectStops.map(stop => (
                        <stop key={stop.offset} offset={stop.offset} stopColor={stop.color} />
                      ))}
                    </linearGradient>
                  </defs>
                )}
                {activePenSlot.tool === 'highlighter' ? (
                  <path
                    data-ink-chisel="true"
                    d={buildChiselHighlighterPath(screenPts, Math.max(2, activePenSlot.width * scale))}
                    fill={strokeColor}
                    stroke="none"
                  />
                ) : screenPts.length === 1 ? (
                  <circle
                    cx={screenPts[0]!.x}
                    cy={screenPts[0]!.y}
                    r={Math.max(1.5, (activePenSlot.width * scale) / 2)}
                    fill={strokeColor}
                  />
                ) : (
                  <path
                    d={buildSmoothSvgPath(screenPts)}
                    fill="none"
                    stroke={strokeColor}
                    strokeWidth={Math.max(0.75, activePenSlot.width * scale)}
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  />
                )}
              </g>
            );
          })()}

          {lassoPoints && lassoPoints.length >= 2 && (
            <path
              className="ink-lasso-path"
              d={buildSmoothSvgPath(lassoPoints.map(pt => ({ x: toOverlayX(pt.x), y: toOverlayY(pt.y) }))) + ' Z'}
              fill="rgba(96, 165, 250, 0.14)"
              stroke="#60a5fa"
              strokeWidth={1.6}
              strokeDasharray="5 3"
            />
          )}
        </svg>
      </div>

      {boxScreen && !suppressSelectionBox && (
        <div
          className="ink-overlay ink-selection-layer"
          style={{
            left: headerLeft,
            top: headerTop,
            width: Math.max(0, bodyWidth),
            height: Math.max(0, bodyHeight),
            zIndex: 10 + maxSelectedZ,
            pointerEvents: 'none',
          }}
        >
          <div
            ref={boxRef}
            tabIndex={0}
            role="region"
            aria-label={
              selectedStrokes.length === 1
                ? `${selectedStrokes[0]!.name ?? 'Ink'} selected`
                : `${selectedStrokes.length} ink strokes selected`
            }
            className="ink-selection-box"
            data-ink-rotation={boxRotation !== 0 ? boxRotation : undefined}
            style={{
              left: boxScreen.x,
              top: boxScreen.y,
              width: boxScreen.width,
              height: boxScreen.height,
              pointerEvents: 'auto',
              ...(boxRotation !== 0 ? { transform: `rotate(${boxRotation}deg)` } : {}),
            }}
            onKeyDown={handleSelectionKeyDown}
            onPointerDown={event => {
              const target = event.target as HTMLElement;
              if (target.closest('[data-ink-rotate]')) {
                beginManipulation(event, 'rotate');
                return;
              }
              const edge = target.closest<HTMLElement>('[data-ink-edge]')?.dataset.inkEdge as InkResizeEdge | undefined;
              if (edge) {
                beginManipulation(event, 'resize', edge);
                return;
              }
              beginManipulation(event, 'move');
            }}
            onPointerMove={handleManipMove}
            onPointerUp={handleManipEnd}
            onPointerCancel={handleManipEnd}
            onContextMenu={event => {
              event.preventDefault();
              event.stopPropagation();
              if (onMixedContextMenu) {
                onMixedContextMenu(event.clientX, event.clientY);
                return;
              }
              setContextMenu({ strokeIds: selectedInkIds, x: event.clientX, y: event.clientY });
            }}
          >
            <span className="drawing-rotate-stem" aria-hidden="true" />
            <button
              type="button"
              className="drawing-rotate-handle"
              data-ink-rotate="true"
              aria-label="Rotate ink"
              title="Rotate ink (hold Shift for 15° steps)"
              tabIndex={-1}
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
            {resizeEdges.map(edge => (
              <button
                key={edge}
                type="button"
                className={'figure-handle ' + edge}
                data-ink-edge={edge}
                aria-label={`Resize ink ${edge.replace('-', ' ')}`}
                title={`Resize ink ${edge.replace('-', ' ')}`}
                style={{ cursor: rotatedResizeCursor(edge, boxRotation) }}
                tabIndex={-1}
              />
            ))}
          </div>
        </div>
      )}

      {contextMenu && createPortal(
        <div
          ref={contextMenuRef}
          className="ribbon-flyout chart-context-menu"
          role="menu"
          aria-label="Ink context menu"
          style={contextMenuPos
            ? { position: 'fixed', left: contextMenuPos.left, top: contextMenuPos.top, maxHeight: contextMenuPos.maxHeight }
            : { position: 'fixed', left: -9999, top: -9999 }}
          onPointerDown={event => event.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            onMouseEnter={() => setContextSubmenu(undefined)}
            onClick={() => {
              onCutInk(contextMenu.strokeIds);
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="cut" /></span>
            <span className="ribbon-flyout-label">Cut</span>
          </button>
          <button
            type="button"
            role="menuitem"
            onMouseEnter={() => setContextSubmenu(undefined)}
            onClick={() => {
              onCopyInk(contextMenu.strokeIds);
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="copy" /></span>
            <span className="ribbon-flyout-label">Copy</span>
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={!hasClipboardInk}
            onMouseEnter={() => setContextSubmenu(undefined)}
            onClick={() => {
              onPasteInk();
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="paste" /></span>
            <span className="ribbon-flyout-label">Paste</span>
          </button>

          <div className="ribbon-flyout-divider" role="none">
            {canUngroupContext ? (
              <button
                type="button"
                role="menuitem"
                onMouseEnter={() => setContextSubmenu(undefined)}
                onClick={() => {
                  onUngroupInk(contextMenu.strokeIds);
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="ungroup" /></span>
                <span className="ribbon-flyout-label">Ungroup</span>
              </button>
            ) : (
              <button
                type="button"
                role="menuitem"
                disabled={!canGroupContext}
                onMouseEnter={() => setContextSubmenu(undefined)}
                onClick={() => {
                  onGroupInk(contextMenu.strokeIds);
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="group" /></span>
                <span className="ribbon-flyout-label">Group</span>
              </button>
            )}

            <div className="context-menu-split-row" role="none">
              <button
                type="button"
                role="menuitem"
                className="context-menu-split-main"
                onMouseEnter={() => setContextSubmenu(undefined)}
                onClick={() => {
                  onReorderInk(contextMenu.strokeIds, 'bringToFront');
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
                onMouseEnter={() => openSubmenu('bringToFront')}
                onMouseLeave={event => {
                  const related = event.relatedTarget;
                  if (!(related instanceof Node) || !contextSubmenuRef.current?.contains(related)) {
                    scheduleSubmenuClose();
                  }
                }}
                onClick={() => openSubmenu('bringToFront')}
              >
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            </div>

            <div className="context-menu-split-row" role="none">
              <button
                type="button"
                role="menuitem"
                className="context-menu-split-main"
                onMouseEnter={() => setContextSubmenu(undefined)}
                onClick={() => {
                  onReorderInk(contextMenu.strokeIds, 'sendToBack');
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
                onMouseEnter={() => openSubmenu('sendToBack')}
                onMouseLeave={event => {
                  const related = event.relatedTarget;
                  if (!(related instanceof Node) || !contextSubmenuRef.current?.contains(related)) {
                    scheduleSubmenuClose();
                  }
                }}
                onClick={() => openSubmenu('sendToBack')}
              >
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            </div>
          </div>

          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onMouseEnter={() => setContextSubmenu(undefined)}
              onClick={() => {
                saveInkAsPicture(contextTargets);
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
              onMouseEnter={() => setContextSubmenu(undefined)}
              onClick={() => {
                onOpenFormatInkPane('sizeProps', 'altText');
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="altText" /></span>
              <span className="ribbon-flyout-label">View Alt Text...</span>
            </button>
            <button
              type="button"
              role="menuitem"
              onMouseEnter={() => setContextSubmenu(undefined)}
              onClick={() => {
                onOpenFormatInkPane('sizeProps', 'size');
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="size" /></span>
              <span className="ribbon-flyout-label">Size and Properties...</span>
            </button>
            <button
              type="button"
              role="menuitem"
              onMouseEnter={() => setContextSubmenu(undefined)}
              onClick={() => {
                onOpenFormatInkPane('inkLine', 'style');
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="format" /></span>
              <span className="ribbon-flyout-label">Format Ink...</span>
            </button>
          </div>

          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onMouseEnter={() => setContextSubmenu(undefined)}
              onClick={() => {
                onDeleteInk(contextMenu.strokeIds);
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
          aria-label={contextSubmenu === 'bringToFront' ? 'Bring to Front submenu' : 'Send to Back submenu'}
          style={{ position: 'fixed' }}
          onPointerDown={event => event.stopPropagation()}
          onMouseEnter={clearSubmenuTimer}
          onMouseLeave={event => {
            const activeTrigger =
              contextSubmenu === 'bringToFront' ? bringSubTriggerRef.current : sendSubTriggerRef.current;
            const related = event.relatedTarget;
            if (!(related instanceof Node) || !activeTrigger?.contains(related)) {
              scheduleSubmenuClose();
            }
          }}
        >
          {contextSubmenu === 'bringToFront' && (
            <>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorderInk(contextMenu.strokeIds, 'bringToFront');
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
                  onReorderInk(contextMenu.strokeIds, 'bringForward');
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
                  onReorderInk(contextMenu.strokeIds, 'sendToBack');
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
                  onReorderInk(contextMenu.strokeIds, 'sendBackward');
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
    </>
  );
}
