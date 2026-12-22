import {
  useEffect,
  useMemo,
  useRef,
  useState,
  type KeyboardEvent,
  type PointerEvent,
} from 'react';
import {
  commentDefaults,
  commentLimits,
  findCommentAt,
  type CellComment,
} from '../../core/comment';
import { cellKey, type Coordinate, type DocumentId, type SheetDocument, type WorkbookName } from '../../core/workbook';
import type { CommentGeometry } from '../../application/comment-commands';
import { filterButtonWidthAtCell } from '../../grid/draw-worksheet';

export interface EditingCommentState {
  readonly sheetId: DocumentId;
  readonly row: number;
  readonly column: number;
  readonly isNew: boolean;
}

export interface CellBoxRect {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly width: number;
  readonly height: number;
}

type ResizeHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';

const resizeHandles: readonly { readonly edge: ResizeHandle; readonly cursor: string }[] = [
  { edge: 'nw', cursor: 'nwse-resize' },
  { edge: 'n', cursor: 'ns-resize' },
  { edge: 'ne', cursor: 'nesw-resize' },
  { edge: 'e', cursor: 'ew-resize' },
  { edge: 'se', cursor: 'nwse-resize' },
  { edge: 's', cursor: 'ns-resize' },
  { edge: 'sw', cursor: 'nesw-resize' },
  { edge: 'w', cursor: 'ew-resize' },
];

interface DragState {
  readonly key: number;
  readonly row: number;
  readonly column: number;
  readonly kind: 'move' | ResizeHandle;
  readonly startX: number;
  readonly startY: number;
  readonly initial: CommentGeometry;
  current: CommentGeometry;
}

function clampGeometry(geo: CommentGeometry): CommentGeometry {
  return {
    offsetX: Math.max(-commentLimits.maxOffset, Math.min(commentLimits.maxOffset, Math.round(geo.offsetX))),
    offsetY: Math.max(-commentLimits.maxOffset, Math.min(commentLimits.maxOffset, Math.round(geo.offsetY))),
    width: Math.max(commentLimits.minWidth, Math.min(commentLimits.maxDimension, Math.round(geo.width))),
    height: Math.max(commentLimits.minHeight, Math.min(commentLimits.maxDimension, Math.round(geo.height))),
  };
}

function connectorArrowPoints(x1: number, y1: number, x2: number, y2: number): string {
  const dx = x2 - x1;
  const dy = y2 - y1;
  const len = Math.hypot(dx, dy);
  if (len < 1) return '';
  const ux = dx / len;
  const uy = dy / len;
  const size = 6;
  const wing = 3.2;
  const bx = x2 - ux * size;
  const by = y2 - uy * size;
  const px = -uy * wing;
  const py = ux * wing;
  return `${x2},${y2} ${bx + px},${by + py} ${bx - px},${by - py}`;
}

export function CommentOverlay({
  sheet,
  tables,
  scale,
  showAllComments,
  hoveredCoord,
  previewedCoord,
  editingComment,
  defaultAuthor,
  cellBounds,
  viewport,
  onStartEdit,
  onCommitEdit,
  onCancelNewEdit,
  onMoveResize,
}: {
  readonly sheet: SheetDocument;
  readonly tables?: readonly WorkbookName[] | undefined;
  readonly scale: number;
  readonly showAllComments: boolean;
  readonly hoveredCoord?: Coordinate | undefined;
  readonly previewedCoord?: Coordinate | undefined;
  readonly editingComment?: EditingCommentState | undefined;
  readonly defaultAuthor: string;
  readonly cellBounds: (row: number, column: number) => CellBoxRect | undefined;
  readonly viewport: { readonly left: number; readonly top: number; readonly width: number; readonly height: number };
  readonly onStartEdit: (coord: Coordinate) => void;
  readonly onCommitEdit: (coord: Coordinate, text: string, geometry?: Partial<CommentGeometry>) => void;
  readonly onCancelNewEdit: () => void;
  readonly onMoveResize: (coord: Coordinate, geometry: Partial<CommentGeometry>) => void;
}) {
  const activeEdit = editingComment && editingComment.sheetId === sheet.id ? editingComment : undefined;
  const [draftText, setDraftText] = useState('');
  const [editGeometry, setEditGeometry] = useState<CommentGeometry | undefined>(undefined);
  const [dragPreview, setDragPreview] = useState<{ readonly key: number; readonly geo: CommentGeometry } | undefined>(undefined);
  const dragRef = useRef<DragState | null>(null);
  const justDraggedRef = useRef(false);
  const editBoxRef = useRef<HTMLDivElement>(null);
  const textareaRef = useRef<HTMLTextAreaElement>(null);

  const activeEditExisting = activeEdit ? findCommentAt(sheet, activeEdit) : undefined;
  const activeEditKey = activeEdit ? `${activeEdit.sheetId}:${activeEdit.row}:${activeEdit.column}` : '';

  useEffect(() => {
    if (!activeEdit) {
      setDraftText('');
      setEditGeometry(undefined);
      return;
    }
    const existing = findCommentAt(sheet, activeEdit);
    setDraftText(existing?.text ?? '');
    setEditGeometry({
      offsetX: existing?.offsetX ?? commentDefaults.offsetX,
      offsetY: existing?.offsetY ?? commentDefaults.offsetY,
      width: existing?.width ?? commentDefaults.width,
      height: existing?.height ?? commentDefaults.height,
    });
    queueMicrotask(() => {
      const ta = textareaRef.current;
      if (ta) {
        ta.focus();
        const len = ta.value.length;
        ta.setSelectionRange(len, len);
      }
    });
  }, [activeEditKey]);

  const draftTextRef = useRef(draftText);
  draftTextRef.current = draftText;
  const editGeometryRef = useRef(editGeometry);
  editGeometryRef.current = editGeometry;

  useEffect(() => {
    if (!activeEdit) return;
    function onWindowPointerDown(event: globalThis.PointerEvent) {
      if (dragRef.current) return;
      const box = editBoxRef.current;
      if (box && box.contains(event.target as Node)) return;
      onCommitEdit(
        { row: activeEdit!.row, column: activeEdit!.column },
        draftTextRef.current,
        editGeometryRef.current,
      );
    }
    window.addEventListener('pointerdown', onWindowPointerDown, true);
    return () => window.removeEventListener('pointerdown', onWindowPointerDown, true);
  }, [activeEdit, onCommitEdit]);

  const items = useMemo(() => {
    const map = new Map<number, { readonly comment: CellComment; readonly isEditing: boolean; readonly isHoverOnly: boolean }>();
    const existingComments = sheet.comments ?? [];

    for (const comment of existingComments) {
      const isEditing = Boolean(activeEdit && activeEdit.row === comment.row && activeEdit.column === comment.column);
      const isPreviewed = Boolean(previewedCoord && previewedCoord.row === comment.row && previewedCoord.column === comment.column);
      if (isEditing || isPreviewed || showAllComments || comment.visible) {
        map.set(cellKey(comment), { comment, isEditing, isHoverOnly: false });
      }
    }

    if (activeEdit && !activeEditExisting) {
      const synthetic: CellComment = {
        row: activeEdit.row,
        column: activeEdit.column,
        author: defaultAuthor,
        text: draftText,
        visible: true,
      };
      map.set(cellKey(synthetic), { comment: synthetic, isEditing: true, isHoverOnly: false });
    }

    if (hoveredCoord && !activeEdit) {
      const hovered = findCommentAt(sheet, hoveredCoord);
      if (hovered) {
        const key = cellKey(hovered);
        if (!map.has(key)) {
          map.set(key, { comment: hovered, isEditing: false, isHoverOnly: true });
        }
      }
    }

    return [...map.values()];
  }, [sheet.comments, activeEdit, activeEditExisting, defaultAuthor, draftText, showAllComments, hoveredCoord, previewedCoord]);

  if (items.length === 0) return null;

  function beginDrag(
    event: PointerEvent<HTMLElement>,
    comment: CellComment,
    kind: 'move' | ResizeHandle,
  ) {
    event.stopPropagation();
    event.preventDefault();
    const target = event.currentTarget;
    target.setPointerCapture(event.pointerId);
    const key = cellKey(comment);
    const baseGeo: CommentGeometry = (activeEdit && activeEdit.row === comment.row && activeEdit.column === comment.column && editGeometry)
      ? editGeometry
      : {
          offsetX: comment.offsetX ?? commentDefaults.offsetX,
          offsetY: comment.offsetY ?? commentDefaults.offsetY,
          width: comment.width ?? commentDefaults.width,
          height: comment.height ?? commentDefaults.height,
        };
    dragRef.current = {
      key,
      row: comment.row,
      column: comment.column,
      kind,
      startX: event.clientX,
      startY: event.clientY,
      initial: baseGeo,
      current: baseGeo,
    };
    setDragPreview({ key, geo: baseGeo });
  }

  function updateDrag(event: PointerEvent<HTMLElement>) {
    const drag = dragRef.current;
    if (!drag) return;
    const dx = (event.clientX - drag.startX) / scale;
    const dy = (event.clientY - drag.startY) / scale;
    let next: CommentGeometry = { ...drag.initial };

    if (drag.kind === 'move') {
      next = {
        ...next,
        offsetX: drag.initial.offsetX + dx,
        offsetY: drag.initial.offsetY + dy,
      };
    } else {
      let { offsetX, offsetY, width, height } = drag.initial;
      if (drag.kind.includes('e')) {
        width = Math.max(commentLimits.minWidth, width + dx);
      }
      if (drag.kind.includes('s')) {
        height = Math.max(commentLimits.minHeight, height + dy);
      }
      if (drag.kind.includes('w')) {
        const applied = Math.min(dx, width - commentLimits.minWidth);
        offsetX += applied;
        width -= applied;
      }
      if (drag.kind.includes('n')) {
        const applied = Math.min(dy, height - commentLimits.minHeight);
        offsetY += applied;
        height -= applied;
      }
      next = { offsetX, offsetY, width, height };
    }

    const clamped = clampGeometry(next);
    drag.current = clamped;
    setDragPreview({ key: drag.key, geo: clamped });
  }

  function finishDrag(event: PointerEvent<HTMLElement>) {
    const drag = dragRef.current;
    if (!drag) return;
    if (event.currentTarget.hasPointerCapture(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
    dragRef.current = null;
    setDragPreview(undefined);
    if (Math.hypot(event.clientX - drag.startX, event.clientY - drag.startY) > 3) {
      justDraggedRef.current = true;
    }
    const { row, column, current } = drag;
    if (activeEdit && activeEdit.row === row && activeEdit.column === column) {
      setEditGeometry(current);
    } else {
      onMoveResize({ row, column }, current);
    }
  }

  function handleTextareaKeyDown(event: KeyboardEvent<HTMLTextAreaElement>, coord: Coordinate) {
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      if (activeEdit?.isNew && draftText.trim() === '') {
        onCancelNewEdit();
      } else {
        onCommitEdit(coord, draftText, editGeometry);
      }
    }
  }

  const rendered = items.flatMap(item => {
    const { comment, isEditing, isHoverOnly } = item;
    const baseBounds = cellBounds(comment.row, comment.column);
    if (!baseBounds) return [];
    const merge = sheet.merges.find(m => m.row === comment.row && m.column === comment.column);
    const rightEndBounds = merge
      ? cellBounds(merge.row, merge.column + merge.columns - 1) ?? baseBounds
      : baseBounds;
    const rightEndCol = merge ? merge.column + merge.columns - 1 : comment.column;
    const cellTotalWidth = rightEndBounds.right - baseBounds.left;
    const filterWidth = filterButtonWidthAtCell(sheet, tables, comment.row, rightEndCol, cellTotalWidth, scale);
    const indicatorRight = Math.max(baseBounds.left, rightEndBounds.right - filterWidth);
    const anchorX = indicatorRight - Math.max(1.5, 2 * scale);
    const anchorY = baseBounds.top + Math.max(1.5, 2 * scale);

    const key = cellKey(comment);
    const activeGeo: CommentGeometry = dragPreview?.key === key
      ? dragPreview.geo
      : isEditing && editGeometry
        ? editGeometry
        : {
            offsetX: comment.offsetX ?? commentDefaults.offsetX,
            offsetY: comment.offsetY ?? commentDefaults.offsetY,
            width: comment.width ?? commentDefaults.width,
            height: comment.height ?? commentDefaults.height,
          };

    const boxWidth = activeGeo.width * scale;
    const boxHeight = activeGeo.height * scale;
    let boxLeft = rightEndBounds.right + activeGeo.offsetX * scale;
    let boxTop = baseBounds.top + activeGeo.offsetY * scale;

    if (!isEditing) {
      const anchorOutside =
        rightEndBounds.right < viewport.left ||
        baseBounds.left > viewport.width ||
        baseBounds.bottom < viewport.top ||
        baseBounds.top > viewport.height;
      const boxOutside =
        boxLeft + boxWidth < viewport.left ||
        boxLeft > viewport.width ||
        boxTop + boxHeight < viewport.top ||
        boxTop > viewport.height;
      if (anchorOutside && boxOutside) {
        return [];
      }
    }

    if (isHoverOnly && comment.offsetX === undefined && comment.offsetY === undefined) {
      if (boxLeft + boxWidth > viewport.width - 4) {
        boxLeft = Math.max(viewport.left + 4, baseBounds.left - boxWidth - 10 * scale);
      }
      boxTop = Math.max(viewport.top + 4, Math.min(boxTop, viewport.height - boxHeight - 4));
    }

    const connStartX = boxLeft + boxWidth < anchorX ? boxLeft + boxWidth : boxLeft;
    const connStartY = boxTop + boxHeight < anchorY ? boxTop + boxHeight : boxTop;

    return [{
      key,
      comment,
      isEditing,
      isHoverOnly,
      anchorX,
      anchorY,
      connStartX,
      connStartY,
      boxLeft,
      boxTop,
      boxWidth,
      boxHeight,
    }];
  });

  if (rendered.length === 0) return null;

  return (
    <div className="comment-overlay-layer" aria-label="Cell comments">
      <svg className="comment-connector-svg" aria-hidden="true" width={viewport.width} height={viewport.height}>
        {rendered.map(entry => {
          const arrow = connectorArrowPoints(entry.connStartX, entry.connStartY, entry.anchorX, entry.anchorY);
          return (
            <g key={`conn-${entry.key}`} className="comment-connector-group">
              <line
                x1={entry.connStartX}
                y1={entry.connStartY}
                x2={entry.anchorX}
                y2={entry.anchorY}
                stroke="currentColor"
                strokeWidth={1}
              />
              {arrow && <polygon points={arrow} fill="currentColor" />}
            </g>
          );
        })}
      </svg>

      {rendered.map(entry => {
        const { comment, isEditing, isHoverOnly, boxLeft, boxTop, boxWidth, boxHeight } = entry;
        const interactive = !isHoverOnly;
        const showHandles = isEditing || Boolean(comment.visible);
        const author = isEditing && activeEdit?.isNew ? defaultAuthor : comment.author;

        return (
          <div
            key={`box-${entry.key}`}
            ref={isEditing ? editBoxRef : undefined}
            className={'comment-box' + (isEditing ? ' editing' : '') + (isHoverOnly ? ' hover-preview' : '')}
            role={isEditing ? 'dialog' : 'note'}
            aria-label={`Comment at row ${comment.row}, column ${comment.column}`}
            style={{
              left: boxLeft,
              top: boxTop,
              width: boxWidth,
              height: boxHeight,
              fontSize: `${Math.max(10, Math.round(12 * scale))}px`,
            }}
            onPointerDown={interactive ? event => {
              event.stopPropagation();
              if (!isEditing) {
                const rect = event.currentTarget.getBoundingClientRect();
                const nearEdge =
                  event.clientX - rect.left <= 6 ||
                  rect.right - event.clientX <= 6 ||
                  event.clientY - rect.top <= 6 ||
                  rect.bottom - event.clientY <= 6;
                if (nearEdge) {
                  beginDrag(event, comment, 'move');
                }
              }
            } : undefined}
            onPointerMove={interactive ? updateDrag : undefined}
            onPointerUp={interactive ? finishDrag : undefined}
            onPointerCancel={interactive ? finishDrag : undefined}
            onClick={interactive && !isEditing ? event => {
              event.stopPropagation();
              if (justDraggedRef.current) {
                justDraggedRef.current = false;
                return;
              }
              onStartEdit({ row: comment.row, column: comment.column });
            } : undefined}
          >
            {isEditing && (
              <div
                className="comment-drag-strip"
                title="Drag to move comment"
                onPointerDown={event => beginDrag(event, comment, 'move')}
                onPointerMove={updateDrag}
                onPointerUp={finishDrag}
                onPointerCancel={finishDrag}
              />
            )}
            <div className="comment-box-content">
              {author && <div className="comment-author">{author}:</div>}
              {isEditing ? (
                <textarea
                  ref={textareaRef}
                  className="comment-textarea"
                  aria-label="Comment text"
                  maxLength={commentLimits.textLength}
                  value={draftText}
                  onChange={event => setDraftText(event.target.value)}
                  onKeyDown={event => handleTextareaKeyDown(event, { row: comment.row, column: comment.column })}
                />
              ) : (
                <div className="comment-text">{comment.text}</div>
              )}
            </div>
            {showHandles && resizeHandles.map(({ edge, cursor }) => (
              <span
                key={edge}
                className={`comment-resize-handle comment-handle-${edge}`}
                style={{ cursor }}
                onPointerDown={event => beginDrag(event, comment, edge)}
                onPointerMove={updateDrag}
                onPointerUp={finishDrag}
                onPointerCancel={finishDrag}
              />
            ))}
          </div>
        );
      })}
    </div>
  );
}
