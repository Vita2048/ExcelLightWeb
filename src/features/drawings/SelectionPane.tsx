import { useState, type KeyboardEvent } from 'react';
import type { ChartDocument } from '../../core/chart';
import type { DrawingObject } from '../../core/drawing';
import type { InkStroke } from '../../core/ink';
import type { SlicerDocument } from '../../core/slicer';
import type { TimelineDocument } from '../../core/timeline';
import type { DocumentId } from '../../core/workbook';

export type SelectionPaneEntry =
  | {
    readonly kind: 'drawing';
    readonly id: DocumentId;
    readonly name: string;
    readonly zIndex: number;
    readonly order: number;
    readonly hidden: boolean;
    readonly drawingKind: DrawingObject['kind'];
  }
  | {
    readonly kind: 'ink';
    readonly id: DocumentId;
    readonly name: string;
    readonly zIndex: number;
    readonly order: number;
    readonly hidden: boolean;
  }
  | {
    readonly kind: 'chart';
    readonly id: DocumentId;
    readonly name: string;
    readonly zIndex: number;
    readonly order: number;
    readonly hidden: false;
  }
  | {
    readonly kind: 'slicer';
    readonly id: DocumentId;
    readonly name: string;
    readonly zIndex: number;
    readonly order: number;
    readonly hidden: false;
  }
  | {
    readonly kind: 'timeline';
    readonly id: DocumentId;
    readonly name: string;
    readonly zIndex: number;
    readonly order: number;
    readonly hidden: false;
  };

export function SelectionPane({
  width,
  drawings,
  inkStrokes = [],
  charts,
  slicers = [],
  timelines = [],
  selectedDrawingIds,
  selectedInkIds = [],
  selectedChartIds = [],
  selectedSlicerIds = [],
  selectedTimelineIds = [],
  onSelectDrawing,
  onSelectInk,
  onSelectChart,
  onSelectSlicer,
  onSelectTimeline,
  onRenameDrawing,
  onRenameInk,
  onRenameChart,
  onRenameSlicer,
  onRenameTimeline,
  onToggleDrawingHidden,
  onToggleInkHidden,
  onShowAll,
  onHideAll,
  onReorderDrawing,
  onReorderInk,
  onReorderChart,
  onReorderSlicer,
  onReorderTimeline,
  onClose,
}: {
  readonly width: number;
  readonly drawings: readonly DrawingObject[];
  readonly inkStrokes?: readonly InkStroke[];
  readonly charts: readonly ChartDocument[];
  readonly slicers?: readonly SlicerDocument[];
  readonly timelines?: readonly TimelineDocument[];
  readonly selectedDrawingIds: readonly DocumentId[];
  readonly selectedInkIds?: readonly DocumentId[];
  readonly selectedChartIds?: readonly DocumentId[];
  readonly selectedSlicerIds?: readonly DocumentId[];
  readonly selectedTimelineIds?: readonly DocumentId[];
  readonly onSelectDrawing: (drawingId: DocumentId, additive: boolean) => void;
  readonly onSelectInk?: (inkId: DocumentId, additive: boolean) => void;
  readonly onSelectChart: (chartId: DocumentId, additive?: boolean) => void;
  readonly onSelectSlicer?: (slicerId: DocumentId, additive?: boolean) => void;
  readonly onSelectTimeline?: (timelineId: DocumentId, additive?: boolean) => void;
  readonly onRenameDrawing: (drawingId: DocumentId, name: string) => void;
  readonly onRenameInk?: (inkId: DocumentId, name: string) => void;
  readonly onRenameChart: (chartId: DocumentId, name: string) => void;
  readonly onRenameSlicer?: (slicerId: DocumentId, name: string) => void;
  readonly onRenameTimeline?: (timelineId: DocumentId, name: string) => void;
  readonly onToggleDrawingHidden: (drawingId: DocumentId, hidden: boolean) => void;
  readonly onToggleInkHidden?: (inkId: DocumentId, hidden: boolean) => void;
  readonly onShowAll: () => void;
  readonly onHideAll: () => void;
  readonly onReorderDrawing: (drawingId: DocumentId, action: 'bringForward' | 'sendBackward') => void;
  readonly onReorderInk?: (inkId: DocumentId, action: 'bringForward' | 'sendBackward') => void;
  readonly onReorderChart: (chartId: DocumentId, action: 'bringForward' | 'sendBackward') => void;
  readonly onReorderSlicer?: (slicerId: DocumentId, action: 'bringForward' | 'sendBackward') => void;
  readonly onReorderTimeline?: (timelineId: DocumentId, action: 'bringForward' | 'sendBackward') => void;
  readonly onClose: () => void;
}) {
  const [editingId, setEditingId] = useState<DocumentId | undefined>(undefined);
  const [nameDraft, setNameDraft] = useState<string>('');
  const selectedDrawingSet = new Set(selectedDrawingIds);
  const selectedInkSet = new Set(selectedInkIds);
  const selectedChartSet = new Set(selectedChartIds);
  const selectedSlicerSet = new Set(selectedSlicerIds);
  const selectedTimelineSet = new Set(selectedTimelineIds);

  const items: SelectionPaneEntry[] = [
    ...charts.map((chart, idx) => ({
      kind: 'chart' as const,
      id: chart.id,
      name: chart.name,
      zIndex: chart.placement.zIndex ?? idx + 1,
      order: idx,
      hidden: false as const,
    })),
    ...drawings
      .filter(d => !(d.kind === 'picture' && d.inCell === true))
      .map((drawing, idx) => ({
        kind: 'drawing' as const,
        id: drawing.id,
        name: drawing.name,
        zIndex: drawing.placement.zIndex ?? charts.length + idx + 1,
        order: charts.length + idx,
        hidden: drawing.hidden === true,
        drawingKind: drawing.kind,
      })),
    ...inkStrokes.map((stroke, idx) => ({
      kind: 'ink' as const,
      id: stroke.id,
      name: stroke.name ?? `Ink ${idx + 1}`,
      zIndex: stroke.zIndex ?? charts.length + drawings.length + idx + 1,
      order: charts.length + drawings.length + idx,
      hidden: stroke.hidden === true,
    })),
    ...slicers.map((slicer, idx) => ({
      kind: 'slicer' as const,
      id: slicer.id,
      name: slicer.name,
      zIndex: slicer.zIndex ?? charts.length + drawings.length + inkStrokes.length + idx + 1,
      order: charts.length + drawings.length + inkStrokes.length + idx,
      hidden: false as const,
    })),
    ...timelines.map((timeline, idx) => ({
      kind: 'timeline' as const,
      id: timeline.id,
      name: timeline.name,
      zIndex: timeline.zIndex ?? charts.length + drawings.length + inkStrokes.length + slicers.length + idx + 1,
      order: charts.length + drawings.length + inkStrokes.length + slicers.length + idx,
      hidden: false as const,
    })),
  ].sort((a, b) => b.zIndex - a.zIndex || b.order - a.order);

  const primarySelectedId =
    selectedDrawingIds.at(-1) ??
    selectedInkIds.at(-1) ??
    selectedChartIds.at(-1) ??
    selectedSlicerIds.at(-1) ??
    selectedTimelineIds.at(-1);
  const primaryEntry = items.find(item => item.id === primarySelectedId);

  function startRename(entry: SelectionPaneEntry) {
    setEditingId(entry.id);
    setNameDraft(entry.name);
  }

  function commitRename(entry: SelectionPaneEntry) {
    const trimmed = nameDraft.trim();
    setEditingId(undefined);
    if (!trimmed || trimmed === entry.name) return;
    if (entry.kind === 'drawing') onRenameDrawing(entry.id, trimmed);
    else if (entry.kind === 'ink') onRenameInk?.(entry.id, trimmed);
    else if (entry.kind === 'slicer') onRenameSlicer?.(entry.id, trimmed);
    else if (entry.kind === 'timeline') onRenameTimeline?.(entry.id, trimmed);
    else onRenameChart(entry.id, trimmed);
  }

  function handleRenameKeyDown(event: KeyboardEvent<HTMLInputElement>, entry: SelectionPaneEntry) {
    if (event.key === 'Enter') {
      event.preventDefault();
      commitRename(entry);
    } else if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      setEditingId(undefined);
    }
  }

  const hasHiddenDrawings = items.some(item => (item.kind === 'drawing' || item.kind === 'ink') && item.hidden);
  const hasVisibleDrawings = items.some(item => (item.kind === 'drawing' || item.kind === 'ink') && !item.hidden);

  return (
    <aside
      className="pivot-pane chart-format-pane selection-pane"
      style={{ width }}
      aria-label="Selection"
    >
      <div className="pivot-pane-header">
        <div className="chart-format-header-title">
          <strong>Selection</strong>
        </div>
        <button
          type="button"
          className="pivot-pane-close"
          aria-label="Close Selection Pane"
          onClick={onClose}
        >
          ×
        </button>
      </div>

      <div className="selection-pane-toolbar">
        <div className="selection-pane-visibility-actions">
          <button
            type="button"
            className="selection-pane-btn"
            disabled={!hasHiddenDrawings}
            onClick={onShowAll}
          >
            Show All
          </button>
          <button
            type="button"
            className="selection-pane-btn"
            disabled={!hasVisibleDrawings}
            onClick={onHideAll}
          >
            Hide All
          </button>
        </div>
        <div className="selection-pane-order-actions">
          <button
            type="button"
            className="selection-pane-icon-btn"
            aria-label="Bring Forward in Selection Pane"
            title="Bring Forward"
            disabled={!primaryEntry}
            onClick={() => {
              if (!primaryEntry) return;
              if (primaryEntry.kind === 'drawing') onReorderDrawing(primaryEntry.id, 'bringForward');
              else if (primaryEntry.kind === 'ink') onReorderInk?.(primaryEntry.id, 'bringForward');
              else if (primaryEntry.kind === 'slicer') onReorderSlicer?.(primaryEntry.id, 'bringForward');
              else if (primaryEntry.kind === 'timeline') onReorderTimeline?.(primaryEntry.id, 'bringForward');
              else onReorderChart(primaryEntry.id, 'bringForward');
            }}
          >
            ▲
          </button>
          <button
            type="button"
            className="selection-pane-icon-btn"
            aria-label="Send Backward in Selection Pane"
            title="Send Backward"
            disabled={!primaryEntry}
            onClick={() => {
              if (!primaryEntry) return;
              if (primaryEntry.kind === 'drawing') onReorderDrawing(primaryEntry.id, 'sendBackward');
              else if (primaryEntry.kind === 'ink') onReorderInk?.(primaryEntry.id, 'sendBackward');
              else if (primaryEntry.kind === 'slicer') onReorderSlicer?.(primaryEntry.id, 'sendBackward');
              else if (primaryEntry.kind === 'timeline') onReorderTimeline?.(primaryEntry.id, 'sendBackward');
              else onReorderChart(primaryEntry.id, 'sendBackward');
            }}
          >
            ▼
          </button>
        </div>
      </div>

      <div className="selection-pane-list" role="list" aria-label="Objects on sheet">
        {items.length === 0 ? (
          <div className="selection-pane-empty">No floating objects on this sheet.</div>
        ) : items.map(entry => {
          const isSelected = entry.kind === 'drawing'
            ? selectedDrawingSet.has(entry.id)
            : entry.kind === 'ink'
              ? selectedInkSet.has(entry.id)
              : entry.kind === 'slicer'
                ? selectedSlicerSet.has(entry.id)
                : entry.kind === 'timeline'
                  ? selectedTimelineSet.has(entry.id)
                  : selectedChartSet.has(entry.id);
          const isEditing = editingId === entry.id;
          return (
            <div
              key={`${entry.kind}:${entry.id}`}
              role="listitem"
              className={'selection-pane-row' + (isSelected ? ' selected' : '') + (entry.hidden ? ' hidden-object' : '')}
            >
              {isEditing ? (
                <input
                  type="text"
                  className="selection-pane-rename-input"
                  aria-label={`Rename ${entry.name}`}
                  value={nameDraft}
                  maxLength={255}
                  autoFocus
                  onChange={event => setNameDraft(event.currentTarget.value)}
                  onBlur={() => commitRename(entry)}
                  onKeyDown={event => handleRenameKeyDown(event, entry)}
                />
              ) : (
                <button
                  type="button"
                  className="selection-pane-select-btn"
                  aria-pressed={isSelected}
                  onClick={event => {
                    const additive = event.ctrlKey || event.metaKey || event.shiftKey;
                    if (entry.kind === 'drawing') onSelectDrawing(entry.id, additive);
                    else if (entry.kind === 'ink') onSelectInk?.(entry.id, additive);
                    else if (entry.kind === 'slicer') onSelectSlicer?.(entry.id, additive);
                    else if (entry.kind === 'timeline') onSelectTimeline?.(entry.id, additive);
                    else onSelectChart(entry.id, additive);
                  }}
                  onDoubleClick={() => startRename(entry)}
                >
                  <span className="selection-pane-kind" aria-hidden="true">
                    {entry.kind === 'chart' ? 'Ch' : entry.kind === 'ink' ? 'Ink' : entry.kind === 'slicer' ? 'Sl' : entry.kind === 'timeline' ? 'Tl' : entry.drawingKind === 'picture' ? 'Pic' : entry.drawingKind === 'connector' ? 'Ln' : 'Sh'}
                  </span>
                  <span className="selection-pane-name">{entry.name}</span>
                </button>
              )}
              {!isEditing && (
                <button
                  type="button"
                  className="selection-pane-rename-trigger"
                  aria-label={`Rename ${entry.name}`}
                  title="Rename"
                  onClick={() => startRename(entry)}
                >
                  ✎
                </button>
              )}
              {(entry.kind === 'drawing' || entry.kind === 'ink') && (
                <button
                  type="button"
                  className="selection-pane-eye-btn"
                  aria-label={entry.hidden ? `Show ${entry.name}` : `Hide ${entry.name}`}
                  aria-pressed={!entry.hidden}
                  title={entry.hidden ? 'Show object' : 'Hide object'}
                  onClick={() => {
                    if (entry.kind === 'drawing') onToggleDrawingHidden(entry.id, !entry.hidden);
                    else onToggleInkHidden?.(entry.id, !entry.hidden);
                  }}
                >
                  {entry.hidden ? (
                    <svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true">
                      <line x1="3" y1="8" x2="13" y2="8" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
                    </svg>
                  ) : (
                    <svg width="14" height="14" viewBox="0 0 16 16" aria-hidden="true">
                      <path d="M1.5 8 Q8 2.5 14.5 8 Q8 13.5 1.5 8 Z" fill="none" stroke="currentColor" strokeWidth="1.3" />
                      <circle cx="8" cy="8" r="2" fill="currentColor" />
                    </svg>
                  )}
                </button>
              )}
            </div>
          );
        })}
      </div>
    </aside>
  );
}
