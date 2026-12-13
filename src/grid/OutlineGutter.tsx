import { useMemo } from 'react';
import { computeOutlineGroups, effectiveOutlineSettings, maxOutlineLevel, type OutlineGroup } from '../core/outline';
import { documentLimits, type SheetDocument } from '../core/workbook';
import type { GridAxis, Track } from './grid-geometry';

const lanePx = 16;

export interface OutlineGutterProps {
  readonly sheet: SheetDocument;
  readonly rowAxis: GridAxis;
  readonly columnAxis: GridAxis;
  readonly rowTracks: readonly Track[];
  readonly columnTracks: readonly Track[];
  readonly viewX: number;
  readonly viewY: number;
  readonly left: number;
  readonly top: number;
  readonly bodyWidth: number;
  readonly bodyHeight: number;
  readonly onToggleGroup: (axis: 'row' | 'column', group: OutlineGroup) => void;
  readonly onCollapseToLevel: (axis: 'row' | 'column', level: number) => void;
}

interface AxisGeometry {
  readonly maxLevel: number;
  readonly groups: readonly OutlineGroup[];
  readonly summaryAfter: boolean;
}

function visibleLinesAndButtons(
  groups: readonly OutlineGroup[],
  tracks: readonly Track[],
  axis: GridAxis,
  bodyExtent: number,
  summaryAfter: boolean,
) {
  const trackMap = new Map<number, Track>(tracks.map(t => [t.index, t]));
  const frozenCount = axis.frozen;
  const frozenSize = axis.frozenSize;

  const lines: { key: string; level: number; start: number; end: number; tickAtStart: boolean; tickAtEnd: boolean }[] = [];
  const buttons: { key: string; group: OutlineGroup; center: number }[] = [];

  for (const g of groups) {
    const summaryTrack = trackMap.get(g.summaryIndex);
    const summaryValid = summaryTrack && !(summaryTrack.index > frozenCount && summaryTrack.start < frozenSize);
    if (summaryValid) {
      const center = summaryTrack.start + summaryTrack.size / 2;
      if (center >= 0 && center <= bodyExtent) {
        buttons.push({
          key: `${g.level}-${g.start}-${g.end}-${g.summaryIndex}`,
          group: g,
          center,
        });
      }
    }

    if (g.collapsed) continue;

    let firstTrack: Track | undefined;
    let lastTrack: Track | undefined;
    for (const t of tracks) {
      if (t.index < g.start || t.index > g.end) continue;
      if (t.index > frozenCount && t.start < frozenSize) continue;
      if (!firstTrack) firstTrack = t;
      lastTrack = t;
    }

    if (!firstTrack && !summaryValid) continue;

    if (summaryAfter) {
      const startPos = firstTrack
        ? (firstTrack.index === g.start ? firstTrack.start + 3 : Math.max(0, firstTrack.start))
        : 0;
      const endPos = summaryValid
        ? summaryTrack.start + summaryTrack.size / 2
        : lastTrack
          ? (lastTrack.index === g.end ? lastTrack.start + lastTrack.size - 3 : Math.min(bodyExtent, lastTrack.start + lastTrack.size))
          : bodyExtent;
      if (endPos > startPos) {
        lines.push({
          key: `l-${g.level}-${g.start}-${g.end}`,
          level: g.level,
          start: startPos,
          end: endPos,
          tickAtStart: firstTrack?.index === g.start,
          tickAtEnd: false,
        });
      }
    } else {
      const startPos = summaryValid
        ? summaryTrack.start + summaryTrack.size / 2
        : firstTrack
          ? (firstTrack.index === g.start ? firstTrack.start + 3 : Math.max(0, firstTrack.start))
          : 0;
      const endPos = lastTrack
        ? (lastTrack.index === g.end ? lastTrack.start + lastTrack.size - 3 : Math.min(bodyExtent, lastTrack.start + lastTrack.size))
        : bodyExtent;
      if (endPos > startPos) {
        lines.push({
          key: `l-${g.level}-${g.start}-${g.end}`,
          level: g.level,
          start: startPos,
          end: endPos,
          tickAtStart: false,
          tickAtEnd: lastTrack?.index === g.end,
        });
      }
    }
  }

  return { lines, buttons };
}

export function useOutlineAxisMeta(sheet: SheetDocument): {
  readonly row: AxisGeometry;
  readonly column: AxisGeometry;
  readonly rowGutterWidth: number;
  readonly colGutterHeight: number;
  readonly hasOutline: boolean;
} {
  return useMemo(() => {
    const settings = effectiveOutlineSettings(sheet);
    const maxRow = maxOutlineLevel(sheet.rows);
    const maxCol = maxOutlineLevel(sheet.columns);
    const rowGroups = maxRow > 0
      ? computeOutlineGroups(sheet.rows, settings.summaryBelow, documentLimits.rows)
      : [];
    const colGroups = maxCol > 0
      ? computeOutlineGroups(sheet.columns, settings.summaryRight, documentLimits.columns)
      : [];
    return {
      row: { maxLevel: maxRow, groups: rowGroups, summaryAfter: settings.summaryBelow },
      column: { maxLevel: maxCol, groups: colGroups, summaryAfter: settings.summaryRight },
      rowGutterWidth: maxRow > 0 ? (maxRow + 1) * lanePx : 0,
      colGutterHeight: maxCol > 0 ? (maxCol + 1) * lanePx : 0,
      hasOutline: maxRow > 0 || maxCol > 0,
    };
  }, [sheet]);
}

export function OutlineCorner({
  rowMaxLevel,
  colMaxLevel,
  rowGutterWidth,
  colGutterHeight,
  onCollapseToLevel,
}: {
  readonly rowMaxLevel: number;
  readonly colMaxLevel: number;
  readonly rowGutterWidth: number;
  readonly colGutterHeight: number;
  readonly onCollapseToLevel: (axis: 'row' | 'column', level: number) => void;
}) {
  return (
    <div
      className="outline-corner"
      style={{ width: rowGutterWidth, height: colGutterHeight }}
      aria-label="Outline level controls"
    >
      <div className="outline-level-strip outline-level-strip-row">
        {Array.from({ length: rowMaxLevel + 1 }, (_, i) => i + 1).map(level => (
          <button
            key={`r-${level}`}
            type="button"
            className="outline-level-btn"
            aria-label={`Row outline level ${level}`}
            title={`Show row outline level ${level}`}
            onMouseDown={e => e.preventDefault()}
            onClick={() => onCollapseToLevel('row', level)}
          >
            {level}
          </button>
        ))}
      </div>
      <div className="outline-level-strip outline-level-strip-col">
        {Array.from({ length: colMaxLevel + 1 }, (_, i) => i + 1).map(level => (
          <button
            key={`c-${level}`}
            type="button"
            className="outline-level-btn"
            aria-label={`Column outline level ${level}`}
            title={`Show column outline level ${level}`}
            onMouseDown={e => e.preventDefault()}
            onClick={() => onCollapseToLevel('column', level)}
          >
            {level}
          </button>
        ))}
      </div>
    </div>
  );
}

export function OutlineRowGutter({
  meta,
  rowAxis,
  rowTracks,
  top,
  bodyHeight,
  width,
  showLevelButtons,
  onToggleGroup,
  onCollapseToLevel,
}: {
  readonly meta: AxisGeometry;
  readonly rowAxis: GridAxis;
  readonly rowTracks: readonly Track[];
  readonly top: number;
  readonly bodyHeight: number;
  readonly width: number;
  readonly showLevelButtons: boolean;
  readonly onToggleGroup: (axis: 'row' | 'column', group: OutlineGroup) => void;
  readonly onCollapseToLevel: (axis: 'row' | 'column', level: number) => void;
}) {
  const { lines, buttons } = useMemo(
    () => visibleLinesAndButtons(meta.groups, rowTracks, rowAxis, bodyHeight, meta.summaryAfter),
    [meta.groups, meta.summaryAfter, rowTracks, rowAxis, bodyHeight],
  );

  return (
    <div className="outline-gutter-row" style={{ width }} aria-label="Row outline">
      {top > 0 && (
        <div className="outline-gutter-header" style={{ height: top }}>
          {showLevelButtons && (
            <div className="outline-level-strip outline-level-strip-row">
              {Array.from({ length: meta.maxLevel + 1 }, (_, i) => i + 1).map(level => (
                <button
                  key={level}
                  type="button"
                  className="outline-level-btn"
                  aria-label={`Row outline level ${level}`}
                  title={`Show row outline level ${level}`}
                  onMouseDown={e => e.preventDefault()}
                  onClick={() => onCollapseToLevel('row', level)}
                >
                  {level}
                </button>
              ))}
            </div>
          )}
        </div>
      )}
      <div className="outline-gutter-body" style={{ height: Math.max(0, bodyHeight) }}>
        {bodyHeight > 0 && (
          <svg className="outline-gutter-svg" width={width} height={bodyHeight} aria-hidden="true">
            {lines.map(line => {
              const cx = (line.level - 0.5) * lanePx;
              return (
                <g key={line.key}>
                  <line x1={cx} y1={line.start} x2={cx} y2={line.end} />
                  {line.tickAtStart && <line x1={cx} y1={line.start} x2={cx + 5} y2={line.start} />}
                  {line.tickAtEnd && <line x1={cx} y1={line.end} x2={cx + 5} y2={line.end} />}
                </g>
              );
            })}
          </svg>
        )}
        {buttons.map(btn => {
          const cx = (btn.group.level - 0.5) * lanePx;
          return (
            <button
              key={btn.key}
              type="button"
              className="outline-toggle-btn"
              style={{ left: cx - 6, top: btn.center - 6 }}
              aria-label={(btn.group.collapsed ? 'Expand' : 'Collapse') + ` row group ${btn.group.start} to ${btn.group.end}`}
              aria-expanded={!btn.group.collapsed}
              onMouseDown={e => e.preventDefault()}
              onClick={() => onToggleGroup('row', btn.group)}
            >
              {btn.group.collapsed ? '+' : '−'}
            </button>
          );
        })}
      </div>
    </div>
  );
}

export function OutlineColumnGutter({
  meta,
  columnAxis,
  columnTracks,
  left,
  bodyWidth,
  height,
  showLevelButtons,
  onToggleGroup,
  onCollapseToLevel,
}: {
  readonly meta: AxisGeometry;
  readonly columnAxis: GridAxis;
  readonly columnTracks: readonly Track[];
  readonly left: number;
  readonly bodyWidth: number;
  readonly height: number;
  readonly showLevelButtons: boolean;
  readonly onToggleGroup: (axis: 'row' | 'column', group: OutlineGroup) => void;
  readonly onCollapseToLevel: (axis: 'row' | 'column', level: number) => void;
}) {
  const { lines, buttons } = useMemo(
    () => visibleLinesAndButtons(meta.groups, columnTracks, columnAxis, bodyWidth, meta.summaryAfter),
    [meta.groups, meta.summaryAfter, columnTracks, columnAxis, bodyWidth],
  );

  return (
    <div className="outline-gutter-column" style={{ height }} aria-label="Column outline">
      {left > 0 && (
        <div className="outline-gutter-header" style={{ width: left }}>
          {showLevelButtons && (
            <div className="outline-level-strip outline-level-strip-col">
              {Array.from({ length: meta.maxLevel + 1 }, (_, i) => i + 1).map(level => (
                <button
                  key={level}
                  type="button"
                  className="outline-level-btn"
                  aria-label={`Column outline level ${level}`}
                  title={`Show column outline level ${level}`}
                  onMouseDown={e => e.preventDefault()}
                  onClick={() => onCollapseToLevel('column', level)}
                >
                  {level}
                </button>
              ))}
            </div>
          )}
        </div>
      )}
      <div className="outline-gutter-body" style={{ width: Math.max(0, bodyWidth) }}>
        {bodyWidth > 0 && (
          <svg className="outline-gutter-svg" width={bodyWidth} height={height} aria-hidden="true">
            {lines.map(line => {
              const cy = (line.level - 0.5) * lanePx;
              return (
                <g key={line.key}>
                  <line x1={line.start} y1={cy} x2={line.end} y2={cy} />
                  {line.tickAtStart && <line x1={line.start} y1={cy} x2={line.start} y2={cy + 5} />}
                  {line.tickAtEnd && <line x1={line.end} y1={cy} x2={line.end} y2={cy + 5} />}
                </g>
              );
            })}
          </svg>
        )}
        {buttons.map(btn => {
          const cy = (btn.group.level - 0.5) * lanePx;
          return (
            <button
              key={btn.key}
              type="button"
              className="outline-toggle-btn"
              style={{ left: btn.center - 6, top: cy - 6 }}
              aria-label={(btn.group.collapsed ? 'Expand' : 'Collapse') + ` column group ${btn.group.start} to ${btn.group.end}`}
              aria-expanded={!btn.group.collapsed}
              onMouseDown={e => e.preventDefault()}
              onClick={() => onToggleGroup('column', btn.group)}
            >
              {btn.group.collapsed ? '+' : '−'}
            </button>
          );
        })}
      </div>
    </div>
  );
}
