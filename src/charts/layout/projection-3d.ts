import { isDepthSeries3D, type Chart3DView, type ChartDocument, type ChartType } from '../../core/chart';
import type { WorkbookTheme } from '../../core/theme';
import type { ResolvedChartData, ResolvedChartSeries } from '../chart-data';
import { getSeriesColor } from '../palettes';
import type {
  Chart3DPolygon,
  ChartAxisLayout,
  ChartAxisTick,
  ChartRect,
} from './core-2d-layout';
import { computeNiceAxisScale, formatAxisTick } from './scales';

export interface ResolvedView3D {
  readonly rotX: number;
  readonly rotY: number;
  readonly perspective: number;
  readonly depthPercent: number;
  readonly hPercent: number;
  readonly rAngAx: boolean;
}

export interface Point2D {
  readonly x: number;
  readonly y: number;
}

export interface Point3D {
  readonly x: number;
  readonly y: number;
  readonly z: number;
}

export interface ProjectedPoint extends Point2D {
  readonly depth: number;
}

export function resolveView3D(chartType: ChartType, view?: Chart3DView): ResolvedView3D {
  if (chartType === 'pie3D') {
    return {
      rotX: view?.rotX ?? 30,
      rotY: view?.rotY ?? 0,
      perspective: view?.perspective ?? 30,
      depthPercent: view?.depthPercent ?? 100,
      hPercent: view?.hPercent ?? 100,
      rAngAx: view?.rAngAx ?? false,
    };
  }
  return {
    rotX: view?.rotX ?? 15,
    rotY: view?.rotY ?? 20,
    perspective: view?.perspective ?? 30,
    depthPercent: view?.depthPercent ?? 100,
    hPercent: view?.hPercent ?? 100,
    rAngAx: view?.rAngAx ?? true,
  };
}

export function shadeHexColor(color: string, factor: number): string {
  const m = /^#?([0-9a-f]{6})$/i.exec(color.trim());
  if (!m) return color;
  const n = Number.parseInt(m[1]!, 16);
  const r = Math.max(0, Math.min(255, Math.round(((n >> 16) & 255) * factor)));
  const g = Math.max(0, Math.min(255, Math.round(((n >> 8) & 255) * factor)));
  const b = Math.max(0, Math.min(255, Math.round((n & 255) * factor)));
  return `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b.toString(16).padStart(2, '0')}`;
}

export function createProjector3D(
  plotArea: ChartRect,
  view: ResolvedView3D,
  maxDepthRatio = 0.28,
): (pt: Point3D) => ProjectedPoint {
  // Normalized input coordinates:
  // x in [0, 1] (left -> right)
  // y in [0, 1] (bottom -> top)
  // z in [0, 1] (front -> back)
  const rotYRad = (Math.max(5, Math.min(60, Math.abs(view.rotY % 90 || 20))) * Math.PI) / 180;
  const rotXRad = (Math.max(5, Math.min(60, Math.abs(view.rotX || 15))) * Math.PI) / 180;
  const depthScale = Math.max(0.18, Math.min(2.2, view.depthPercent / 100));
  const defaultRotYScale = Math.sin((20 * Math.PI) / 180);
  const defaultRotXScale = Math.sin((15 * Math.PI) / 180);
  const dxMax = Math.min(
    plotArea.width * 0.35,
    plotArea.width * maxDepthRatio * (Math.sin(rotYRad) / defaultRotYScale) * depthScale,
  );
  const dyMax = Math.min(
    plotArea.height * 0.35,
    plotArea.height * maxDepthRatio * (Math.sin(rotXRad) / defaultRotXScale) * depthScale,
  );

  const frontW = Math.max(40, plotArea.width - dxMax);
  const frontH = Math.max(40, plotArea.height - dyMax);
  const originX = plotArea.x;
  const originY = plotArea.y + plotArea.height;

  return (pt: Point3D): ProjectedPoint => {
    const px = originX + pt.x * frontW + pt.z * dxMax;
    const py = originY - pt.y * frontH - pt.z * dyMax;
    // Larger depth = further back (drawn earlier in painter's algorithm)
    const depth = pt.z * 100 - pt.y * 0.01 - pt.x * 0.001;
    return { x: px, y: py, depth };
  };
}

function polyPath(points: readonly Point2D[]): string {
  if (points.length === 0) return '';
  return points
    .map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`)
    .join(' ') + ' Z';
}

function openLinePath(points: readonly Point2D[]): string {
  if (points.length === 0) return '';
  return points
    .map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`)
    .join(' ');
}

function ellipticalArcPoints(
  cx: number,
  cy: number,
  rx: number,
  ry: number,
  startAngle: number,
  endAngle: number,
  steps = 20,
): Point2D[] {
  const pts: Point2D[] = [];
  const count = Math.max(2, steps);
  for (let i = 0; i <= count; i++) {
    const a = startAngle + ((endAngle - startAngle) * i) / count;
    pts.push({ x: cx + rx * Math.cos(a), y: cy + ry * Math.sin(a) });
  }
  return pts;
}

function wrapLabelLines(text: string, maxChars = 18, maxLines = 3): string[] {
  const words = text.split(/\s+/).filter(Boolean);
  if (words.length <= 1) return [text];
  const lines: string[] = [];
  let cur = '';
  for (const w of words) {
    if (!cur) {
      cur = w;
    } else if (cur.length + 1 + w.length <= maxChars) {
      cur += ' ' + w;
    } else {
      lines.push(cur);
      cur = w;
      if (lines.length === maxLines - 1) break;
    }
  }
  const consumed = lines.join(' ').split(/\s+/).filter(Boolean).length;
  const remaining = words.slice(consumed).join(' ');
  if (remaining) lines.push(remaining.length > maxChars + 4 ? remaining.slice(0, maxChars + 3) + '…' : remaining);
  return lines.length > 0 ? lines : [text];
}

export function layoutPie3D(
  data: ResolvedChartData,
  chart: ChartDocument,
  activeSeries: readonly { readonly series: ResolvedChartSeries; readonly index: number }[],
  plotArea: ChartRect,
  theme?: WorkbookTheme,
): {
  readonly polygons3D: readonly Chart3DPolygon[];
  readonly calloutConnectors: readonly { readonly x1: number; readonly y1: number; readonly x2: number; readonly y2: number }[];
  readonly isEmpty: boolean;
} {
  const primary = activeSeries[0];
  if (!primary) return { polygons3D: [], calloutConnectors: [], isEmpty: true };

  const view = resolveView3D('pie3D', chart.view3D);
  const rotXRad = (Math.max(10, Math.min(75, Math.abs(view.rotX || 30))) * Math.PI) / 180;
  // In Excel, rotX is the elevation angle above the horizon (0 = flat edge-on, 90 = top-down circle).
  const ryRatio = Math.max(0.24, Math.min(0.85, Math.sin(rotXRad)));
  const thicknessRatio = 0.22;

  const dlCfg = chart.elements.dataLabels;
  const showLabels = dlCfg?.show === true;
  const useOutsideLabels = showLabels && dlCfg?.position !== 'center' && dlCfg?.position !== 'insideEnd';

  const maxRxByWidth = useOutsideLabels ? plotArea.width * 0.25 : plotArea.width * 0.42;
  const maxRxByHeight = (plotArea.height * 0.84) / (2 * ryRatio + thicknessRatio);
  const rx = Math.max(20, Math.min(maxRxByWidth, maxRxByHeight));
  const ry = Math.max(10, rx * ryRatio);
  const thickness = Math.max(8, Math.min(44, rx * thicknessRatio));
  const cx = plotArea.x + plotArea.width / 2;
  const cy = plotArea.y + plotArea.height / 2 - thickness / 2;

  const points = primary.series.points.map((p, idx) => ({
    value: Math.max(0, p.value ?? 0),
    formatted: p.formatted || String(p.value ?? 0),
    category: data.categories[idx] ?? String(idx + 1),
    index: idx,
  })).filter(p => p.value > 0);
  const total = points.reduce((s, p) => s + p.value, 0);
  if (total <= 0 || points.length === 0) return { polygons3D: [], calloutConnectors: [], isEmpty: true };

  const polygons: Chart3DPolygon[] = [];
  const calloutConnectors: { x1: number; y1: number; x2: number; y2: number }[] = [];
  const firstAngleDeg = primary.series.sourceSeries.firstSliceAngle ?? 0;
  let angle = ((firstAngleDeg - 90) * Math.PI) / 180;

  interface OutsideLabelCandidate {
    polyIndex: number;
    side: 'left' | 'right';
    rimX: number;
    rimY: number;
    targetY: number;
    lines: string[];
  }
  const outsideLabels: OutsideLabelCandidate[] = [];

  const emitFrontSkirt = (
    a0: number,
    a1: number,
    fill: string,
    stroke: string,
    seriesIndex: number,
    categoryIndex: number,
    title: string,
    detail: string,
  ): void => {
    const topArc = ellipticalArcPoints(cx, cy, rx, ry, a0, a1, Math.max(4, Math.ceil(Math.abs(a1 - a0) * 10)));
    const botArc = topArc.map(p => ({ x: p.x, y: p.y + thickness })).reverse();
    const mid = (a0 + a1) / 2;
    polygons.push({
      path: polyPath([...topArc, ...botArc]),
      fill: shadeHexColor(fill, 0.72),
      stroke,
      strokeWidth: 0.9,
      // Front-most skirt has largest sin(mid) -> drawn later (smaller depth value)
      depth: 50 - Math.sin(mid) * 20,
      seriesIndex,
      categoryIndex,
      tooltipTitle: title,
      tooltipDetail: detail,
    });
  };

  for (const pt of points) {
    const sweep = (pt.value / total) * Math.PI * 2;
    const end = angle + sweep;
    const mid = (angle + end) / 2;
    const baseFill = getSeriesColor(chart.paletteId, pt.index, undefined, theme);
    const stroke = '#181b20';
    const pctNum = (pt.value / total) * 100;
    const pctText = Number.isInteger(Math.round(pctNum * 10) / 10)
      ? `${pctNum.toFixed(1)}%`
      : `${pctNum.toFixed(1)}%`;
    const pctRounded = Math.round(pctNum);
    const detail = `${pt.formatted} (${pctRounded}%)`;

    // Split front-facing sub-arcs where sin(theta) > 0 (bottom half of ellipse)
    const steps = 64;
    let segStart: number | undefined;
    for (let s = 0; s <= steps; s++) {
      const theta = angle + (sweep * s) / steps;
      const isFront = Math.sin(theta) > 0;
      if (isFront && segStart === undefined) {
        segStart = theta;
      } else if ((!isFront || s === steps) && segStart !== undefined) {
        const segEnd = isFront ? theta : angle + (sweep * (s - 1)) / steps;
        if (segEnd - segStart > 0.005) {
          emitFrontSkirt(segStart, segEnd, baseFill, stroke, primary.index, pt.index, pt.category, detail);
        }
        segStart = undefined;
      }
    }

    // Build label lines honoring dataLabels flags
    const labelParts: string[] = [];
    if (showLabels) {
      if (dlCfg?.showSeriesName) labelParts.push(primary.series.name);
      if (dlCfg?.showCategoryName) labelParts.push(pt.category);
      if (dlCfg?.showValue !== false && !dlCfg?.showCategoryName && !dlCfg?.showPercentage) {
        labelParts.push(pt.formatted);
      } else if (dlCfg?.showValue === true) {
        labelParts.push(pt.formatted);
      }
      if (dlCfg?.showPercentage) labelParts.push(pctText);
    }

    const arcPts = ellipticalArcPoints(cx, cy, rx, ry, angle, end, Math.max(6, Math.ceil(sweep * 14)));
    const topPath = polyPath([{ x: cx, y: cy }, ...arcPts]);
    const polyIndex = polygons.length;
    const insideX = cx + rx * 0.62 * Math.cos(mid);
    const insideY = cy + ry * 0.62 * Math.sin(mid);
    const summaryText = labelParts.length > 0 ? labelParts.join(' ') : `${pt.category} ${pctText}`;

    polygons.push({
      path: topPath,
      fill: baseFill,
      stroke,
      strokeWidth: 1.2,
      // Top faces sit above all skirts
      depth: -10 - Math.sin(mid) * 0.1,
      seriesIndex: primary.index,
      categoryIndex: pt.index,
      tooltipTitle: pt.category,
      tooltipDetail: detail,
      ...(showLabels && !useOutsideLabels && sweep > 0.18
        ? { label: { x: insideX, y: insideY, text: summaryText, anchor: 'middle' } }
        : {}),
    });

    if (useOutsideLabels && sweep > 0.04) {
      const cosM = Math.cos(mid);
      const sinM = Math.sin(mid);
      const side: 'left' | 'right' = cosM >= 0 ? 'right' : 'left';
      const rimX = cx + rx * cosM;
      const rimY = cy + ry * sinM + (sinM > 0.15 ? thickness * 0.5 : 0);
      const radialY = cy + (ry + Math.max(22, ry * 0.42)) * sinM + (sinM > 0 ? thickness * 0.6 : 0);
      const maxChars = Math.max(10, Math.floor((plotArea.width * 0.22 - 14) / 6.2));
      const lines: string[] = [];
      if (dlCfg?.showCategoryName) lines.push(...wrapLabelLines(pt.category, maxChars, 2));
      if (dlCfg?.showValue === true) lines.push(pt.formatted);
      if (dlCfg?.showPercentage) lines.push(pctText);
      if (lines.length === 0) lines.push(...wrapLabelLines(summaryText, maxChars, 2));
      outsideLabels.push({ polyIndex, side, rimX, rimY, targetY: radialY, lines });
    }

    angle = end;
  }

  // De-overlap outside labels vertically per side and emit leader lines
  if (useOutsideLabels && outsideLabels.length > 0) {
    const lineH = 12;
    const minY = plotArea.y + 12;
    const maxY = plotArea.y + plotArea.height - 12;
    const leftAnchorX = cx - rx - Math.max(18, plotArea.width * 0.05);
    const rightAnchorX = cx + rx + Math.max(18, plotArea.width * 0.05);

    for (const side of ['left', 'right'] as const) {
      const group = outsideLabels.filter(l => l.side === side).sort((a, b) => a.targetY - b.targetY);
      let prevBottom = minY - lineH;
      for (const lbl of group) {
        const blockH = Math.max(lineH, lbl.lines.length * lineH);
        const y = Math.max(minY, Math.max(lbl.targetY, prevBottom + 6));
        prevBottom = y + blockH;
        lbl.targetY = y;
      }
      // Pull back up if the last label overflows plotArea bottom
      if (group.length > 0) {
        const last = group[group.length - 1]!;
        const lastBottom = last.targetY + (last.lines.length - 1) * lineH;
        if (lastBottom > maxY) {
          let shift = lastBottom - maxY;
          for (let i = group.length - 1; i >= 0 && shift > 0; i--) {
            const g = group[i]!;
            const canMove = i === 0
              ? Math.max(0, g.targetY - minY)
              : Math.max(0, g.targetY - (group[i - 1]!.targetY + group[i - 1]!.lines.length * lineH + 4));
            const move = Math.min(shift, canMove);
            g.targetY -= move;
            shift -= move;
          }
        }
      }
      const anchorX = side === 'left' ? leftAnchorX : rightAnchorX;
      for (const lbl of group) {
        const labelX = side === 'left' ? anchorX - 4 : anchorX + 4;
        const midY = lbl.targetY + ((lbl.lines.length - 1) * lineH) / 2;
        calloutConnectors.push({
          x1: lbl.rimX,
          y1: lbl.rimY,
          x2: anchorX,
          y2: midY,
        });
        const existing = polygons[lbl.polyIndex]!;
        polygons[lbl.polyIndex] = {
          ...existing,
          label: {
            x: labelX,
            y: lbl.targetY,
            text: lbl.lines.join(' '),
            anchor: side === 'left' ? 'end' : 'start',
            lines: lbl.lines,
          },
        };
      }
    }
  }

  // Painter's algorithm: largest depth first (back-to-front)
  polygons.sort((a, b) => b.depth - a.depth);
  return { polygons3D: polygons, calloutConnectors, isEmpty: false };
}

function isStacked3D(type: ChartType): boolean {
  return (
    type === 'stackedColumn3D' || type === 'stackedColumn100_3D' ||
    type === 'stackedBar3D' || type === 'stackedBar100_3D' ||
    type === 'stackedArea3D' || type === 'stackedArea100_3D'
  );
}

function isPercent100_3D(type: ChartType): boolean {
  return (
    type === 'stackedColumn100_3D' ||
    type === 'stackedBar100_3D' ||
    type === 'stackedArea100_3D'
  );
}

export function layoutCartesian3D(
  data: ResolvedChartData,
  chart: ChartDocument,
  activeSeries: readonly { readonly series: ResolvedChartSeries; readonly index: number }[],
  plotArea: ChartRect,
  theme?: WorkbookTheme,
): {
  readonly polygons3D: readonly Chart3DPolygon[];
  readonly gridlines: readonly { readonly x1: number; readonly y1: number; readonly x2: number; readonly y2: number }[];
  readonly xAxis?: ChartAxisLayout;
  readonly yAxis?: ChartAxisLayout;
  readonly zAxis?: ChartAxisLayout;
  readonly isEmpty: boolean;
} {
  const catCount = data.categories.length;
  const serCount = activeSeries.length;
  if (catCount === 0 || serCount === 0) {
    return { polygons3D: [], gridlines: [], isEmpty: true };
  }

  const type = chart.chartType;
  const isBar = type === 'bar3D' || type === 'bar3DStandard' || type === 'stackedBar3D' || type === 'stackedBar100_3D';
  const isArea = type === 'area3D' || type === 'stackedArea3D' || type === 'stackedArea100_3D';
  const isLine = type === 'line3D';
  const isSurface = type === 'surface3D' || type === 'wireframeSurface3D';
  const isWireframe = type === 'wireframeSurface3D';
  const isClustered = type === 'column3D' || type === 'bar3D';
  const isStandard = type === 'column3DStandard' || type === 'bar3DStandard';
  const depthSeries = isDepthSeries3D(type);
  const stacked = isStacked3D(type);
  const percent100 = isPercent100_3D(type);

  const view = resolveView3D(type, chart.view3D);
  const proj = createProjector3D(plotArea, view, depthSeries ? 0.28 : isClustered ? 0.075 : 0.11);

  // Value range computation
  let rawMin = 0;
  let rawMax = 0;
  const catTotals = new Array<number>(catCount).fill(0);
  if (stacked) {
    for (let c = 0; c < catCount; c++) {
      let posSum = 0;
      let negSum = 0;
      for (const s of activeSeries) {
        const v = s.series.points[c]?.value ?? 0;
        if (v >= 0) posSum += v;
        else negSum += v;
      }
      catTotals[c] = posSum;
      rawMax = Math.max(rawMax, posSum);
      rawMin = Math.min(rawMin, negSum);
    }
  } else {
    for (const s of activeSeries) {
      for (const p of s.series.points) {
        if (p.value === null) continue;
        rawMax = Math.max(rawMax, p.value);
        rawMin = Math.min(rawMin, p.value);
      }
    }
  }

  const valAxisCfg = chart.elements.axes?.value;
  const scale = percent100
    ? { min: 0, max: 1, step: 0.25, ticks: [0, 0.25, 0.5, 0.75, 1] }
    : computeNiceAxisScale(rawMin, rawMax === rawMin ? rawMin + 1 : rawMax, {
        ...(valAxisCfg?.min !== undefined && { min: valAxisCfg.min }),
        ...(valAxisCfg?.max !== undefined && { max: valAxisCfg.max }),
        ...(valAxisCfg?.majorUnit !== undefined && { majorUnit: valAxisCfg.majorUnit }),
        includeZero: true,
      });

  const valRange = Math.max(1e-9, scale.max - scale.min);
  const normVal = (v: number): number => Math.max(0, Math.min(1, (v - scale.min) / valRange));
  const zeroNorm = normVal(0);

  const wallPolygons: Chart3DPolygon[] = [];
  const gridlines: { x1: number; y1: number; x2: number; y2: number }[] = [];

  // Back wall (z=1), Left side wall (x=0), Floor (y=0)
  wallPolygons.push({
    path: polyPath([
      proj({ x: 0, y: 0, z: 1 }),
      proj({ x: 1, y: 0, z: 1 }),
      proj({ x: 1, y: 1, z: 1 }),
      proj({ x: 0, y: 1, z: 1 }),
    ]),
    fill: '#1e222a',
    stroke: '#353c48',
    strokeWidth: 1,
    opacity: 0.45,
    depth: 1000,
  });
  wallPolygons.push({
    path: polyPath([
      proj({ x: 0, y: 0, z: 0 }),
      proj({ x: 0, y: 0, z: 1 }),
      proj({ x: 0, y: 1, z: 1 }),
      proj({ x: 0, y: 1, z: 0 }),
    ]),
    fill: '#191d24',
    stroke: '#353c48',
    strokeWidth: 1,
    opacity: 0.45,
    depth: 1000,
  });
  wallPolygons.push({
    path: polyPath([
      proj({ x: 0, y: 0, z: 0 }),
      proj({ x: 1, y: 0, z: 0 }),
      proj({ x: 1, y: 0, z: 1 }),
      proj({ x: 0, y: 0, z: 1 }),
    ]),
    fill: '#232832',
    stroke: '#353c48',
    strokeWidth: 1,
    opacity: 0.55,
    depth: 1000,
  });

  // Gridlines on back wall
  for (const tv of scale.ticks) {
    if (isBar) {
      const nx = normVal(tv);
      const p1 = proj({ x: nx, y: 0, z: 1 });
      const p2 = proj({ x: nx, y: 1, z: 1 });
      gridlines.push({ x1: p1.x, y1: p1.y, x2: p2.x, y2: p2.y });
    } else {
      const ny = normVal(tv);
      const p1 = proj({ x: 0, y: ny, z: 1 });
      const p2 = proj({ x: 1, y: ny, z: 1 });
      gridlines.push({ x1: p1.x, y1: p1.y, x2: p2.x, y2: p2.y });
    }
  }

  // Axis lines & ticks
  const xStart = proj({ x: 0, y: 0, z: 0 });
  const xEnd = proj({ x: 1, y: 0, z: 0 });
  const yStart = proj({ x: 0, y: 0, z: 0 });
  const yEnd = proj({ x: 0, y: 1, z: 0 });
  const zStart = proj({ x: 1, y: 0, z: 0 });
  const zEnd = proj({ x: 1, y: 0, z: 1 });

  const xTicks: ChartAxisTick[] = [];
  const yTicks: ChartAxisTick[] = [];
  const zTicks: ChartAxisTick[] = [];

  if (isBar) {
    for (const tv of scale.ticks) {
      const pt = proj({ x: normVal(tv), y: 0, z: 0 });
      xTicks.push({
        label: percent100 ? `${Math.round(tv * 100)}%` : formatAxisTick(tv),
        x: pt.x,
        y: pt.y + 14,
        anchor: 'middle',
      });
    }
    for (let c = 0; c < catCount; c++) {
      const ny = (c + 0.5) / catCount;
      const pt = proj({ x: 0, y: ny, z: 0 });
      yTicks.push({
        label: data.categories[c] ?? String(c + 1),
        x: pt.x - 8,
        y: pt.y + 4,
        anchor: 'end',
      });
    }
  } else {
    for (let c = 0; c < catCount; c++) {
      const nx = isArea || isLine || isSurface
        ? (catCount === 1 ? 0.5 : c / (catCount - 1))
        : (c + 0.5) / catCount;
      const pt = proj({ x: nx, y: 0, z: 0 });
      xTicks.push({
        label: data.categories[c] ?? String(c + 1),
        x: pt.x,
        y: pt.y + 14,
        anchor: 'middle',
      });
    }
    for (const tv of scale.ticks) {
      const pt = proj({ x: 0, y: normVal(tv), z: 0 });
      yTicks.push({
        label: percent100 ? `${Math.round(tv * 100)}%` : formatAxisTick(tv),
        x: pt.x - 8,
        y: pt.y + 4,
        anchor: 'end',
      });
    }
  }

  const showZAxis = depthSeries && chart.elements.axes?.series?.show !== false;
  if (showZAxis) {
    for (let s = 0; s < serCount; s++) {
      const nz = isSurface
        ? (serCount === 1 ? 0.5 : s / (serCount - 1))
        : (serCount === 1 ? 0.5 : (s + 0.5) / serCount);
      const pt = proj({ x: 1, y: 0, z: nz });
      zTicks.push({
        label: activeSeries[s]!.series.name,
        x: pt.x + 8,
        y: pt.y + 4,
        anchor: 'start',
      });
    }
  }

  const dataPolygons: Chart3DPolygon[] = [];
  const pushBox = (
    x0: number, x1: number,
    y0: number, y1: number,
    z0: number, z1: number,
    baseColor: string,
    seriesIndex: number,
    categoryIndex: number,
    tooltipTitle: string,
    tooltipDetail: string,
    depthOverride?: number,
  ): void => {
    const loX = Math.min(x0, x1);
    const hiX = Math.max(x0, x1);
    const loY = Math.min(y0, y1);
    const hiY = Math.max(y0, y1);
    const loZ = Math.min(z0, z1);
    const hiZ = Math.max(z0, z1);
    const stroke = '#181b20';
    // Sort primarily by series depth (z), then slightly by x/y unless overridden
    const baseDepth = depthOverride ?? (((loZ + hiZ) / 2) * 100 - loX * 0.5 - loY * 0.1);

    // Front face (z = loZ)
    dataPolygons.push({
      path: polyPath([
        proj({ x: loX, y: loY, z: loZ }),
        proj({ x: hiX, y: loY, z: loZ }),
        proj({ x: hiX, y: hiY, z: loZ }),
        proj({ x: loX, y: hiY, z: loZ }),
      ]),
      fill: baseColor,
      stroke,
      strokeWidth: 0.7,
      depth: baseDepth,
      seriesIndex,
      categoryIndex,
      tooltipTitle,
      tooltipDetail,
    });
    // Right side face (x = hiX)
    dataPolygons.push({
      path: polyPath([
        proj({ x: hiX, y: loY, z: loZ }),
        proj({ x: hiX, y: loY, z: hiZ }),
        proj({ x: hiX, y: hiY, z: hiZ }),
        proj({ x: hiX, y: hiY, z: loZ }),
      ]),
      fill: shadeHexColor(baseColor, 0.76),
      stroke,
      strokeWidth: 0.7,
      depth: baseDepth + 0.01,
      seriesIndex,
      categoryIndex,
      tooltipTitle,
      tooltipDetail,
    });
    // Top face (y = hiY)
    dataPolygons.push({
      path: polyPath([
        proj({ x: loX, y: hiY, z: loZ }),
        proj({ x: hiX, y: hiY, z: loZ }),
        proj({ x: hiX, y: hiY, z: hiZ }),
        proj({ x: loX, y: hiY, z: hiZ }),
      ]),
      fill: shadeHexColor(baseColor, 1.15),
      stroke,
      strokeWidth: 0.7,
      depth: baseDepth - 0.01,
      seriesIndex,
      categoryIndex,
      tooltipTitle,
      tooltipDetail,
    });
  };

  if (isSurface) {
    const bandCount = Math.max(4, Math.min(6, Math.max(1, scale.ticks.length - 1)));
    const bandColorFor = (normY: number): string => {
      const idx = Math.max(0, Math.min(bandCount - 1, Math.floor(normY * bandCount)));
      return getSeriesColor(chart.paletteId, idx, undefined, theme);
    };
    const xAt = (c: number) => (catCount <= 1 ? 0.5 : c / (catCount - 1));
    const zAt = (s: number) => (serCount <= 1 ? 0.5 : s / (serCount - 1));
    const valAt = (s: number, c: number) => activeSeries[s]!.series.points[c]?.value ?? 0;

    if (serCount >= 2 && catCount >= 2) {
      for (let s = 0; s < serCount - 1; s++) {
        for (let c = 0; c < catCount - 1; c++) {
          const x0 = xAt(c);
          const x1 = xAt(c + 1);
          const z0 = zAt(s);
          const z1 = zAt(s + 1);
          const y00 = normVal(valAt(s, c));
          const y10 = normVal(valAt(s, c + 1));
          const y11 = normVal(valAt(s + 1, c + 1));
          const y01 = normVal(valAt(s + 1, c));
          const p00 = proj({ x: x0, y: y00, z: z0 });
          const p10 = proj({ x: x1, y: y10, z: z0 });
          const p11 = proj({ x: x1, y: y11, z: z1 });
          const p01 = proj({ x: x0, y: y01, z: z1 });
          const cellDepth = ((z0 + z1) / 2) * 100 - ((x0 + x1) / 2) * 0.5;
          const avgNorm = (y00 + y10 + y11 + y01) / 4;
          const tip = `${activeSeries[s]!.series.name} · ${data.categories[c] ?? ''}`;
          const tipVal = String(valAt(s, c));

          if (isWireframe) {
            const strokeCol = bandColorFor(avgNorm);
            dataPolygons.push({
              path: polyPath([p00, p10, p11, p01]),
              fill: 'none',
              stroke: strokeCol,
              strokeWidth: 1.4,
              depth: cellDepth,
              seriesIndex: activeSeries[s]!.index,
              categoryIndex: c,
              tooltipTitle: tip,
              tooltipDetail: tipVal,
            });
          } else {
            // Split quad into 2 shaded elevation triangles
            const avg1 = (y00 + y10 + y11) / 3;
            const slope1 = (y11 - y00) * 0.18 + (y10 - y00) * 0.08;
            dataPolygons.push({
              path: polyPath([p00, p10, p11]),
              fill: shadeHexColor(bandColorFor(avg1), Math.max(0.75, Math.min(1.22, 1 + slope1))),
              stroke: '#181b20',
              strokeWidth: 0.45,
              depth: cellDepth,
              seriesIndex: activeSeries[s]!.index,
              categoryIndex: c,
              tooltipTitle: tip,
              tooltipDetail: tipVal,
            });
            const avg2 = (y00 + y11 + y01) / 3;
            const slope2 = (y01 - y00) * 0.18 + (y11 - y01) * 0.08;
            dataPolygons.push({
              path: polyPath([p00, p11, p01]),
              fill: shadeHexColor(bandColorFor(avg2), Math.max(0.75, Math.min(1.22, 1 + slope2))),
              stroke: '#181b20',
              strokeWidth: 0.45,
              depth: cellDepth + 0.001,
              seriesIndex: activeSeries[s]!.index,
              categoryIndex: c,
              tooltipTitle: tip,
              tooltipDetail: tipVal,
            });
          }
        }
      }
    }
  } else if (isArea) {
    const prevTop = new Array<number>(catCount).fill(0);
    for (let sIdx = 0; sIdx < serCount; sIdx++) {
      const sEntry = activeSeries[sIdx]!;
      const color = getSeriesColor(chart.paletteId, sEntry.index, undefined, theme);
      const z0 = (sIdx + 0.15) / Math.max(1, serCount);
      const z1 = (sIdx + 0.75) / Math.max(1, serCount);
      const depth = ((z0 + z1) / 2) * 100;

      const xs: number[] = [];
      const yBots: number[] = [];
      const yTops: number[] = [];
      for (let c = 0; c < catCount; c++) {
        const raw = sEntry.series.points[c]?.value ?? 0;
        const val = percent100 && catTotals[c]! > 0 ? raw / catTotals[c]! : raw;
        const bot = stacked ? prevTop[c]! : 0;
        const top = stacked ? bot + Math.max(0, val) : val;
        if (stacked) prevTop[c] = top;
        xs.push(catCount === 1 ? 0.5 : c / (catCount - 1));
        yBots.push(normVal(bot));
        yTops.push(normVal(top));
      }

      // Top ribbon segments
      for (let c = 0; c < catCount - 1; c++) {
        dataPolygons.push({
          path: polyPath([
            proj({ x: xs[c]!, y: yTops[c]!, z: z0 }),
            proj({ x: xs[c + 1]!, y: yTops[c + 1]!, z: z0 }),
            proj({ x: xs[c + 1]!, y: yTops[c + 1]!, z: z1 }),
            proj({ x: xs[c]!, y: yTops[c]!, z: z1 }),
          ]),
          fill: shadeHexColor(color, 1.15),
          stroke: '#181b20',
          strokeWidth: 0.6,
          opacity: 0.92,
          depth: depth - 0.02,
          seriesIndex: sEntry.index,
          tooltipTitle: sEntry.series.name,
        });
      }
      // Front face
      const frontPts = [
        ...xs.map((x, c) => proj({ x, y: yTops[c]!, z: z0 })),
        ...[...xs].reverse().map((x, rIdx) => proj({ x, y: yBots[catCount - 1 - rIdx]!, z: z0 })),
      ];
      dataPolygons.push({
        path: polyPath(frontPts),
        fill: color,
        stroke: '#181b20',
        strokeWidth: 0.8,
        opacity: 0.9,
        depth,
        seriesIndex: sEntry.index,
        tooltipTitle: sEntry.series.name,
      });
      // Right end cap
      const lastC = catCount - 1;
      dataPolygons.push({
        path: polyPath([
          proj({ x: xs[lastC]!, y: yBots[lastC]!, z: z0 }),
          proj({ x: xs[lastC]!, y: yBots[lastC]!, z: z1 }),
          proj({ x: xs[lastC]!, y: yTops[lastC]!, z: z1 }),
          proj({ x: xs[lastC]!, y: yTops[lastC]!, z: z0 }),
        ]),
        fill: shadeHexColor(color, 0.76),
        stroke: '#181b20',
        strokeWidth: 0.7,
        opacity: 0.92,
        depth: depth + 0.01,
        seriesIndex: sEntry.index,
        tooltipTitle: sEntry.series.name,
      });
    }
  } else if (isLine) {
    for (let sIdx = 0; sIdx < serCount; sIdx++) {
      const sEntry = activeSeries[sIdx]!;
      const color = getSeriesColor(chart.paletteId, sEntry.index, undefined, theme);
      const z0 = (sIdx + 0.25) / Math.max(1, serCount);
      const z1 = (sIdx + 0.75) / Math.max(1, serCount);
      const depth = ((z0 + z1) / 2) * 100;
      const pts = sEntry.series.points.map((p, c) => ({
        x: catCount === 1 ? 0.5 : c / (catCount - 1),
        y: normVal(p.value ?? 0),
        raw: p,
      }));
      for (let c = 0; c < pts.length - 1; c++) {
        const a = pts[c]!;
        const b = pts[c + 1]!;
        dataPolygons.push({
          path: polyPath([
            proj({ x: a.x, y: a.y, z: z0 }),
            proj({ x: b.x, y: b.y, z: z0 }),
            proj({ x: b.x, y: b.y, z: z1 }),
            proj({ x: a.x, y: a.y, z: z1 }),
          ]),
          fill: color,
          stroke: shadeHexColor(color, 0.72),
          strokeWidth: 0.8,
          depth,
          seriesIndex: sEntry.index,
          categoryIndex: c,
          tooltipTitle: sEntry.series.name,
          tooltipDetail: `${data.categories[c] ?? ''}: ${a.raw.formatted}`,
        });
      }
      if (pts.length === 1) {
        const a = pts[0]!;
        dataPolygons.push({
          path: openLinePath([proj({ x: a.x, y: a.y, z: z0 }), proj({ x: a.x, y: a.y, z: z1 })]),
          fill: 'none',
          stroke: color,
          strokeWidth: 3,
          depth,
          seriesIndex: sEntry.index,
        });
      }
    }
  } else if (isBar) {
    const bandH = 1 / catCount;
    const runningPos = new Array<number>(catCount).fill(0);
    const runningNeg = new Array<number>(catCount).fill(0);
    for (let sIdx = 0; sIdx < serCount; sIdx++) {
      const sEntry = activeSeries[sIdx]!;
      const color = getSeriesColor(chart.paletteId, sEntry.index, undefined, theme);
      const z0 = isStandard ? (sIdx + 0.18) / serCount : isClustered ? 0.28 : 0.22;
      const z1 = isStandard ? (sIdx + 0.82) / serCount : isClustered ? 0.72 : 0.78;
      for (let c = 0; c < catCount; c++) {
        const pt = sEntry.series.points[c];
        const raw = pt?.value ?? 0;
        const val = percent100 && catTotals[c]! > 0 ? raw / catTotals[c]! : raw;
        let y0: number;
        let y1: number;
        if (isClustered) {
          const groupH = bandH * 0.72;
          const barH = groupH / serCount;
          // Excel lists first series at bottom of each category cluster
          y0 = c * bandH + (bandH - groupH) / 2 + sIdx * barH;
          y1 = y0 + barH;
        } else {
          const barH = isStandard ? bandH * 0.46 : bandH * 0.62;
          y0 = c * bandH + (bandH - barH) / 2;
          y1 = y0 + barH;
        }
        let x0: number;
        let x1: number;
        if (stacked) {
          if (val >= 0) {
            x0 = normVal(runningPos[c]!);
            runningPos[c] = runningPos[c]! + val;
            x1 = normVal(runningPos[c]!);
          } else {
            x1 = normVal(runningNeg[c]!);
            runningNeg[c] = runningNeg[c]! + val;
            x0 = normVal(runningNeg[c]!);
          }
        } else {
          x0 = zeroNorm;
          x1 = normVal(val);
        }
        const depthOverride = isStandard
          ? undefined
          : isClustered
            ? 50 - y0 * 10 - Math.min(x0, x1) * 0.1
            : 50 - y0 * 10 - Math.min(x0, x1) * 0.5;
        pushBox(x0, x1, y0, y1, z0, z1, color, sEntry.index, c, `${sEntry.series.name} · ${data.categories[c] ?? ''}`, pt?.formatted ?? String(raw), depthOverride);
      }
    }
  } else {
    // 3D Column
    const bandW = 1 / catCount;
    const runningPos = new Array<number>(catCount).fill(0);
    const runningNeg = new Array<number>(catCount).fill(0);
    for (let sIdx = 0; sIdx < serCount; sIdx++) {
      const sEntry = activeSeries[sIdx]!;
      const color = getSeriesColor(chart.paletteId, sEntry.index, undefined, theme);
      const z0 = isStandard ? (sIdx + 0.18) / serCount : isClustered ? 0.28 : 0.22;
      const z1 = isStandard ? (sIdx + 0.82) / serCount : isClustered ? 0.72 : 0.78;
      for (let c = 0; c < catCount; c++) {
        const pt = sEntry.series.points[c];
        const raw = pt?.value ?? 0;
        const val = percent100 && catTotals[c]! > 0 ? raw / catTotals[c]! : raw;
        let x0: number;
        let x1: number;
        if (isClustered) {
          const groupW = bandW * 0.72;
          const colW = groupW / serCount;
          x0 = c * bandW + (bandW - groupW) / 2 + sIdx * colW;
          x1 = x0 + colW;
        } else {
          const colW = isStandard ? bandW * 0.46 : bandW * 0.62;
          x0 = c * bandW + (bandW - colW) / 2;
          x1 = x0 + colW;
        }
        let y0: number;
        let y1: number;
        if (stacked) {
          if (val >= 0) {
            y0 = normVal(runningPos[c]!);
            runningPos[c] = runningPos[c]! + val;
            y1 = normVal(runningPos[c]!);
          } else {
            y1 = normVal(runningNeg[c]!);
            runningNeg[c] = runningNeg[c]! + val;
            y0 = normVal(runningNeg[c]!);
          }
        } else {
          y0 = zeroNorm;
          y1 = normVal(val);
        }
        const depthOverride = isStandard
          ? undefined
          : isClustered
            ? 50 - x0 * 10 - Math.min(y0, y1) * 0.1
            : 50 - Math.min(y0, y1) * 10 - x0 * 0.5;
        pushBox(x0, x1, y0, y1, z0, z1, color, sEntry.index, c, `${sEntry.series.name} · ${data.categories[c] ?? ''}`, pt?.formatted ?? String(raw), depthOverride);
      }
    }
  }

  // Painter's algorithm: walls first (depth 1000), then data polygons back-to-front
  dataPolygons.sort((a, b) => b.depth - a.depth);
  const polygons3D = [...wallPolygons, ...dataPolygons];

  return {
    polygons3D,
    gridlines,
    xAxis: {
      line: { x1: xStart.x, y1: xStart.y, x2: xEnd.x, y2: xEnd.y },
      ticks: xTicks,
    },
    yAxis: {
      line: { x1: yStart.x, y1: yStart.y, x2: yEnd.x, y2: yEnd.y },
      ticks: yTicks,
    },
    ...(showZAxis ? {
      zAxis: {
        line: { x1: zStart.x, y1: zStart.y, x2: zEnd.x, y2: zEnd.y },
        ticks: zTicks,
      },
    } : {}),
    isEmpty: false,
  };
}
