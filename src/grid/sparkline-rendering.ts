import type { EvaluatedSparkline } from '../calculation/sparkline';
import type { SparklineColorKey, SparklineGroup } from '../core/sparkline';
import type { CellRect } from './conditional-format-rendering';

export const defaultSparklineColors: Readonly<Record<SparklineColorKey, string>> = Object.freeze({
  series: '#5B9BD5',
  negative: '#E05A5A',
  axis: '#8E96A4',
  markers: '#5B9BD5',
  first: '#70AD47',
  last: '#70AD47',
  high: '#FFC000',
  low: '#E05A5A',
});

export function resolveSparklineColor(
  group: SparklineGroup,
  key: SparklineColorKey,
  forced: boolean,
  monochrome = false,
): string {
  if (forced) {
    if (key === 'axis') return 'GrayText';
    if (key === 'series' || key === 'markers') return 'CanvasText';
    return 'Highlight';
  }
  if (monochrome) {
    if (key === 'axis') return '#666666';
    if (key === 'series' || key === 'markers') return '#000000';
    return '#333333';
  }
  const authored = group.colors?.[key];
  return authored ? `#${authored}` : defaultSparklineColors[key];
}

function pointColorKey(
  group: SparklineGroup,
  pt: EvaluatedSparkline['points'][number],
  includeMarkersFlag: boolean,
): SparklineColorKey | undefined {
  if (group.high && pt.isHigh) return 'high';
  if (group.low && pt.isLow) return 'low';
  if (group.negative && pt.isNegative) return 'negative';
  if (group.first && pt.isFirst) return 'first';
  if (group.last && pt.isLast) return 'last';
  if (includeMarkersFlag && group.markers) return 'markers';
  return includeMarkersFlag ? undefined : 'series';
}

export function drawSparkline(
  ctx: CanvasRenderingContext2D,
  sparkline: EvaluatedSparkline,
  rect: CellRect,
  scale: number,
  forced: boolean,
  monochrome = false,
): void {
  const { group, points, minValue, maxValue } = sparkline;
  if (points.length === 0) return;

  const padX = Math.max(2, 3 * scale);
  const padY = Math.max(2, 3 * scale);
  const innerX = rect.x + padX;
  const innerY = rect.y + padY;
  const innerW = rect.width - 2 * padX;
  const innerH = rect.height - 2 * padY;
  if (innerW <= 2 || innerH <= 2) return;

  ctx.save();
  ctx.beginPath();
  ctx.rect(rect.x, rect.y, rect.width, rect.height);
  ctx.clip();

  const span = Math.max(1e-9, maxValue - minValue);
  const yOf = (val: number): number => {
    const ratio = Math.max(0, Math.min(1, (val - minValue) / span));
    return innerY + innerH - ratio * innerH;
  };

  if (group.displayXAxis && minValue <= 0 && maxValue >= 0) {
    const axisY = yOf(0);
    ctx.strokeStyle = resolveSparklineColor(group, 'axis', forced, monochrome);
    ctx.lineWidth = Math.max(1, scale);
    ctx.beginPath();
    ctx.moveTo(innerX, axisY);
    ctx.lineTo(innerX + innerW, axisY);
    ctx.stroke();
  }

  const n = points.length;
  const rtl = group.rightToLeft === true;
  const useDateAxis = sparkline.hasDateAxis &&
    sparkline.minDate !== undefined &&
    sparkline.maxDate !== undefined &&
    sparkline.maxDate > sparkline.minDate;

  const dateFrac = (i: number): number => {
    if (useDateAxis && points[i]?.dateSerial !== undefined) {
      const t = (points[i]!.dateSerial! - sparkline.minDate!) / (sparkline.maxDate! - sparkline.minDate!);
      return rtl ? 1 - t : t;
    }
    const t = n <= 1 ? 0.5 : i / (n - 1);
    return rtl ? 1 - t : t;
  };

  if (group.type === 'line') {
    const connectGaps = group.displayEmptyCellsAs === 'span';
    const xs = points.map((_, i) => innerX + dateFrac(i) * innerW);
    const ys = points.map(pt => (pt.value === null ? null : yOf(pt.value)));

    const segments: { x: number; y: number }[][] = [];
    let current: { x: number; y: number }[] = [];
    for (let i = 0; i < n; i++) {
      const py = ys[i] ?? null;
      if (py === null) {
        if (!connectGaps && current.length > 0) {
          segments.push(current);
          current = [];
        }
        continue;
      }
      current.push({ x: xs[i]!, y: py });
    }
    if (current.length > 0) segments.push(current);

    const lineW = Math.max(1, (group.lineWeight ?? 0.75) * scale);
    const seriesColor = resolveSparklineColor(group, 'series', forced, monochrome);
    ctx.strokeStyle = seriesColor;
    ctx.fillStyle = seriesColor;
    ctx.lineWidth = lineW;
    ctx.lineJoin = 'round';
    ctx.lineCap = 'round';

    for (const seg of segments) {
      if (seg.length === 1) {
        const pt = seg[0]!;
        const r = Math.max(1.5, lineW);
        ctx.beginPath();
        ctx.arc(pt.x, pt.y, r, 0, Math.PI * 2);
        ctx.fill();
      } else {
        ctx.beginPath();
        ctx.moveTo(seg[0]!.x, seg[0]!.y);
        for (let k = 1; k < seg.length; k++) {
          ctx.lineTo(seg[k]!.x, seg[k]!.y);
        }
        ctx.stroke();
      }
    }

    const markerSize = Math.max(3, 3.5 * scale);
    const halfMarker = markerSize / 2;
    for (let i = 0; i < n; i++) {
      const py = ys[i] ?? null;
      if (py === null) continue;
      const key = pointColorKey(group, points[i]!, true);
      if (!key) continue;
      ctx.fillStyle = resolveSparklineColor(group, key, forced, monochrome);
      ctx.fillRect(xs[i]! - halfMarker, py - halfMarker, markerSize, markerSize);
    }
  } else {
    const slotW = innerW / n;
    const gap = Math.max(1, Math.min(2 * scale, slotW * 0.25));
    const barW = useDateAxis
      ? Math.max(1.5, Math.min(slotW * 0.72, 16 * scale))
      : Math.max(1, slotW - gap);

    const barLeft = (i: number): number => {
      if (useDateAxis) {
        return innerX + dateFrac(i) * Math.max(0, innerW - barW);
      }
      const slotIdx = rtl ? n - 1 - i : i;
      return innerX + slotIdx * slotW + gap / 2;
    };

    if (group.type === 'column') {
      const clampedZero = Math.max(minValue, Math.min(maxValue, 0));
      const zeroY = yOf(clampedZero);
      for (let i = 0; i < n; i++) {
        const pt = points[i]!;
        if (pt.value === null || pt.value === 0) continue;
        const py = yOf(pt.value);
        const top = Math.min(zeroY, py);
        const barH = Math.max(1, Math.abs(py - zeroY));
        const key = pointColorKey(group, pt, false) ?? 'series';
        ctx.fillStyle = resolveSparklineColor(group, key, forced, monochrome);
        ctx.fillRect(barLeft(i), top, barW, barH);
      }
    } else {
      // Win/Loss ('stacked'): equal-height positive/negative bars around midline
      const midY = yOf(0);
      const halfH = Math.max(2, innerH * 0.42);
      for (let i = 0; i < n; i++) {
        const pt = points[i]!;
        if (pt.value === null || pt.value === 0) continue;
        const top = pt.value > 0 ? midY - halfH : midY;
        const key = pointColorKey(group, pt, false) ?? 'series';
        ctx.fillStyle = resolveSparklineColor(group, key, forced, monochrome);
        ctx.fillRect(barLeft(i), top, barW, halfH);
      }
    }
  }

  ctx.restore();
}

export function describeSparkline(sparkline: EvaluatedSparkline | undefined): string | undefined {
  if (!sparkline) return undefined;
  const label = sparkline.group.type === 'line'
    ? 'Line sparkline'
    : sparkline.group.type === 'column'
      ? 'Column sparkline'
      : 'Win/Loss sparkline';
  const count = sparkline.points.length;
  return `${label} (${count} ${count === 1 ? 'point' : 'points'})`;
}
