import type {
  EvaluatedCellConditionalFormat,
  EvaluatedDataBar,
  EvaluatedIcon,
} from '../calculation/conditional-format';
import { iconSetCount, type IconSetName } from '../core/conditional-format';

export interface CellRect {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

export function drawDataBar(
  ctx: CanvasRenderingContext2D,
  bar: EvaluatedDataBar,
  rect: CellRect,
  scale: number,
  forced: boolean,
  monochrome = false,
): void {
  const padX = Math.max(1, 2 * scale);
  const padY = Math.max(1, 2 * scale);
  const innerX = rect.x + padX;
  const innerY = rect.y + padY;
  const innerW = rect.width - 2 * padX;
  const innerH = rect.height - 2 * padY;
  if (innerW <= 1 || innerH <= 1) return;

  const rtl = bar.direction === 'rightToLeft';
  const axisRatio = rtl ? 1 - bar.axisRatio : bar.axisRatio;
  const axisX = innerX + innerW * axisRatio;

  const ratio = Math.max(0, Math.min(1, bar.fillRatio));
  if (ratio > 0) {
    const goesLeft = rtl ? !bar.negative : bar.negative;
    const maxLen = goesLeft ? axisX - innerX : (innerX + innerW) - axisX;
    const barW = Math.max(1, maxLen * ratio);
    const barX = goesLeft ? axisX - barW : axisX;

    if (forced) {
      ctx.save();
      ctx.fillStyle = 'Highlight';
      ctx.globalAlpha = 0.55;
      ctx.fillRect(barX, innerY, barW, innerH);
      ctx.globalAlpha = 1;
      ctx.strokeStyle = 'CanvasText';
      ctx.lineWidth = Math.max(1, scale);
      ctx.strokeRect(barX + 0.5, innerY + 0.5, Math.max(0, barW - 1), Math.max(0, innerH - 1));
      ctx.restore();
    } else if (monochrome) {
      ctx.save();
      if (bar.fillType === 'gradient' && barW > 2) {
        const grad = goesLeft
          ? ctx.createLinearGradient(axisX, innerY, barX, innerY)
          : ctx.createLinearGradient(axisX, innerY, barX + barW, innerY);
        grad.addColorStop(0, '#BDBDBD');
        grad.addColorStop(1, '#E8E8E8');
        ctx.fillStyle = grad;
      } else {
        ctx.fillStyle = '#D0D0D0';
      }
      ctx.fillRect(barX, innerY, barW, innerH);
      ctx.strokeStyle = '#000000';
      ctx.lineWidth = Math.max(1, scale);
      ctx.strokeRect(barX + 0.5, innerY + 0.5, Math.max(0, barW - 1), Math.max(0, innerH - 1));
      ctx.restore();
    } else {
      ctx.save();
      if (bar.fillType === 'gradient' && barW > 2) {
        const grad = goesLeft
          ? ctx.createLinearGradient(axisX, innerY, barX, innerY)
          : ctx.createLinearGradient(axisX, innerY, barX + barW, innerY);
        grad.addColorStop(0, '#' + bar.color);
        grad.addColorStop(1, '#' + bar.color + '40');
        ctx.fillStyle = grad;
      } else {
        ctx.fillStyle = '#' + bar.color + 'CC';
      }
      ctx.fillRect(barX, innerY, barW, innerH);
      ctx.strokeStyle = '#' + (bar.borderColor ?? bar.color);
      ctx.lineWidth = Math.max(1, scale);
      ctx.strokeRect(barX + 0.5, innerY + 0.5, Math.max(0, barW - 1), Math.max(0, innerH - 1));
      ctx.restore();
    }
  }

  if (bar.axisRatio > 0 && bar.axisRatio < 1) {
    ctx.save();
    ctx.strokeStyle = forced ? 'CanvasText' : monochrome ? '#404040' : '#' + (bar.axisColor ?? '9AA2AD');
    ctx.lineWidth = Math.max(1, scale);
    ctx.setLineDash([Math.max(1, 2 * scale), Math.max(1, 2 * scale)]);
    const snapX = Math.round(axisX) + 0.5;
    ctx.beginPath();
    ctx.moveTo(snapX, innerY);
    ctx.lineTo(snapX, innerY + innerH);
    ctx.stroke();
    ctx.restore();
  }
}

const GREEN = '#4CAF50';
const YELLOW = '#F0B429';
const ORANGE = '#E67E22';
const RED = '#E05252';
const BLUE = '#4EA1FF';
const GRAY_DARK = '#6E7681';
const GRAY_MID = '#9AA2AD';
const GRAY_LIGHT = '#D0D7DE';

function tierColor(iconSet: IconSetName, index: number, count: number, forced: boolean, monochrome = false): string {
  if (forced) return 'CanvasText';
  if (monochrome) {
    if (count === 3) {
      return ['#000000', '#666666', '#B0B0B0'][index] ?? '#666666';
    }
    if (count === 4) {
      return ['#000000', '#4A4A4A', '#888888', '#C0C0C0'][index] ?? '#666666';
    }
    return ['#000000', '#383838', '#707070', '#A0A0A0', '#C8C8C8'][index] ?? '#666666';
  }
  if (iconSet.includes('Gray')) {
    if (index === count - 1) return GRAY_LIGHT;
    if (index === 0) return GRAY_DARK;
    return GRAY_MID;
  }
  if (iconSet === '4RedToBlack') {
    return [GRAY_DARK, GRAY_MID, '#E88B8B', RED][index] ?? GRAY_MID;
  }
  if (count === 3) {
    return [RED, YELLOW, GREEN][index] ?? YELLOW;
  }
  if (count === 4) {
    return [RED, ORANGE, YELLOW, GREEN][index] ?? YELLOW;
  }
  return [RED, ORANGE, YELLOW, '#8CC665', GREEN][index] ?? YELLOW;
}

function drawArrow(
  ctx: CanvasRenderingContext2D,
  cx: number,
  cy: number,
  r: number,
  angleRad: number,
  color: string,
): void {
  ctx.save();
  ctx.translate(cx, cy);
  ctx.rotate(angleRad);
  ctx.fillStyle = color;
  ctx.beginPath();
  // Upward-pointing arrow before rotation
  ctx.moveTo(0, -r * 0.9);
  ctx.lineTo(r * 0.72, -r * 0.05);
  ctx.lineTo(r * 0.28, -r * 0.05);
  ctx.lineTo(r * 0.28, r * 0.85);
  ctx.lineTo(-r * 0.28, r * 0.85);
  ctx.lineTo(-r * 0.28, -r * 0.05);
  ctx.lineTo(-r * 0.72, -r * 0.05);
  ctx.closePath();
  ctx.fill();
  ctx.restore();
}

export function drawConditionalIcon(
  ctx: CanvasRenderingContext2D,
  icon: EvaluatedIcon,
  x: number,
  y: number,
  size: number,
  forced: boolean,
  monochrome = false,
): void {
  const count = iconSetCount(icon.iconSet);
  const idx = Math.max(0, Math.min(count - 1, icon.index));
  const cx = x + size / 2;
  const cy = y + size / 2;
  const r = size * 0.44;
  const color = tierColor(icon.iconSet, idx, count, forced, monochrome);

  ctx.save();
  if (icon.iconSet === '3Arrows' || icon.iconSet === '3ArrowsGray') {
    const angle = idx === 2 ? 0 : idx === 1 ? Math.PI / 2 : Math.PI;
    drawArrow(ctx, cx, cy, r, angle, color);
  } else if (icon.iconSet === '4Arrows' || icon.iconSet === '4ArrowsGray') {
    const angles = [Math.PI, (Math.PI * 3) / 4, Math.PI / 4, 0];
    drawArrow(ctx, cx, cy, r, angles[idx] ?? 0, color);
  } else if (icon.iconSet === '5Arrows' || icon.iconSet === '5ArrowsGray') {
    const angles = [Math.PI, (Math.PI * 3) / 4, Math.PI / 2, Math.PI / 4, 0];
    drawArrow(ctx, cx, cy, r, angles[idx] ?? 0, color);
  } else if (icon.iconSet === '3Triangles') {
    ctx.fillStyle = color;
    ctx.beginPath();
    if (idx === 2) {
      ctx.moveTo(cx, cy - r * 0.75);
      ctx.lineTo(cx + r * 0.8, cy + r * 0.55);
      ctx.lineTo(cx - r * 0.8, cy + r * 0.55);
      ctx.closePath();
      ctx.fill();
    } else if (idx === 1) {
      ctx.fillRect(cx - r * 0.75, cy - r * 0.22, r * 1.5, r * 0.44);
    } else {
      ctx.moveTo(cx - r * 0.8, cy - r * 0.55);
      ctx.lineTo(cx + r * 0.8, cy - r * 0.55);
      ctx.lineTo(cx, cy + r * 0.75);
      ctx.closePath();
      ctx.fill();
    }
  } else if (icon.iconSet === '3Flags') {
    ctx.strokeStyle = forced ? 'CanvasText' : monochrome ? '#000000' : '#C8CED6';
    ctx.lineWidth = Math.max(1, size * 0.1);
    ctx.beginPath();
    ctx.moveTo(cx - r * 0.45, cy - r * 0.8);
    ctx.lineTo(cx - r * 0.45, cy + r * 0.85);
    ctx.stroke();
    ctx.fillStyle = color;
    ctx.beginPath();
    ctx.moveTo(cx - r * 0.4, cy - r * 0.78);
    ctx.lineTo(cx + r * 0.72, cy - r * 0.36);
    ctx.lineTo(cx - r * 0.4, cy + r * 0.06);
    ctx.closePath();
    ctx.fill();
  } else if (icon.iconSet === '3Signs') {
    ctx.fillStyle = color;
    ctx.beginPath();
    if (idx === 2) {
      ctx.arc(cx, cy, r * 0.85, 0, Math.PI * 2);
    } else if (idx === 1) {
      ctx.moveTo(cx, cy - r * 0.85);
      ctx.lineTo(cx + r * 0.85, cy + r * 0.75);
      ctx.lineTo(cx - r * 0.85, cy + r * 0.75);
      ctx.closePath();
    } else {
      ctx.moveTo(cx, cy - r * 0.9);
      ctx.lineTo(cx + r * 0.9, cy);
      ctx.lineTo(cx, cy + r * 0.9);
      ctx.lineTo(cx - r * 0.9, cy);
      ctx.closePath();
    }
    ctx.fill();
  } else if (icon.iconSet === '3Symbols' || icon.iconSet === '3Symbols2') {
    const stroke = forced ? 'CanvasText' : monochrome ? '#000000' : color;
    if (icon.iconSet === '3Symbols') {
      ctx.fillStyle = color;
      ctx.beginPath();
      ctx.arc(cx, cy, r * 0.9, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = forced ? 'Canvas' : monochrome ? '#FFFFFF' : '#181B20';
    } else {
      ctx.strokeStyle = stroke;
    }
    ctx.lineWidth = Math.max(1.4, size * 0.14);
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';
    ctx.beginPath();
    if (idx === 2) {
      ctx.moveTo(cx - r * 0.48, cy + r * 0.04);
      ctx.lineTo(cx - r * 0.12, cy + r * 0.42);
      ctx.lineTo(cx + r * 0.5, cy - r * 0.36);
    } else if (idx === 1) {
      ctx.moveTo(cx, cy - r * 0.48);
      ctx.lineTo(cx, cy + r * 0.12);
      ctx.moveTo(cx, cy + r * 0.45);
      ctx.lineTo(cx, cy + r * 0.48);
    } else {
      ctx.moveTo(cx - r * 0.38, cy - r * 0.38);
      ctx.lineTo(cx + r * 0.38, cy + r * 0.38);
      ctx.moveTo(cx + r * 0.38, cy - r * 0.38);
      ctx.lineTo(cx - r * 0.38, cy + r * 0.38);
    }
    ctx.stroke();
  } else if (icon.iconSet === '3TrafficLights2') {
    ctx.fillStyle = forced ? 'Canvas' : monochrome ? '#FFFFFF' : '#3A404A';
    ctx.fillRect(cx - r * 0.92, cy - r * 0.92, r * 1.84, r * 1.84);
    ctx.strokeStyle = forced ? 'CanvasText' : monochrome ? '#000000' : '#8A929E';
    ctx.lineWidth = 1;
    ctx.strokeRect(cx - r * 0.92, cy - r * 0.92, r * 1.84, r * 1.84);
    ctx.fillStyle = color;
    ctx.beginPath();
    ctx.arc(cx, cy, r * 0.62, 0, Math.PI * 2);
    ctx.fill();
  } else if (icon.iconSet === '3Stars') {
    const outer = r * 0.95;
    const inner = r * 0.42;
    const starPath = () => {
      ctx.beginPath();
      for (let i = 0; i < 10; i++) {
        const rad = i % 2 === 0 ? outer : inner;
        const a = -Math.PI / 2 + (i * Math.PI) / 5;
        const px = cx + Math.cos(a) * rad;
        const py = cy + Math.sin(a) * rad;
        if (i === 0) ctx.moveTo(px, py);
        else ctx.lineTo(px, py);
      }
      ctx.closePath();
    };
    const fill = forced ? 'CanvasText' : monochrome ? '#000000' : YELLOW;
    starPath();
    ctx.strokeStyle = forced ? 'CanvasText' : monochrome ? '#000000' : '#9AA2AD';
    ctx.lineWidth = 1;
    ctx.stroke();
    if (idx === 2) {
      ctx.fillStyle = fill;
      ctx.fill();
    } else if (idx === 1) {
      ctx.save();
      starPath();
      ctx.clip();
      ctx.fillStyle = fill;
      ctx.fillRect(cx - outer, cy - outer, outer, outer * 2);
      ctx.restore();
    }
  } else if (icon.iconSet === '4Rating' || icon.iconSet === '5Rating') {
    const bars = icon.iconSet === '4Rating' ? 4 : 5;
    const activeBars = bars === 4 ? idx + 1 : idx;
    const barW = Math.max(1.5, (size * 0.85 - (bars - 1)) / bars);
    const step = barW + 1;
    const startX = cx - ((bars - 1) * step + barW) / 2;
    const baseY = cy + r * 0.85;
    for (let b = 0; b < bars; b++) {
      const h = Math.max(2, (r * 1.7 * (b + 1)) / bars);
      ctx.fillStyle = b < activeBars
        ? (forced ? 'CanvasText' : monochrome ? '#000000' : BLUE)
        : (forced ? 'GrayText' : monochrome ? '#CCCCCC' : '#4E5663');
      ctx.fillRect(startX + b * step, baseY - h, barW, h);
    }
  } else if (icon.iconSet === '5Quarters') {
    ctx.beginPath();
    ctx.arc(cx, cy, r * 0.86, 0, Math.PI * 2);
    ctx.strokeStyle = forced ? 'CanvasText' : monochrome ? '#000000' : '#9AA2AD';
    ctx.lineWidth = 1;
    ctx.stroke();
    if (idx > 0) {
      ctx.fillStyle = forced ? 'CanvasText' : monochrome ? '#000000' : '#E6EDF3';
      ctx.beginPath();
      ctx.moveTo(cx, cy);
      ctx.arc(cx, cy, r * 0.84, -Math.PI / 2, -Math.PI / 2 + (idx / 4) * Math.PI * 2);
      ctx.closePath();
      ctx.fill();
    }
  } else if (icon.iconSet === '5Boxes') {
    const boxW = r * 0.78;
    const gap = Math.max(1, r * 0.14);
    const coords = [
      [cx - boxW - gap / 2, cy - boxW - gap / 2],
      [cx + gap / 2, cy - boxW - gap / 2],
      [cx - boxW - gap / 2, cy + gap / 2],
      [cx + gap / 2, cy + gap / 2],
    ] as const;
    for (let b = 0; b < 4; b++) {
      const [bx, by] = coords[b]!;
      ctx.fillStyle = b < idx
        ? (forced ? 'CanvasText' : monochrome ? '#000000' : BLUE)
        : (forced ? 'GrayText' : monochrome ? '#CCCCCC' : '#4E5663');
      ctx.fillRect(bx, by, boxW, boxW);
    }
  } else {
    // 3TrafficLights1, 4TrafficLights, 4RedToBlack
    ctx.fillStyle = color;
    ctx.beginPath();
    ctx.arc(cx, cy, r * 0.84, 0, Math.PI * 2);
    ctx.fill();
    if (forced || monochrome) {
      ctx.strokeStyle = forced ? 'CanvasText' : '#000000';
      ctx.lineWidth = 1;
      ctx.stroke();
    }
  }
  ctx.restore();
}

export function describeConditionalFormat(cf: EvaluatedCellConditionalFormat | undefined): string | undefined {
  if (!cf) return undefined;
  const parts: string[] = [];
  if (cf.colorScaleFillRgb) parts.push(`Color scale #${cf.colorScaleFillRgb}`);
  else if (cf.dxf?.fillRgb) parts.push(`Conditional fill #${cf.dxf.fillRgb}`);
  else if (cf.dxf?.textRgb) parts.push(`Conditional text #${cf.dxf.textRgb}`);
  else if (cf.dxf) parts.push('Conditional style');
  if (cf.dataBar) parts.push(`Data bar ${Math.round(cf.dataBar.fillRatio * 100)}%`);
  if (cf.icon) {
    const total = iconSetCount(cf.icon.iconSet);
    parts.push(`Icon ${cf.icon.iconSet} ${cf.icon.index + 1}/${total}`);
  }
  return parts.length > 0 ? parts.join(', ') : undefined;
}
