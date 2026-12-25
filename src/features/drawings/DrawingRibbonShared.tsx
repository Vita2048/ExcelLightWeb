import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import {
  isValidDrawing3dBevelPreset,
  normalizeDrawing3dEffects,
  type Drawing3dEffects,
  type DrawingLineDash,
  type DrawingLineSketch,
  type PictureEffects,
} from '../../core/drawing';
import type { ConnectorArrowHead } from '../../core/shape-geometry';
import type { DrawingReorderAction } from '../../application/drawing-commands';
import { positionRibbonPopup, RibbonFlyout } from '../shell/RibbonFlyout';
import {
  BringForwardIcon,
  BringToFrontIcon,
  SendBackwardIcon,
  SendToBackIcon,
} from '../charts/chart-ribbon-icons';
import {
  bevelPresets,
  buildPictureVisualStyles,
  glowColors,
  glowSizes,
  presetEffectItems,
  reflectionPresets,
  rotation3dPresets,
  shadowPresets,
  softEdgeSizes,
} from './picture-effects';

export type DrawingAlignAction =
  | 'left'
  | 'center'
  | 'right'
  | 'top'
  | 'middle'
  | 'bottom'
  | 'distributeH'
  | 'distributeV';

export type DrawingRotateAction = 'right90' | 'left90' | 'flipV' | 'flipH';

export const outlineWeights: readonly { readonly pt: number; readonly label: string }[] = [
  { pt: 0.25, label: '¼ pt' },
  { pt: 0.5, label: '½ pt' },
  { pt: 0.75, label: '¾ pt' },
  { pt: 1, label: '1 pt' },
  { pt: 1.5, label: '1½ pt' },
  { pt: 2.25, label: '2¼ pt' },
  { pt: 3, label: '3 pt' },
  { pt: 4.5, label: '4½ pt' },
  { pt: 6, label: '6 pt' },
];

export const outlineSketches: readonly { readonly id: DrawingLineSketch; readonly label: string; readonly pathD: string }[] = [
  { id: 'none', label: 'Not Sketched', pathD: 'M 4 8 L 106 8' },
  { id: 'curved', label: 'Curved', pathD: 'M 4 9 Q 55 3 106 9' },
  { id: 'freehand', label: 'Freehand', pathD: 'M 4 8 C 22 6, 36 10, 56 7 C 76 5, 92 9, 106 7' },
  { id: 'scribble', label: 'Scribble', pathD: 'M 4 8 C 12 4, 20 12, 28 8 C 36 4, 44 12, 52 8 C 60 4, 68 12, 76 8 C 84 4, 92 12, 106 8' },
];

export const outlineDashes: readonly { readonly id: DrawingLineDash; readonly label: string }[] = [
  { id: 'solid', label: 'Solid' },
  { id: 'roundDot', label: 'Round Dot' },
  { id: 'squareDot', label: 'Square Dot' },
  { id: 'dash', label: 'Dash' },
  { id: 'dashDot', label: 'Dash Dot' },
  { id: 'longDash', label: 'Long Dash' },
  { id: 'longDashDot', label: 'Long Dash Dot' },
  { id: 'longDashDotDot', label: 'Long Dash Dot Dot' },
];

export const connectorArrowOptions: readonly {
  readonly label: string;
  readonly startArrow: ConnectorArrowHead;
  readonly endArrow: ConnectorArrowHead;
}[] = [
  { label: 'No Arrows', startArrow: 'none', endArrow: 'none' },
  { label: 'Open Arrow End', startArrow: 'none', endArrow: 'open' },
  { label: 'Open Arrow Start', startArrow: 'open', endArrow: 'none' },
  { label: 'Double Open Arrow', startArrow: 'open', endArrow: 'open' },
  { label: 'Arrow End (Triangle)', startArrow: 'none', endArrow: 'triangle' },
  { label: 'Arrow Start (Triangle)', startArrow: 'triangle', endArrow: 'none' },
  { label: 'Double Arrow (Triangle)', startArrow: 'triangle', endArrow: 'triangle' },
  { label: 'Oval Start -> Triangle End', startArrow: 'oval', endArrow: 'triangle' },
  { label: 'Triangle Start -> Oval End', startArrow: 'triangle', endArrow: 'oval' },
  { label: 'Diamond Start -> Triangle End', startArrow: 'diamond', endArrow: 'triangle' },
  { label: 'Stealth Arrow End', startArrow: 'none', endArrow: 'stealth' },
];

function renderArrowPreviewCap(kind: ConnectorArrowHead, side: 'start' | 'end') {
  if (kind === 'none') return null;
  const x = side === 'start' ? 10 : 100;
  const dir = side === 'start' ? 1 : -1;
  if (kind === 'open') {
    return (
      <path
        d={`M${x + dir * 7} 3.5 L${x} 8 L${x + dir * 7} 12.5`}
        fill="none"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    );
  }
  if (kind === 'triangle') {
    return (
      <polygon
        points={`${x},8 ${x + dir * 8},3.5 ${x + dir * 8},12.5`}
        fill="currentColor"
      />
    );
  }
  if (kind === 'stealth') {
    return (
      <polygon
        points={`${x},8 ${x + dir * 9},3.5 ${x + dir * 6},8 ${x + dir * 9},12.5`}
        fill="currentColor"
      />
    );
  }
  if (kind === 'diamond') {
    const cx = x + dir * 4.5;
    return (
      <polygon
        points={`${cx - 4.5},8 ${cx},3.8 ${cx + 4.5},8 ${cx},12.2`}
        fill="currentColor"
      />
    );
  }
  if (kind === 'oval') {
    return <circle cx={x + dir * 3.5} cy={8} r={3.5} fill="currentColor" />;
  }
  return null;
}

export function ArrowOptionPreviewSvg({
  startArrow,
  endArrow,
}: {
  readonly startArrow: ConnectorArrowHead;
  readonly endArrow: ConnectorArrowHead;
}) {
  const x1 = startArrow === 'none' ? 8 : startArrow === 'oval' ? 14 : 15;
  const x2 = endArrow === 'none' ? 102 : endArrow === 'oval' ? 96 : 95;
  return (
    <svg width="110" height="16" viewBox="0 0 110 16" aria-hidden="true">
      <line x1={x1} y1="8" x2={x2} y2="8" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
      {renderArrowPreviewCap(startArrow, 'start')}
      {renderArrowPreviewCap(endArrow, 'end')}
    </svg>
  );
}

export function AltTextIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="5" width="18" height="14" rx="2" fill="none" stroke="currentColor" strokeWidth="1.4" />
      <path d="M6.5 10 H17.5 M6.5 14 H13.5" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" />
    </svg>
  );
}

export function PagerChevronIcon({ kind }: { readonly kind: 'up' | 'down' | 'more' }) {
  if (kind === 'up') {
    return (
      <svg width="11" height="11" viewBox="0 0 12 12" aria-hidden="true">
        <path d="M2.5 7.5 L6 4 L9.5 7.5" fill="none" stroke="currentColor" strokeWidth="1.65" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    );
  }
  if (kind === 'down') {
    return (
      <svg width="11" height="11" viewBox="0 0 12 12" aria-hidden="true">
        <path d="M2.5 4.2 L6 7.7 L9.5 4.2" fill="none" stroke="currentColor" strokeWidth="1.65" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    );
  }
  return (
    <svg width="11" height="11" viewBox="0 0 12 12" aria-hidden="true">
      <line x1="2" y1="2.6" x2="10" y2="2.6" stroke="currentColor" strokeWidth="1.65" strokeLinecap="round" />
      <path d="M2.5 5.4 L6 8.8 L9.5 5.4" fill="none" stroke="currentColor" strokeWidth="1.65" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

export function SelectionPaneIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="5" y="4" width="11" height="8" rx="1" fill="#e09a2f" stroke="#2c3544" strokeWidth="1" />
      <rect x="4" y="10" width="11" height="8" rx="1" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.3" />
      <polygon points="15,12 15,21 17.5,18.5 20.5,19.5" fill="#f3f5f8" stroke="#18202c" strokeWidth="1" strokeLinejoin="round" />
    </svg>
  );
}

export function SelectObjectsMenuItemIcon() {
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <polygon points="6,3 6,19 10.5,14.8 14,21 16.5,19.6 13,13.5 18.5,13.5" fill="#f3f5f8" stroke="#18202c" strokeWidth="1.2" strokeLinejoin="round" />
    </svg>
  );
}

export function SelectionPaneMenuItemIcon() {
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="4" y="4" width="12" height="8" rx="1" fill="#e09a2f" stroke="#2c3544" strokeWidth="1" />
      <rect x="4" y="10" width="12" height="8" rx="1" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.3" />
    </svg>
  );
}

export function EffectsCubeIcon() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <polygon points="12,3 20,7.5 20,16.5 12,21 4,16.5 4,7.5" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.4" />
      <path d="M4 7.5 L12 12 L20 7.5 M12 12 V21" fill="none" stroke="#9aa3b2" strokeWidth="1.2" />
    </svg>
  );
}

function EffectCategoryIcon({ kind }: { readonly kind: EffectSub }) {
  if (kind === 'preset') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="4" y="4" width="14" height="14" rx="1" fill="#4b5563" stroke="#d1d5db" strokeWidth="1.3" />
        <path d="M7 19 H19 V7" fill="none" stroke="#9ca3af" strokeWidth="1.6" />
      </svg>
    );
  }
  if (kind === 'shadow') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="7" y="7" width="13" height="13" fill="rgba(0,0,0,0.65)" />
        <rect x="4" y="4" width="13" height="13" fill="#2b3340" stroke="#c8d0dc" strokeWidth="1.3" />
      </svg>
    );
  }
  if (kind === 'reflection') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="4" y="4" width="16" height="9" fill="#2b3340" stroke="#c8d0dc" strokeWidth="1.3" />
        <rect x="4" y="15" width="16" height="5" fill="#64748b" opacity="0.55" />
      </svg>
    );
  }
  if (kind === 'glow') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="4" y="4" width="16" height="16" rx="2" fill="none" stroke="#60a5fa" strokeWidth="2.8" opacity="0.55" />
        <rect x="6" y="6" width="12" height="12" fill="#2b3340" stroke="#c8d0dc" strokeWidth="1.2" />
      </svg>
    );
  }
  if (kind === 'softEdges') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="5" y="5" width="14" height="14" rx="2" fill="#4b5563" stroke="#9ca3af" strokeWidth="1.2" strokeDasharray="2 1.5" />
      </svg>
    );
  }
  if (kind === 'bevel') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="4" y="4" width="16" height="16" fill="#2b3340" stroke="#d1d5db" strokeWidth="1.3" />
        <rect x="7.5" y="7.5" width="9" height="9" fill="#4b5563" stroke="#9ca3af" strokeWidth="1" />
      </svg>
    );
  }
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <polygon points="12,3 20,7.5 20,16.5 12,21 4,16.5 4,7.5" fill="#4b5563" stroke="#e5e7eb" strokeWidth="1.3" />
      <path d="M4 7.5 L12 12 L20 7.5 M12 12 V21" fill="none" stroke="#9ca3af" strokeWidth="1.1" />
    </svg>
  );
}

function AlignIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <line x1="4" y1="3" x2="4" y2="21" stroke="#4ea1ff" strokeWidth="1.8" strokeLinecap="round" />
      <rect x="7" y="5" width="13" height="5" rx="1" fill="#2b3340" stroke="#c8d0dc" strokeWidth="1.3" />
      <rect x="7" y="13" width="9" height="5" rx="1" fill="#2b3340" stroke="#c8d0dc" strokeWidth="1.3" />
    </svg>
  );
}

function RotateIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <polygon points="13,9 21,19 13,19" fill="#465061" stroke="#c8d0dc" strokeWidth="1.3" strokeLinejoin="round" />
      <polygon points="10,13 4,19 10,19" fill="none" stroke="#c8d0dc" strokeWidth="1.3" strokeLinejoin="round" />
      <path d="M6 10 A6 6 0 0 1 16.5 6.5 M16.5 3.5 V7 H13" fill="none" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

function GroupIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="4" y="4" width="10" height="10" rx="1" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.3" />
      <rect x="10" y="10" width="10" height="10" rx="1" fill="#3a4556" stroke="#4ea1ff" strokeWidth="1.3" />
      <rect x="3" y="3" width="2" height="2" fill="#4ea1ff" />
      <rect x="19" y="19" width="2" height="2" fill="#4ea1ff" />
    </svg>
  );
}

function AlignMenuItemIcon({ kind }: { readonly kind: DrawingAlignAction | 'snap' | 'snapShape' | 'gridlines' }) {
  if (kind === 'distributeH') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <line x1="6" y1="3" x2="6" y2="21" stroke="#4ea1ff" strokeWidth="1.6" />
        <line x1="18" y1="3" x2="18" y2="21" stroke="#4ea1ff" strokeWidth="1.6" />
        <rect x="4" y="6" width="4" height="12" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.2" />
        <rect x="16" y="8" width="4" height="8" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.2" />
      </svg>
    );
  }
  if (kind === 'distributeV') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <line x1="3" y1="6" x2="21" y2="6" stroke="#4ea1ff" strokeWidth="1.6" />
        <line x1="3" y1="18" x2="21" y2="18" stroke="#4ea1ff" strokeWidth="1.6" />
        <rect x="6" y="4" width="12" height="4" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.2" />
        <rect x="8" y="16" width="8" height="4" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.2" />
      </svg>
    );
  }
  if (kind === 'snap') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <path d="M4 8 H20 M4 16 H20 M8 4 V20 M16 4 V20" stroke="#9aa3b2" strokeWidth="1.4" />
        <path d="M12 9 L15 12 L12 15" fill="none" stroke="#4ea1ff" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" />
      </svg>
    );
  }
  if (kind === 'snapShape') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="4" y="7" width="11" height="11" fill="none" stroke="#c8d0dc" strokeWidth="1.4" />
        <path d="M15 7 L19 4 M15 7 L19 10" fill="none" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" />
      </svg>
    );
  }
  if (kind === 'gridlines') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="4" y="4" width="16" height="16" rx="1" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.4" />
        <path d="M4 10 H20 M4 15 H20 M10 4 V20 M15 4 V20" stroke="#4ea1ff" strokeWidth="1.2" />
      </svg>
    );
  }
  if (kind === 'left' || kind === 'center' || kind === 'right') {
    const lineX = kind === 'left' ? 4 : kind === 'center' ? 12 : 20;
    const x1 = kind === 'left' ? 7 : 5;
    const x2 = kind === 'left' ? 7 : kind === 'center' ? 8 : 9;
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <line x1={lineX} y1="3" x2={lineX} y2="21" stroke="#4ea1ff" strokeWidth="1.8" />
        <rect x={x1} y="6" width="12" height="4" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.2" />
        <rect x={x2} y="14" width="8" height="4" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.2" />
      </svg>
    );
  }
  const lineY = kind === 'top' ? 4 : kind === 'middle' ? 12 : 20;
  const y1 = kind === 'top' ? 7 : kind === 'middle' ? 6 : 5;
  const y2 = kind === 'top' ? 7 : kind === 'middle' ? 8 : 9;
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <line x1="3" y1={lineY} x2="21" y2={lineY} stroke="#4ea1ff" strokeWidth="1.8" />
      <rect x="6" y={y1} width="4" height="12" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.2" />
      <rect x="14" y={y2} width="4" height="8" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.2" />
    </svg>
  );
}

function RotateMenuItemIcon({ kind }: { readonly kind: DrawingRotateAction }) {
  if (kind === 'right90') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <polygon points="9,18 19,18 9,11" fill="#465061" stroke="#c8d0dc" strokeWidth="1.3" strokeLinejoin="round" />
        <path d="M5 10 A5.5 5.5 0 0 1 14 7 M14 4.5 V7.5 H11" fill="none" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" />
      </svg>
    );
  }
  if (kind === 'left90') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <polygon points="15,18 5,18 15,11" fill="#465061" stroke="#c8d0dc" strokeWidth="1.3" strokeLinejoin="round" />
        <path d="M19 10 A5.5 5.5 0 0 0 10 7 M10 4.5 V7.5 H13" fill="none" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" />
      </svg>
    );
  }
  if (kind === 'flipV') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <line x1="3" y1="12" x2="21" y2="12" stroke="#4ea1ff" strokeWidth="1.6" />
        <polygon points="6,10 18,10 6,4" fill="#465061" stroke="#c8d0dc" strokeWidth="1.2" />
        <polygon points="6,14 18,14 6,20" fill="none" stroke="#c8d0dc" strokeWidth="1.2" />
      </svg>
    );
  }
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <line x1="12" y1="3" x2="12" y2="21" stroke="#4ea1ff" strokeWidth="1.6" />
      <polygon points="10,6 10,18 4,18" fill="#465061" stroke="#c8d0dc" strokeWidth="1.2" />
      <polygon points="14,6 14,18 20,18" fill="none" stroke="#c8d0dc" strokeWidth="1.2" />
    </svg>
  );
}

function GroupMenuItemIcon({ kind }: { readonly kind: 'group' | 'regroup' | 'ungroup' }) {
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="4" y="4" width="10" height="10" rx="1" fill="#2c3544" stroke="#c8d0dc" strokeWidth="1.3" />
      <rect x="10" y="10" width="10" height="10" rx="1" fill="#3a4556" stroke={kind === 'ungroup' ? '#9aa3b2' : '#4ea1ff'} strokeWidth="1.3" />
    </svg>
  );
}

export function DrawingArrangeGroup({
  selectedCount,
  snapToGrid,
  snapToShape,
  showGridlines,
  canGroup,
  canRegroup,
  canUngroup,
  canRotate = true,
  selectionPaneOpen,
  onToggleSelectionPane,
  onReorder,
  onAlign,
  onToggleSnapToGrid,
  onToggleSnapToShape,
  onToggleGridlines,
  onGroup,
  onRegroup,
  onUngroup,
  onRotate,
  onMoreRotation,
}: {
  readonly selectedCount: number;
  readonly snapToGrid: boolean;
  readonly snapToShape: boolean;
  readonly showGridlines: boolean;
  readonly canGroup: boolean;
  readonly canRegroup: boolean;
  readonly canUngroup: boolean;
  readonly canRotate?: boolean;
  readonly selectionPaneOpen: boolean;
  readonly onToggleSelectionPane: () => void;
  readonly onReorder: (action: DrawingReorderAction) => void;
  readonly onAlign: (alignment: DrawingAlignAction) => void;
  readonly onToggleSnapToGrid: () => void;
  readonly onToggleSnapToShape: () => void;
  readonly onToggleGridlines: () => void;
  readonly onGroup: () => void;
  readonly onRegroup: () => void;
  readonly onUngroup: () => void;
  readonly onRotate: (action: DrawingRotateAction) => void;
  readonly onMoreRotation?: () => void;
}) {
  return (
    <fieldset>
      <legend>Arrange</legend>
      <div className="ribbon-stack outline-split-stack">
        <button
          type="button"
          className="ribbon-command outline-split-primary"
          aria-label="Bring Forward"
          title="Bring Forward"
          onClick={() => onReorder('bringForward')}
        >
          <BringForwardIcon size={28} />
        </button>
        <RibbonFlyout
          label="Bring Forward options"
          caption={<>Bring<br />Forward</>}
          preserveFocus
          items={[
            { label: 'Bring Forward', iconNode: <BringForwardIcon size={20} />, select: () => onReorder('bringForward') },
            { label: 'Bring to Front', iconNode: <BringToFrontIcon size={20} />, select: () => onReorder('bringToFront') },
          ]}
        />
      </div>
      <div className="ribbon-stack outline-split-stack">
        <button
          type="button"
          className="ribbon-command outline-split-primary"
          aria-label="Send Backward"
          title="Send Backward"
          onClick={() => onReorder('sendBackward')}
        >
          <SendBackwardIcon size={28} />
        </button>
        <RibbonFlyout
          label="Send Backward options"
          caption={<>Send<br />Backward</>}
          preserveFocus
          items={[
            { label: 'Send Backward', iconNode: <SendBackwardIcon size={20} />, select: () => onReorder('sendBackward') },
            { label: 'Send to Back', iconNode: <SendToBackIcon size={20} />, select: () => onReorder('sendToBack') },
          ]}
        />
      </div>
      <button
        type="button"
        className={'ribbon-command ribbon-large' + (selectionPaneOpen ? ' active' : '')}
        aria-pressed={selectionPaneOpen}
        onClick={onToggleSelectionPane}
      >
        <SelectionPaneIcon />
        <span>Selection<br />Pane</span>
      </button>
      <RibbonFlyout
        label="Align"
        caption="Align"
        iconNode={<AlignIcon />}
        large
        preserveFocus
        items={[
          { label: 'Align Left', iconNode: <AlignMenuItemIcon kind="left" />, disabled: selectedCount < 2, select: () => onAlign('left') },
          { label: 'Align Center', iconNode: <AlignMenuItemIcon kind="center" />, disabled: selectedCount < 2, select: () => onAlign('center') },
          { label: 'Align Right', iconNode: <AlignMenuItemIcon kind="right" />, disabled: selectedCount < 2, select: () => onAlign('right') },
          { label: 'Align Top', divider: true, iconNode: <AlignMenuItemIcon kind="top" />, disabled: selectedCount < 2, select: () => onAlign('top') },
          { label: 'Align Middle', iconNode: <AlignMenuItemIcon kind="middle" />, disabled: selectedCount < 2, select: () => onAlign('middle') },
          { label: 'Align Bottom', iconNode: <AlignMenuItemIcon kind="bottom" />, disabled: selectedCount < 2, select: () => onAlign('bottom') },
          { label: 'Distribute Horizontally', divider: true, iconNode: <AlignMenuItemIcon kind="distributeH" />, disabled: selectedCount < 3, select: () => onAlign('distributeH') },
          { label: 'Distribute Vertically', iconNode: <AlignMenuItemIcon kind="distributeV" />, disabled: selectedCount < 3, select: () => onAlign('distributeV') },
          { label: 'Snap to Grid', divider: true, iconNode: <AlignMenuItemIcon kind="snap" />, checked: snapToGrid, select: onToggleSnapToGrid },
          { label: 'Snap to Shape', iconNode: <AlignMenuItemIcon kind="snapShape" />, checked: snapToShape, select: onToggleSnapToShape },
          { label: 'View Gridlines', iconNode: <AlignMenuItemIcon kind="gridlines" />, checked: showGridlines, select: onToggleGridlines },
        ]}
      />
      <RibbonFlyout
        label="Group"
        caption="Group"
        iconNode={<GroupIcon />}
        large
        disabled={!canGroup && !canRegroup && !canUngroup}
        preserveFocus
        items={[
          { label: 'Group', iconNode: <GroupMenuItemIcon kind="group" />, disabled: !canGroup, select: onGroup },
          { label: 'Regroup', iconNode: <GroupMenuItemIcon kind="regroup" />, disabled: !canRegroup, select: onRegroup },
          { label: 'Ungroup', divider: true, iconNode: <GroupMenuItemIcon kind="ungroup" />, disabled: !canUngroup, select: onUngroup },
        ]}
      />
      <RibbonFlyout
        label="Rotate"
        caption="Rotate"
        iconNode={<RotateIcon />}
        large
        disabled={!canRotate}
        preserveFocus
        items={[
          { label: 'Rotate Right 90°', iconNode: <RotateMenuItemIcon kind="right90" />, select: () => onRotate('right90') },
          { label: 'Rotate Left 90°', iconNode: <RotateMenuItemIcon kind="left90" />, select: () => onRotate('left90') },
          { label: 'Flip Vertical', iconNode: <RotateMenuItemIcon kind="flipV" />, select: () => onRotate('flipV') },
          { label: 'Flip Horizontal', iconNode: <RotateMenuItemIcon kind="flipH" />, select: () => onRotate('flipH') },
          ...(onMoreRotation ? [{ label: 'More Rotation Options...', divider: true, select: onMoreRotation }] : []),
        ]}
      />
    </fieldset>
  );
}

type EffectSub = 'preset' | 'shadow' | 'reflection' | 'glow' | 'softEdges' | 'bevel' | 'rotation3d';

const effectCategories: readonly { readonly id: EffectSub; readonly label: string }[] = [
  { id: 'preset', label: 'Preset' },
  { id: 'shadow', label: 'Shadow' },
  { id: 'reflection', label: 'Reflection' },
  { id: 'glow', label: 'Glow' },
  { id: 'softEdges', label: 'Soft Edges' },
  { id: 'bevel', label: 'Bevel' },
  { id: 'rotation3d', label: '3-D Rotation' },
];

export function DrawingEffectsFlyout({
  label,
  fx,
  disabled = false,
  onUpdateEffects,
  onOpenTrigger,
}: {
  readonly label: string;
  readonly fx: PictureEffects;
  readonly disabled?: boolean;
  readonly onUpdateEffects: (patch: Partial<{ [K in keyof PictureEffects]: PictureEffects[K] | undefined }> | null) => void;
  readonly onOpenTrigger?: () => void;
}) {
  const [open, setOpen] = useState(false);
  const [effectSub, setEffectSub] = useState<EffectSub | undefined>(undefined);
  const effectsId = useId();
  const triggerRef = useRef<HTMLButtonElement>(null);
  const menuRef = useRef<HTMLDivElement>(null);
  const subMenuRef = useRef<HTMLDivElement>(null);
  const subTriggers = useRef<Partial<Record<EffectSub, HTMLButtonElement | null>>>({});

  useEffect(() => {
    if (!open) {
      setEffectSub(undefined);
      return;
    }
    const onPointer = (event: PointerEvent) => {
      const target = event.target as Node;
      if (!triggerRef.current?.contains(target) && !menuRef.current?.contains(target) && !subMenuRef.current?.contains(target)) {
        setOpen(false);
      }
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setOpen(false);
    };
    window.addEventListener('pointerdown', onPointer, true);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('pointerdown', onPointer, true);
      window.removeEventListener('keydown', onKey);
    };
  }, [open]);

  useLayoutEffect(() => {
    if (!open || !triggerRef.current || !menuRef.current) return;
    positionRibbonPopup(triggerRef.current, menuRef.current);
  }, [open]);

  useLayoutEffect(() => {
    if (!open || !effectSub || !subMenuRef.current) return;
    const trigger = subTriggers.current[effectSub] ?? menuRef.current;
    if (trigger) positionRibbonPopup(trigger, subMenuRef.current, true);
  }, [open, effectSub]);

  return (
    <div className="ribbon-menu-anchor">
      <button
        ref={triggerRef}
        type="button"
        className="ribbon-command picture-compact-cmd"
        disabled={disabled}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-controls={open ? effectsId : undefined}
        onClick={() => {
          onOpenTrigger?.();
          setOpen(v => !v);
        }}
      >
        <EffectsCubeIcon />
        <span>{label}</span>
        <span className="ribbon-chevron" aria-hidden="true" />
      </button>
      {open && createPortal(
        <>
          <div
            ref={menuRef}
            id={effectsId}
            role="menu"
            aria-label={label}
            className="ribbon-flyout picture-effects-menu"
            onPointerDown={event => event.stopPropagation()}
          >
            {effectCategories.map(cat => (
              <button
                key={cat.id}
                ref={el => { subTriggers.current[cat.id] = el; }}
                type="button"
                role="menuitem"
                className="chart-outline-subtrigger"
                aria-haspopup="menu"
                aria-expanded={effectSub === cat.id}
                onMouseEnter={() => setEffectSub(cat.id)}
                onClick={() => setEffectSub(cat.id)}
              >
                <span className="effect-cat-icon" aria-hidden="true"><EffectCategoryIcon kind={cat.id} /></span>
                <span>{cat.label}</span>
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            ))}
          </div>
          {effectSub && (
            <div
              ref={subMenuRef}
              role="menu"
              aria-label={`${label} ${effectSub}`}
              className="ribbon-flyout picture-effects-submenu"
              onPointerDown={event => event.stopPropagation()}
            >
              {effectSub === 'preset' && (
                <>
                  <div className="picture-gallery-heading">No Presets</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={(fx.preset ?? 'none') === 'none' && !fx.shadow && !fx.reflection && !fx.glow && !fx.softEdges && !fx.bevel && !fx.rotation3d}
                      aria-label="No Presets"
                      title="No Presets"
                      className={'picture-effect-swatch' + ((fx.preset ?? 'none') === 'none' && !fx.shadow && !fx.reflection && !fx.glow && !fx.softEdges && !fx.bevel && !fx.rotation3d ? ' selected' : '')}
                      onClick={() => {
                        onUpdateEffects(null);
                        setOpen(false);
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Presets</div>
                    <div className="picture-thumb-grid cols-4">
                      {presetEffectItems.filter(p => p.id !== 'none').map(item => (
                        <button
                          key={item.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={(fx.preset ?? 'none') === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + ((fx.preset ?? 'none') === item.id ? ' selected' : '')}
                          onClick={() => {
                            onUpdateEffects({
                              preset: item.id,
                              shadow: item.effects.shadow,
                              reflection: item.effects.reflection,
                              glow: item.effects.glow,
                              softEdges: item.effects.softEdges,
                              bevel: item.effects.bevel,
                              rotation3d: item.effects.rotation3d,
                            });
                            setOpen(false);
                          }}
                        >
                          <span className="effect-chip" style={buildPictureVisualStyles({ effects: item.effects }).frameStyle} />
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}

              {effectSub === 'shadow' && (
                <>
                  <div className="picture-gallery-heading">No Shadow</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={!fx.shadow || fx.shadow === 'none'}
                      aria-label="No Shadow"
                      title="No Shadow"
                      className={'picture-effect-swatch' + (!fx.shadow || fx.shadow === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateEffects({ shadow: undefined });
                        setOpen(false);
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  {(['outer', 'inner', 'perspective'] as const).map(group => {
                    const list = shadowPresets.filter(s => s.group === group);
                    return (
                      <div key={group} className="effect-submenu-section">
                        <div className="picture-gallery-heading">
                          {group === 'outer' ? 'Outer' : group === 'inner' ? 'Inner' : 'Perspective'}
                        </div>
                        <div className="picture-thumb-grid cols-3">
                          {list.map(item => (
                            <button
                              key={item.id}
                              type="button"
                              role="menuitemradio"
                              aria-checked={(fx.shadow ?? 'none') === item.id}
                              aria-label={item.label}
                              title={item.label}
                              className={'picture-effect-swatch' + ((fx.shadow ?? 'none') === item.id ? ' selected' : '')}
                              onClick={() => {
                                onUpdateEffects({ shadow: item.id });
                                setOpen(false);
                              }}
                            >
                              <span className="effect-chip" style={{ boxShadow: item.cssShadow }} />
                            </button>
                          ))}
                        </div>
                      </div>
                    );
                  })}
                </>
              )}

              {effectSub === 'reflection' && (
                <>
                  <div className="picture-gallery-heading">No Reflection</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={!fx.reflection || fx.reflection === 'none'}
                      aria-label="No Reflection"
                      title="No Reflection"
                      className={'picture-effect-swatch' + (!fx.reflection || fx.reflection === 'none' ? ' selected' : '')}
                      onClick={() => {
                        onUpdateEffects({ reflection: undefined });
                        setOpen(false);
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Reflection Variations</div>
                    <div className="picture-thumb-grid cols-3">
                      {reflectionPresets.filter(r => r.id !== 'none').map(item => (
                        <button
                          key={item.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={(fx.reflection ?? 'none') === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + ((fx.reflection ?? 'none') === item.id ? ' selected' : '')}
                          onClick={() => {
                            onUpdateEffects({ reflection: item.id });
                            setOpen(false);
                          }}
                        >
                          <span className="effect-chip-reflect">
                            <span className="effect-chip-top" />
                            <span className="effect-chip-bottom" style={{ opacity: item.startOpacity }} />
                          </span>
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}

              {effectSub === 'glow' && (
                <>
                  <div className="picture-gallery-heading">No Glow</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={!fx.glow}
                      aria-label="No Glow"
                      title="No Glow"
                      className={'picture-effect-swatch' + (!fx.glow ? ' selected' : '')}
                      onClick={() => {
                        onUpdateEffects({ glow: undefined });
                        setOpen(false);
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Glow Variations</div>
                    <div className="picture-thumb-grid cols-6">
                      {glowSizes.flatMap(size =>
                        glowColors.map(color => {
                          const active = fx.glow?.colorRgb === color.rgb && fx.glow?.size === size;
                          const itemLabel = `${color.name}, ${size} pt glow`;
                          return (
                            <button
                              key={`${color.rgb}-${size}`}
                              type="button"
                              role="menuitemradio"
                              aria-checked={active}
                              aria-label={itemLabel}
                              title={itemLabel}
                              className={'picture-effect-swatch' + (active ? ' selected' : '')}
                              onClick={() => {
                                onUpdateEffects({ glow: { colorRgb: color.rgb, size } });
                                setOpen(false);
                              }}
                            >
                              <span
                                className="effect-chip"
                                style={{ boxShadow: `0 0 ${Math.round(size / 2 + 2)}px #${color.rgb}` }}
                              />
                            </button>
                          );
                        }),
                      )}
                    </div>
                  </div>
                </>
              )}

              {effectSub === 'softEdges' && (
                <>
                  <div className="picture-gallery-heading">No Soft Edges</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={(fx.softEdges ?? 0) === 0}
                      aria-label="No Soft Edges"
                      title="No Soft Edges"
                      className={'picture-effect-swatch' + ((fx.softEdges ?? 0) === 0 ? ' selected' : '')}
                      onClick={() => {
                        onUpdateEffects({ softEdges: undefined });
                        setOpen(false);
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Soft Edge Variations</div>
                    <div className="picture-thumb-grid cols-3">
                      {softEdgeSizes.filter(item => item.pt > 0).map(item => (
                        <button
                          key={item.pt}
                          type="button"
                          role="menuitemradio"
                          aria-checked={(fx.softEdges ?? 0) === item.pt}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + ((fx.softEdges ?? 0) === item.pt ? ' selected' : '')}
                          onClick={() => {
                            onUpdateEffects({ softEdges: item.pt });
                            setOpen(false);
                          }}
                        >
                          <span
                            className="effect-chip"
                            style={{ filter: `blur(${Math.min(4, item.pt / 5)}px)` }}
                          />
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}

              {effectSub === 'bevel' && (
                <>
                  <div className="picture-gallery-heading">No Bevel</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={(!fx.bevel || fx.bevel === 'none') && !fx.format3d?.topBevel}
                      aria-label="No Bevel"
                      title="No Bevel"
                      className={'picture-effect-swatch' + ((!fx.bevel || fx.bevel === 'none') && !fx.format3d?.topBevel ? ' selected' : '')}
                      onClick={() => {
                        if (fx.format3d?.topBevel) {
                          const { topBevel: _tb, ...rest3d } = fx.format3d;
                          onUpdateEffects({ bevel: undefined, format3d: normalizeDrawing3dEffects(rest3d) });
                        } else {
                          onUpdateEffects({ bevel: undefined });
                        }
                        setOpen(false);
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  <div className="effect-submenu-section">
                    <div className="picture-gallery-heading">Bevel</div>
                    <div className="picture-thumb-grid cols-4">
                      {bevelPresets.filter(b => b.id !== 'none').map(item => (
                        <button
                          key={item.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={(fx.bevel ?? fx.format3d?.topBevel?.preset ?? 'none') === item.id}
                          aria-label={item.label}
                          title={item.label}
                          className={'picture-effect-swatch' + ((fx.bevel ?? fx.format3d?.topBevel?.preset ?? 'none') === item.id ? ' selected' : '')}
                          onClick={() => {
                            if (fx.format3d?.topBevel && isValidDrawing3dBevelPreset(item.id)) {
                              const next3d: Drawing3dEffects = {
                                ...fx.format3d,
                                topBevel: { ...fx.format3d.topBevel, preset: item.id },
                              };
                              onUpdateEffects({ bevel: item.id, format3d: normalizeDrawing3dEffects(next3d) });
                            } else {
                              onUpdateEffects({ bevel: item.id });
                            }
                            setOpen(false);
                          }}
                        >
                          <span className="effect-chip" style={{ boxShadow: item.cssInset || undefined }} />
                        </button>
                      ))}
                    </div>
                  </div>
                </>
              )}

              {effectSub === 'rotation3d' && (
                <>
                  <div className="picture-gallery-heading">No Rotation</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={
                        (!fx.rotation3d || fx.rotation3d === 'none') &&
                        !fx.format3d?.cameraPreset &&
                        !fx.format3d?.rotX &&
                        !fx.format3d?.rotY &&
                        !fx.format3d?.rotZ
                      }
                      aria-label="No Rotation"
                      title="No Rotation"
                      className={
                        'picture-effect-swatch' +
                        ((!fx.rotation3d || fx.rotation3d === 'none') &&
                        !fx.format3d?.cameraPreset &&
                        !fx.format3d?.rotX &&
                        !fx.format3d?.rotY &&
                        !fx.format3d?.rotZ
                          ? ' selected'
                          : '')
                      }
                      onClick={() => {
                        if (fx.format3d) {
                          const {
                            rotX: _rx,
                            rotY: _ry,
                            rotZ: _rz,
                            fov: _fov,
                            distanceFromGroundPt: _dg,
                            cameraPreset: _cp,
                            ...rest3d
                          } = fx.format3d;
                          onUpdateEffects({
                            rotation3d: undefined,
                            format3d: normalizeDrawing3dEffects(rest3d),
                          });
                        } else {
                          onUpdateEffects({ rotation3d: undefined });
                        }
                        setOpen(false);
                      }}
                    >
                      <span className="effect-chip" />
                    </button>
                  </div>
                  {(['parallel', 'perspective', 'oblique'] as const).map(group => {
                    const list = rotation3dPresets.filter(r => r.group === group);
                    return (
                      <div key={group} className="effect-submenu-section">
                        <div className="picture-gallery-heading">
                          {group === 'parallel' ? 'Parallel' : group === 'perspective' ? 'Perspective' : 'Oblique'}
                        </div>
                        <div className="picture-thumb-grid cols-4">
                          {list.map(item => (
                            <button
                              key={item.id}
                              type="button"
                              role="menuitemradio"
                              aria-checked={(fx.rotation3d ?? fx.format3d?.cameraPreset ?? 'none') === item.id}
                              aria-label={item.label}
                              title={item.label}
                              className={'picture-effect-swatch' + ((fx.rotation3d ?? fx.format3d?.cameraPreset ?? 'none') === item.id ? ' selected' : '')}
                              onClick={() => {
                                if (fx.format3d) {
                                  const { rotX: _rx, rotY: _ry, rotZ: _rz, fov: _fov, ...rest3d } = fx.format3d;
                                  onUpdateEffects({
                                    rotation3d: item.id,
                                    format3d: normalizeDrawing3dEffects({ ...rest3d, cameraPreset: item.id }),
                                  });
                                } else {
                                  onUpdateEffects({ rotation3d: item.id });
                                }
                                setOpen(false);
                              }}
                            >
                              <span className="effect-chip" style={{ transform: item.transform || undefined }} />
                            </button>
                          ))}
                        </div>
                      </div>
                    );
                  })}
                </>
              )}
            </div>
          )}
        </>,
        document.body,
      )}
    </div>
  );
}
