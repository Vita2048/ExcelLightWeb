import { useId, useLayoutEffect, useRef, type KeyboardEvent } from 'react';
import { createPortal } from 'react-dom';
import {
  buildConnectorSvgPath,
  buildShapeSvgPaths,
  findShapeGalleryItem,
  shapeGalleryCategories,
  type ConnectorArrowHead,
  type ShapeGalleryItem,
} from '../../core/shape-geometry';
import { positionRibbonPopup } from '../shell/RibbonFlyout';

function ConnectorPreviewArrowHead({
  kind,
  x,
  y,
  angleDeg,
}: {
  readonly kind: ConnectorArrowHead | undefined;
  readonly x: number;
  readonly y: number;
  readonly angleDeg: number;
}) {
  if (!kind || kind === 'none') return null;
  return (
    <g transform={`translate(${x} ${y}) rotate(${angleDeg})`}>
      <path d="M -4.2 -2.6 L 0 0 L -4.2 2.6 Z" fill="currentColor" stroke="none" />
    </g>
  );
}

const presetBadgeNumber: Partial<Record<string, string>> = {
  heptagon: '7',
  octagon: '8',
  decagon: '10',
  dodecagon: '12',
  star8: '8',
  star10: '10',
  star12: '12',
  star16: '16',
  star24: '24',
  star32: '32',
};

export function ShapeGalleryGlyph({ item }: { readonly item: ShapeGalleryItem }) {
  if (item.kind === 'connector') {
    const routing = item.routing ?? 'straight';
    const path = buildConnectorSvgPath(routing, 2.5, 2.5, 15.5, 15.5);
    const startAngle = routing === 'elbow' ? 180 : routing === 'curved' ? 180 : -135;
    const endAngle = routing === 'elbow' ? 0 : routing === 'curved' ? 0 : 45;
    return (
      <svg width={18} height={18} viewBox="0 0 18 18" aria-hidden="true">
        <path d={path} fill="none" stroke="currentColor" strokeWidth={1.35} strokeLinecap="round" strokeLinejoin="round" />
        <ConnectorPreviewArrowHead kind={item.startArrow} x={2.5} y={2.5} angleDeg={startAngle} />
        <ConnectorPreviewArrowHead kind={item.endArrow} x={15.5} y={15.5} angleDeg={endAngle} />
      </svg>
    );
  }

  if (item.preset === 'textBox') {
    return (
      <svg width={18} height={18} viewBox="0 0 18 18" aria-hidden="true">
        <rect x="2.5" y="2.5" width="13" height="13" fill="none" stroke="currentColor" strokeWidth="1" />
        <rect x="1" y="1" width="3" height="3" fill="#2f85f5" />
        <rect x="14" y="1" width="3" height="3" fill="#2f85f5" />
        <rect x="1" y="14" width="3" height="3" fill="#2f85f5" />
        <rect x="14" y="14" width="3" height="3" fill="#2f85f5" />
        <text
          x="9"
          y="12.3"
          textAnchor="middle"
          fontSize="9.5"
          fontWeight="600"
          fill="currentColor"
          stroke="none"
          fontFamily="Segoe UI, sans-serif"
        >
          A
        </text>
      </svg>
    );
  }

  const geom = buildShapeSvgPaths(item.preset ?? 'rect', 14, 14);
  const badge = item.preset ? presetBadgeNumber[item.preset] : undefined;
  return (
    <svg width={18} height={18} viewBox="-2 -2 18 18" aria-hidden="true">
      {geom.paths.map((seg, idx) => (
        <path
          key={idx}
          d={seg.d}
          fill={seg.noFill ? 'none' : seg.shade === 'darken' ? 'rgba(0, 0, 0, 0.28)' : 'rgba(255, 255, 255, 0.05)'}
          fillRule={seg.fillRule}
          stroke="currentColor"
          strokeWidth={seg.noStroke ? 0.9 : 1.15}
          strokeDasharray={seg.noStroke ? '1.8 1.5' : undefined}
          strokeLinejoin="round"
          strokeLinecap="round"
        />
      ))}
      {badge && (
        <text
          x="7"
          y="9.2"
          textAnchor="middle"
          fontSize="6"
          fontWeight="600"
          fill="currentColor"
          stroke="none"
          fontFamily="Segoe UI, sans-serif"
        >
          {badge}
        </text>
      )}
    </svg>
  );
}

export function ShapesGallery({
  anchorRef,
  recentIds,
  overlayAnchor = false,
  onSelect,
  onClose,
}: {
  readonly anchorRef: React.RefObject<HTMLElement | null>;
  readonly recentIds: readonly string[];
  readonly overlayAnchor?: boolean;
  readonly onSelect: (item: ShapeGalleryItem) => void;
  readonly onClose: (restoreFocus?: boolean) => void;
}) {
  const panelRef = useRef<HTMLDivElement>(null);
  const titleId = useId();

  useLayoutEffect(() => {
    const anchor = anchorRef.current;
    const panel = panelRef.current;
    if (!anchor || !panel) return;
    const position = () => {
      if (!overlayAnchor) {
        positionRibbonPopup(anchor, panel);
        return;
      }
      const rect = anchor.getBoundingClientRect();
      panel.style.maxHeight = `${Math.max(120, window.innerHeight - rect.top - 8)}px`;
      const left = Math.max(4, Math.min(rect.left, window.innerWidth - panel.offsetWidth - 4));
      const top = Math.max(4, Math.min(rect.top, window.innerHeight - panel.offsetHeight - 4));
      panel.style.left = `${left}px`;
      panel.style.top = `${top}px`;
    };
    position();
    panel.querySelector<HTMLButtonElement>('button.shapes-gallery-tile')?.focus({ preventScroll: true });

    function onDismiss(event: PointerEvent | FocusEvent) {
      const target = event.target as Node;
      if (!panel?.contains(target) && !anchor?.contains(target)) {
        onClose(false);
      }
    }
    function onScroll(event: Event) {
      if (event.target instanceof Node && panel?.contains(event.target)) return;
      position();
    }

    window.addEventListener('resize', position);
    document.addEventListener('scroll', onScroll, true);
    document.addEventListener('pointerdown', onDismiss);
    document.addEventListener('focusin', onDismiss);
    return () => {
      window.removeEventListener('resize', position);
      document.removeEventListener('scroll', onScroll, true);
      document.removeEventListener('pointerdown', onDismiss);
      document.removeEventListener('focusin', onDismiss);
    };
  }, [anchorRef, onClose, overlayAnchor]);

  function handleKeyDown(event: KeyboardEvent<HTMLDivElement>) {
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      onClose(true);
    }
  }

  const recentItems = recentIds
    .map(id => findShapeGalleryItem(id))
    .filter((item): item is ShapeGalleryItem => item !== undefined);

  return createPortal(
    <div
      ref={panelRef}
      className="shapes-gallery-popover"
      role="dialog"
      aria-labelledby={titleId}
      tabIndex={-1}
      onKeyDown={handleKeyDown}
    >
      <span id={titleId} className="sr-only">Shapes gallery</span>
      {recentItems.length > 0 && (
        <section className="shapes-gallery-section" aria-label="Recently Used Shapes">
          <div className="shapes-gallery-header">Recently Used Shapes</div>
          <div className="shapes-gallery-grid">
            {recentItems.map(item => (
              <button
                key={`recent-${item.id}`}
                type="button"
                className="shapes-gallery-tile"
                title={item.label}
                aria-label={item.label}
                onClick={() => onSelect(item)}
              >
                <ShapeGalleryGlyph item={item} />
              </button>
            ))}
          </div>
        </section>
      )}
      {shapeGalleryCategories.map(category => (
        <section key={category.id} className="shapes-gallery-section" aria-label={category.label}>
          <div className="shapes-gallery-header">{category.label}</div>
          <div className="shapes-gallery-grid">
            {category.items.map(item => (
              <button
                key={item.id}
                type="button"
                className="shapes-gallery-tile"
                title={item.label}
                aria-label={item.label}
                onClick={() => onSelect(item)}
              >
                <ShapeGalleryGlyph item={item} />
              </button>
            ))}
          </div>
        </section>
      ))}
    </div>,
    document.body,
  );
}
