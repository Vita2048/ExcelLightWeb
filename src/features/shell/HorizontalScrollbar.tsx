import { useEffect, useRef, useState } from 'react';
import type { HorizontalScrollMetrics } from '../../grid/Worksheet';

interface HorizontalScrollbarProps {
  readonly metrics: HorizontalScrollMetrics;
  readonly onScrollTo: (scrollLeft: number) => void;
  readonly onScrollBy: (deltaPx: number) => void;
  readonly onDragChange?: (dragging: boolean) => void;
}

export function HorizontalScrollbar({ metrics, onScrollTo, onScrollBy, onDragChange }: HorizontalScrollbarProps) {
  const trackRef = useRef<HTMLDivElement>(null);
  const [trackWidth, setTrackWidth] = useState(0);
  const holdTimerRef = useRef<number>(0);
  const holdIntervalRef = useRef<number>(0);
  const dragRef = useRef<{
    readonly pointerId: number;
    readonly startX: number;
    readonly startScrollLeft: number;
    readonly maxThumbLeft: number;
    readonly maxScrollLeft: number;
  } | null>(null);

  useEffect(() => {
    const el = trackRef.current;
    if (!el) return;
    const measure = () => setTrackWidth(el.clientWidth);
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(el);
    return () => {
      observer.disconnect();
      window.clearTimeout(holdTimerRef.current);
      window.clearInterval(holdIntervalRef.current);
    };
  }, []);

  const stopHold = () => {
    window.clearTimeout(holdTimerRef.current);
    window.clearInterval(holdIntervalRef.current);
    holdTimerRef.current = 0;
    holdIntervalRef.current = 0;
  };

  const startHold = (deltaPx: number) => {
    stopHold();
    onScrollBy(deltaPx);
    holdTimerRef.current = window.setTimeout(() => {
      holdIntervalRef.current = window.setInterval(() => onScrollBy(deltaPx), 55);
    }, 320);
  };

  const safeScrollWidth = Math.max(metrics.scrollWidth, metrics.clientWidth, 1);
  const maxScrollLeft = Math.max(0, metrics.maxScrollLeft);
  const scrollLeft = Math.min(maxScrollLeft, Math.max(0, metrics.scrollLeft));
  const thumbRatio = Math.min(1, metrics.clientWidth / safeScrollWidth);
  const thumbWidth = trackWidth > 0 ? Math.min(trackWidth, Math.max(28, Math.round(trackWidth * thumbRatio))) : 28;
  const maxThumbLeft = Math.max(0, trackWidth - thumbWidth);
  const thumbLeft = maxScrollLeft > 0 ? Math.round((scrollLeft / maxScrollLeft) * maxThumbLeft) : 0;

  return (
    <div className="h-scrollbar" role="group" aria-label="Horizontal scrollbar">
      <button
        type="button"
        className="h-scrollbar-btn"
        aria-label="Scroll left"
        tabIndex={-1}
        disabled={scrollLeft <= 0}
        onMouseDown={event => {
          event.preventDefault();
          if (scrollLeft > 0) startHold(-96);
        }}
        onPointerUp={stopHold}
        onPointerCancel={stopHold}
        onPointerLeave={stopHold}
      >
        <span className="h-scrollbar-arrow h-scrollbar-arrow-left" aria-hidden="true" />
      </button>
      <div
        ref={trackRef}
        className="h-scrollbar-track"
        role="scrollbar"
        aria-label="Horizontal scroll"
        aria-orientation="horizontal"
        aria-valuemin={0}
        aria-valuemax={Math.round(maxScrollLeft)}
        aria-valuenow={Math.round(scrollLeft)}
        onMouseDown={event => {
          event.preventDefault();
          if (event.target !== event.currentTarget) return;
          const rect = event.currentTarget.getBoundingClientRect();
          const clickX = event.clientX - rect.left;
          const pageDelta = Math.max(96, Math.round(metrics.clientWidth * 0.85));
          onScrollBy(clickX < thumbLeft ? -pageDelta : pageDelta);
        }}
      >
        <div
          className="h-scrollbar-thumb"
          style={{ width: `${thumbWidth}px`, transform: `translateX(${thumbLeft}px)` }}
          onPointerDown={event => {
            if (event.button !== 0 || !event.isPrimary) return;
            event.preventDefault();
            event.stopPropagation();
            if (maxThumbLeft <= 0 || maxScrollLeft <= 0) return;
            event.currentTarget.setPointerCapture(event.pointerId);
            onDragChange?.(true);
            dragRef.current = {
              pointerId: event.pointerId,
              startX: event.clientX,
              startScrollLeft: scrollLeft,
              maxThumbLeft,
              maxScrollLeft,
            };
          }}
          onPointerMove={event => {
            const drag = dragRef.current;
            if (!drag || drag.pointerId !== event.pointerId) return;
            const dx = event.clientX - drag.startX;
            const nextScrollLeft = drag.startScrollLeft + (dx / drag.maxThumbLeft) * drag.maxScrollLeft;
            onScrollTo(Math.max(0, Math.min(drag.maxScrollLeft, nextScrollLeft)));
          }}
          onPointerUp={event => {
            const drag = dragRef.current;
            if (!drag || drag.pointerId !== event.pointerId) return;
            dragRef.current = null;
            onDragChange?.(false);
            if (event.currentTarget.hasPointerCapture(event.pointerId)) {
              event.currentTarget.releasePointerCapture(event.pointerId);
            }
          }}
          onPointerCancel={event => {
            const drag = dragRef.current;
            if (!drag || drag.pointerId !== event.pointerId) return;
            dragRef.current = null;
            onDragChange?.(false);
            if (event.currentTarget.hasPointerCapture(event.pointerId)) {
              event.currentTarget.releasePointerCapture(event.pointerId);
            }
          }}
        />
      </div>
      <button
        type="button"
        className="h-scrollbar-btn"
        aria-label="Scroll right"
        tabIndex={-1}
        onMouseDown={event => {
          event.preventDefault();
          startHold(96);
        }}
        onPointerUp={stopHold}
        onPointerCancel={stopHold}
        onPointerLeave={stopHold}
      >
        <span className="h-scrollbar-arrow h-scrollbar-arrow-right" aria-hidden="true" />
      </button>
    </div>
  );
}
