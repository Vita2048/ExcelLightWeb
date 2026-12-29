import { useEffect, useImperativeHandle, useRef, type Ref } from 'react';
import type { HorizontalScrollMetrics } from '../../grid/Worksheet';

export interface HorizontalScrollbarHandle {
  updateMetrics(metrics: HorizontalScrollMetrics): void;
}

interface HorizontalScrollbarProps {
  readonly ref?: Ref<HorizontalScrollbarHandle>;
  readonly onScrollTo: (scrollLeft: number) => void;
  readonly onScrollBy: (deltaPx: number) => void;
  readonly onDragChange?: (dragging: boolean) => void;
}

const defaultMetrics: HorizontalScrollMetrics = {
  scrollLeft: 0,
  maxScrollLeft: 0,
  clientWidth: 1,
  scrollWidth: 1,
};

export function HorizontalScrollbar({ ref, onScrollTo, onScrollBy, onDragChange }: HorizontalScrollbarProps) {
  const trackRef = useRef<HTMLDivElement>(null);
  const thumbRef = useRef<HTMLDivElement>(null);
  const leftBtnRef = useRef<HTMLButtonElement>(null);
  const metricsRef = useRef<HorizontalScrollMetrics>(defaultMetrics);
  const trackWidthRef = useRef(0);
  const lastSentScrollLeftRef = useRef<number | null>(null);
  const holdTimerRef = useRef<number>(0);
  const holdIntervalRef = useRef<number>(0);
  const dragRef = useRef<{
    readonly pointerId: number;
    readonly startX: number;
    readonly startScrollLeft: number;
    readonly maxThumbLeft: number;
    readonly maxScrollLeft: number;
  } | null>(null);

  const computeLayout = () => {
    const metrics = metricsRef.current;
    const trackWidth = trackWidthRef.current;
    const safeScrollWidth = Math.max(metrics.scrollWidth, metrics.clientWidth, 1);
    const maxScrollLeft = Math.max(0, metrics.maxScrollLeft);
    const scrollLeft = Math.min(maxScrollLeft, Math.max(0, metrics.scrollLeft));
    const thumbRatio = Math.min(1, metrics.clientWidth / safeScrollWidth);
    const thumbWidth = trackWidth > 0 ? Math.min(trackWidth, Math.max(28, Math.round(trackWidth * thumbRatio))) : 28;
    const maxThumbLeft = Math.max(0, trackWidth - thumbWidth);
    const thumbLeft = maxScrollLeft > 0 ? Math.round((scrollLeft / maxScrollLeft) * maxThumbLeft) : 0;
    return { maxScrollLeft, scrollLeft, thumbWidth, maxThumbLeft, thumbLeft };
  };

  const applyThumbDOM = () => {
    const { maxScrollLeft, scrollLeft, thumbWidth, thumbLeft } = computeLayout();
    const thumb = thumbRef.current;
    if (thumb) {
      thumb.style.width = `${thumbWidth}px`;
      thumb.style.transform = `translate3d(${thumbLeft}px, 0, 0)`;
    }
    const track = trackRef.current;
    if (track) {
      track.setAttribute('aria-valuemax', String(Math.round(maxScrollLeft)));
      track.setAttribute('aria-valuenow', String(Math.round(scrollLeft)));
    }
    const leftBtn = leftBtnRef.current;
    if (leftBtn) {
      leftBtn.disabled = scrollLeft <= 0;
    }
  };

  useImperativeHandle(ref, () => ({
    updateMetrics(metrics: HorizontalScrollMetrics) {
      metricsRef.current = metrics;
      applyThumbDOM();
    },
  }));

  useEffect(() => {
    const el = trackRef.current;
    if (!el) return;
    const measure = () => {
      trackWidthRef.current = el.clientWidth;
      applyThumbDOM();
    };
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

  return (
    <div className="h-scrollbar" role="group" aria-label="Horizontal scrollbar">
      <button
        ref={leftBtnRef}
        type="button"
        className="h-scrollbar-btn"
        aria-label="Scroll left"
        tabIndex={-1}
        disabled
        onMouseDown={event => {
          event.preventDefault();
          if (metricsRef.current.scrollLeft > 0) startHold(-96);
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
        aria-valuemax={0}
        aria-valuenow={0}
        onMouseDown={event => {
          event.preventDefault();
          if (event.target !== event.currentTarget) return;
          const rect = event.currentTarget.getBoundingClientRect();
          const clickX = event.clientX - rect.left;
          const { thumbLeft } = computeLayout();
          const pageDelta = Math.max(96, Math.round(metricsRef.current.clientWidth * 0.85));
          onScrollBy(clickX < thumbLeft ? -pageDelta : pageDelta);
        }}
      >
        <div
          ref={thumbRef}
          className="h-scrollbar-thumb"
          style={{ width: '28px', transform: 'translate3d(0px, 0, 0)' }}
          onPointerDown={event => {
            if (event.button !== 0 || !event.isPrimary) return;
            event.preventDefault();
            event.stopPropagation();
            const { maxThumbLeft, maxScrollLeft, scrollLeft } = computeLayout();
            if (maxThumbLeft <= 0 || maxScrollLeft <= 0) return;
            event.currentTarget.setPointerCapture(event.pointerId);
            lastSentScrollLeftRef.current = Math.round(scrollLeft);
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
            const clamped = Math.max(0, Math.min(drag.maxScrollLeft, drag.startScrollLeft + (dx / drag.maxThumbLeft) * drag.maxScrollLeft));
            const rounded = Math.round(clamped);
            if (rounded === lastSentScrollLeftRef.current) return;
            lastSentScrollLeftRef.current = rounded;
            onScrollTo(clamped);
          }}
          onPointerUp={event => {
            const drag = dragRef.current;
            if (!drag || drag.pointerId !== event.pointerId) return;
            dragRef.current = null;
            lastSentScrollLeftRef.current = null;
            onDragChange?.(false);
            if (event.currentTarget.hasPointerCapture(event.pointerId)) {
              event.currentTarget.releasePointerCapture(event.pointerId);
            }
          }}
          onPointerCancel={event => {
            const drag = dragRef.current;
            if (!drag || drag.pointerId !== event.pointerId) return;
            dragRef.current = null;
            lastSentScrollLeftRef.current = null;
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
