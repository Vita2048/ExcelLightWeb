import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';

export interface DatePickerPopoverProps {
  readonly valueIso?: string | undefined;
  readonly ariaLabel: string;
  readonly disabled?: boolean | undefined;
  readonly onSelectIso: (iso: string) => void;
}

const WEEKDAYS = ['Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa', 'Su'] as const;
const MONTH_NAMES = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
] as const;

function parseIso(iso: string | undefined): { year: number; month: number; day: number } | null {
  if (!iso) return null;
  const match = /^(\d{4})-(\d{1,2})-(\d{1,2})$/u.exec(iso.trim());
  if (!match) return null;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  if (year < 1900 || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) return null;
  const check = new Date(Date.UTC(year, month - 1, day));
  if (check.getUTCFullYear() !== year || check.getUTCMonth() !== month - 1 || check.getUTCDate() !== day) {
    return null;
  }
  return { year, month, day };
}

function formatIso(year: number, month: number, day: number): string {
  return `${String(year).padStart(4, '0')}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
}

function todayIso(): { year: number; month: number; day: number; iso: string } {
  const now = new Date();
  const year = now.getFullYear();
  const month = now.getMonth() + 1;
  const day = now.getDate();
  return { year, month, day, iso: formatIso(year, month, day) };
}

function daysInMonth(year: number, month: number): number {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

export function DatePickerPopover({
  valueIso,
  ariaLabel,
  disabled,
  onSelectIso,
}: DatePickerPopoverProps) {
  const [open, setOpen] = useState(false);
  const triggerRef = useRef<HTMLButtonElement>(null);
  const popoverRef = useRef<HTMLDivElement>(null);
  const [coords, setCoords] = useState<{ top: number; left: number }>({ top: 0, left: 0 });

  const selected = parseIso(valueIso);
  const today = todayIso();
  const [viewYear, setViewYear] = useState(selected?.year ?? today.year);
  const [viewMonth, setViewMonth] = useState(selected?.month ?? today.month);

  useEffect(() => {
    if (open) {
      const target = parseIso(valueIso) ?? today;
      setViewYear(target.year);
      setViewMonth(target.month);
    }
  }, [open, valueIso]);

  useLayoutEffect(() => {
    if (!open || !triggerRef.current) return;
    const rect = triggerRef.current.getBoundingClientRect();
    const popW = 240;
    const popH = 264;
    let left = rect.left;
    let top = rect.bottom + 4;
    if (left + popW > window.innerWidth - 8) left = Math.max(8, window.innerWidth - popW - 8);
    if (top + popH > window.innerHeight - 8) top = Math.max(8, rect.top - popH - 4);
    setCoords({ top, left });
  }, [open]);

  useEffect(() => {
    if (!open) return;
    const onPointerDown = (event: PointerEvent) => {
      const target = event.target as Node | null;
      if (!target) return;
      if (triggerRef.current?.contains(target) || popoverRef.current?.contains(target)) return;
      setOpen(false);
    };
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.stopPropagation();
        setOpen(false);
        triggerRef.current?.focus();
      }
    };
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [open]);

  const shiftMonth = (delta: number) => {
    const zero = viewYear * 12 + (viewMonth - 1) + delta;
    const nextY = Math.floor(zero / 12);
    if (nextY < 1900 || nextY > 9999) return;
    setViewYear(nextY);
    setViewMonth(zero - nextY * 12 + 1);
  };

  // Monday-first 6x7 grid (42 cells)
  const firstDow = (new Date(Date.UTC(viewYear, viewMonth - 1, 1)).getUTCDay() + 6) % 7;
  const curDays = daysInMonth(viewYear, viewMonth);
  const prevZero = viewYear * 12 + (viewMonth - 1) - 1;
  const prevYear = Math.floor(prevZero / 12);
  const prevMonth = prevZero - prevYear * 12 + 1;
  const prevDays = daysInMonth(prevYear, prevMonth);
  const nextZero = viewYear * 12 + (viewMonth - 1) + 1;
  const nextYear = Math.floor(nextZero / 12);
  const nextMonth = nextZero - nextYear * 12 + 1;

  const cells: { year: number; month: number; day: number; outside: boolean; iso: string }[] = [];
  for (let i = firstDow - 1; i >= 0; i--) {
    const day = prevDays - i;
    cells.push({ year: prevYear, month: prevMonth, day, outside: true, iso: formatIso(prevYear, prevMonth, day) });
  }
  for (let day = 1; day <= curDays; day++) {
    cells.push({ year: viewYear, month: viewMonth, day, outside: false, iso: formatIso(viewYear, viewMonth, day) });
  }
  let trailingDay = 1;
  while (cells.length < 42) {
    cells.push({ year: nextYear, month: nextMonth, day: trailingDay, outside: true, iso: formatIso(nextYear, nextMonth, trailingDay) });
    trailingDay++;
  }

  const pick = (iso: string) => {
    onSelectIso(iso);
    setOpen(false);
    triggerRef.current?.focus();
  };

  return (
    <span className="date-picker-anchor">
      <button
        ref={triggerRef}
        type="button"
        className="date-picker-trigger"
        disabled={disabled}
        aria-label={ariaLabel}
        aria-expanded={open}
        title={ariaLabel}
        onClick={() => setOpen(v => !v)}
      >
        <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
          <rect x="2" y="3" width="12" height="11" rx="1.5" stroke="currentColor" strokeWidth="1.25" />
          <path d="M2 6.5H14M5.5 1.75V4M10.5 1.75V4" stroke="currentColor" strokeWidth="1.25" strokeLinecap="round" />
          <rect x="4.5" y="8.5" width="2" height="1.8" fill="currentColor" />
          <rect x="7.5" y="8.5" width="2" height="1.8" fill="currentColor" />
          <rect x="10.5" y="8.5" width="1.5" height="1.8" fill="currentColor" />
          <rect x="4.5" y="11" width="2" height="1.6" fill="currentColor" />
          <rect x="7.5" y="11" width="2" height="1.6" fill="currentColor" />
        </svg>
      </button>
      {open && createPortal(
        <div
          ref={popoverRef}
          className="date-picker-popover"
          role="application"
          aria-label={`${ariaLabel} calendar`}
          style={{ top: coords.top, left: coords.left }}
        >
          <div className="date-picker-header">
            <button type="button" className="date-picker-nav" aria-label="Previous month" onClick={() => shiftMonth(-1)}>
              ‹
            </button>
            <span className="date-picker-title">{MONTH_NAMES[viewMonth - 1]} {viewYear}</span>
            <button type="button" className="date-picker-nav" aria-label="Next month" onClick={() => shiftMonth(1)}>
              ›
            </button>
          </div>
          <div className="date-picker-weekdays">
            {WEEKDAYS.map(day => <span key={day}>{day}</span>)}
          </div>
          <div className="date-picker-grid">
            {cells.map(cell => {
              const isSelected = Boolean(selected && formatIso(selected.year, selected.month, selected.day) === cell.iso) || valueIso?.trim() === cell.iso;
              const isToday = today.iso === cell.iso;
              const cls = [
                'date-picker-day',
                cell.outside ? 'outside' : '',
                isSelected ? 'selected' : '',
                isToday ? 'today' : '',
              ].filter(Boolean).join(' ');
              return (
                <button
                  key={cell.iso}
                  type="button"
                  className={cls}
                  aria-label={cell.iso}
                  aria-selected={isSelected}
                  onClick={() => pick(cell.iso)}
                >
                  {cell.day}
                </button>
              );
            })}
          </div>
          <div className="date-picker-footer">
            <button type="button" onClick={() => pick(today.iso)}>Today</button>
          </div>
        </div>,
        triggerRef.current?.closest('dialog') ?? document.body,
      )}
    </span>
  );
}
