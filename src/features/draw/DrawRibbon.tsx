import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import type { InkEffect } from '../../core/ink';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import {
  drawEffectOptions,
  drawInkPaletteColors,
  highlighterThicknessPresets,
  penThicknessPresets,
  type DrawPenSlot,
  type DrawToolMode,
} from './draw-presets';

export interface DrawRibbonProps {
  readonly activeTool: DrawToolMode;
  readonly activePenSlotId: string;
  readonly penSlots: readonly DrawPenSlot[];
  readonly onSelectTool: (tool: DrawToolMode) => void;
  readonly onSelectPenSlot: (slotId: string) => void;
  readonly onUpdatePenSlot: (
    slotId: string,
    patch: Partial<Pick<DrawPenSlot, 'colorRgb' | 'effect' | 'width' | 'opacity'>>,
  ) => void;
  readonly disabled?: boolean;
}

function SelectCursorToolIcon() {
  return (
    <svg width="26" height="32" viewBox="0 0 28 34" aria-hidden="true">
      <path
        d="M5 4 L5 27 L11.5 21 L16 30 L19.5 28.4 L15 19.5 L23 19.5 Z"
        fill="#1f2328"
        stroke="#f3f5f8"
        strokeWidth="1.7"
        strokeLinejoin="round"
      />
    </svg>
  );
}

function LassoToolIcon() {
  return (
    <svg width="32" height="32" viewBox="0 0 34 34" aria-hidden="true">
      <ellipse
        cx="16"
        cy="15"
        rx="11"
        ry="10"
        fill="none"
        stroke="#f3f5f8"
        strokeWidth="1.8"
        strokeDasharray="3.2 2.2"
      />
      <circle cx="17" cy="24.5" r="2.6" fill="none" stroke="#f3f5f8" strokeWidth="1.6" />
      <path
        d="M19.5 25 C23 26.5 26 28.5 29 31"
        fill="none"
        stroke="#f3f5f8"
        strokeWidth="1.8"
        strokeDasharray="3 2"
        strokeLinecap="round"
      />
    </svg>
  );
}

function EraserToolIcon() {
  return (
    <svg width="26" height="34" viewBox="0 0 26 36" aria-hidden="true">
      <rect x="6" y="3" width="14" height="11" rx="1" fill="#d97706" stroke="#f3f5f8" strokeWidth="1.2" />
      <rect x="6" y="14" width="14" height="8" fill="#111827" stroke="#f3f5f8" strokeWidth="1.2" />
      <path d="M6 22 H20 V29.5 Q20 32.5 17 32.5 H9 Q6 32.5 6 29.5 Z" fill="#c084fc" stroke="#f3f5f8" strokeWidth="1.2" />
    </svg>
  );
}

function PenNibIcon({ slot }: { readonly slot: DrawPenSlot }) {
  const gradId = useId();
  const barrelColor = `#${slot.colorRgb}`;
  const isGalaxy = slot.effect === 'galaxy' || slot.variant === 'galaxyPen';
  const isRainbow = slot.effect === 'rainbow';
  const isGold = slot.effect === 'gold';
  const isSilver = slot.effect === 'silver';

  let barrelFill = barrelColor;
  if (isGalaxy || isRainbow || isGold || isSilver) {
    barrelFill = `url(#${gradId})`;
  }

  if (slot.tool === 'pencil') {
    return (
      <svg width="24" height="34" viewBox="0 0 24 36" aria-hidden="true">
        <path d="M6 3 H18 V15 L15 11.5 L12 15 L9 11.5 L6 15 Z" fill={barrelFill} stroke="#f3f5f8" strokeWidth="1.1" />
        <path d="M6 15 L12 32 L18 15 L15 11.5 L12 15 L9 11.5 Z" fill="#111827" stroke="#f3f5f8" strokeWidth="1.1" />
        <path d="M10.2 27 L12 32 L13.8 27 Z" fill={barrelColor} />
      </svg>
    );
  }

  if (slot.tool === 'highlighter') {
    return (
      <svg width="28" height="34" viewBox="0 0 28 36" aria-hidden="true">
        <defs>
          <linearGradient id={gradId} x1="0%" y1="0%" x2="100%" y2="100%">
            <stop offset="0%" stopColor="#6366f1" />
            <stop offset="50%" stopColor="#a855f7" />
            <stop offset="100%" stopColor="#38bdf8" />
          </linearGradient>
        </defs>
        <rect x="6" y="3" width="16" height="10" rx="1" fill={barrelFill} stroke="#f3f5f8" strokeWidth="1.2" />
        <path d="M6 13 H22 L17.5 22 H10.5 Z" fill="#111827" stroke="#f3f5f8" strokeWidth="1.2" />
        <path d="M11 22 H17 V29 L11 32 Z" fill={barrelColor} stroke="#f3f5f8" strokeWidth="1.1" />
      </svg>
    );
  }

  return (
    <svg width="24" height="34" viewBox="0 0 24 36" aria-hidden="true">
      <defs>
        <linearGradient id={gradId} x1="0%" y1="0%" x2="100%" y2="100%">
          {isRainbow ? (
            <>
              <stop offset="0%" stopColor="#ef4444" />
              <stop offset="33%" stopColor="#f59e0b" />
              <stop offset="66%" stopColor="#22c55e" />
              <stop offset="100%" stopColor="#3b82f6" />
            </>
          ) : isGold ? (
            <>
              <stop offset="0%" stopColor="#b45309" />
              <stop offset="55%" stopColor="#fbbf24" />
              <stop offset="100%" stopColor="#fef08a" />
            </>
          ) : isSilver ? (
            <>
              <stop offset="0%" stopColor="#6b7280" />
              <stop offset="55%" stopColor="#f3f4f6" />
              <stop offset="100%" stopColor="#9ca3af" />
            </>
          ) : (
            <>
              <stop offset="0%" stopColor="#312e81" />
              <stop offset="48%" stopColor="#7c3aed" />
              <stop offset="100%" stopColor="#38bdf8" />
            </>
          )}
        </linearGradient>
      </defs>
      <rect
        x="6.5"
        y="3"
        width="11"
        height="11.5"
        rx="1"
        fill={slot.variant === 'darkPen' && !slot.effect && slot.colorRgb === 'F3F5F8' ? '#111827' : barrelFill}
        stroke="#f3f5f8"
        strokeWidth="1.2"
      />
      <path d="M6.5 14.5 H17.5 L14.5 23.5 H9.5 Z" fill="#111827" stroke="#f3f5f8" strokeWidth="1.2" />
      <path
        d="M10.2 23.5 H13.8 L13 31.2 Q12 32.5 11 31.2 Z"
        fill={slot.variant === 'darkPen' && !slot.effect && slot.colorRgb === 'F3F5F8' ? '#111827' : barrelFill}
        stroke="#f3f5f8"
        strokeWidth="1.1"
      />
    </svg>
  );
}

export function DrawRibbon({
  activeTool,
  activePenSlotId,
  penSlots,
  onSelectTool,
  onSelectPenSlot,
  onUpdatePenSlot,
  disabled,
}: DrawRibbonProps) {
  const [openSlotId, setOpenSlotId] = useState<string | undefined>(undefined);
  const triggerRefs = useRef<Record<string, HTMLButtonElement | null>>({});
  const popoverRef = useRef<HTMLDivElement>(null);
  const popoverId = useId();

  const editingSlot = openSlotId ? penSlots.find(s => s.id === openSlotId) : undefined;

  useLayoutEffect(() => {
    if (!openSlotId) return;
    const trigger = triggerRefs.current[openSlotId];
    const pop = popoverRef.current;
    if (!trigger || !pop) return;
    const position = () => {
      positionRibbonPopup(trigger, pop);
    };
    position();
    window.addEventListener('resize', position);
    return () => window.removeEventListener('resize', position);
  }, [openSlotId]);

  useEffect(() => {
    if (!openSlotId) return;
    const handlePointerDown = (event: globalThis.PointerEvent) => {
      const target = event.target as Node | null;
      if (!target) return;
      if (popoverRef.current?.contains(target)) return;
      const trigger = triggerRefs.current[openSlotId];
      if (trigger?.contains(target)) return;
      setOpenSlotId(undefined);
    };
    const handleKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        setOpenSlotId(undefined);
      }
    };
    window.addEventListener('pointerdown', handlePointerDown, true);
    window.addEventListener('keydown', handleKeyDown);
    return () => {
      window.removeEventListener('pointerdown', handlePointerDown, true);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [openSlotId]);

  return (
    <>
      <fieldset className="draw-ribbon-group" disabled={disabled}>
        <legend>Drawing Tools</legend>
        <div className="draw-tools-strip" role="toolbar" aria-label="Drawing Tools">
          <button
            type="button"
            className={'draw-ribbon-tool' + (activeTool === 'select' ? ' active' : '')}
            aria-label="Select"
            title="Select"
            aria-pressed={activeTool === 'select'}
            onClick={() => {
              setOpenSlotId(undefined);
              onSelectTool('select');
            }}
          >
            <SelectCursorToolIcon />
          </button>
          <button
            type="button"
            className={'draw-ribbon-tool' + (activeTool === 'lasso' ? ' active' : '')}
            aria-label="Lasso Select"
            title="Lasso Select"
            aria-pressed={activeTool === 'lasso'}
            onClick={() => {
              setOpenSlotId(undefined);
              onSelectTool('lasso');
            }}
          >
            <LassoToolIcon />
          </button>
          <button
            type="button"
            className={'draw-ribbon-tool' + (activeTool === 'eraser' ? ' active' : '')}
            aria-label="Eraser"
            title="Eraser"
            aria-pressed={activeTool === 'eraser'}
            onClick={() => {
              setOpenSlotId(undefined);
              onSelectTool('eraser');
            }}
          >
            <EraserToolIcon />
          </button>

          {penSlots.map(slot => {
            const isActive = activeTool === slot.tool && activePenSlotId === slot.id;
            return (
              <div key={slot.id} className="draw-pen-slot">
                <button
                  ref={el => { triggerRefs.current[slot.id] = el; }}
                  type="button"
                  className={'draw-ribbon-tool draw-pen-tool' + (isActive ? ' active' : '')}
                  aria-label={slot.label}
                  title={`${slot.label} (${slot.width} px)`}
                  aria-pressed={isActive}
                  aria-expanded={openSlotId === slot.id}
                  aria-controls={openSlotId === slot.id ? popoverId : undefined}
                  onClick={() => {
                    if (isActive) {
                      setOpenSlotId(cur => (cur === slot.id ? undefined : slot.id));
                    } else {
                      setOpenSlotId(undefined);
                      onSelectPenSlot(slot.id);
                    }
                  }}
                >
                  <PenNibIcon slot={slot} />
                </button>
                <button
                  type="button"
                  className="draw-pen-dropdown-btn"
                  aria-label={`${slot.label} options`}
                  title={`${slot.label} options`}
                  aria-haspopup="menu"
                  aria-expanded={openSlotId === slot.id}
                  onClick={() => {
                    if (!isActive) onSelectPenSlot(slot.id);
                    setOpenSlotId(cur => (cur === slot.id ? undefined : slot.id));
                  }}
                >
                  <span className="ribbon-chevron" aria-hidden="true" />
                </button>
              </div>
            );
          })}
        </div>
      </fieldset>

      {editingSlot && createPortal(
        <div
          ref={popoverRef}
          id={popoverId}
          role="dialog"
          aria-label={`${editingSlot.label} settings`}
          className="ribbon-flyout draw-pen-popover"
          style={{ position: 'fixed' }}
        >
          <div className="draw-pen-popover-section">
            <div className="draw-pen-popover-heading">Thickness ({editingSlot.width} px)</div>
            <div className="draw-pen-thickness-row">
              {(editingSlot.tool === 'highlighter' ? highlighterThicknessPresets : penThicknessPresets).map(w => (
                <button
                  key={w}
                  type="button"
                  className={'draw-pen-thickness-btn' + (Math.abs(editingSlot.width - w) < 0.01 ? ' active' : '')}
                  aria-label={`${w} px`}
                  title={`${w} px`}
                  onClick={() => onUpdatePenSlot(editingSlot.id, { width: w })}
                >
                  <span
                    className="draw-pen-thickness-dot"
                    style={{
                      width: Math.max(4, Math.min(20, w * (editingSlot.tool === 'highlighter' ? 0.65 : 1.6))),
                      height: Math.max(4, Math.min(20, w * (editingSlot.tool === 'highlighter' ? 0.65 : 1.6))),
                      backgroundColor: `#${editingSlot.colorRgb}`,
                    }}
                  />
                </button>
              ))}
            </div>
          </div>

          <div className="draw-pen-popover-section">
            <div className="draw-pen-popover-heading">Color</div>
            <div className="draw-pen-color-grid">
              {drawInkPaletteColors.map(swatch => (
                <button
                  key={swatch.hex}
                  type="button"
                  className={'draw-pen-color-swatch' + (editingSlot.colorRgb === swatch.hex && (!editingSlot.effect || editingSlot.effect === 'solid') ? ' active' : '')}
                  aria-label={swatch.label}
                  title={swatch.label}
                  style={{ backgroundColor: `#${swatch.hex}` }}
                  onClick={() => onUpdatePenSlot(editingSlot.id, { colorRgb: swatch.hex, effect: 'solid' })}
                />
              ))}
            </div>
          </div>

          {editingSlot.tool === 'pen' && (
            <div className="draw-pen-popover-section">
              <div className="draw-pen-popover-heading">Effects</div>
              <div className="draw-pen-effects-row">
                {drawEffectOptions.map(eff => (
                  <button
                    key={eff.id}
                    type="button"
                    className={'draw-pen-effect-btn' + ((editingSlot.effect ?? 'solid') === eff.id ? ' active' : '')}
                    aria-label={eff.label}
                    title={eff.label}
                    onClick={() => onUpdatePenSlot(editingSlot.id, { effect: eff.id })}
                  >
                    <span className="draw-pen-effect-swatch" style={{ background: eff.background }} />
                  </button>
                ))}
              </div>
            </div>
          )}
        </div>,
        document.body,
      )}
    </>
  );
}
