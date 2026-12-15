import { useEffect, useId, useLayoutEffect, useRef, useState, type ChangeEvent, type ReactNode } from 'react';
import { createPortal } from 'react-dom';
import type {
  DrawingBorderStyle,
  DrawingPlacement,
  MediaAsset,
  PictureAdjustments,
  PictureEffects,
  PictureObject,
} from '../../core/drawing';
import type { DrawingReorderAction, PictureStylePatch } from '../../application/drawing-commands';
import { ColorPalette, ColorPickerDialog, ribbonColors, standards } from '../formatting/ColorControl';
import { positionRibbonPopup, RibbonFlyout } from '../shell/RibbonFlyout';
import { dashArrayFor } from '../charts/chart-chrome';
import {
  artisticEffectPresets,
  brightnessContrastSteps,
  buildFilterString,
  buildPictureVisualStyles,
  pictureStylePresets,
  recolorPresets,
  saturationPresets,
  sharpenSoftenPresets,
  temperaturePresets,
  transparencyPresets,
} from './picture-effects';
import type { FormatPictureCategory, FormatPictureSection } from './FormatPicturePane';
import {
  AltTextIcon,
  DrawingArrangeGroup,
  DrawingEffectsFlyout,
  outlineDashes,
  outlineWeights,
  PagerChevronIcon,
  type DrawingAlignAction,
  type DrawingRotateAction,
} from './DrawingRibbonShared';

export type { DrawingAlignAction, DrawingRotateAction };

export interface PictureFormatRibbonProps {
  readonly picture: PictureObject;
  readonly mediaAsset?: MediaAsset | undefined;
  readonly selectedCount: number;
  readonly cropMode: boolean;
  readonly snapToGrid: boolean;
  readonly snapToShape: boolean;
  readonly showGridlines: boolean;
  readonly canGroup: boolean;
  readonly canRegroup: boolean;
  readonly canUngroup: boolean;
  readonly selectionPaneOpen?: boolean;
  readonly onToggleSelectionPane?: () => void;
  readonly onToggleCrop: () => void;
  readonly onToggleSnapToGrid: () => void;
  readonly onToggleSnapToShape: () => void;
  readonly onToggleGridlines: () => void;
  readonly onAlignPicture: (alignment: DrawingAlignAction) => void;
  readonly onRotatePictures: (action: DrawingRotateAction) => void;
  readonly onGroupPictures: () => void;
  readonly onRegroupPictures: () => void;
  readonly onUngroupPictures: () => void;
  readonly onUpdateStyle: (patch: PictureStylePatch) => void;
  readonly onUpdatePlacement: (patch: Partial<DrawingPlacement>) => void;
  readonly onResetPicture: (resetSize?: boolean) => void;
  readonly onReorderPicture: (action: DrawingReorderAction) => void;
  readonly onOpenAltText: () => void;
  readonly onChangePictureFile: (file: File) => void;
  readonly onOpenCompressDialog: () => void;
  readonly onOpenFormatPane: (category: FormatPictureCategory, section?: FormatPictureSection) => void;
}

function CorrectionsIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <circle cx="12" cy="12" r="4.2" fill="#f3c14b" />
      <path d="M12 2.5 V5 M12 19 V21.5 M2.5 12 H5 M19 12 H21.5 M5.3 5.3 L7.1 7.1 M16.9 16.9 L18.7 18.7 M18.7 5.3 L16.9 7.1 M7.1 16.9 L5.3 18.7" stroke="#f3c14b" strokeWidth="1.6" strokeLinecap="round" />
    </svg>
  );
}

function ColorIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="18" height="16" rx="1.5" fill="#1b3a5c" stroke="#c8d0dc" strokeWidth="1.3" />
      <circle cx="15.5" cy="8.5" r="1.5" fill="#7dd3fc" />
      <path d="M4.5 18.5 L9.5 12 L13 15.5 L15.5 13 L19.5 18.5 Z" fill="#4ea1ff" />
    </svg>
  );
}

function ArtisticIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="9" height="16" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.2" />
      <rect x="12" y="4" width="9" height="16" fill="#1d4f3c" stroke="#6ee7b7" strokeWidth="1.2" />
      <path d="M4.5 17 L8.5 12 L12 15.5 L15.5 11.5 L19.5 17 Z" fill="#6ee7b7" />
    </svg>
  );
}

function TransparencyIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="9" height="16" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.2" />
      <rect x="12" y="4" width="9" height="16" fill="#3a4250" stroke="#9aa3b2" strokeWidth="1.2" strokeDasharray="2 1.5" />
      <line x1="12" y1="2.5" x2="12" y2="21.5" stroke="#d4d8df" strokeWidth="1.2" />
    </svg>
  );
}

function CompressIcon() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="5" y="5" width="14" height="14" rx="1.5" fill="none" stroke="#c8d0dc" strokeWidth="1.5" />
      <path d="M2 2 L6.5 6.5 M22 2 L17.5 6.5 M2 22 L6.5 17.5 M22 22 L17.5 17.5" stroke="#4ea1ff" strokeWidth="1.7" strokeLinecap="round" />
    </svg>
  );
}

function ChangePictureIcon() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="15" height="13" rx="1.5" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.4" />
      <path d="M5 15 L9 10.5 L12.5 13.5 L16 10 V15 Z" fill="#4ea1ff" />
      <path d="M19 14 A4.5 4.5 0 1 1 14 19 M19 11 V14 H16" fill="none" stroke="#6ee7b7" strokeWidth="1.6" strokeLinecap="round" />
    </svg>
  );
}

function CompactResetPictureIcon() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="4" y="4" width="16" height="16" rx="1.5" fill="none" stroke="#c8d0dc" strokeWidth="1.4" />
      <path d="M8 9 A4.5 4.5 0 1 1 8 15 M8 6 V9 H11" fill="none" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" />
    </svg>
  );
}

function CompactPictureBorderIcon({ color }: { readonly color?: string | undefined }) {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <path d="M4 15 L14.5 4.5 L18.5 8.5 L8 19 H4 Z" fill="#c8d0dc" stroke="#5b6473" strokeWidth="1.2" />
      <rect x="3" y="20" width="18" height="2.8" fill={color ?? '#4ea1ff'} />
    </svg>
  );
}

type AdjustPopupKind = 'corrections' | 'color' | 'artistic' | 'transparency';

function CropIcon() {
  return (
    <svg className="ribbon-glyph" width={28} height={28} viewBox="0 0 24 24" aria-hidden="true">
      <path d="M6 3 V17 H21 M3 7 H17 V21 M7 17 L18 6" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
    </svg>
  );
}

function CropSmallIcon({ kind }: { readonly kind: 'crop' | 'fill' | 'fit' }) {
  if (kind === 'fill') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="4" y="5" width="16" height="14" fill="#1b3a5c" stroke="#c8d0dc" strokeWidth="1.4" />
        <path d="M5.5 17 L9.5 12 L13 15 L15.5 12.5 L18.5 17 Z" fill="#4ea1ff" />
      </svg>
    );
  }
  if (kind === 'fit') {
    return (
      <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="3" y="4" width="18" height="16" fill="none" stroke="#9aa3b2" strokeWidth="1.2" strokeDasharray="2 1.5" />
        <rect x="6" y="7" width="12" height="10" fill="#1b3a5c" stroke="#c8d0dc" strokeWidth="1.3" />
        <path d="M7.5 15.5 L10.5 12 L13 14 L15 12 L16.5 15.5 Z" fill="#4ea1ff" />
      </svg>
    );
  }
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <path d="M7 3 V17 H21 M3 7 H17 V21" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" />
    </svg>
  );
}

export function PictureFormatRibbon({
  picture,
  mediaAsset,
  selectedCount,
  cropMode,
  snapToGrid,
  snapToShape,
  showGridlines,
  canGroup,
  canRegroup,
  canUngroup,
  selectionPaneOpen = false,
  onToggleSelectionPane,
  onToggleCrop,
  onToggleSnapToGrid,
  onToggleSnapToShape,
  onToggleGridlines,
  onAlignPicture,
  onRotatePictures,
  onGroupPictures,
  onRegroupPictures,
  onUngroupPictures,
  onUpdateStyle,
  onUpdatePlacement,
  onResetPicture,
  onReorderPicture,
  onOpenAltText,
  onChangePictureFile,
  onOpenCompressDialog,
  onOpenFormatPane,
}: PictureFormatRibbonProps) {
  const [widthDraft, setWidthDraft] = useState(String(Math.round(picture.placement.width)));
  const [heightDraft, setHeightDraft] = useState(String(Math.round(picture.placement.height)));

  const changeInputRef = useRef<HTMLInputElement>(null);

  const [resetMenuOpen, setResetMenuOpen] = useState(false);
  const resetId = useId();
  const resetTriggerRef = useRef<HTMLButtonElement>(null);
  const resetMenuRef = useRef<HTMLDivElement>(null);

  const [adjustOpen, setAdjustOpen] = useState<AdjustPopupKind | undefined>(undefined);
  const adjustTriggers = useRef<Partial<Record<AdjustPopupKind, HTMLButtonElement | null>>>({});
  const adjustMenuRef = useRef<HTMLDivElement>(null);

  const [borderOpen, setBorderOpen] = useState(false);
  const [borderSub, setBorderSub] = useState<'weight' | 'dashes' | undefined>(undefined);
  const [borderCustomOpen, setBorderCustomOpen] = useState(false);
  const [recentBorderColors, setRecentBorderColors] = useState<string[]>([]);
  const [stylePage, setStylePage] = useState(0);
  const [stylesMoreOpen, setStylesMoreOpen] = useState(false);
  const stylesMoreId = useId();
  const stylesBoxRef = useRef<HTMLDivElement>(null);
  const stylesMoreTriggerRef = useRef<HTMLButtonElement>(null);
  const stylesMoreMenuRef = useRef<HTMLDivElement>(null);
  const borderId = useId();
  const borderTrigger = useRef<HTMLButtonElement>(null);
  const borderMenu = useRef<HTMLDivElement>(null);
  const weightTrigger = useRef<HTMLButtonElement>(null);
  const dashesTrigger = useRef<HTMLButtonElement>(null);
  const borderSubMenu = useRef<HTMLDivElement>(null);

  useLayoutEffect(() => {
    if (!stylesMoreOpen) return;
    const menu = stylesMoreMenuRef.current;
    const box = stylesBoxRef.current;
    const trigger = stylesMoreTriggerRef.current;
    if (!menu || !box) return;
    const position = () => {
      const rect = box.getBoundingClientRect();
      menu.style.maxHeight = `${Math.max(120, window.innerHeight - rect.top - 8)}px`;
      const left = Math.max(4, Math.min(rect.left, window.innerWidth - menu.offsetWidth - 4));
      const top = Math.max(4, Math.min(rect.top, window.innerHeight - menu.offsetHeight - 4));
      menu.style.left = `${left}px`;
      menu.style.top = `${top}px`;
    };
    const dismiss = (event: Event) => {
      const target = event.target as Node;
      if (!menu.contains(target) && !trigger?.contains(target)) {
        setStylesMoreOpen(false);
      }
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setStylesMoreOpen(false);
    };
    position();
    window.addEventListener('pointerdown', dismiss, true);
    window.addEventListener('resize', position);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('pointerdown', dismiss, true);
      window.removeEventListener('resize', position);
      window.removeEventListener('keydown', onKey);
    };
  }, [stylesMoreOpen]);

  useEffect(() => {
    setWidthDraft(String(Math.round(picture.placement.width)));
    setHeightDraft(String(Math.round(picture.placement.height)));
  }, [picture.id, picture.placement.width, picture.placement.height]);

  useLayoutEffect(() => {
    if (!resetMenuOpen) return;
    const button = resetTriggerRef.current;
    const panel = resetMenuRef.current;
    if (!button || !panel) return;
    const position = () => positionRibbonPopup(button, panel);
    const dismiss = (event: Event) => {
      const target = event.target as Node;
      if (!panel.contains(target) && !button.contains(target)) setResetMenuOpen(false);
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setResetMenuOpen(false);
    };
    position();
    window.addEventListener('pointerdown', dismiss, true);
    window.addEventListener('resize', position);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('pointerdown', dismiss, true);
      window.removeEventListener('resize', position);
      window.removeEventListener('keydown', onKey);
    };
  }, [resetMenuOpen]);

  useLayoutEffect(() => {
    if (!adjustOpen) return;
    const button = adjustTriggers.current[adjustOpen];
    const panel = adjustMenuRef.current;
    if (!button || !panel) return;
    const position = () => positionRibbonPopup(button, panel);
    const dismiss = (event: Event) => {
      const target = event.target as Node;
      if (!panel.contains(target) && !button.contains(target)) setAdjustOpen(undefined);
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setAdjustOpen(undefined);
    };
    position();
    window.addEventListener('pointerdown', dismiss, true);
    window.addEventListener('resize', position);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('pointerdown', dismiss, true);
      window.removeEventListener('resize', position);
      window.removeEventListener('keydown', onKey);
    };
  }, [adjustOpen]);

  useLayoutEffect(() => {
    if (!borderOpen) {
      setBorderSub(undefined);
      return;
    }
    const button = borderTrigger.current!;
    const panel = borderMenu.current!;
    const position = () => positionRibbonPopup(button, panel);
    const dismiss = (event: Event) => {
      const target = event.target as Node;
      if (!panel.contains(target) && !button.contains(target) && !borderSubMenu.current?.contains(target)) {
        setBorderOpen(false);
      }
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setBorderOpen(false);
    };
    position();
    window.addEventListener('pointerdown', dismiss, true);
    window.addEventListener('resize', position);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('pointerdown', dismiss, true);
      window.removeEventListener('resize', position);
      window.removeEventListener('keydown', onKey);
    };
  }, [borderOpen]);

  useLayoutEffect(() => {
    if (!borderOpen || !borderSub || !borderSubMenu.current) return;
    const subTrigger = borderSub === 'weight' ? weightTrigger.current : dashesTrigger.current;
    if (!subTrigger) return;
    const sub = borderSubMenu.current;
    const tr = subTrigger.getBoundingClientRect();
    const sr = sub.getBoundingClientRect();
    const left = tr.right + 4 + sr.width <= window.innerWidth - 8
      ? tr.right + 4
      : Math.max(8, tr.left - sr.width - 4);
    const top = Math.max(8, Math.min(tr.top, window.innerHeight - sr.height - 8));
    sub.style.left = `${left}px`;
    sub.style.top = `${top}px`;
  }, [borderOpen, borderSub]);

  const currentOpacity = picture.opacity ?? 1;
  const currentBorder = picture.border;
  const borderColorHex = currentBorder?.colorRgb;
  const borderWidth = currentBorder?.width ?? 1.5;
  const borderDash = currentBorder?.dash ?? 'solid';
  const lockAspect = picture.lockAspectRatio !== false;
  const adj = picture.adjustments ?? {};
  const fx = picture.effects ?? {};

  const thumbSrc = mediaAsset ? `data:${mediaAsset.mimeType};base64,${mediaAsset.dataBase64}` : undefined;

  function updateAdjustments(patch: Partial<Record<keyof PictureAdjustments, number | string | undefined>>) {
    const merged: Record<string, unknown> = { ...adj };
    for (const [k, v] of Object.entries(patch)) {
      if (v === undefined) delete merged[k];
      else merged[k] = v;
    }
    onUpdateStyle({
      adjustments: Object.keys(merged).length > 0 ? (merged as PictureAdjustments) : null,
    });
  }

  function updateEffects(
    patch: Partial<{ [K in keyof PictureEffects]: PictureEffects[K] | undefined }> | null,
  ) {
    if (patch === null) {
      onUpdateStyle({ effects: null });
      return;
    }
    const merged: Record<string, unknown> = { ...fx };
    for (const [k, v] of Object.entries(patch)) {
      if (v === undefined) delete merged[k];
      else merged[k] = v;
    }
    onUpdateStyle({
      effects: Object.keys(merged).length > 0 ? (merged as PictureEffects) : null,
    });
  }

  function applyCropAspectRatio(ratioW: number, ratioH: number) {
    const frameW = Math.max(24, picture.placement.width);
    const frameH = Math.max(24, picture.placement.height);
    const boxRatio = frameW / frameH;
    const targetRatio = ratioW / ratioH;
    const round3 = (n: number) => Math.round(n * 1000) / 1000;
    if (Math.abs(boxRatio - targetRatio) < 0.005) {
      onUpdateStyle({ crop: null });
    } else if (boxRatio > targetRatio) {
      const visibleW = targetRatio / boxRatio;
      const trim = round3(Math.max(0, Math.min(0.45, (1 - visibleW) / 2)));
      onUpdateStyle({ crop: { top: 0, right: trim, bottom: 0, left: trim } });
    } else {
      const visibleH = boxRatio / targetRatio;
      const trim = round3(Math.max(0, Math.min(0.45, (1 - visibleH) / 2)));
      onUpdateStyle({ crop: { top: trim, right: 0, bottom: trim, left: 0 } });
    }
    if (!cropMode) onToggleCrop();
  }

  function applyCropFill() {
    const natW = mediaAsset?.width ?? picture.placement.width;
    const natH = mediaAsset?.height ?? picture.placement.height;
    const natRatio = natW / Math.max(1, natH);
    const frameRatio = picture.placement.width / Math.max(1, picture.placement.height);
    const round3 = (n: number) => Math.round(n * 1000) / 1000;
    if (Math.abs(natRatio - frameRatio) < 0.005) {
      onUpdateStyle({ crop: null });
    } else if (natRatio > frameRatio) {
      const visibleW = frameRatio / natRatio;
      const trim = round3(Math.max(0, Math.min(0.45, (1 - visibleW) / 2)));
      onUpdateStyle({ crop: { top: 0, right: trim, bottom: 0, left: trim } });
    } else {
      const visibleH = natRatio / frameRatio;
      const trim = round3(Math.max(0, Math.min(0.45, (1 - visibleH) / 2)));
      onUpdateStyle({ crop: { top: trim, right: 0, bottom: trim, left: 0 } });
    }
    if (!cropMode) onToggleCrop();
  }

  function applyCropFit() {
    onUpdateStyle({ crop: null });
    if (mediaAsset && mediaAsset.width > 0 && mediaAsset.height > 0) {
      const nextHeight = Math.max(
        24,
        Math.min(4096, Math.round((picture.placement.width * mediaAsset.height) / mediaAsset.width)),
      );
      if (nextHeight !== Math.round(picture.placement.height)) {
        onUpdatePlacement({ height: nextHeight });
      }
    }
    if (!cropMode) onToggleCrop();
  }

  function applyBorderPatch(patch: Partial<DrawingBorderStyle>) {
    const next: DrawingBorderStyle = {
      colorRgb: patch.colorRgb ?? borderColorHex ?? '4EA1FF',
      width: patch.width ?? borderWidth,
      dash: patch.dash ?? borderDash,
    };
    onUpdateStyle({ border: next });
  }

  function handleChangeFile(event: ChangeEvent<HTMLInputElement>) {
    const file = event.currentTarget.files?.[0];
    event.currentTarget.value = '';
    if (file) onChangePictureFile(file);
  }

  function commitDimension(axis: 'width' | 'height') {
    const raw = axis === 'width' ? Number(widthDraft) : Number(heightDraft);
    if (!Number.isFinite(raw)) {
      setWidthDraft(String(Math.round(picture.placement.width)));
      setHeightDraft(String(Math.round(picture.placement.height)));
      return;
    }
    const clamped = Math.max(24, Math.min(4096, Math.round(raw)));
    const ratio = picture.placement.width / Math.max(1, picture.placement.height);
    if (axis === 'width') {
      if (clamped === Math.round(picture.placement.width)) return;
      if (lockAspect) {
        const nextHeight = Math.max(24, Math.min(4096, Math.round(clamped / ratio)));
        onUpdatePlacement({ width: clamped, height: nextHeight });
      } else {
        onUpdatePlacement({ width: clamped });
      }
    } else {
      if (clamped === Math.round(picture.placement.height)) return;
      if (lockAspect) {
        const nextWidth = Math.max(24, Math.min(4096, Math.round(clamped * ratio)));
        onUpdatePlacement({ width: nextWidth, height: clamped });
      } else {
        onUpdatePlacement({ height: clamped });
      }
    }
  }

  function renderThumbnail(opts: {
    readonly filter?: string;
    readonly opacity?: number;
    readonly bg?: string;
    readonly softBlur?: number;
  }) {
    if (!thumbSrc) {
      return (
        <div
          className="picture-thumb-placeholder"
          style={{
            filter: opts.filter,
            opacity: opts.opacity ?? 1,
            background: opts.bg ?? '#18202c',
          }}
        />
      );
    }
    return (
      <div className="picture-thumb-box" style={{ background: opts.bg ?? '#0e1116' }}>
        <img
          src={thumbSrc}
          alt=""
          draggable={false}
          style={{
            filter: opts.filter,
            opacity: opts.opacity ?? 1,
            ...(opts.softBlur ? { maskImage: `radial-gradient(closest-side, #000 ${Math.max(40, 100 - opts.softBlur * 2)}%, transparent 100%)` } : {}),
          }}
        />
      </div>
    );
  }

  function renderAdjustButton(kind: AdjustPopupKind, label: string, caption: ReactNode, icon: ReactNode) {
    const open = adjustOpen === kind;
    return (
      <button
        ref={node => { adjustTriggers.current[kind] = node; }}
        type="button"
        className={'ribbon-command ribbon-large' + (open ? ' active' : '')}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label={label}
        onClick={() => setAdjustOpen(cur => (cur === kind ? undefined : kind))}
      >
        {icon}
        <span className="ribbon-caption">{caption}</span>
        <span className="ribbon-chevron" aria-hidden="true" />
      </button>
    );
  }

  return (
    <>
      <fieldset>
        <legend>Adjust</legend>
        {renderAdjustButton('corrections', 'Corrections', 'Corrections', <CorrectionsIcon />)}
        {renderAdjustButton('color', 'Color', 'Color', <ColorIcon />)}
        {renderAdjustButton('artistic', 'Artistic Effects', <>Artistic<br />Effects</>, <ArtisticIcon />)}
        {renderAdjustButton('transparency', 'Transparency', 'Transparency', <TransparencyIcon />)}

        <div className="ribbon-stack picture-adjust-stack">
          <button
            type="button"
            className="ribbon-command picture-compact-cmd"
            onClick={onOpenCompressDialog}
          >
            <CompressIcon />
            <span>Compress Pictures</span>
          </button>

          <input
            ref={changeInputRef}
            type="file"
            hidden
            style={{ display: 'none' }}
            accept="image/png,image/jpeg,image/webp,image/svg+xml,.png,.jpg,.jpeg,.webp,.svg"
            aria-label="Choose replacement picture"
            data-testid="change-picture-file-input"
            tabIndex={-1}
            onChange={handleChangeFile}
          />
          <button
            type="button"
            className="ribbon-command picture-compact-cmd"
            onClick={() => changeInputRef.current?.click()}
          >
            <ChangePictureIcon />
            <span>Change Picture</span>
          </button>

          <div className="ribbon-split picture-reset-split">
            <button
              type="button"
              className="ribbon-command picture-reset-main"
              onClick={() => {
                setResetMenuOpen(false);
                onResetPicture(false);
              }}
            >
              <CompactResetPictureIcon />
              <span>Reset Picture</span>
            </button>
            <button
              ref={resetTriggerRef}
              type="button"
              className={'ribbon-command picture-reset-chevron' + (resetMenuOpen ? ' active' : '')}
              aria-label="Reset Picture options"
              aria-haspopup="menu"
              aria-expanded={resetMenuOpen}
              aria-controls={resetMenuOpen ? resetId : undefined}
              onClick={() => setResetMenuOpen(open => !open)}
            >
              <span className="ribbon-chevron" aria-hidden="true" />
            </button>
          </div>
          {resetMenuOpen && createPortal(
            <div
              ref={resetMenuRef}
              id={resetId}
              role="menu"
              aria-label="Reset Picture options"
              className="ribbon-flyout"
              onPointerDown={event => event.stopPropagation()}
            >
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setResetMenuOpen(false);
                  onResetPicture(false);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><CompactResetPictureIcon /></span>
                <span className="ribbon-flyout-label">Reset Picture</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  setResetMenuOpen(false);
                  onResetPicture(true);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><CompactResetPictureIcon /></span>
                <span className="ribbon-flyout-label">Reset Picture &amp; Size</span>
              </button>
            </div>,
            document.body,
          )}
        </div>

        {adjustOpen && createPortal(
          <div
            ref={adjustMenuRef}
            role="menu"
            aria-label={
              adjustOpen === 'corrections'
                ? 'Picture Corrections'
                : adjustOpen === 'color'
                  ? 'Picture Color'
                  : adjustOpen === 'artistic'
                    ? 'Artistic Effects'
                    : 'Picture Transparency'
            }
            className="ribbon-flyout picture-gallery-flyout"
            onPointerDown={event => event.stopPropagation()}
          >
            {adjustOpen === 'corrections' && (
              <>
                <div className="picture-gallery-heading">Sharpen/Soften</div>
                <div className="picture-thumb-grid cols-5">
                  {sharpenSoftenPresets.map(preset => (
                    <button
                      key={preset.value}
                      type="button"
                      role="menuitemradio"
                      aria-checked={(adj.sharpness ?? 0) === preset.value}
                      aria-label={preset.label}
                      title={preset.label}
                      className={'picture-thumb-item' + ((adj.sharpness ?? 0) === preset.value ? ' selected' : '')}
                      onClick={() => {
                        updateAdjustments({ sharpness: preset.value });
                        setAdjustOpen(undefined);
                      }}
                    >
                      {renderThumbnail({ filter: buildFilterString({ ...adj, sharpness: preset.value }) })}
                    </button>
                  ))}
                </div>
                <div className="picture-gallery-heading">Brightness/Contrast</div>
                <div className="picture-thumb-grid cols-5">
                  {brightnessContrastSteps.flatMap(contrast =>
                    brightnessContrastSteps.map(brightness => {
                      const active = (adj.brightness ?? 0) === brightness && (adj.contrast ?? 0) === contrast;
                      const label = `Brightness: ${brightness >= 0 ? '+' : ''}${brightness}% Contrast: ${contrast >= 0 ? '+' : ''}${contrast}%`;
                      return (
                        <button
                          key={`${brightness}:${contrast}`}
                          type="button"
                          role="menuitemradio"
                          aria-checked={active}
                          aria-label={label}
                          title={label}
                          className={'picture-thumb-item' + (active ? ' selected' : '')}
                          onClick={() => {
                            updateAdjustments({ brightness, contrast });
                            setAdjustOpen(undefined);
                          }}
                        >
                          {renderThumbnail({ filter: buildFilterString({ ...adj, brightness, contrast }) })}
                        </button>
                      );
                    }),
                  )}
                </div>
                <div className="ribbon-flyout-divider">
                  <button
                    type="button"
                    role="menuitem"
                    className="ribbon-palette-action"
                    onClick={() => {
                      setAdjustOpen(undefined);
                      onOpenFormatPane('picture', 'corrections');
                    }}
                  >
                    Picture Corrections Options…
                  </button>
                </div>
              </>
            )}

            {adjustOpen === 'color' && (
              <>
                <div className="picture-gallery-heading">Color Saturation</div>
                <div className="picture-thumb-grid cols-7">
                  {saturationPresets.map(preset => (
                    <button
                      key={preset.value}
                      type="button"
                      role="menuitemradio"
                      aria-checked={(adj.saturation ?? 100) === preset.value}
                      aria-label={preset.label}
                      title={preset.label}
                      className={'picture-thumb-item' + ((adj.saturation ?? 100) === preset.value ? ' selected' : '')}
                      onClick={() => {
                        updateAdjustments({ saturation: preset.value });
                        setAdjustOpen(undefined);
                      }}
                    >
                      {renderThumbnail({ filter: buildFilterString({ ...adj, saturation: preset.value }) })}
                    </button>
                  ))}
                </div>
                <div className="picture-gallery-heading">Color Tone</div>
                <div className="picture-thumb-grid cols-7">
                  {temperaturePresets.map(preset => (
                    <button
                      key={preset.value}
                      type="button"
                      role="menuitemradio"
                      aria-checked={(adj.temperature ?? 6500) === preset.value}
                      aria-label={preset.label}
                      title={preset.label}
                      className={'picture-thumb-item' + ((adj.temperature ?? 6500) === preset.value ? ' selected' : '')}
                      onClick={() => {
                        updateAdjustments({ temperature: preset.value });
                        setAdjustOpen(undefined);
                      }}
                    >
                      {renderThumbnail({ filter: buildFilterString({ ...adj, temperature: preset.value }) })}
                    </button>
                  ))}
                </div>
                <div className="picture-gallery-heading">Recolor</div>
                <div className="picture-thumb-grid cols-7">
                  {recolorPresets.map(preset => (
                    <button
                      key={preset.id}
                      type="button"
                      role="menuitemradio"
                      aria-checked={(adj.recolor ?? 'none') === preset.id}
                      aria-label={preset.label}
                      title={preset.label}
                      className={'picture-thumb-item' + ((adj.recolor ?? 'none') === preset.id ? ' selected' : '')}
                      onClick={() => {
                        updateAdjustments({ recolor: preset.id === 'none' ? undefined : preset.id });
                        setAdjustOpen(undefined);
                      }}
                    >
                      {renderThumbnail({
                        filter: buildFilterString({ ...adj, recolor: preset.id }),
                        ...(preset.tintBg && { bg: preset.tintBg }),
                      })}
                    </button>
                  ))}
                </div>
                <div className="ribbon-flyout-divider">
                  <button
                    type="button"
                    role="menuitem"
                    className="ribbon-palette-action"
                    onClick={() => {
                      setAdjustOpen(undefined);
                      onOpenFormatPane('picture', 'color');
                    }}
                  >
                    Picture Color Options…
                  </button>
                </div>
              </>
            )}

            {adjustOpen === 'artistic' && (
              <>
                <div className="picture-thumb-grid cols-5">
                  {artisticEffectPresets.map(preset => (
                    <button
                      key={preset.id}
                      type="button"
                      role="menuitemradio"
                      aria-checked={(adj.artisticEffect ?? 'none') === preset.id}
                      aria-label={preset.label}
                      title={preset.label}
                      className={'picture-thumb-item' + ((adj.artisticEffect ?? 'none') === preset.id ? ' selected' : '')}
                      onClick={() => {
                        updateAdjustments({ artisticEffect: preset.id === 'none' ? undefined : preset.id });
                        setAdjustOpen(undefined);
                      }}
                    >
                      {renderThumbnail({ filter: buildFilterString({ ...adj, artisticEffect: preset.id }) })}
                    </button>
                  ))}
                </div>
                <div className="ribbon-flyout-divider">
                  <button
                    type="button"
                    role="menuitem"
                    className="ribbon-palette-action"
                    onClick={() => {
                      setAdjustOpen(undefined);
                      onOpenFormatPane('picture', 'artistic');
                    }}
                  >
                    Artistic Effects Options…
                  </button>
                </div>
              </>
            )}

            {adjustOpen === 'transparency' && (
              <>
                <div className="picture-thumb-grid cols-7">
                  {transparencyPresets.map(preset => {
                    const targetOpacity = Math.round((1 - preset.pct / 100) * 100) / 100;
                    const active = Math.abs(currentOpacity - targetOpacity) < 0.03;
                    return (
                      <button
                        key={preset.pct}
                        type="button"
                        role="menuitemradio"
                        aria-checked={active}
                        aria-label={`Transparency ${preset.label}`}
                        title={`Transparency ${preset.label}`}
                        className={'picture-thumb-item' + (active ? ' selected' : '')}
                        onClick={() => {
                          onUpdateStyle({ opacity: targetOpacity });
                          setAdjustOpen(undefined);
                        }}
                      >
                        {renderThumbnail({ opacity: targetOpacity, bg: '#d4d8df' })}
                      </button>
                    );
                  })}
                </div>
                <div className="ribbon-flyout-divider">
                  <button
                    type="button"
                    role="menuitem"
                    className="ribbon-palette-action"
                    onClick={() => {
                      setAdjustOpen(undefined);
                      onOpenFormatPane('picture', 'transparency');
                    }}
                  >
                    Picture Transparency Options…
                  </button>
                </div>
              </>
            )}
          </div>,
          document.body,
        )}
      </fieldset>

      <fieldset>
        <legend>Picture Styles</legend>
        {(() => {
          const pageSize = 7;
          const stylePageCount = Math.max(1, Math.ceil(pictureStylePresets.length / pageSize));
          const clampedStylePage = Math.min(stylePage, stylePageCount - 1);
          const visibleStyles = pictureStylePresets.slice(
            clampedStylePage * pageSize,
            (clampedStylePage + 1) * pageSize,
          );
          const renderStyleCard = (stylePreset: (typeof pictureStylePresets)[number], expanded: boolean) => {
            const active = fx.preset === stylePreset.id;
            const previewFx = buildPictureVisualStyles({ effects: stylePreset.effects });
            return (
              <button
                key={stylePreset.id}
                type="button"
                role="option"
                aria-selected={active}
                aria-label={stylePreset.label}
                title={stylePreset.label}
                className={'picture-style-card' + (active ? ' selected' : '')}
                onClick={() => {
                  onUpdateStyle({
                    border: stylePreset.border ?? null,
                    effects: stylePreset.effects,
                  });
                  if (expanded) setStylesMoreOpen(false);
                }}
              >
                <span
                  className="picture-style-sample"
                  style={{
                    ...previewFx.frameStyle,
                    ...(stylePreset.border ? {
                      border: `${Math.min(3, stylePreset.border.width)}px solid #${stylePreset.border.colorRgb}`,
                    } : {}),
                  }}
                >
                  <svg width={expanded ? 34 : 25} height={expanded ? 24 : 22} viewBox="0 0 28 20" aria-hidden="true">
                    <rect width="28" height="20" fill="#d7e8f7" />
                    <path d="M0 15 Q7 9 14 14 T28 12 V20 H0 Z" fill="#1e8e5a" />
                    <circle cx="8" cy="6" r="2.2" fill="#f3c14b" />
                  </svg>
                </span>
              </button>
            );
          };
          return (
            <>
              <div ref={stylesBoxRef} className="shape-format-styles-box">
                <div className="picture-styles-gallery" role="listbox" aria-label="Picture Styles">
                  {visibleStyles.map(stylePreset => renderStyleCard(stylePreset, false))}
                </div>
                <div className="shape-format-gallery-pager" aria-label="Picture Styles navigation">
                  <button
                    type="button"
                    className="shape-format-pager-btn"
                    aria-label="Previous picture styles"
                    disabled={clampedStylePage === 0}
                    onClick={() => setStylePage(p => Math.max(0, p - 1))}
                  >
                    <PagerChevronIcon kind="up" />
                  </button>
                  <button
                    type="button"
                    className="shape-format-pager-btn"
                    aria-label="Next picture styles"
                    disabled={clampedStylePage >= stylePageCount - 1}
                    onClick={() => setStylePage(p => Math.min(stylePageCount - 1, p + 1))}
                  >
                    <PagerChevronIcon kind="down" />
                  </button>
                  <button
                    ref={stylesMoreTriggerRef}
                    type="button"
                    className="shape-format-pager-btn"
                    aria-label="More picture styles"
                    aria-haspopup="menu"
                    aria-expanded={stylesMoreOpen}
                    aria-controls={stylesMoreOpen ? stylesMoreId : undefined}
                    onClick={() => setStylesMoreOpen(open => !open)}
                  >
                    <PagerChevronIcon kind="more" />
                  </button>
                </div>
              </div>
              {stylesMoreOpen && createPortal(
                <div
                  ref={stylesMoreMenuRef}
                  id={stylesMoreId}
                  role="menu"
                  aria-label="All Picture Styles"
                  className="ribbon-flyout ribbon-palette shape-styles-more-popover picture-styles-more-popover"
                  onPointerDown={event => event.stopPropagation()}
                >
                  <div className="picture-thumb-grid cols-12" role="listbox" aria-label="All Picture Styles grid">
                    {pictureStylePresets.map(stylePreset => renderStyleCard(stylePreset, true))}
                  </div>
                </div>,
                document.body,
              )}
            </>
          );
        })()}

        <div className="ribbon-stack picture-styles-stack">
          <div className="ribbon-menu-anchor">
            <button
              ref={borderTrigger}
              type="button"
              className="ribbon-command picture-compact-cmd"
              aria-haspopup="menu"
              aria-expanded={borderOpen}
              aria-controls={borderOpen ? borderId : undefined}
              onClick={() => {
                setBorderOpen(open => !open);
              }}
            >
              <CompactPictureBorderIcon color={borderColorHex ? '#' + borderColorHex : undefined} />
              <span>Picture Border</span>
              <span className="ribbon-chevron" aria-hidden="true" />
            </button>
            {borderOpen && createPortal(
              <>
                <div
                  ref={borderMenu}
                  id={borderId}
                  role="menu"
                  aria-label="Picture Border"
                  className="ribbon-flyout ribbon-palette chart-shape-palette"
                  onPointerDown={event => event.stopPropagation()}
                >
                  <fieldset className="ribbon-theme-colors">
                    <legend>Theme Colors</legend>
                    <ColorPalette
                      colors={ribbonColors}
                      value={borderColorHex}
                      onChange={hex => {
                        applyBorderPatch({ colorRgb: hex });
                        setBorderOpen(false);
                      }}
                    />
                  </fieldset>
                  <fieldset>
                    <legend>Standard Colors</legend>
                    <ColorPalette
                      colors={standards}
                      value={borderColorHex}
                      onChange={hex => {
                        applyBorderPatch({ colorRgb: hex });
                        setBorderOpen(false);
                      }}
                    />
                  </fieldset>
                  <button
                    type="button"
                    className="ribbon-palette-action"
                    onClick={() => {
                      onUpdateStyle({ border: null });
                      setBorderOpen(false);
                    }}
                  >
                    No Outline
                  </button>
                  <button
                    type="button"
                    className="ribbon-palette-action"
                    onClick={() => {
                      setBorderOpen(false);
                      setBorderCustomOpen(true);
                    }}
                  >
                    More Outline Colors…
                  </button>
                  <div className="ribbon-flyout-divider">
                    <button
                      ref={weightTrigger}
                      type="button"
                      className="ribbon-palette-action chart-outline-subtrigger"
                      aria-haspopup="menu"
                      aria-expanded={borderSub === 'weight'}
                      onMouseEnter={() => setBorderSub('weight')}
                      onClick={() => setBorderSub('weight')}
                    >
                      <span>Weight</span>
                      <span className="ribbon-submenu-chevron" aria-hidden="true" />
                    </button>
                    <button
                      ref={dashesTrigger}
                      type="button"
                      className="ribbon-palette-action chart-outline-subtrigger"
                      aria-haspopup="menu"
                      aria-expanded={borderSub === 'dashes'}
                      onMouseEnter={() => setBorderSub('dashes')}
                      onClick={() => setBorderSub('dashes')}
                    >
                      <span>Dashes</span>
                      <span className="ribbon-submenu-chevron" aria-hidden="true" />
                    </button>
                  </div>
                </div>
                {borderSub && (
                  <div
                    ref={borderSubMenu}
                    role="menu"
                    aria-label={borderSub === 'weight' ? 'Border Weight' : 'Border Dashes'}
                    className="ribbon-flyout chart-outline-submenu"
                    onPointerDown={event => event.stopPropagation()}
                  >
                    {borderSub === 'weight'
                      ? outlineWeights.map(w => (
                        <button
                          key={w.pt}
                          type="button"
                          role="menuitemradio"
                          aria-checked={Math.abs(borderWidth - w.pt) < 0.05}
                          onClick={() => {
                            applyBorderPatch({ width: w.pt });
                            setBorderOpen(false);
                          }}
                        >
                          <span className="chart-weight-label">{w.label}</span>
                          <svg width="90" height="12" viewBox="0 0 90 12" aria-hidden="true">
                            <line x1="2" y1="6" x2="88" y2="6" stroke="currentColor" strokeWidth={Math.min(6, w.pt)} />
                          </svg>
                        </button>
                      ))
                      : outlineDashes.map(d => (
                        <button
                          key={d.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={borderDash === d.id}
                          aria-label={d.label}
                          onClick={() => {
                            applyBorderPatch({ dash: d.id });
                            setBorderOpen(false);
                          }}
                        >
                          <svg width="110" height="12" viewBox="0 0 110 12" aria-hidden="true">
                            <line
                              x1="2"
                              y1="6"
                              x2="108"
                              y2="6"
                              stroke="currentColor"
                              strokeWidth="2"
                              strokeDasharray={dashArrayFor(d.id, 2)}
                            />
                          </svg>
                        </button>
                      ))}
                  </div>
                )}
              </>,
              document.body,
            )}
            {borderCustomOpen && (
              <ColorPickerDialog
                label="More Outline Colors"
                value={borderColorHex}
                automatic
                ribbon
                customOnly
                recentColors={recentBorderColors}
                onClose={() => setBorderCustomOpen(false)}
                onChange={(hex, custom) => {
                  if (hex && custom) setRecentBorderColors(c => [hex, ...c.filter(x => x !== hex)].slice(0, 8));
                  if (hex) applyBorderPatch({ colorRgb: hex });
                  else onUpdateStyle({ border: null });
                  setBorderCustomOpen(false);
                }}
              />
            )}
          </div>

          <DrawingEffectsFlyout
            label="Picture Effects"
            fx={fx}
            onUpdateEffects={updateEffects}
            onOpenTrigger={() => setBorderOpen(false)}
          />
        </div>
      </fieldset>

      <fieldset className="ribbon-group-accessibility">
        <legend>Accessibility</legend>
        <button type="button" className="ribbon-command ribbon-large" onClick={onOpenAltText}>
          <AltTextIcon />
          Alt Text
        </button>
      </fieldset>

      <DrawingArrangeGroup
        selectedCount={selectedCount}
        snapToGrid={snapToGrid}
        snapToShape={snapToShape}
        showGridlines={showGridlines}
        canGroup={canGroup}
        canRegroup={canRegroup}
        canUngroup={canUngroup}
        selectionPaneOpen={selectionPaneOpen}
        onToggleSelectionPane={() => onToggleSelectionPane?.()}
        onReorder={onReorderPicture}
        onAlign={onAlignPicture}
        onToggleSnapToGrid={onToggleSnapToGrid}
        onToggleSnapToShape={onToggleSnapToShape}
        onToggleGridlines={onToggleGridlines}
        onGroup={onGroupPictures}
        onRegroup={onRegroupPictures}
        onUngroup={onUngroupPictures}
        onRotate={onRotatePictures}
        onMoreRotation={() => onOpenFormatPane('sizeProps', 'size')}
      />

      <fieldset>
        <legend>Size</legend>
        <div className="ribbon-stack outline-split-stack">
          <button
            type="button"
            className={'ribbon-command outline-split-primary' + (cropMode ? ' active' : '')}
            aria-label="Crop"
            aria-pressed={cropMode}
            title="Crop"
            onClick={onToggleCrop}
          >
            <CropIcon />
          </button>
          <RibbonFlyout
            label="Crop options"
            caption={<span>Crop</span>}
            preserveFocus
            items={[
              { label: 'Crop', iconNode: <CropSmallIcon kind="crop" />, select: onToggleCrop },
              {
                label: 'Aspect Ratio',
                children: [
                  { group: 'Square', label: '1:1', select: () => applyCropAspectRatio(1, 1) },
                  { group: 'Portrait', label: '2:3', select: () => applyCropAspectRatio(2, 3) },
                  { group: 'Portrait', label: '3:4', select: () => applyCropAspectRatio(3, 4) },
                  { group: 'Portrait', label: '3:5', select: () => applyCropAspectRatio(3, 5) },
                  { group: 'Portrait', label: '4:5', select: () => applyCropAspectRatio(4, 5) },
                  { group: 'Landscape', label: '3:2', select: () => applyCropAspectRatio(3, 2) },
                  { group: 'Landscape', label: '4:3', select: () => applyCropAspectRatio(4, 3) },
                  { group: 'Landscape', label: '5:3', select: () => applyCropAspectRatio(5, 3) },
                  { group: 'Landscape', label: '5:4', select: () => applyCropAspectRatio(5, 4) },
                  { group: 'Landscape', label: '16:9', select: () => applyCropAspectRatio(16, 9) },
                  { group: 'Landscape', label: '16:10', select: () => applyCropAspectRatio(16, 10) },
                ],
              },
              { label: 'Fill', divider: true, iconNode: <CropSmallIcon kind="fill" />, select: applyCropFill },
              { label: 'Fit', iconNode: <CropSmallIcon kind="fit" />, select: applyCropFit },
            ]}
          />
        </div>
        <div className="ribbon-stack chart-format-size">
          <label>
            <span>Height:</span>
            <input
              type="number"
              min={24}
              max={4096}
              aria-label="Picture Height"
              value={heightDraft}
              onChange={event => setHeightDraft(event.currentTarget.value)}
              onBlur={() => commitDimension('height')}
              onKeyDown={event => { if (event.key === 'Enter') commitDimension('height'); }}
            />
            <span className="chart-size-unit">px</span>
          </label>
          <label>
            <span>Width:</span>
            <input
              type="number"
              min={24}
              max={4096}
              aria-label="Picture Width"
              value={widthDraft}
              onChange={event => setWidthDraft(event.currentTarget.value)}
              onBlur={() => commitDimension('width')}
              onKeyDown={event => { if (event.key === 'Enter') commitDimension('width'); }}
            />
            <span className="chart-size-unit">px</span>
          </label>
        </div>
      </fieldset>
    </>
  );
}
