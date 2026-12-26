import { useEffect, useId, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';
import type {
  ConnectorObject,
  DrawingBorderStyle,
  DrawingFillStyle,
  DrawingLineDash,
  DrawingLineSketch,
  DrawingObject,
  DrawingPlacement,
  PictureEffects,
  ShapeObject,
} from '../../core/drawing';
import type { InkStroke } from '../../core/ink';
import type { DocumentId } from '../../core/workbook';
import {
  allShapeGalleryItems,
  defaultRecentShapeIds,
  findShapeGalleryItem,
  shapeGalleryCategories,
  type ShapeGalleryItem,
  type ShapePreset,
} from '../../core/shape-geometry';
import type { ConnectorPatch, DrawingReorderAction, DrawingTextStylePatch, ShapeStylePatch } from '../../application/drawing-commands';
import { ColorPalette, ColorPickerDialog, ribbonColors, standards } from '../formatting/ColorControl';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import { dashArrayFor } from '../charts/chart-chrome';
import {
  AltTextIcon,
  ArrowOptionPreviewSvg,
  connectorArrowOptions,
  DrawingArrangeGroup,
  DrawingEffectsFlyout,
  outlineDashes,
  outlineSketches,
  outlineWeights,
  PagerChevronIcon,
  type DrawingAlignAction,
  type DrawingRotateAction,
} from './DrawingRibbonShared';
import {
  gradientSwatchBackground,
  shapeGradientPresets,
  shapeTexturePresets,
  textureSwatchBackground,
} from './shape-fills';
import { ShapeGalleryGlyph, ShapesGallery } from './ShapesGallery';
import { TextEffectsFlyout } from './TextEffectsFlyout';

export interface ShapeFormatRibbonProps {
  readonly primaryId?: DocumentId;
  readonly primarySize?: { readonly width: number; readonly height: number };
  readonly primaryDrawing?: DrawingObject | undefined;
  readonly activeShape?: ShapeObject | undefined;
  readonly activeConnector?: ConnectorObject | undefined;
  readonly activeInk?: InkStroke | undefined;
  readonly hasShapeSelected: boolean;
  readonly hasConnectorSelected: boolean;
  readonly selectedCount: number;
  readonly snapToGrid: boolean;
  readonly snapToShape: boolean;
  readonly showGridlines: boolean;
  readonly canGroup: boolean;
  readonly canRegroup: boolean;
  readonly canUngroup: boolean;
  readonly canRotate?: boolean;
  readonly selectionPaneOpen: boolean;
  readonly editPointsActive: boolean;
  readonly recentShapeIds?: readonly string[];
  readonly activeShapeToolId?: string | undefined;
  readonly onSelectShapeTool: (item: ShapeGalleryItem) => void;
  readonly onChangeShapePreset: (preset: ShapePreset) => void;
  readonly onToggleEditPoints: () => void;
  readonly onSetShapePictureFill: (file: File) => void;
  readonly onUpdateShapeStyle: (patch: ShapeStylePatch) => void;
  readonly onUpdateConnector: (patch: ConnectorPatch) => void;
  readonly onUpdateInkOutline?: (patch: { readonly colorRgb?: string; readonly width?: number; readonly dash?: DrawingLineDash }) => void;
  readonly onUpdatePlacement: (patch: Partial<DrawingPlacement>) => void;
  readonly onReorderDrawing: (action: DrawingReorderAction) => void;
  readonly onToggleSelectionPane: () => void;
  readonly onToggleSnapToGrid: () => void;
  readonly onToggleSnapToShape: () => void;
  readonly onToggleGridlines: () => void;
  readonly onAlignDrawings: (alignment: DrawingAlignAction) => void;
  readonly onRotateDrawings: (action: DrawingRotateAction) => void;
  readonly onGroupDrawings: () => void;
  readonly onRegroupDrawings: () => void;
  readonly onUngroupDrawings: () => void;
  readonly onOpenAltText: () => void;
  readonly onSetDefaultShapeStyle?: (style: {
    readonly fill: DrawingFillStyle;
    readonly outline: DrawingBorderStyle;
    readonly textColorRgb: string;
    readonly opacity?: number;
    readonly effects?: PictureEffects;
  }) => void;
}

interface ShapeStylePreset {
  readonly id: string;
  readonly label: string;
  readonly fill: DrawingFillStyle;
  readonly outline: DrawingBorderStyle;
  readonly textColorRgb: string;
  readonly effects?: PictureEffects | null;
  readonly opacity?: number;
  readonly checkerboard?: boolean;
}

const themeShapeColors = [
  { name: 'Black, Dark 1', fill: '000000', darkOutline: '000000', lightFill: 'D9D9D9', medFill: '3B3B3B', lightText: '111827', tintFill: '808080' },
  { name: 'Blue, Accent 1', fill: '4472C4', darkOutline: '2F528F', lightFill: 'D9E1F2', medFill: '8EA9DB', lightText: '2F5496', tintFill: '6B91D6' },
  { name: 'Orange, Accent 2', fill: 'ED7D31', darkOutline: 'AE5A21', lightFill: 'FCE4D6', medFill: 'F4B084', lightText: 'C65911', tintFill: 'F29B5F' },
  { name: 'Gray, Accent 3', fill: 'A5A5A5', darkOutline: '787878', lightFill: 'EDEDED', medFill: 'C9C9C9', lightText: '525252', tintFill: 'BDBDBD' },
  { name: 'Gold, Accent 4', fill: 'FFC000', darkOutline: 'BC8C00', lightFill: 'FFF2CC', medFill: 'FFD966', lightText: '806000', tintFill: 'FFCE3B' },
  { name: 'Light Blue, Accent 5', fill: '5B9BD5', darkOutline: '41719C', lightFill: 'DDEBF7', medFill: '9BC2E6', lightText: '2F75B5', tintFill: '7EB2E0' },
  { name: 'Green, Accent 6', fill: '70AD47', darkOutline: '507E32', lightFill: 'E2EFDA', medFill: 'A9D08E', lightText: '548235', tintFill: '8EC06D' },
] as const;

const themeRowColoredOutline: readonly ShapeStylePreset[] = themeShapeColors.map(c => ({
  id: `outline-${c.fill}`,
  label: `Colored Outline - ${c.name}`,
  fill: { kind: 'solid', colorRgb: 'FFFFFF' },
  outline: { colorRgb: c.fill, width: 1.75, dash: 'solid' },
  textColorRgb: c.fill,
  effects: null,
}));

const themeRowColoredFill: readonly ShapeStylePreset[] = themeShapeColors.map(c => ({
  id: `fill-${c.fill}`,
  label: `Colored Fill - ${c.name}`,
  fill: { kind: 'solid', colorRgb: c.fill },
  outline: { colorRgb: c.darkOutline, width: 1.5, dash: 'solid' },
  textColorRgb: 'FFFFFF',
  effects: null,
}));

const themeRowFlatFill: readonly ShapeStylePreset[] = themeShapeColors.map(c => ({
  id: `flat-${c.fill}`,
  label: `Subtle Fill - ${c.name}`,
  fill: { kind: 'solid', colorRgb: c.fill },
  outline: { colorRgb: c.fill, width: 1, dash: 'solid' },
  textColorRgb: 'FFFFFF',
  effects: null,
}));

const themeRowLightFill: readonly ShapeStylePreset[] = themeShapeColors.map(c => ({
  id: `light-${c.fill}`,
  label: `Subtle Effect - ${c.name}`,
  fill: { kind: 'solid', colorRgb: c.medFill },
  outline: { colorRgb: c.fill, width: 1.25, dash: 'solid' },
  textColorRgb: '111827',
  effects: null,
}));

const themeRowModerateEffect: readonly ShapeStylePreset[] = themeShapeColors.map(c => ({
  id: `mod-${c.fill}`,
  label: `Moderate Effect - ${c.name}`,
  fill: { kind: 'solid', colorRgb: c.fill },
  outline: { colorRgb: c.darkOutline, width: 1.5, dash: 'solid' },
  textColorRgb: 'FFFFFF',
  effects: { shadow: 'outerBottomRight', bevel: 'circle' },
}));

const themeRowIntenseEffect: readonly ShapeStylePreset[] = themeShapeColors.map(c => ({
  id: `intense-${c.fill}`,
  label: `Intense Effect - ${c.name}`,
  fill: { kind: 'solid', colorRgb: c.darkOutline },
  outline: { colorRgb: c.fill, width: 1.5, dash: 'solid' },
  textColorRgb: 'FFFFFF',
  effects: { shadow: 'outerBottom', bevel: 'relaxedInset' },
}));

const themeStyleRows: readonly ShapeStylePreset[] = [
  ...themeRowColoredOutline,
  ...themeRowColoredFill,
  ...themeRowFlatFill,
  ...themeRowLightFill,
  ...themeRowModerateEffect,
  ...themeRowIntenseEffect,
];

const presetStyleRows: readonly ShapeStylePreset[] = [
  ...themeShapeColors.map(c => ({
    id: `preset-trans-none-${c.fill}`,
    label: `Transparent No Outline - ${c.name}`,
    fill: { kind: 'none' as const },
    outline: { colorRgb: c.fill, width: 0, dash: 'solid' as const },
    textColorRgb: c.fill,
    opacity: 0.75,
    checkerboard: true,
    effects: null,
  })),
  ...themeShapeColors.map(c => ({
    id: `preset-trans-outline-${c.fill}`,
    label: `Transparent Outline - ${c.name}`,
    fill: { kind: 'none' as const },
    outline: { colorRgb: c.fill, width: 1.5, dash: 'solid' as const },
    textColorRgb: c.fill,
    opacity: 0.85,
    checkerboard: true,
    effects: null,
  })),
  ...themeShapeColors.map(c => ({
    id: `preset-matte-${c.fill}`,
    label: `Translucent Fill - ${c.name}`,
    fill: { kind: 'solid' as const, colorRgb: c.tintFill },
    outline: { colorRgb: c.fill, width: 1.25, dash: 'solid' as const },
    textColorRgb: 'FFFFFF',
    opacity: 0.75,
    checkerboard: true,
    effects: null,
  })),
  ...themeShapeColors.map(c => ({
    id: `preset-gloss-${c.fill}`,
    label: `Glossy Effect - ${c.name}`,
    fill: { kind: 'solid' as const, colorRgb: c.fill },
    outline: { colorRgb: c.darkOutline, width: 1.5, dash: 'solid' as const },
    textColorRgb: 'FFFFFF',
    effects: { shadow: 'outerBottomRight' },
  })),
  ...themeShapeColors.map(c => ({
    id: `preset-deep-${c.fill}`,
    label: `Soft Bevel - ${c.name}`,
    fill: { kind: 'solid' as const, colorRgb: c.tintFill },
    outline: { colorRgb: c.darkOutline, width: 1.5, dash: 'solid' as const },
    textColorRgb: 'FFFFFF',
    effects: { shadow: 'outerBottomRight', bevel: 'softRound' },
  })),
];

const ribbonStripStyleRows: readonly ShapeStylePreset[] = [
  ...themeRowColoredFill,
  ...themeRowColoredOutline,
  ...themeRowFlatFill,
  ...themeRowLightFill,
  ...themeRowModerateEffect,
  ...themeRowIntenseEffect,
];

interface WordArtPreset {
  readonly id: string;
  readonly label: string;
  readonly textStyle: DrawingTextStylePatch;
}

const wordArtPresets: readonly WordArtPreset[] = [
  { id: 'wa-black', label: 'Fill: Black, Text color 1; Shadow', textStyle: { colorRgb: '000000', outlineColorRgb: undefined, shadow: 'drop', glowColorRgb: undefined, bold: true } },
  { id: 'wa-blue', label: 'Fill: Blue, Accent color 1; Shadow', textStyle: { colorRgb: '4472C4', outlineColorRgb: undefined, shadow: 'drop', glowColorRgb: undefined, bold: true } },
  { id: 'wa-orange-outline', label: 'Fill: White; Outline: Orange, Accent color 2', textStyle: { colorRgb: 'FFFFFF', outlineColorRgb: 'ED7D31', shadow: 'drop', glowColorRgb: undefined, bold: true } },
  { id: 'wa-orange', label: 'Fill: Orange, Accent color 2; Shadow', textStyle: { colorRgb: 'ED7D31', outlineColorRgb: undefined, shadow: 'drop', glowColorRgb: undefined, bold: true } },
  { id: 'wa-gold-glow', label: 'Fill: Gold, Accent color 4; Soft Glow', textStyle: { colorRgb: 'FFC000', outlineColorRgb: '7A5900', shadow: 'glow', glowColorRgb: 'FFC000', bold: true } },
  { id: 'wa-sky-outline', label: 'Fill: Sky Blue; Outline: White', textStyle: { colorRgb: '5B9BD5', outlineColorRgb: 'FFFFFF', shadow: 'drop', glowColorRgb: undefined, bold: true } },
  { id: 'wa-green', label: 'Fill: Green, Accent color 6; Shadow', textStyle: { colorRgb: '70AD47', outlineColorRgb: undefined, shadow: 'drop', glowColorRgb: undefined, bold: true } },
  { id: 'wa-white-glow', label: 'Fill: White; Blue Glow', textStyle: { colorRgb: 'FFFFFF', outlineColorRgb: '4472C4', shadow: 'glow', glowColorRgb: '4472C4', bold: true } },
  { id: 'wa-gold-outline', label: 'Fill: Dark Gray; Outline: Gold', textStyle: { colorRgb: '1F2937', outlineColorRgb: 'FFC000', shadow: 'drop', glowColorRgb: undefined, bold: true } },
];

function EditShapeIcon() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="4" y="5" width="14" height="14" rx="2" fill="none" stroke="#c8d0dc" strokeWidth="1.4" />
      <rect x="2" y="3" width="4" height="4" fill="#4ea1ff" />
      <rect x="16" y="3" width="4" height="4" fill="#4ea1ff" />
      <rect x="16" y="17" width="4" height="4" fill="#4ea1ff" />
    </svg>
  );
}

function ChangeShapeMenuIcon() {
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="11" height="11" fill="#1b5ea8" stroke="#93c5fd" strokeWidth="1.3" />
      <circle cx="15" cy="15" r="5.5" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.3" />
    </svg>
  );
}

function RerouteConnectorsIcon() {
  return (
    <svg className="ribbon-glyph" width={18} height={18} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="6" height="6" fill="none" stroke="currentColor" strokeWidth="1.3" />
      <rect x="15" y="14" width="6" height="6" fill="none" stroke="currentColor" strokeWidth="1.3" />
      <path d="M9 7 H14 V17 H15" fill="none" stroke="currentColor" strokeWidth="1.3" />
    </svg>
  );
}

function SmallTextBoxIcon() {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="3" width="18" height="18" rx="1" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.3" />
      <rect x="1.5" y="1.5" width="3" height="3" fill="#4ea1ff" />
      <rect x="19.5" y="1.5" width="3" height="3" fill="#4ea1ff" />
      <text x="12" y="16" textAnchor="middle" fontSize="11.5" fontWeight="700" fill="#f3f5f8">A</text>
    </svg>
  );
}

function ShapeFillIcon({ color }: { readonly color?: string | undefined }) {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <path d="M5 12 L11 5 L18 12 L12 19 Z" fill="none" stroke="#c8d0dc" strokeWidth="1.4" />
      <path d="M18.5 13 C19.5 15 20 16.5 18.8 17.6 C17.6 18.6 16.6 17.5 17.6 15.2 Z" fill={color ?? '#4ea1ff'} />
      <rect x="2.5" y="20" width="19" height="2.8" fill={color ?? '#4ea1ff'} />
    </svg>
  );
}

function ShapeOutlineIcon({ color }: { readonly color?: string | undefined }) {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <path d="M4 15 L14.5 4.5 L18.5 8.5 L8 19 H4 Z" fill="#c8d0dc" stroke="#5b6473" strokeWidth="1.2" />
      <rect x="2.5" y="20" width="19" height="2.8" fill={color ?? '#4ea1ff'} />
    </svg>
  );
}

function TextFillIcon({ color }: { readonly color?: string | undefined }) {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <text x="12" y="16" textAnchor="middle" fontSize="15" fontWeight="700" fill="#e5e7eb">A</text>
      <rect x="2.5" y="19.5" width="19" height="3" fill={color ?? '#ffffff'} />
    </svg>
  );
}

function TextOutlineIcon({ color }: { readonly color?: string | undefined }) {
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <text x="12" y="16" textAnchor="middle" fontSize="15" fontWeight="700" fill="none" stroke="#e5e7eb" strokeWidth="1.2">A</text>
      <rect x="2.5" y="19.5" width="19" height="3" fill={color ?? '#ed7d31'} />
    </svg>
  );
}

type PopupKind = 'editShape' | 'shapeStylesMore' | 'shapeFill' | 'shapeOutline' | 'wordArtMore' | 'textFill' | 'textOutline';
type FillSubKind = 'gradient' | 'texture';
type OutlineSubKind = 'weight' | 'sketched' | 'dashes' | 'arrows';

function FillSubMenuIcon({ kind }: { readonly kind: 'picture' | FillSubKind }) {
  if (kind === 'picture') {
    return (
      <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
        <rect x="3" y="4" width="18" height="16" rx="1.5" fill="#18202c" stroke="#c8d0dc" strokeWidth="1.3" />
        <circle cx="8.5" cy="9.5" r="2" fill="#facc15" />
        <polygon points="5,18 11,12 15,15.5 18,13 20,18" fill="#4ea1ff" />
      </svg>
    );
  }
  if (kind === 'gradient') {
    return (
      <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
        <defs>
          <linearGradient id="fill-sub-grad-ico" x1="0" y1="0" x2="1" y2="1">
            <stop offset="0%" stopColor="#93c5fd" />
            <stop offset="100%" stopColor="#1e3a8a" />
          </linearGradient>
        </defs>
        <rect x="3" y="4" width="18" height="16" rx="1.5" fill="url(#fill-sub-grad-ico)" stroke="#c8d0dc" strokeWidth="1.3" />
      </svg>
    );
  }
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <rect x="3" y="4" width="18" height="16" rx="1.5" fill="#2b3340" stroke="#c8d0dc" strokeWidth="1.3" />
      <path d="M5 10 H19 M5 15 H19 M9 5 V19 M15 5 V19" stroke="#60a5fa" strokeWidth="1.2" opacity="0.85" />
    </svg>
  );
}

function OutlineSubMenuIcon({ kind }: { readonly kind: OutlineSubKind }) {
  if (kind === 'weight') {
    return (
      <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
        <line x1="3" y1="5" x2="21" y2="5" stroke="#4ea1ff" strokeWidth="1" />
        <line x1="3" y1="10" x2="21" y2="10" stroke="#4ea1ff" strokeWidth="2" />
        <line x1="3" y1="16" x2="21" y2="16" stroke="#4ea1ff" strokeWidth="3.5" />
      </svg>
    );
  }
  if (kind === 'sketched') {
    return (
      <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
        <path d="M3 8 C8 5, 13 11, 21 7 M3 16 C7 13, 11 19, 15 15 C18 12, 20 17, 21 15" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
      </svg>
    );
  }
  if (kind === 'dashes') {
    return (
      <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
        <line x1="3" y1="7" x2="21" y2="7" stroke="currentColor" strokeWidth="1.5" />
        <line x1="3" y1="12" x2="21" y2="12" stroke="currentColor" strokeWidth="1.5" strokeDasharray="3 2" />
        <line x1="3" y1="17" x2="21" y2="17" stroke="currentColor" strokeWidth="1.5" strokeDasharray="6 2.5" />
      </svg>
    );
  }
  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      <line x1="4" y1="8" x2="20" y2="8" stroke="#4ea1ff" strokeWidth="1.6" />
      <path d="M16 5 L20 8 L16 11" fill="none" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
      <line x1="4" y1="16" x2="20" y2="16" stroke="#4ea1ff" strokeWidth="1.6" />
      <path d="M8 13 L4 16 L8 19" fill="none" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

export function ShapeFormatRibbon({
  primaryId,
  primarySize,
  primaryDrawing,
  activeShape,
  activeConnector,
  activeInk,
  hasShapeSelected,
  hasConnectorSelected,
  selectedCount,
  snapToGrid,
  snapToShape,
  showGridlines,
  canGroup,
  canRegroup,
  canUngroup,
  canRotate = true,
  selectionPaneOpen,
  editPointsActive,
  recentShapeIds,
  activeShapeToolId,
  onSelectShapeTool,
  onChangeShapePreset,
  onToggleEditPoints,
  onSetShapePictureFill,
  onUpdateShapeStyle,
  onUpdateConnector,
  onUpdateInkOutline,
  onUpdatePlacement,
  onReorderDrawing,
  onToggleSelectionPane,
  onToggleSnapToGrid,
  onToggleSnapToShape,
  onToggleGridlines,
  onAlignDrawings,
  onRotateDrawings,
  onGroupDrawings,
  onRegroupDrawings,
  onUngroupDrawings,
  onOpenAltText,
  onSetDefaultShapeStyle,
}: ShapeFormatRibbonProps) {
  const [miniPage, setMiniPage] = useState(0);
  const [moreShapesOpen, setMoreShapesOpen] = useState(false);
  const [stylePage, setStylePage] = useState(0);
  const [wordArtPage, setWordArtPage] = useState(0);
  const [popup, setPopup] = useState<PopupKind | undefined>(undefined);
  const [shapeStylesFilter, setShapeStylesFilter] = useState<'all' | 'theme' | 'presets'>('all');
  const [shapeStylesFilterOpen, setShapeStylesFilterOpen] = useState(false);
  const [changeShapeOpen, setChangeShapeOpen] = useState(false);
  const [fillSub, setFillSub] = useState<FillSubKind | undefined>(undefined);
  const [outlineSub, setOutlineSub] = useState<OutlineSubKind | undefined>(undefined);
  const [customColorTarget, setCustomColorTarget] = useState<'fill' | 'outline' | 'textFill' | 'textOutline' | undefined>(undefined);
  const [recentCustomColors, setRecentCustomColors] = useState<string[]>([]);
  const [styleContextMenu, setStyleContextMenu] = useState<{
    readonly preset: ShapeStylePreset;
    readonly x: number;
    readonly y: number;
  } | undefined>(undefined);
  const styleContextRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!styleContextMenu) return;
    const onPointerDown = (event: PointerEvent) => {
      if (styleContextRef.current?.contains(event.target as Node)) return;
      setStyleContextMenu(undefined);
    };
    const onKeyDown = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault();
        setStyleContextMenu(undefined);
      }
    };
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown, true);
    };
  }, [styleContextMenu]);

  const resolvedId = primaryId ?? primaryDrawing?.id ?? activeInk?.id ?? '';
  const resolvedWidth = primarySize?.width ?? primaryDrawing?.placement.width ?? 24;
  const resolvedHeight = primarySize?.height ?? primaryDrawing?.placement.height ?? 24;

  const [widthDraft, setWidthDraft] = useState(String(Math.round(resolvedWidth)));
  const [heightDraft, setHeightDraft] = useState(String(Math.round(resolvedHeight)));

  const miniBoxRef = useRef<HTMLDivElement>(null);
  const stylesBoxRef = useRef<HTMLDivElement>(null);
  const fillPictureInputRef = useRef<HTMLInputElement>(null);
  const changeShapeTriggerRef = useRef<HTMLButtonElement>(null);
  const popupMenuRef = useRef<HTMLDivElement>(null);
  const popupSubMenuRef = useRef<HTMLDivElement>(null);
  const popupTriggers = useRef<Partial<Record<PopupKind, HTMLButtonElement | null>>>({});
  const fillSubTriggers = useRef<Partial<Record<FillSubKind, HTMLButtonElement | null>>>({});
  const outlineSubTriggers = useRef<Partial<Record<OutlineSubKind, HTMLButtonElement | null>>>({});
  const popupMenuId = useId();

  useEffect(() => {
    setWidthDraft(String(Math.round(resolvedWidth)));
    setHeightDraft(String(Math.round(resolvedHeight)));
  }, [resolvedId, resolvedWidth, resolvedHeight]);

  useLayoutEffect(() => {
    if (!popup) {
      setFillSub(undefined);
      setOutlineSub(undefined);
      setChangeShapeOpen(false);
      return;
    }
    const trigger = popupTriggers.current[popup];
    const menu = popupMenuRef.current;
    if (!trigger || !menu) return;
    const position = () => {
      if (popup === 'shapeStylesMore' && stylesBoxRef.current) {
        const rect = stylesBoxRef.current.getBoundingClientRect();
        menu.style.maxHeight = `${Math.max(120, window.innerHeight - rect.top - 8)}px`;
        const left = Math.max(4, Math.min(rect.left, window.innerWidth - menu.offsetWidth - 4));
        const top = Math.max(4, Math.min(rect.top, window.innerHeight - menu.offsetHeight - 4));
        menu.style.left = `${left}px`;
        menu.style.top = `${top}px`;
        return;
      }
      positionRibbonPopup(trigger, menu);
    };
    const dismiss = (event: Event) => {
      const target = event.target as Node;
      if (!menu.contains(target) && !trigger.contains(target) && !popupSubMenuRef.current?.contains(target)) {
        setPopup(undefined);
      }
    };
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setPopup(undefined);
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
  }, [popup]);

  useLayoutEffect(() => {
    if (!popup || !popupSubMenuRef.current) return;
    const trigger = popup === 'editShape' && changeShapeOpen
      ? changeShapeTriggerRef.current
      : popup === 'shapeFill' && fillSub
        ? fillSubTriggers.current[fillSub]
        : popup === 'shapeOutline' && outlineSub
          ? outlineSubTriggers.current[outlineSub]
          : undefined;
    if (!trigger) return;
    positionRibbonPopup(trigger, popupSubMenuRef.current, true);
  }, [popup, changeShapeOpen, fillSub, outlineSub]);

  const orderedMiniShapes = useMemo(() => {
    const seen = new Set<string>();
    const list: ShapeGalleryItem[] = [];
    for (const id of recentShapeIds ?? defaultRecentShapeIds) {
      const item = findShapeGalleryItem(id);
      if (item && !seen.has(item.id)) {
        seen.add(item.id);
        list.push(item);
      }
    }
    for (const item of allShapeGalleryItems) {
      if (!seen.has(item.id)) {
        seen.add(item.id);
        list.push(item);
      }
    }
    return list;
  }, [recentShapeIds]);

  const miniPageCount = Math.max(1, Math.ceil(orderedMiniShapes.length / 18));
  const clampedMiniPage = Math.max(0, Math.min(miniPage, miniPageCount - 1));
  const visibleMiniShapes = orderedMiniShapes.slice(clampedMiniPage * 18, clampedMiniPage * 18 + 18);

  const stylePageCount = Math.ceil(ribbonStripStyleRows.length / 7);
  const clampedStylePage = Math.max(0, Math.min(stylePage, stylePageCount - 1));
  const visibleStyles = ribbonStripStyleRows.slice(clampedStylePage * 7, clampedStylePage * 7 + 7);

  const wordArtPageCount = Math.ceil(wordArtPresets.length / 3);
  const clampedWordArtPage = Math.max(0, Math.min(wordArtPage, wordArtPageCount - 1));
  const visibleWordArt = wordArtPresets.slice(clampedWordArtPage * 3, clampedWordArtPage * 3 + 3);

  const isInkSelected = Boolean(activeInk && !hasShapeSelected && !hasConnectorSelected);
  const currentFillHex = activeShape?.fill?.kind === 'solid' || activeShape?.fill?.kind === 'gradient'
    ? (activeShape.fill.colorRgb ?? '4472C4')
    : undefined;
  const currentOutline = activeShape?.outline ?? activeConnector?.outline ?? (
    activeInk
      ? { colorRgb: activeInk.colorRgb, width: activeInk.width, dash: activeInk.dash ?? 'solid' }
      : undefined
  );
  const currentOutlineHex = currentOutline?.colorRgb;
  const currentOutlineWidth = currentOutline?.width ?? 1.5;
  const currentOutlineDash = currentOutline?.dash ?? 'solid';
  const currentOutlineSketch: DrawingLineSketch = currentOutline?.sketch ?? 'none';
  const canSketchOutline = !isInkSelected && Boolean(currentOutline) &&
    !(activeShape && (activeShape.preset === 'curve' || activeShape.preset === 'freeformShape' || activeShape.preset === 'scribble'));
  const canArrowOutline = hasConnectorSelected;
  const currentTextFillHex = activeShape?.textStyle?.colorRgb;
  const currentTextOutlineHex = activeShape?.textStyle?.outlineColorRgb;
  const fx = activeShape?.effects ?? activeConnector?.effects ?? {};

  function togglePopup(kind: PopupKind) {
    setMoreShapesOpen(false);
    setPopup(current => (current === kind ? undefined : kind));
  }

  function applyOutlinePatch(patch: Partial<{ colorRgb: string; width: number; dash: DrawingLineDash; sketch: DrawingLineSketch }>) {
    if (isInkSelected) {
      onUpdateInkOutline?.({
        ...(patch.colorRgb !== undefined ? { colorRgb: patch.colorRgb } : {}),
        ...(patch.width !== undefined ? { width: patch.width } : {}),
        ...(patch.dash !== undefined ? { dash: patch.dash } : {}),
      });
      return;
    }
    const nextColor = patch.colorRgb ?? currentOutlineHex ?? '5B9BD5';
    const nextWidth = patch.width ?? currentOutlineWidth;
    const nextDash = patch.dash ?? currentOutlineDash;
    const nextSketch = patch.sketch !== undefined ? patch.sketch : currentOutline?.sketch;
    onUpdateShapeStyle({
      outline: {
        colorRgb: nextColor,
        width: nextWidth,
        dash: nextDash,
        ...(nextSketch !== undefined && nextSketch !== 'none' && { sketch: nextSketch }),
      },
    });
  }

  function applyShapeEffectsPatch(
    patch: Partial<{ [K in keyof PictureEffects]: PictureEffects[K] | undefined }> | null,
  ) {
    if (patch === null) {
      onUpdateShapeStyle({ effects: null });
      return;
    }
    onUpdateShapeStyle({ effects: patch });
  }

  function applyShapePresetStyle(preset: ShapeStylePreset) {
    onUpdateShapeStyle({
      fill: preset.fill,
      outline: preset.outline,
      opacity: preset.opacity ?? null,
      effects: preset.effects ?? null,
      textStyle: { colorRgb: preset.textColorRgb },
    });
  }

  function renderShapeStyleSwatch(stylePreset: ShapeStylePreset, inGallery = false) {
    const active = !inGallery && Boolean(
      activeShape &&
      activeShape.fill?.kind === stylePreset.fill.kind &&
      activeShape.fill?.colorRgb === stylePreset.fill.colorRgb &&
      activeShape.outline?.colorRgb === stylePreset.outline.colorRgb,
    );
    const isNoFill = stylePreset.fill.kind === 'none';
    return (
      <button
        key={stylePreset.id}
        type="button"
        role={inGallery ? 'menuitem' : 'option'}
        {...(!inGallery && { 'aria-selected': active })}
        aria-label={stylePreset.label}
        title={stylePreset.label}
        disabled={!hasShapeSelected}
        className={'shape-style-card' + (active ? ' selected' : '')}
        onClick={() => {
          applyShapePresetStyle(stylePreset);
          if (inGallery) setPopup(undefined);
        }}
        onContextMenu={event => {
          event.preventDefault();
          event.stopPropagation();
          setStyleContextMenu({
            preset: stylePreset,
            x: Math.min(event.clientX, window.innerWidth - 200),
            y: Math.min(event.clientY, window.innerHeight - 90),
          });
        }}
      >
        <span
          className={'shape-style-sample' + (stylePreset.checkerboard ? ' checkerboard' : '')}
          style={{
            ...(isNoFill
              ? (stylePreset.checkerboard ? {} : { background: 'transparent' })
              : stylePreset.checkerboard
                ? {
                  backgroundColor: `#${stylePreset.fill.colorRgb ?? '4472C4'}`,
                  opacity: stylePreset.opacity ?? 0.65,
                }
                : { background: `#${stylePreset.fill.colorRgb ?? '4472C4'}` }),
            border: (stylePreset.outline.width ?? 0) > 0
              ? `2px solid #${stylePreset.outline.colorRgb ?? '2F528F'}`
              : '1px solid transparent',
            color: `#${stylePreset.textColorRgb}`,
            boxShadow: stylePreset.effects?.shadow ? '0 3px 6px rgba(0,0,0,0.45)' : undefined,
          }}
        >
          Abc
        </span>
      </button>
    );
  }

  function commitDimension(axis: 'width' | 'height') {
    const raw = axis === 'width' ? widthDraft : heightDraft;
    const parsed = Math.round(Number(raw));
    const minDim = isInkSelected ? 12 : 16;
    if (!Number.isFinite(parsed) || parsed < minDim || parsed > 4096) {
      setWidthDraft(String(Math.round(resolvedWidth)));
      setHeightDraft(String(Math.round(resolvedHeight)));
      return;
    }
    if (axis === 'width' && parsed !== Math.round(resolvedWidth)) {
      onUpdatePlacement({ width: parsed });
    } else if (axis === 'height' && parsed !== Math.round(resolvedHeight)) {
      onUpdatePlacement({ height: parsed });
    }
  }

  const changeShapeCategories = shapeGalleryCategories.filter(
    cat => cat.id !== 'lines',
  );
  const textBoxItem = findShapeGalleryItem('textBox');

  return (
    <>
      <fieldset>
        <legend>Insert Shapes</legend>
        <div ref={miniBoxRef} className="shape-format-mini-box">
          <div className="shape-format-mini-grid" role="group" aria-label="Insert shapes quick gallery">
            {visibleMiniShapes.map(item => (
              <button
                key={item.id}
                type="button"
                className={'shape-format-mini-tile' + (activeShapeToolId === item.id ? ' active' : '')}
                aria-label={item.label}
                title={item.label}
                aria-pressed={activeShapeToolId === item.id}
                onClick={() => onSelectShapeTool(item)}
              >
                <ShapeGalleryGlyph item={item} />
              </button>
            ))}
          </div>
          <div className="shape-format-gallery-pager" aria-label="Mini shapes gallery navigation">
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Scroll shapes up"
              disabled={clampedMiniPage === 0}
              onClick={() => setMiniPage(p => Math.max(0, p - 1))}
            >
              <PagerChevronIcon kind="up" />
            </button>
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Scroll shapes down"
              disabled={clampedMiniPage >= miniPageCount - 1}
              onClick={() => setMiniPage(p => Math.min(miniPageCount - 1, p + 1))}
            >
              <PagerChevronIcon kind="down" />
            </button>
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="More shapes"
              aria-haspopup="dialog"
              aria-expanded={moreShapesOpen}
              onClick={() => {
                setPopup(undefined);
                setMoreShapesOpen(open => !open);
              }}
            >
              <PagerChevronIcon kind="more" />
            </button>
          </div>
          {moreShapesOpen && (
            <ShapesGallery
              anchorRef={miniBoxRef}
              overlayAnchor
              recentIds={recentShapeIds ?? defaultRecentShapeIds}
              onSelect={item => {
                setMoreShapesOpen(false);
                onSelectShapeTool(item);
              }}
              onClose={() => setMoreShapesOpen(false)}
            />
          )}
        </div>

        <div className="ribbon-stack picture-styles-stack">
          <div className="ribbon-menu-anchor">
            <button
              ref={el => { popupTriggers.current.editShape = el; }}
              type="button"
              className="ribbon-command picture-compact-cmd"
              disabled={!hasShapeSelected && !hasConnectorSelected}
              aria-haspopup="menu"
              aria-expanded={popup === 'editShape'}
              aria-controls={popup === 'editShape' ? popupMenuId : undefined}
              onClick={() => togglePopup('editShape')}
            >
              <EditShapeIcon />
              <span>Edit Shape</span>
              <span className="ribbon-chevron" aria-hidden="true" />
            </button>
          </div>
          <button
            type="button"
            className={'ribbon-command picture-compact-cmd' + (activeShapeToolId === 'textBox' ? ' active' : '')}
            aria-pressed={activeShapeToolId === 'textBox'}
            onClick={() => {
              if (textBoxItem) onSelectShapeTool(textBoxItem);
            }}
          >
            <SmallTextBoxIcon />
            <span>Text Box</span>
          </button>
        </div>
      </fieldset>

      <fieldset>
        <legend>Shape Styles</legend>
        <div ref={stylesBoxRef} className="shape-format-styles-box">
          <div className="shape-styles-gallery" role="listbox" aria-label="Shape Styles">
            {visibleStyles.map(stylePreset => renderShapeStyleSwatch(stylePreset, false))}
          </div>
          <div className="shape-format-gallery-pager" aria-label="Shape Styles navigation">
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Previous shape styles"
              disabled={clampedStylePage === 0}
              onClick={() => setStylePage(p => Math.max(0, p - 1))}
            >
              <PagerChevronIcon kind="up" />
            </button>
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Next shape styles"
              disabled={clampedStylePage >= stylePageCount - 1}
              onClick={() => setStylePage(p => Math.min(stylePageCount - 1, p + 1))}
            >
              <PagerChevronIcon kind="down" />
            </button>
            <button
              ref={el => { popupTriggers.current.shapeStylesMore = el; }}
              type="button"
              className="shape-format-pager-btn"
              aria-label="More shape styles"
              disabled={!hasShapeSelected}
              aria-haspopup="menu"
              aria-expanded={popup === 'shapeStylesMore'}
              onClick={() => togglePopup('shapeStylesMore')}
            >
              <PagerChevronIcon kind="more" />
            </button>
          </div>
        </div>

        <div className="ribbon-stack picture-styles-stack">
          <div className="ribbon-menu-anchor">
            <button
              ref={el => { popupTriggers.current.shapeFill = el; }}
              type="button"
              className="ribbon-command picture-compact-cmd"
              disabled={!hasShapeSelected}
              aria-haspopup="menu"
              aria-expanded={popup === 'shapeFill'}
              onClick={() => togglePopup('shapeFill')}
            >
              <ShapeFillIcon color={currentFillHex ? `#${currentFillHex}` : undefined} />
              <span>Shape Fill</span>
              <span className="ribbon-chevron" aria-hidden="true" />
            </button>
          </div>
          <div className="ribbon-menu-anchor">
            <button
              ref={el => { popupTriggers.current.shapeOutline = el; }}
              type="button"
              className="ribbon-command picture-compact-cmd"
              aria-haspopup="menu"
              aria-expanded={popup === 'shapeOutline'}
              onClick={() => togglePopup('shapeOutline')}
            >
              <ShapeOutlineIcon color={currentOutlineHex ? `#${currentOutlineHex}` : undefined} />
              <span>Shape Outline</span>
              <span className="ribbon-chevron" aria-hidden="true" />
            </button>
          </div>
          <DrawingEffectsFlyout
            label="Shape Effects"
            fx={fx}
            disabled={!hasShapeSelected && !hasConnectorSelected}
            onUpdateEffects={applyShapeEffectsPatch}
            onOpenTrigger={() => setPopup(undefined)}
          />
        </div>
      </fieldset>

      <fieldset>
        <legend>WordArt Styles</legend>
        <div className="shape-format-styles-box">
          <div className="wordart-styles-gallery" role="listbox" aria-label="WordArt Styles">
            {visibleWordArt.map(wa => {
              const active = Boolean(
                activeShape &&
                activeShape.textStyle?.colorRgb === wa.textStyle.colorRgb &&
                activeShape.textStyle?.outlineColorRgb === wa.textStyle.outlineColorRgb &&
                activeShape.textStyle?.shadow === wa.textStyle.shadow,
              );
              return (
                <button
                  key={wa.id}
                  type="button"
                  role="option"
                  aria-selected={active}
                  aria-label={wa.label}
                  title={wa.label}
                  disabled={!hasShapeSelected}
                  className={'wordart-style-card' + (active ? ' selected' : '')}
                  onClick={() => onUpdateShapeStyle({ textStyle: wa.textStyle })}
                >
                  <span
                    className="wordart-style-sample"
                    style={{
                      color: `#${wa.textStyle.colorRgb ?? 'FFFFFF'}`,
                      WebkitTextStroke: wa.textStyle.outlineColorRgb ? `1px #${wa.textStyle.outlineColorRgb}` : undefined,
                      textShadow: wa.textStyle.shadow === 'glow' && wa.textStyle.glowColorRgb
                        ? `0 0 6px #${wa.textStyle.glowColorRgb}`
                        : wa.textStyle.shadow === 'drop'
                          ? '1px 2px 2px rgba(0,0,0,0.45)'
                          : undefined,
                    }}
                  >
                    A
                  </span>
                </button>
              );
            })}
          </div>
          <div className="shape-format-gallery-pager" aria-label="WordArt Styles navigation">
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Previous WordArt styles"
              disabled={clampedWordArtPage === 0}
              onClick={() => setWordArtPage(p => Math.max(0, p - 1))}
            >
              <PagerChevronIcon kind="up" />
            </button>
            <button
              type="button"
              className="shape-format-pager-btn"
              aria-label="Next WordArt styles"
              disabled={clampedWordArtPage >= wordArtPageCount - 1}
              onClick={() => setWordArtPage(p => Math.min(wordArtPageCount - 1, p + 1))}
            >
              <PagerChevronIcon kind="down" />
            </button>
            <button
              ref={el => { popupTriggers.current.wordArtMore = el; }}
              type="button"
              className="shape-format-pager-btn"
              aria-label="More WordArt styles"
              disabled={!hasShapeSelected}
              aria-haspopup="menu"
              aria-expanded={popup === 'wordArtMore'}
              onClick={() => togglePopup('wordArtMore')}
            >
              <PagerChevronIcon kind="more" />
            </button>
          </div>
        </div>

        <div className="ribbon-stack picture-styles-stack">
          <div className="ribbon-menu-anchor">
            <button
              ref={el => { popupTriggers.current.textFill = el; }}
              type="button"
              className="ribbon-command picture-compact-cmd"
              disabled={!hasShapeSelected}
              aria-haspopup="menu"
              aria-expanded={popup === 'textFill'}
              onClick={() => togglePopup('textFill')}
            >
              <TextFillIcon color={currentTextFillHex ? `#${currentTextFillHex}` : undefined} />
              <span>Text Fill</span>
              <span className="ribbon-chevron" aria-hidden="true" />
            </button>
          </div>
          <div className="ribbon-menu-anchor">
            <button
              ref={el => { popupTriggers.current.textOutline = el; }}
              type="button"
              className="ribbon-command picture-compact-cmd"
              disabled={!hasShapeSelected}
              aria-haspopup="menu"
              aria-expanded={popup === 'textOutline'}
              onClick={() => togglePopup('textOutline')}
            >
              <TextOutlineIcon color={currentTextOutlineHex ? `#${currentTextOutlineHex}` : undefined} />
              <span>Text Outline</span>
              <span className="ribbon-chevron" aria-hidden="true" />
            </button>
          </div>
          <TextEffectsFlyout
            textStyle={activeShape?.textStyle}
            disabled={!hasShapeSelected}
            onUpdateTextStyle={patch => onUpdateShapeStyle({ textStyle: patch })}
            onOpenTrigger={() => setPopup(undefined)}
          />
        </div>
      </fieldset>

      <fieldset className="ribbon-group-accessibility">
        <legend>Accessibility</legend>
        <button type="button" className="ribbon-command ribbon-large" onClick={onOpenAltText}>
          <AltTextIcon />
          <span>Alt<br />Text</span>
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
        canRotate={canRotate}
        selectionPaneOpen={selectionPaneOpen}
        onToggleSelectionPane={onToggleSelectionPane}
        onReorder={onReorderDrawing}
        onAlign={onAlignDrawings}
        onToggleSnapToGrid={onToggleSnapToGrid}
        onToggleSnapToShape={onToggleSnapToShape}
        onToggleGridlines={onToggleGridlines}
        onGroup={onGroupDrawings}
        onRegroup={onRegroupDrawings}
        onUngroup={onUngroupDrawings}
        onRotate={onRotateDrawings}
      />

      <fieldset>
        <legend>Size</legend>
        <div className="ribbon-stack chart-format-size">
          <label>
            <span>Height:</span>
            <input
              type="number"
              min={isInkSelected ? 12 : 16}
              max={4096}
              aria-label="Shape Height"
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
              min={isInkSelected ? 12 : 16}
              max={4096}
              aria-label="Shape Width"
              value={widthDraft}
              onChange={event => setWidthDraft(event.currentTarget.value)}
              onBlur={() => commitDimension('width')}
              onKeyDown={event => { if (event.key === 'Enter') commitDimension('width'); }}
            />
            <span className="chart-size-unit">px</span>
          </label>
        </div>
      </fieldset>

      {popup === 'editShape' && createPortal(
        <>
          <div
            ref={popupMenuRef}
            id={popupMenuId}
            role="menu"
            aria-label="Edit Shape"
            className="ribbon-flyout picture-effects-menu shape-edit-menu"
            onPointerDown={event => event.stopPropagation()}
          >
            <button
              ref={changeShapeTriggerRef}
              type="button"
              role="menuitem"
              className="chart-outline-subtrigger"
              disabled={!hasShapeSelected}
              aria-haspopup="menu"
              aria-expanded={changeShapeOpen}
              onMouseEnter={() => { if (hasShapeSelected) setChangeShapeOpen(true); }}
              onClick={() => { if (hasShapeSelected) setChangeShapeOpen(v => !v); }}
            >
              <ChangeShapeMenuIcon />
              <span>Change Shape</span>
              <span className="ribbon-submenu-chevron" aria-hidden="true" />
            </button>
            <button
              type="button"
              role="menuitemradio"
              aria-checked={editPointsActive}
              className="chart-outline-subtrigger"
              disabled={!hasShapeSelected}
              onMouseEnter={() => setChangeShapeOpen(false)}
              onClick={() => {
                onToggleEditPoints();
                setPopup(undefined);
              }}
            >
              <EditShapeIcon />
              <span>Edit Points</span>
            </button>
            <button
              type="button"
              role="menuitem"
              className="chart-outline-subtrigger"
              disabled={!hasConnectorSelected}
              onMouseEnter={() => setChangeShapeOpen(false)}
              onClick={() => {
                onUpdateConnector({ adjustments: null });
                setPopup(undefined);
              }}
            >
              <RerouteConnectorsIcon />
              <span>Reroute Connectors</span>
            </button>
          </div>
          {changeShapeOpen && hasShapeSelected && (
            <div
              ref={popupSubMenuRef}
              role="menu"
              aria-label="Change Shape gallery"
              className="shapes-gallery-popover shape-change-submenu"
              onPointerDown={event => event.stopPropagation()}
            >
              {changeShapeCategories.map(category => (
                <section key={category.id} className="shapes-gallery-section" aria-label={category.label}>
                  <div className="shapes-gallery-header">{category.label}</div>
                  <div className="shapes-gallery-grid">
                    {category.items.map(item => (
                      <button
                        key={item.id}
                        type="button"
                        role="menuitem"
                        className="shapes-gallery-tile"
                        aria-label={`Change to ${item.label}`}
                        title={item.label}
                        onClick={() => {
                          if (item.preset) onChangeShapePreset(item.preset);
                          setPopup(undefined);
                        }}
                      >
                        <ShapeGalleryGlyph item={item} />
                      </button>
                    ))}
                  </div>
                </section>
              ))}
            </div>
          )}
        </>,
        document.body,
      )}

      {popup === 'shapeStylesMore' && createPortal(
        <div
          ref={popupMenuRef}
          id={popupMenuId}
          role="menu"
          aria-label="All Shape Styles"
          className="ribbon-flyout ribbon-palette shape-styles-more-popover"
          onPointerDown={event => event.stopPropagation()}
        >
          <div className="shape-styles-more-bar">
            <div className="shape-styles-filter-wrap">
              <button
                type="button"
                className="shape-styles-filter-trigger"
                aria-label="Filter Shape Styles"
                aria-haspopup="menu"
                aria-expanded={shapeStylesFilterOpen}
                onClick={() => setShapeStylesFilterOpen(prev => !prev)}
              >
                <span>
                  {shapeStylesFilter === 'theme'
                    ? 'Theme Styles'
                    : shapeStylesFilter === 'presets'
                      ? 'Presets'
                      : 'All'}
                </span>
                <span className="ribbon-chevron" aria-hidden="true" />
              </button>
              {shapeStylesFilterOpen && (
                <div
                  role="menu"
                  aria-label="Shape Styles Filter"
                  className="shape-styles-filter-menu"
                >
                  {([
                    { id: 'all', label: 'All' },
                    { id: 'theme', label: 'Theme Styles' },
                    { id: 'presets', label: 'Presets' },
                  ] as const).map(opt => {
                    const selected = shapeStylesFilter === opt.id;
                    return (
                      <button
                        key={opt.id}
                        type="button"
                        role="menuitemradio"
                        aria-checked={selected}
                        className={`shape-styles-filter-item${selected ? ' is-selected' : ''}`}
                        onClick={() => {
                          setShapeStylesFilter(opt.id);
                          setShapeStylesFilterOpen(false);
                        }}
                      >
                        <span className="shape-styles-filter-check" aria-hidden="true">
                          {selected ? '✓' : ''}
                        </span>
                        <span>{opt.label}</span>
                      </button>
                    );
                  })}
                </div>
              )}
            </div>
          </div>
          {(shapeStylesFilter === 'all' || shapeStylesFilter === 'theme') && (
            <>
              <div className="picture-gallery-heading">Theme Styles</div>
              <div className="picture-thumb-grid cols-7">
                {themeStyleRows.map(stylePreset => renderShapeStyleSwatch(stylePreset, true))}
              </div>
            </>
          )}
          {(shapeStylesFilter === 'all' || shapeStylesFilter === 'presets') && (
            <>
              <div className="picture-gallery-heading">Presets</div>
              <div className="picture-thumb-grid cols-7">
                {presetStyleRows.map(stylePreset => renderShapeStyleSwatch(stylePreset, true))}
              </div>
            </>
          )}
        </div>,
        document.body,
      )}

      {styleContextMenu && createPortal(
        <div
          ref={styleContextRef}
          role="menu"
          aria-label="Shape Style options"
          className="ribbon-flyout table-style-context-menu"
          style={{ position: 'fixed', left: styleContextMenu.x, top: styleContextMenu.y }}
        >
          <button
            type="button"
            role="menuitem"
            className="table-style-context-item"
            onClick={() => {
              const target = styleContextMenu.preset;
              setStyleContextMenu(undefined);
              applyShapePresetStyle(target);
              setPopup(undefined);
            }}
          >
            Apply
          </button>
          <button
            type="button"
            role="menuitem"
            className="table-style-context-item"
            onClick={() => {
              const target = styleContextMenu.preset;
              setStyleContextMenu(undefined);
              onSetDefaultShapeStyle?.({
                fill: target.fill,
                outline: target.outline,
                textColorRgb: target.textColorRgb,
                ...(target.opacity !== undefined ? { opacity: target.opacity } : {}),
                ...(target.effects ? { effects: target.effects } : {}),
              });
              setPopup(undefined);
            }}
          >
            Set as Default Shape
          </button>
        </div>,
        document.body,
      )}

      <input
        ref={fillPictureInputRef}
        type="file"
        accept="image/png,image/jpeg,image/webp,image/svg+xml"
        hidden
        aria-label="Choose picture for shape fill"
        onChange={event => {
          const file = event.currentTarget.files?.[0];
          event.currentTarget.value = '';
          if (file) onSetShapePictureFill(file);
        }}
      />

      {popup === 'shapeFill' && createPortal(
        <>
          <div
            ref={popupMenuRef}
            id={popupMenuId}
            role="menu"
            aria-label="Shape Fill"
            className="ribbon-flyout ribbon-palette chart-shape-palette"
            onPointerDown={event => event.stopPropagation()}
          >
            <fieldset className="ribbon-theme-colors">
              <legend>Theme Colors</legend>
              <ColorPalette
                colors={ribbonColors}
                value={currentFillHex}
                onChange={hex => {
                  onUpdateShapeStyle({ fill: { kind: 'solid', colorRgb: hex } });
                  setPopup(undefined);
                }}
              />
            </fieldset>
            <fieldset>
              <legend>Standard Colors</legend>
              <ColorPalette
                colors={standards}
                value={currentFillHex}
                onChange={hex => {
                  onUpdateShapeStyle({ fill: { kind: 'solid', colorRgb: hex } });
                  setPopup(undefined);
                }}
              />
            </fieldset>
            <button
              type="button"
              className="ribbon-palette-action"
              onClick={() => {
                onUpdateShapeStyle({ fill: { kind: 'none' } });
                setPopup(undefined);
              }}
            >
              No Fill
            </button>
            <button
              type="button"
              className="ribbon-palette-action"
              onClick={() => {
                setPopup(undefined);
                setCustomColorTarget('fill');
              }}
            >
              More Fill Colors…
            </button>
            <div className="ribbon-flyout-divider">
              <button
                type="button"
                className="ribbon-palette-action chart-outline-subtrigger"
                onMouseEnter={() => setFillSub(undefined)}
                onClick={() => {
                  setPopup(undefined);
                  fillPictureInputRef.current?.click();
                }}
              >
                <span className="effect-cat-icon" aria-hidden="true"><FillSubMenuIcon kind="picture" /></span>
                <span>Picture…</span>
              </button>
              <button
                ref={el => { fillSubTriggers.current.gradient = el; }}
                type="button"
                className="ribbon-palette-action chart-outline-subtrigger"
                aria-haspopup="menu"
                aria-expanded={fillSub === 'gradient'}
                onMouseEnter={() => setFillSub('gradient')}
                onClick={() => setFillSub('gradient')}
              >
                <span className="effect-cat-icon" aria-hidden="true"><FillSubMenuIcon kind="gradient" /></span>
                <span>Gradient</span>
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
              <button
                ref={el => { fillSubTriggers.current.texture = el; }}
                type="button"
                className="ribbon-palette-action chart-outline-subtrigger"
                aria-haspopup="menu"
                aria-expanded={fillSub === 'texture'}
                onMouseEnter={() => setFillSub('texture')}
                onClick={() => setFillSub('texture')}
              >
                <span className="effect-cat-icon" aria-hidden="true"><FillSubMenuIcon kind="texture" /></span>
                <span>Texture</span>
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            </div>
          </div>
          {fillSub && (
            <div
              ref={popupSubMenuRef}
              role="menu"
              aria-label={`Shape Fill ${fillSub}`}
              className="ribbon-flyout picture-effects-submenu shape-fill-submenu"
              onPointerDown={event => event.stopPropagation()}
            >
              {fillSub === 'gradient' ? (
                <>
                  <div className="picture-gallery-heading">No Gradient</div>
                  <div className="picture-thumb-grid cols-1-tile">
                    <button
                      type="button"
                      role="menuitemradio"
                      aria-checked={activeShape?.fill?.kind === 'solid'}
                      aria-label="No Gradient"
                      title="No Gradient"
                      className={'shape-fill-swatch-tile' + (activeShape?.fill?.kind === 'solid' ? ' selected' : '')}
                      style={{ background: `#${currentFillHex ?? '4472C4'}` }}
                      onClick={() => {
                        onUpdateShapeStyle({ fill: { kind: 'solid', colorRgb: currentFillHex ?? '4472C4' } });
                        setPopup(undefined);
                      }}
                    />
                  </div>
                  {(['light', 'dark'] as const).map(group => {
                    const list = shapeGradientPresets.filter(g => g.group === group);
                    return (
                      <div key={group} className="effect-submenu-section">
                        <div className="picture-gallery-heading">
                          {group === 'light' ? 'Light Variations' : 'Dark Variations'}
                        </div>
                        <div className="shape-gradient-grid">
                          {list.map(grad => {
                            const checked = activeShape?.fill?.kind === 'gradient' && activeShape.fill.gradientVariant === grad.id;
                            return (
                              <button
                                key={grad.id}
                                type="button"
                                role="menuitemradio"
                                aria-checked={checked}
                                aria-label={grad.label}
                                title={grad.label}
                                className={'shape-fill-swatch-tile' + (checked ? ' selected' : '')}
                                style={{ background: gradientSwatchBackground(currentFillHex ?? '4472C4', grad) }}
                                onClick={() => {
                                  onUpdateShapeStyle({
                                    fill: {
                                      kind: 'gradient',
                                      colorRgb: currentFillHex ?? '4472C4',
                                      gradientVariant: grad.id,
                                    },
                                  });
                                  setPopup(undefined);
                                }}
                              />
                            );
                          })}
                        </div>
                      </div>
                    );
                  })}
                </>
              ) : (
                <>
                  <div className="picture-gallery-heading">Textures</div>
                  <div className="shape-texture-grid">
                    {shapeTexturePresets.map(tex => {
                      const checked = activeShape?.fill?.kind === 'texture' && activeShape.fill.textureId === tex.id;
                      return (
                        <button
                          key={tex.id}
                          type="button"
                          role="menuitemradio"
                          aria-checked={checked}
                          aria-label={tex.label}
                          title={tex.label}
                          className={'shape-texture-swatch-tile' + (checked ? ' selected' : '')}
                          style={{ background: textureSwatchBackground(tex) }}
                          onClick={() => {
                            onUpdateShapeStyle({
                              fill: { kind: 'texture', textureId: tex.id },
                            });
                            setPopup(undefined);
                          }}
                        />
                      );
                    })}
                  </div>
                </>
              )}
            </div>
          )}
        </>,
        document.body,
      )}

      {popup === 'shapeOutline' && createPortal(
        <>
          <div
            ref={popupMenuRef}
            id={popupMenuId}
            role="menu"
            aria-label="Shape Outline"
            className="ribbon-flyout ribbon-palette chart-shape-palette"
            onPointerDown={event => event.stopPropagation()}
          >
            <fieldset className="ribbon-theme-colors">
              <legend>Theme Colors</legend>
              <ColorPalette
                colors={ribbonColors}
                value={currentOutlineHex}
                onChange={hex => {
                  applyOutlinePatch({ colorRgb: hex });
                  setPopup(undefined);
                }}
              />
            </fieldset>
            <fieldset>
              <legend>Standard Colors</legend>
              <ColorPalette
                colors={standards}
                value={currentOutlineHex}
                onChange={hex => {
                  applyOutlinePatch({ colorRgb: hex });
                  setPopup(undefined);
                }}
              />
            </fieldset>
            {!isInkSelected && (
              <button
                type="button"
                className="ribbon-palette-action"
                onClick={() => {
                  onUpdateShapeStyle({ outline: null });
                  setPopup(undefined);
                }}
              >
                No Outline
              </button>
            )}
            <button
              type="button"
              className="ribbon-palette-action"
              onClick={() => {
                setPopup(undefined);
                setCustomColorTarget('outline');
              }}
            >
              More Outline Colors…
            </button>
            <div className="ribbon-flyout-divider">
              <button
                ref={el => { outlineSubTriggers.current.weight = el; }}
                type="button"
                className="ribbon-palette-action chart-outline-subtrigger"
                aria-haspopup="menu"
                aria-expanded={outlineSub === 'weight'}
                onMouseEnter={() => setOutlineSub('weight')}
                onClick={() => setOutlineSub('weight')}
              >
                <span className="effect-cat-icon" aria-hidden="true"><OutlineSubMenuIcon kind="weight" /></span>
                <span>Weight</span>
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
              <button
                ref={el => { outlineSubTriggers.current.sketched = el; }}
                type="button"
                className="ribbon-palette-action chart-outline-subtrigger"
                disabled={!canSketchOutline}
                aria-haspopup="menu"
                aria-expanded={canSketchOutline && outlineSub === 'sketched'}
                onMouseEnter={() => { if (canSketchOutline) setOutlineSub('sketched'); else setOutlineSub(undefined); }}
                onClick={() => { if (canSketchOutline) setOutlineSub('sketched'); }}
              >
                <span className="effect-cat-icon" aria-hidden="true"><OutlineSubMenuIcon kind="sketched" /></span>
                <span>Sketched</span>
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
              <button
                ref={el => { outlineSubTriggers.current.dashes = el; }}
                type="button"
                className="ribbon-palette-action chart-outline-subtrigger"
                aria-haspopup="menu"
                aria-expanded={outlineSub === 'dashes'}
                onMouseEnter={() => setOutlineSub('dashes')}
                onClick={() => setOutlineSub('dashes')}
              >
                <span className="effect-cat-icon" aria-hidden="true"><OutlineSubMenuIcon kind="dashes" /></span>
                <span>Dashes</span>
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
              <button
                ref={el => { outlineSubTriggers.current.arrows = el; }}
                type="button"
                className="ribbon-palette-action chart-outline-subtrigger"
                disabled={!canArrowOutline}
                aria-haspopup="menu"
                aria-expanded={canArrowOutline && outlineSub === 'arrows'}
                onMouseEnter={() => { if (canArrowOutline) setOutlineSub('arrows'); else setOutlineSub(undefined); }}
                onClick={() => { if (canArrowOutline) setOutlineSub('arrows'); }}
              >
                <span className="effect-cat-icon" aria-hidden="true"><OutlineSubMenuIcon kind="arrows" /></span>
                <span>Arrows</span>
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            </div>
          </div>
          {outlineSub && (
            <div
              ref={popupSubMenuRef}
              role="menu"
              aria-label={`Shape Outline ${outlineSub}`}
              className="ribbon-flyout chart-outline-submenu"
              onPointerDown={event => event.stopPropagation()}
            >
              {outlineSub === 'weight'
                ? outlineWeights.map(w => (
                  <button
                    key={w.pt}
                    type="button"
                    role="menuitemradio"
                    aria-checked={Math.abs(currentOutlineWidth - w.pt) < 0.05}
                    onClick={() => {
                      applyOutlinePatch({ width: w.pt });
                      setPopup(undefined);
                    }}
                  >
                    <span className="chart-weight-label">{w.label}</span>
                    <svg width="90" height="12" viewBox="0 0 90 12" aria-hidden="true">
                      <line x1="2" y1="6" x2="88" y2="6" stroke="currentColor" strokeWidth={Math.max(0.5, Math.min(6, w.pt))} />
                    </svg>
                  </button>
                ))
                : outlineSub === 'sketched'
                  ? outlineSketches.map(sk => (
                    <button
                      key={sk.id}
                      type="button"
                      role="menuitemradio"
                      aria-checked={currentOutlineSketch === sk.id}
                      aria-label={sk.label}
                      title={sk.label}
                      onClick={() => {
                        applyOutlinePatch({ sketch: sk.id });
                        setPopup(undefined);
                      }}
                    >
                      <svg width="110" height="16" viewBox="0 0 110 16" aria-hidden="true">
                        <path
                          d={sk.pathD}
                          fill="none"
                          stroke="currentColor"
                          strokeWidth="1.8"
                          strokeLinecap="round"
                        />
                      </svg>
                    </button>
                  ))
                  : outlineSub === 'dashes'
                    ? outlineDashes.map(d => (
                      <button
                        key={d.id}
                        type="button"
                        role="menuitemradio"
                        aria-checked={currentOutlineDash === d.id}
                        aria-label={d.label}
                        onClick={() => {
                          applyOutlinePatch({ dash: d.id });
                          setPopup(undefined);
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
                    ))
                    : connectorArrowOptions.map(opt => {
                      const currentStart = activeConnector?.startArrow ?? 'none';
                      const currentEnd = activeConnector?.endArrow ?? 'none';
                      const checked = currentStart === opt.startArrow && currentEnd === opt.endArrow;
                      return (
                        <button
                          key={opt.label}
                          type="button"
                          role="menuitemradio"
                          aria-checked={checked}
                          aria-label={opt.label}
                          title={opt.label}
                          onClick={() => {
                            onUpdateConnector({ startArrow: opt.startArrow, endArrow: opt.endArrow });
                            setPopup(undefined);
                          }}
                        >
                          <ArrowOptionPreviewSvg startArrow={opt.startArrow} endArrow={opt.endArrow} />
                        </button>
                      );
                    })}
            </div>
          )}
        </>,
        document.body,
      )}

      {popup === 'wordArtMore' && createPortal(
        <div
          ref={popupMenuRef}
          id={popupMenuId}
          role="menu"
          aria-label="All WordArt Styles"
          className="ribbon-flyout ribbon-palette"
          onPointerDown={event => event.stopPropagation()}
        >
          <div className="picture-thumb-grid cols-3">
            {wordArtPresets.map(wa => (
              <button
                key={wa.id}
                type="button"
                role="menuitem"
                aria-label={wa.label}
                title={wa.label}
                className="wordart-style-card"
                onClick={() => {
                  onUpdateShapeStyle({ textStyle: wa.textStyle });
                  setPopup(undefined);
                }}
              >
                <span
                  className="wordart-style-sample"
                  style={{
                    color: `#${wa.textStyle.colorRgb ?? 'FFFFFF'}`,
                    WebkitTextStroke: wa.textStyle.outlineColorRgb ? `1px #${wa.textStyle.outlineColorRgb}` : undefined,
                    textShadow: wa.textStyle.shadow === 'glow' && wa.textStyle.glowColorRgb
                      ? `0 0 6px #${wa.textStyle.glowColorRgb}`
                      : wa.textStyle.shadow === 'drop'
                        ? '1px 2px 2px rgba(0,0,0,0.45)'
                        : undefined,
                  }}
                >
                  A
                </span>
              </button>
            ))}
          </div>
        </div>,
        document.body,
      )}

      {(popup === 'textFill' || popup === 'textOutline') && createPortal(
        <div
          ref={popupMenuRef}
          id={popupMenuId}
          role="menu"
          aria-label={popup === 'textFill' ? 'Text Fill' : 'Text Outline'}
          className="ribbon-flyout ribbon-palette chart-shape-palette"
          onPointerDown={event => event.stopPropagation()}
        >
          <fieldset className="ribbon-theme-colors">
            <legend>Theme Colors</legend>
            <ColorPalette
              colors={ribbonColors}
              value={popup === 'textFill' ? currentTextFillHex : currentTextOutlineHex}
              onChange={hex => {
                onUpdateShapeStyle({
                  textStyle: popup === 'textFill' ? { colorRgb: hex } : { outlineColorRgb: hex },
                });
                setPopup(undefined);
              }}
            />
          </fieldset>
          <fieldset>
            <legend>Standard Colors</legend>
            <ColorPalette
              colors={standards}
              value={popup === 'textFill' ? currentTextFillHex : currentTextOutlineHex}
              onChange={hex => {
                onUpdateShapeStyle({
                  textStyle: popup === 'textFill' ? { colorRgb: hex } : { outlineColorRgb: hex },
                });
                setPopup(undefined);
              }}
            />
          </fieldset>
          {popup === 'textOutline' && (
            <button
              type="button"
              className="ribbon-palette-action"
              onClick={() => {
                onUpdateShapeStyle({ textStyle: { outlineColorRgb: undefined } });
                setPopup(undefined);
              }}
            >
              No Outline
            </button>
          )}
          <button
            type="button"
            className="ribbon-palette-action"
            onClick={() => {
              const target = popup;
              setPopup(undefined);
              setCustomColorTarget(target);
            }}
          >
            {popup === 'textFill' ? 'More Fill Colors…' : 'More Outline Colors…'}
          </button>
        </div>,
        document.body,
      )}

      {customColorTarget && (
        <ColorPickerDialog
          label={
            customColorTarget === 'fill'
              ? 'More Fill Colors'
              : customColorTarget === 'outline'
                ? 'More Outline Colors'
                : customColorTarget === 'textFill'
                  ? 'More Text Fill Colors'
                  : 'More Text Outline Colors'
          }
          value={
            customColorTarget === 'fill'
              ? currentFillHex
              : customColorTarget === 'outline'
                ? currentOutlineHex
                : customColorTarget === 'textFill'
                  ? currentTextFillHex
                  : currentTextOutlineHex
          }
          automatic
          ribbon
          customOnly
          recentColors={recentCustomColors}
          onClose={() => setCustomColorTarget(undefined)}
          onChange={(hex, custom) => {
            if (hex && custom) setRecentCustomColors(c => [hex, ...c.filter(x => x !== hex)].slice(0, 8));
            if (customColorTarget === 'fill') {
              onUpdateShapeStyle({ fill: hex ? { kind: 'solid', colorRgb: hex } : { kind: 'none' } });
            } else if (customColorTarget === 'outline') {
              if (hex) applyOutlinePatch({ colorRgb: hex });
              else onUpdateShapeStyle({ outline: null });
            } else if (customColorTarget === 'textFill') {
              onUpdateShapeStyle({ textStyle: { colorRgb: hex ?? 'FFFFFF' } });
            } else {
              onUpdateShapeStyle({ textStyle: { outlineColorRgb: hex } });
            }
            setCustomColorTarget(undefined);
          }}
        />
      )}
    </>
  );
}
