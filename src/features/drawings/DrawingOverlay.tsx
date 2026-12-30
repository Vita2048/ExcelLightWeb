import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type ChangeEvent,
  type CSSProperties,
  type KeyboardEvent,
  type PointerEvent,
} from 'react';
import { createPortal } from 'react-dom';
import { applyColorTransparency } from '../formatting/ColorControl';
import { ShapeTextMiniToolbar } from './ShapeTextMiniToolbar';
import { buildTextEffectStyles } from './text-effects';
import { renderWarpedTextToCanvas } from './text-warp-renderer';
import {
  hasTrue3dEffects,
  resolveEffective3d,
  type ConnectorObject,
  type ConnectorPoint,
  type DrawingFillStyle,
  type DrawingObject,
  type DrawingPlacement,
  type DrawingTextRun,
  type MediaAsset,
  type PictureCrop,
  type PictureEffects,
  type PictureObject,
  type ShapeCustomSubpath,
  type ShapeObject,
} from '../../core/drawing';
import { compute3dRenderPadding } from './drawing-3d-mesh';
import { renderDrawing3dToCanvas } from './drawing-3d-renderer';
import {
  buildConnectorSvgPath,
  buildShapeSvgPaths,
  buildSvgPathsFromCustomPaths,
  extractCustomPathsFromPreset,
  getConnectorAdjustmentHandle,
  getShapeAdjustmentHandles,
  moveCustomPathVertex,
  normalizeConnectorEndpoints,
  rotateDeltaToLocal,
  rotateDeltaToWorld,
  rotatedResizeCursor,
  snapConnectorAngle,
  updateConnectorAdjustmentFromPoint,
  updateShapeAdjustmentsFromPoint,
  type ConnectorArrowHead,
  type ShapePreset,
} from '../../core/shape-geometry';
import {
  applyStyleToTextRange,
  clearRunKeysForWholeShapePatch,
  getEffectiveStyleAtRange,
  stepFontSizeInTextRange,
  stepWholeShapeFontSize,
  updateTextPreservingRuns,
} from '../../core/shape-text-runs';
import {
  buildTextRunSpanStyle,
  renderRunsIntoEditorDom,
} from './shape-text-editor-dom';
import {
  readEditorPlainText,
  readEditorSelectionOffsets,
  restoreEditorSelectionOffsets,
} from '../shared/contenteditable-selection';
import { resolveGradientStops, shapeTexturePresets } from './shape-fills';
import { getShapeSvgFilterSpec, type ShapeSvgFilterSpec } from './shape-svg-effects';
import type { CellExtent, Coordinate, DocumentId } from '../../core/workbook';
import type {
  ConnectorPatch,
  DrawingReorderAction,
  PictureStylePatch,
  ShapeStylePatch,
} from '../../application/drawing-commands';
import {
  drawingLogicalRect,
  drawingPlacementFromRect,
  drawingScreenRect,
  logicalPoint,
  type FigureRect,
} from '../../grid/figure-geometry';
import { clamp, type GridAxis } from '../../grid/grid-geometry';
import { positionRibbonPopup } from '../shell/RibbonFlyout';
import { dashArrayFor } from '../charts/chart-chrome';
import {
  BringForwardIcon,
  BringToFrontIcon,
  SendBackwardIcon,
  SendToBackIcon,
} from '../charts/chart-ribbon-icons';
import { buildPictureVisualStyles } from './picture-effects';
import type { FormatPictureCategory, FormatPictureSection } from './FormatPicturePane';
import type { FormatShapeCategory, FormatShapeSection } from './FormatShapePane';

function PictureArtisticSvgFilters() {
  return (
    <svg width="0" height="0" style={{ position: 'absolute', pointerEvents: 'none' }} aria-hidden="true">
      <defs>
        <filter id="pic-fx-sharpen-25">
          <feConvolveMatrix order="3" kernelMatrix="0 -0.5 0 -0.5 3 -0.5 0 -0.5 0" preserveAlpha="true" />
        </filter>
        <filter id="pic-fx-sharpen-50">
          <feConvolveMatrix order="3" kernelMatrix="0 -1 0 -1 5 -1 0 -1 0" preserveAlpha="true" />
        </filter>
        <filter id="pic-fx-pencil-gray">
          <feColorMatrix type="saturate" values="0" />
          <feConvolveMatrix order="3" kernelMatrix="-1 -1 -1 -1 9 -1 -1 -1 -1" preserveAlpha="true" />
        </filter>
        <filter id="pic-fx-paint">
          <feMorphology operator="dilate" radius="1.4" />
        </filter>
        <filter id="pic-fx-mosaic">
          <feFlood x="2" y="2" height="2" width="2" />
          <feComposite width="6" height="6" />
          <feTile result="a" />
          <feComposite in="SourceGraphic" in2="a" operator="in" />
          <feMorphology operator="dilate" radius="2" />
        </filter>
        <filter id="pic-fx-glass">
          <feTurbulence type="fractalNoise" baseFrequency="0.06" numOctaves="2" result="noise" />
          <feDisplacementMap in="SourceGraphic" in2="noise" scale="8" />
        </filter>
        <filter id="pic-fx-cutout">
          <feComponentTransfer>
            <feFuncR type="discrete" tableValues="0 0.35 0.7 1" />
            <feFuncG type="discrete" tableValues="0 0.35 0.7 1" />
            <feFuncB type="discrete" tableValues="0 0.35 0.7 1" />
          </feComponentTransfer>
        </filter>
        <filter id="pic-fx-glow-edges">
          <feConvolveMatrix order="3" kernelMatrix="-1 -1 -1 -1 8 -1 -1 -1 -1" preserveAlpha="true" />
        </filter>
      </defs>
    </svg>
  );
}

function ShapeFilterElement({ id, spec }: { readonly id: string; readonly spec: ShapeSvgFilterSpec }) {
  const bevel = spec.bevel;
  const outer = spec.outerShadow;
  const inner = spec.innerShadow;
  const glow = spec.glow;
  const softBlur = spec.softEdgeBlur;
  const sketch = spec.sketch;
  const hasSoftBlur = softBlur !== undefined && softBlur > 0;

  return (
    <filter id={id} x="-40%" y="-40%" width="180%" height="180%" colorInterpolationFilters="sRGB">
      {bevel ? (
        <>
          <feGaussianBlur in="SourceAlpha" stdDeviation={bevel.stdDeviation} result="bevBlur" />
          <feSpecularLighting
            in="bevBlur"
            surfaceScale={bevel.surfaceScale}
            specularConstant={bevel.specularConstant}
            specularExponent={bevel.specularExponent}
            lightingColor="#ffffff"
            result="bevSpec"
          >
            <feDistantLight azimuth={bevel.azimuth} elevation={bevel.elevation} />
          </feSpecularLighting>
          <feComposite in="bevSpec" in2="SourceAlpha" operator="in" result="bevHighlight" />
          <feSpecularLighting
            in="bevBlur"
            surfaceScale={bevel.surfaceScale}
            specularConstant={0.62}
            specularExponent={14}
            lightingColor="#ffffff"
            result="bevDarkLight"
          >
            <feDistantLight azimuth={(bevel.azimuth + 180) % 360} elevation={Math.max(16, bevel.elevation - 8)} />
          </feSpecularLighting>
          <feColorMatrix
            in="bevDarkLight"
            type="matrix"
            values="0 0 0 0 0  0 0 0 0 0  0 0 0 0 0  0 0 0 0.34 0"
            result="bevDarkTinted"
          />
          <feComposite in="bevDarkTinted" in2="SourceAlpha" operator="in" result="bevDarkClip" />
          <feComposite in="SourceGraphic" in2="bevHighlight" operator="arithmetic" k1="0" k2="1" k3="0.42" k4="0" result="bevLit" />
          <feMerge result="bevPrimary">
            <feMergeNode in="bevLit" />
            <feMergeNode in="bevDarkClip" />
          </feMerge>
          {bevel.stepRadius ? (
            <>
              <feMorphology in="SourceAlpha" operator="erode" radius={bevel.stepRadius} result="bevStepAlpha" />
              <feGaussianBlur in="bevStepAlpha" stdDeviation="1.1" result="bevStepBlur" />
              <feSpecularLighting
                in="bevStepBlur"
                surfaceScale={bevel.surfaceScale}
                specularConstant={0.9}
                specularExponent={22}
                lightingColor="#ffffff"
                result="bevStepSpec"
              >
                <feDistantLight azimuth={bevel.azimuth} elevation={bevel.elevation} />
              </feSpecularLighting>
              <feComposite in="bevStepSpec" in2="bevStepAlpha" operator="in" result="bevStepHi" />
              <feSpecularLighting
                in="bevStepBlur"
                surfaceScale={bevel.surfaceScale}
                specularConstant={0.75}
                specularExponent={16}
                lightingColor="#ffffff"
                result="bevStepDarkRaw"
              >
                <feDistantLight azimuth={(bevel.azimuth + 180) % 360} elevation={Math.max(16, bevel.elevation - 8)} />
              </feSpecularLighting>
              <feColorMatrix
                in="bevStepDarkRaw"
                type="matrix"
                values="0 0 0 0 0  0 0 0 0 0  0 0 0 0 0  0 0 0 0.46 0"
                result="bevStepDarkTinted"
              />
              <feComposite in="bevStepDarkTinted" in2="SourceAlpha" operator="in" result="bevStepDark" />
              <feComposite in="bevPrimary" in2="bevStepHi" operator="arithmetic" k1="0" k2="1" k3="0.45" k4="0" result="bevStepLit" />
              <feMerge result="bevBase">
                <feMergeNode in="bevStepLit" />
                <feMergeNode in="bevStepDark" />
              </feMerge>
            </>
          ) : (
            <feOffset in="bevPrimary" dx="0" dy="0" result="bevBase" />
          )}
        </>
      ) : (
        <feOffset in="SourceGraphic" dx="0" dy="0" result="bevBase" />
      )}

      {inner ? (
        <>
          <feComponentTransfer in="SourceAlpha" result="inAlpha">
            <feFuncA type="table" tableValues="1 0" />
          </feComponentTransfer>
          <feGaussianBlur in="inAlpha" stdDeviation={inner.stdDeviation} result="inBlur" />
          <feOffset in="inBlur" dx={inner.dx} dy={inner.dy} result="inOffset" />
          <feFlood floodColor="#000000" floodOpacity={inner.opacity} result="inFlood" />
          <feComposite in="inFlood" in2="inOffset" operator="in" result="inShadow" />
          <feComposite in="inShadow" in2="SourceAlpha" operator="in" result="inShadowClip" />
          <feMerge result="withInner">
            <feMergeNode in="bevBase" />
            <feMergeNode in="inShadowClip" />
          </feMerge>
        </>
      ) : (
        <feOffset in="bevBase" dx="0" dy="0" result="withInner" />
      )}

      {glow ? (
        <>
          <feGaussianBlur in="SourceAlpha" stdDeviation={glow.stdDeviation} result="glowBlur" />
          <feFlood floodColor={`#${glow.colorRgb}`} floodOpacity="0.92" result="glowFlood" />
          <feComposite in="glowFlood" in2="glowBlur" operator="in" result="glowImg" />
        </>
      ) : null}

      {outer ? (
        <>
          <feGaussianBlur in="SourceAlpha" stdDeviation={outer.stdDeviation} result="outBlur" />
          <feOffset in="outBlur" dx={outer.dx} dy={outer.dy} result="outOffset" />
          <feComponentTransfer in="outOffset" result="outShadow">
            <feFuncA type="linear" slope={outer.opacity} />
          </feComponentTransfer>
        </>
      ) : null}

      <feMerge result="merged">
        {outer && <feMergeNode in="outShadow" />}
        {glow && <feMergeNode in="glowImg" />}
        <feMergeNode in="withInner" />
      </feMerge>

      {hasSoftBlur ? (
        <feGaussianBlur in="merged" stdDeviation={softBlur} result="afterSoft" />
      ) : null}

      {sketch ? (
        <>
          <feTurbulence type="fractalNoise" baseFrequency={sketch.baseFrequency} numOctaves={sketch.numOctaves} seed="7" result="sketchNoise" />
          <feDisplacementMap in={hasSoftBlur ? 'afterSoft' : 'merged'} in2="sketchNoise" scale={sketch.scale} xChannelSelector="R" yChannelSelector="G" />
        </>
      ) : null}
    </filter>
  );
}

function Drawing3dCanvas({
  width,
  height,
  svgPaths,
  effects,
  baseColorRgb,
  outlineColorRgb,
  outlineWidthPx,
  opacity,
  asset,
}: {
  readonly width: number;
  readonly height: number;
  readonly svgPaths: readonly string[];
  readonly effects: PictureEffects;
  readonly baseColorRgb?: string;
  readonly outlineColorRgb?: string;
  readonly outlineWidthPx?: number;
  readonly opacity?: number;
  readonly asset?: MediaAsset | undefined;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const [backend, setBackend] = useState<'webgl2' | 'canvas2d'>('canvas2d');
  const [loadedImg, setLoadedImg] = useState<HTMLImageElement | undefined>(undefined);
  const pad = compute3dRenderPadding(width, height, resolveEffective3d(effects));
  const pathsKey = svgPaths.join('|');
  const fxKey = JSON.stringify(effects);

  const dropShadows: string[] = [];
  if (effects.glow && effects.glow.size > 0) {
    dropShadows.push(`drop-shadow(0 0 ${Math.max(2, Math.round(effects.glow.size * 0.75))}px #${effects.glow.colorRgb})`);
  }
  if (effects.shadow && effects.shadow.startsWith('outer-')) {
    dropShadows.push('drop-shadow(4px 4px 6px rgba(0,0,0,0.45))');
  }
  const canvasFilter = dropShadows.length > 0 ? dropShadows.join(' ') : undefined;

  useEffect(() => {
    if (!asset) {
      setLoadedImg(undefined);
      return;
    }
    let cancelled = false;
    const img = new Image();
    img.onload = () => {
      if (!cancelled) setLoadedImg(img);
    };
    img.onerror = () => {
      if (!cancelled) setLoadedImg(undefined);
    };
    img.src = `data:${asset.mimeType};base64,${asset.dataBase64}`;
    return () => {
      cancelled = true;
    };
  }, [asset?.id, asset?.mimeType, asset?.dataBase64]);

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    const result = renderDrawing3dToCanvas(canvas, {
      width,
      height,
      svgPaths,
      effects,
      ...(baseColorRgb !== undefined ? { baseColorRgb } : {}),
      ...(outlineColorRgb !== undefined ? { outlineColorRgb } : {}),
      ...(outlineWidthPx !== undefined ? { outlineWidthPx } : {}),
      ...(opacity !== undefined ? { opacity } : {}),
      ...(loadedImg ? { frontImage: loadedImg } : {}),
    });
    setBackend(result.backend);
  }, [width, height, pathsKey, fxKey, baseColorRgb, outlineColorRgb, outlineWidthPx, opacity, loadedImg]);

  return (
    <canvas
      ref={canvasRef}
      className="drawing-3d-canvas"
      data-drawing-3d="active"
      data-drawing-3d-backend={backend}
      aria-hidden="true"
      style={{
        position: 'absolute',
        left: -pad,
        top: -pad,
        width: width + pad * 2,
        height: height + pad * 2,
        pointerEvents: 'none',
        ...(canvasFilter ? { filter: canvasFilter } : {}),
      }}
    />
  );
}

function ShapeWarpedTextCanvas({
  width,
  height,
  presetId,
  text,
  textStyle,
  textRuns,
  scale,
}: {
  readonly width: number;
  readonly height: number;
  readonly presetId: string;
  readonly text: string;
  readonly textStyle: ShapeObject['textStyle'];
  readonly textRuns: readonly DrawingTextRun[] | undefined;
  readonly scale: number;
}) {
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const styleKey = JSON.stringify(textStyle ?? null);
  const runsKey = JSON.stringify(textRuns ?? null);

  useLayoutEffect(() => {
    const canvas = canvasRef.current;
    if (!canvas) return;
    renderWarpedTextToCanvas(canvas, {
      width,
      height,
      presetId,
      text,
      textStyle,
      textRuns,
      scale,
    });
  }, [width, height, presetId, text, styleKey, runsKey, scale]);

  return (
    <canvas
      ref={canvasRef}
      className="drawing-shape-text-warp-canvas"
      data-text-transform={presetId}
      aria-hidden="true"
      style={{
        width: '100%',
        height: '100%',
        display: 'block',
        pointerEvents: 'none',
      }}
    />
  );
}

function ShapeSvgFilterDefs({ id, spec }: { readonly id: string; readonly spec: ShapeSvgFilterSpec }) {
  return (
    <defs>
      <ShapeFilterElement id={id} spec={spec} />
    </defs>
  );
}

function ShapeFillDefs({ id, fill, media }: {
  readonly id: string;
  readonly fill: DrawingFillStyle;
  readonly media?: MediaAsset | undefined;
}) {
  if (fill.kind === 'gradient') {
    const { preset, startColor, midColor, endColor } = resolveGradientStops(fill.colorRgb, fill.gradientVariant);
    if (preset.kind === 'radial') {
      const cx = preset.cx ?? '50%';
      const cy = preset.cy ?? '50%';
      return (
        <defs>
          <radialGradient id={id} cx={cx} cy={cy} r={cx === '50%' && cy === '50%' ? '60%' : '85%'}>
            <stop offset="0%" stopColor={startColor} />
            <stop offset="55%" stopColor={midColor} />
            <stop offset="100%" stopColor={endColor} />
          </radialGradient>
        </defs>
      );
    }
    return (
      <defs>
        <linearGradient id={id} x1={preset.x1} y1={preset.y1} x2={preset.x2} y2={preset.y2}>
          <stop offset="0%" stopColor={startColor} />
          <stop offset="50%" stopColor={midColor} />
          <stop offset="100%" stopColor={endColor} />
        </linearGradient>
      </defs>
    );
  }
  if (fill.kind === 'texture') {
    const tex = shapeTexturePresets.find(t => t.id === fill.textureId) ?? shapeTexturePresets[0]!;
    return (
      <defs>
        <pattern id={id} width="24" height="24" patternUnits="userSpaceOnUse">
          <rect width="24" height="24" fill={tex.baseHex} />
          {tex.motif === 'weave' && (
            <>
              <path d="M0 4 H24 M0 12 H24 M0 20 H24" stroke={tex.accentHex} strokeWidth="1.2" opacity="0.5" />
              <path d="M4 0 V24 M12 0 V24 M20 0 V24" stroke={tex.highlightHex} strokeWidth="1" opacity="0.45" />
            </>
          )}
          {tex.motif === 'wood' && (
            <>
              <path d="M0 5 Q8 2 16 5 T24 5" fill="none" stroke={tex.accentHex} strokeWidth="2.2" opacity="0.65" />
              <path d="M0 14 Q10 17 18 13 T24 14" fill="none" stroke={tex.highlightHex} strokeWidth="1.4" opacity="0.55" />
              <path d="M0 21 Q6 19 14 22 T24 21" fill="none" stroke={tex.accentHex} strokeWidth="1.8" opacity="0.6" />
            </>
          )}
          {tex.motif === 'drops' && (
            <>
              <circle cx="6" cy="7" r="3.2" fill={tex.accentHex} opacity="0.5" />
              <circle cx="5.2" cy="6" r="1" fill={tex.highlightHex} opacity="0.85" />
              <circle cx="17" cy="17" r="4" fill={tex.accentHex} opacity="0.45" />
              <circle cx="15.8" cy="15.8" r="1.2" fill={tex.highlightHex} opacity="0.85" />
            </>
          )}
          {tex.motif === 'stone' && (
            <>
              <path d="M0 10 L10 4 L19 13 L24 8" fill="none" stroke={tex.highlightHex} strokeWidth="1.8" opacity="0.55" />
              <path d="M2 22 L14 15 L22 23" fill="none" stroke={tex.accentHex} strokeWidth="1.5" opacity="0.6" />
            </>
          )}
          {tex.motif === 'cork' && (
            <>
              <rect x="2" y="3" width="4" height="3" fill={tex.accentHex} opacity="0.65" />
              <rect x="13" y="5" width="5" height="4" fill={tex.highlightHex} opacity="0.55" />
              <rect x="7" y="14" width="6" height="4" fill={tex.accentHex} opacity="0.6" />
              <rect x="18" y="17" width="4" height="4" fill={tex.highlightHex} opacity="0.5" />
            </>
          )}
          {tex.motif === 'paper' && (
            <>
              <path d="M0 8 L9 3 L16 12 L24 6" fill="none" stroke={tex.accentHex} strokeWidth="1.4" opacity="0.45" />
              <path d="M3 20 L12 14 L21 21" fill="none" stroke={tex.highlightHex} strokeWidth="1.2" opacity="0.55" />
            </>
          )}
        </pattern>
      </defs>
    );
  }
  if (fill.kind === 'picture' && media) {
    return (
      <defs>
        <pattern id={id} width="100%" height="100%" patternContentUnits="objectBoundingBox">
          <image
            href={`data:${media.mimeType};base64,${media.dataBase64}`}
            width="1"
            height="1"
            preserveAspectRatio="xMidYMid slice"
          />
        </pattern>
      </defs>
    );
  }
  return null;
}

type DrawingEdge = 'left' | 'top' | 'right' | 'bottom' | 'top-left' | 'top-right' | 'bottom-right' | 'bottom-left';
const drawingEdges: readonly DrawingEdge[] = [
  'top-left', 'top', 'top-right', 'right', 'bottom-right', 'bottom', 'bottom-left', 'left',
];

type DrawingDragState =
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'move' | 'resize' | 'crop';
      readonly groupMove?: boolean;
      readonly edge?: DrawingEdge;
      readonly start: { readonly x: number; readonly y: number };
      readonly initialRect: FigureRect;
      readonly multiInitialRects?: ReadonlyMap<DocumentId, FigureRect>;
      readonly initialCrop: PictureCrop;
      readonly lockAspect: boolean;
      readonly rotation: number;
    }
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'rotate';
      readonly center: { readonly x: number; readonly y: number };
      readonly initialRotation: number;
    }
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'connectorEndpoint';
      readonly endpoint: 'start' | 'end';
      readonly fixedLogical: { readonly x: number; readonly y: number };
      readonly initialOther: { readonly x: number; readonly y: number };
    }
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'adjustShape';
      readonly key: string;
      readonly preset: ShapePreset;
      readonly centerClient: { readonly x: number; readonly y: number };
      readonly width: number;
      readonly height: number;
      readonly rotation: number;
      readonly initialAdjustments: Readonly<Record<string, number>>;
    }
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'adjustConnector';
      readonly routing: 'straight' | 'elbow' | 'curved';
      readonly x1: number;
      readonly y1: number;
      readonly x2: number;
      readonly y2: number;
      readonly initialAdjustments: Readonly<Record<string, number>>;
    }
  | {
      readonly pointerId: number;
      readonly drawingId: DocumentId;
      readonly mode: 'editPoint';
      readonly subIndex: number;
      readonly pointIndex: number;
      readonly centerClient: { readonly x: number; readonly y: number };
      readonly width: number;
      readonly height: number;
      readonly rotation: number;
      readonly initialPaths: readonly ShapeCustomSubpath[];
    }
  | {
      readonly pointerId: number;
      readonly mode: 'groupRotate';
      readonly centerClient: { readonly x: number; readonly y: number };
      readonly centerLogical: { readonly x: number; readonly y: number };
      readonly members: readonly {
        readonly id: DocumentId;
        readonly rect: FigureRect;
        readonly initialRotation: number;
      }[];
    };

function snapToOtherEdges(
  value: number,
  size: number,
  candidates: readonly { readonly start: number; readonly end: number }[],
  threshold = 6,
): number {
  let bestDist = threshold;
  let snapped = value;
  for (const target of candidates) {
    for (const candidateVal of [target.start, target.end]) {
      const dStart = Math.abs(value - candidateVal);
      if (dStart < bestDist) {
        bestDist = dStart;
        snapped = candidateVal;
      }
      const dEnd = Math.abs(value + size - candidateVal);
      if (dEnd < bestDist) {
        bestDist = dEnd;
        snapped = candidateVal - size;
      }
    }
  }
  return snapped;
}

export type DrawingContextIconKind =
  | 'cut'
  | 'copy'
  | 'paste'
  | 'editText'
  | 'editPoints'
  | 'inCell'
  | 'change'
  | 'group'
  | 'regroup'
  | 'ungroup'
  | 'bringToFront'
  | 'bringForward'
  | 'sendToBack'
  | 'sendBackward'
  | 'link'
  | 'openLink'
  | 'removeLink'
  | 'save'
  | 'altText'
  | 'size'
  | 'format'
  | 'delete';

export function DrawingContextIcon({ kind }: { readonly kind: DrawingContextIconKind }) {
  if (kind === 'bringToFront') return <BringToFrontIcon size={16} />;
  if (kind === 'bringForward') return <BringForwardIcon size={16} />;
  if (kind === 'sendToBack') return <SendToBackIcon size={16} />;
  if (kind === 'sendBackward') return <SendBackwardIcon size={16} />;

  return (
    <svg className="ribbon-glyph" width={16} height={16} viewBox="0 0 24 24" aria-hidden="true">
      {kind === 'cut' && (
        <path d="M6 6 L18 18 M18 6 L6 18 M6 19 A2 2 0 1 0 6 15 A2 2 0 1 0 6 19 M18 19 A2 2 0 1 0 18 15 A2 2 0 1 0 18 19" fill="none" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
      )}
      {kind === 'copy' && (
        <>
          <rect x="8" y="8" width="11" height="12" rx="1.2" fill="none" stroke="currentColor" strokeWidth="1.5" />
          <path d="M5 15 V5 H15" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
        </>
      )}
      {kind === 'paste' && (
        <>
          <rect x="5" y="6" width="14" height="15" rx="1.5" fill="none" stroke="currentColor" strokeWidth="1.5" />
          <rect x="9" y="3" width="6" height="4" rx="1" fill="#4ea1ff" />
        </>
      )}
      {kind === 'editText' && (
        <>
          <rect x="3" y="4" width="18" height="16" rx="1.2" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <path d="M8 9 H16 M12 9 V16" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" />
        </>
      )}
      {kind === 'editPoints' && (
        <>
          <path d="M6 17 L9 6 L18 9 L15 18 Z" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinejoin="round" />
          <rect x="7" y="4" width="4" height="4" fill="#4ea1ff" />
          <rect x="16" y="7" width="4" height="4" fill="#4ea1ff" />
          <rect x="4" y="15" width="4" height="4" fill="#4ea1ff" />
        </>
      )}
      {kind === 'link' && (
        <>
          <path d="M10 14 L14 10" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" />
          <path d="M8 16 A3.8 3.8 0 0 1 8 10.5 L10 8.5 A3.8 3.8 0 0 1 15.5 8.5" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
          <path d="M16 8 A3.8 3.8 0 0 1 16 13.5 L14 15.5 A3.8 3.8 0 0 1 8.5 15.5" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
        </>
      )}
      {kind === 'openLink' && (
        <>
          <path d="M3 7 H9 L11 9 H21 V18 H3 Z" fill="none" stroke="currentColor" strokeWidth="1.4" strokeLinejoin="round" />
          <circle cx="15" cy="14" r="3.5" fill="none" stroke="#4ea1ff" strokeWidth="1.3" />
        </>
      )}
      {kind === 'removeLink' && (
        <>
          <path d="M8 15 A3.5 3.5 0 0 1 8 10 L10 8 A3.5 3.5 0 0 1 14 7.5" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
          <path d="M15 14 L19 18 M19 14 L15 18" stroke="#f87171" strokeWidth="1.7" strokeLinecap="round" />
        </>
      )}
      {kind === 'inCell' && (
        <>
          <rect x="3" y="4" width="18" height="16" fill="none" stroke="#9aa3b2" strokeWidth="1.4" />
          <rect x="6" y="7" width="12" height="10" fill="#1b3a5c" stroke="#4ea1ff" strokeWidth="1.3" />
          <path d="M7.5 15.5 L11 11.5 L13.5 14 L16 12 V15.5 Z" fill="#4ea1ff" />
        </>
      )}
      {kind === 'change' && (
        <>
          <rect x="3" y="4" width="14" height="12" rx="1.2" fill="#18202c" stroke="currentColor" strokeWidth="1.4" />
          <path d="M5 14 L9 10 L12 12.5 L15 9.5 V14 Z" fill="#4ea1ff" />
          <path d="M19 14 A4.5 4.5 0 1 1 14 19 M19 11 V14 H16" fill="none" stroke="#6ee7b7" strokeWidth="1.5" strokeLinecap="round" />
        </>
      )}
      {kind === 'group' && (
        <>
          <rect x="4" y="4" width="9" height="9" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <rect x="11" y="11" width="9" height="9" fill="#2c3544" stroke="currentColor" strokeWidth="1.4" />
        </>
      )}
      {kind === 'regroup' && (
        <>
          <rect x="5" y="5" width="8" height="8" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <rect x="11" y="11" width="8" height="8" fill="#2c3544" stroke="currentColor" strokeWidth="1.4" />
          <path d="M3 10 A5 5 0 0 1 8 5" fill="none" stroke="#4ea1ff" strokeWidth="1.5" />
        </>
      )}
      {kind === 'ungroup' && (
        <>
          <rect x="3" y="3" width="8" height="8" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <rect x="13" y="13" width="8" height="8" fill="#2c3544" stroke="#4ea1ff" strokeWidth="1.4" />
        </>
      )}
      {kind === 'save' && (
        <>
          <path d="M4 4 H17 L20 7 V20 H4 Z" fill="none" stroke="currentColor" strokeWidth="1.5" />
          <rect x="7" y="4" width="8" height="5" fill="none" stroke="currentColor" strokeWidth="1.2" />
          <rect x="7" y="13" width="10" height="7" fill="none" stroke="#4ea1ff" strokeWidth="1.2" />
        </>
      )}
      {kind === 'altText' && (
        <>
          <rect x="3" y="5" width="18" height="14" rx="1.5" fill="none" stroke="currentColor" strokeWidth="1.4" />
          <path d="M6.5 10 H17.5 M6.5 14 H13.5" stroke="#4ea1ff" strokeWidth="1.6" strokeLinecap="round" />
        </>
      )}
      {kind === 'size' && (
        <>
          <rect x="7" y="7" width="12" height="12" fill="none" stroke="currentColor" strokeWidth="1.5" />
          <path d="M3 7 V19 M2 7 H4 M2 19 H4 M7 3 H19 M7 2 V4 M19 2 V4" stroke="#4ea1ff" strokeWidth="1.4" strokeLinecap="round" />
        </>
      )}
      {kind === 'format' && (
        <>
          <path d="M15 4 L20 9 L10 19 L5 19 L5 14 Z" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinejoin="round" />
          <path d="M12.5 6.5 L17.5 11.5" stroke="#4ea1ff" strokeWidth="1.5" />
        </>
      )}
      {kind === 'delete' && (
        <path d="M5 7 H19 M9 4 H15 M8 7 V19 H16 V7" fill="none" stroke="#f87171" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />
      )}
    </svg>
  );
}

function snapLogicalCoord(coord: number, axis: GridAxis, scaleValue: number): number {
  const track = axis.at(clamp(coord * scaleValue, 0, Math.max(0, axis.total - 1)));
  if (!track) return coord;
  const start = track.start / scaleValue;
  const end = (track.start + track.size) / scaleValue;
  return Math.abs(coord - start) <= Math.abs(coord - end) ? start : end;
}

function rotationAngleForEvent(
  center: { readonly x: number; readonly y: number },
  clientX: number,
  clientY: number,
  shiftKey: boolean,
): number {
  const raw = ((Math.atan2(clientY - center.y, clientX - center.x) * 180) / Math.PI + 90 + 360) % 360;
  const snapped = shiftKey ? Math.round(raw / 15) * 15 : Math.round(raw);
  return ((snapped % 360) + 360) % 360;
}

function savePictureAsFile(drawing: PictureObject, asset: MediaAsset) {
  const binary = atob(asset.dataBase64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  const blob = new Blob([bytes], { type: asset.mimeType });
  const ext = asset.mimeType === 'image/png'
    ? 'png'
    : asset.mimeType === 'image/jpeg'
      ? 'jpg'
      : asset.mimeType === 'image/webp'
        ? 'webp'
        : 'svg';
  const baseName = asset.fileName || `${drawing.name.replace(/[^\w.-]+/g, '_')}.${ext}`;
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = baseName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function CropHandleSvg({ edge }: { readonly edge: DrawingEdge }) {
  if (edge === 'top-left' || edge === 'top-right' || edge === 'bottom-right' || edge === 'bottom-left') {
    const rot = edge === 'top-left' ? 0 : edge === 'top-right' ? 90 : edge === 'bottom-right' ? 180 : 270;
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" style={{ transform: `rotate(${rot}deg)` }} aria-hidden="true">
        <path d="M2 13 V2 H13" fill="none" stroke="#d4d8df" strokeWidth="5.5" strokeLinecap="square" strokeLinejoin="miter" />
        <path d="M2 13 V2 H13" fill="none" stroke="#000000" strokeWidth="3.5" strokeLinecap="square" strokeLinejoin="miter" />
      </svg>
    );
  }
  const horizontal = edge === 'top' || edge === 'bottom';
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" aria-hidden="true">
      {horizontal ? (
        <rect x="1" y="5.5" width="14" height="5" fill="#000000" stroke="#d4d8df" strokeWidth="1" />
      ) : (
        <rect x="5.5" y="1" width="5" height="14" fill="#000000" stroke="#d4d8df" strokeWidth="1" />
      )}
    </svg>
  );
}

export function ConnectorArrowMarker({
  id,
  kind,
  color,
}: {
  readonly id: string;
  readonly kind: ConnectorArrowHead | undefined;
  readonly color: string;
}) {
  if (!kind || kind === 'none') return null;
  return (
    <marker
      id={id}
      viewBox="0 0 10 10"
      refX="8.5"
      refY="5"
      markerWidth="5.5"
      markerHeight="5.5"
      orient="auto-start-reverse"
      markerUnits="strokeWidth"
    >
      {kind === 'triangle' && <path d="M 1 1.5 L 9 5 L 1 8.5 Z" fill={color} />}
      {kind === 'stealth' && <path d="M 1 1.5 L 9 5 L 1 8.5 L 3 5 Z" fill={color} />}
      {kind === 'diamond' && <path d="M 1 5 L 5 1.5 L 9 5 L 5 8.5 Z" fill={color} />}
      {kind === 'oval' && <circle cx="5" cy="5" r="3.2" fill={color} />}
      {kind === 'open' && <path d="M 1.5 1.5 L 8.5 5 L 1.5 8.5" fill="none" stroke={color} strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" />}
    </marker>
  );
}

const emptyCrop: PictureCrop = { top: 0, right: 0, bottom: 0, left: 0 };

function normalizeCrop(crop?: PictureCrop): PictureCrop {
  return crop ?? emptyCrop;
}

function isZeroCrop(crop: PictureCrop): boolean {
  return crop.top < 0.002 && crop.right < 0.002 && crop.bottom < 0.002 && crop.left < 0.002;
}

export function DrawingOverlay({
  drawings,
  media,
  merges = [],
  activeCell,
  selectedDrawingIds = [],
  cropMode,
  editPointsDrawingId,
  onExitEditPoints,
  autoEditDrawingId,
  onConsumedAutoEdit,
  snapToGrid = false,
  snapToShape = false,
  canGroup = false,
  canRegroup = false,
  canUngroup = false,
  hasClipboardDrawing = false,
  suppressGroupFrame = false,
  drawingBoxOverrides,
  drawingRotationOverrides,
  rangePicking = false,
  rows,
  columns,
  scale,
  scrollX,
  scrollY,
  headerLeft,
  headerTop,
  scrollContainer,
  scrollOrigin,
  onSelectDrawing,
  onToggleCropMode,
  onUpdatePlacement,
  onUpdateDrawingsPlacement,
  onUpdateStyle,
  onUpdateShapeStyle,
  onUpdateShapeText,
  onShapeTextSelectionChange,
  onUpdateConnector,
  onResetPicture: _onResetPicture,
  onReorderDrawing,
  onSetPictureInCell,
  onChangePictureFile,
  onGroupDrawings,
  onRegroupDrawings,
  onUngroupDrawings,
  onCopyDrawing,
  onCutDrawing,
  onPasteDrawing,
  onDuplicateDrawing,
  onDeleteDrawing,
  onDeleteDrawings,
  onOpenAltText,
  onOpenFormatPane,
  onEditPoints,
  onOpenDrawingHyperlink,
  onActivateDrawingHyperlink,
  onRemoveDrawingHyperlink,
  onSetDefaultShape,
  onOpenFormatShapePane,
  onMixedContextMenu,
  onDragFloatingMove,
  onFocusGrid,
}: {
  readonly drawings: readonly DrawingObject[];
  readonly media: readonly MediaAsset[];
  readonly merges?: readonly CellExtent[];
  readonly activeCell?: Coordinate;
  readonly selectedDrawingIds?: readonly DocumentId[];
  readonly cropMode: boolean;
  readonly editPointsDrawingId?: DocumentId;
  readonly onExitEditPoints?: () => void;
  readonly autoEditDrawingId?: DocumentId;
  readonly onConsumedAutoEdit?: () => void;
  readonly snapToGrid?: boolean;
  readonly snapToShape?: boolean;
  readonly canGroup?: boolean;
  readonly canRegroup?: boolean;
  readonly canUngroup?: boolean;
  readonly hasClipboardDrawing?: boolean;
  readonly suppressGroupFrame?: boolean;
  readonly drawingBoxOverrides?: ReadonlyMap<DocumentId, FigureRect> | undefined;
  readonly drawingRotationOverrides?: ReadonlyMap<DocumentId, number> | undefined;
  readonly rangePicking?: boolean;
  readonly rows: GridAxis;
  readonly columns: GridAxis;
  readonly scale: number;
  readonly scrollX: number;
  readonly scrollY: number;
  readonly headerLeft: number;
  readonly headerTop: number;
  readonly scrollContainer: () => HTMLDivElement | null;
  readonly scrollOrigin: (node: HTMLDivElement) => { readonly x: number; readonly y: number };
  readonly onSelectDrawing: (drawingId: DocumentId | undefined, additive?: boolean) => void;
  readonly onToggleCropMode: (next?: boolean) => void;
  readonly onUpdatePlacement: (drawingId: DocumentId, patch: Partial<DrawingPlacement>) => void;
  readonly onUpdateDrawingsPlacement?: (updates: readonly { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[]) => void;
  readonly onUpdateStyle: (drawingId: DocumentId, patch: PictureStylePatch) => void;
  readonly onUpdateShapeStyle?: (drawingId: DocumentId, patch: ShapeStylePatch) => void;
  readonly onUpdateShapeText?: (drawingId: DocumentId, text: string) => void;
  readonly onShapeTextSelectionChange?: (selection: {
    readonly drawingId: DocumentId;
    readonly text: string;
    readonly start: number;
    readonly end: number;
  } | undefined) => void;
  readonly onUpdateConnector?: (drawingId: DocumentId, patch: ConnectorPatch) => void;
  readonly onResetPicture: (drawingId: DocumentId, resetSize?: boolean) => void;
  readonly onReorderDrawing: (drawingId: DocumentId, action: DrawingReorderAction) => void;
  readonly onSetPictureInCell: (drawingId: DocumentId, inCell: boolean) => void;
  readonly onChangePictureFile?: (drawingId: DocumentId, file: File) => void;
  readonly onGroupDrawings?: () => void;
  readonly onRegroupDrawings?: () => void;
  readonly onUngroupDrawings?: () => void;
  readonly onCopyDrawing: (drawingId: DocumentId) => void;
  readonly onCutDrawing: (drawingId: DocumentId) => void;
  readonly onPasteDrawing: () => void;
  readonly onDuplicateDrawing: (drawingId: DocumentId) => void;
  readonly onDeleteDrawing: (drawingId: DocumentId) => void;
  readonly onDeleteDrawings?: (drawingIds: readonly DocumentId[]) => void;
  readonly onOpenAltText: (drawingId: DocumentId) => void;
  readonly onOpenFormatPane?: (drawingId: DocumentId, category: FormatPictureCategory, section?: FormatPictureSection) => void;
  readonly onEditPoints?: (drawingId: DocumentId) => void;
  readonly onOpenDrawingHyperlink?: (drawingId: DocumentId) => void;
  readonly onActivateDrawingHyperlink?: (drawingId: DocumentId) => void;
  readonly onRemoveDrawingHyperlink?: (drawingId: DocumentId) => void;
  readonly onSetDefaultShape?: ((drawingId: DocumentId) => void) | undefined;
  readonly onOpenFormatShapePane?: (drawingId: DocumentId, category: FormatShapeCategory, section?: FormatShapeSection) => void;
  readonly onMixedContextMenu?: ((x: number, y: number) => void) | undefined;
  readonly onDragFloatingMove?: ((dx: number, dy: number, commit: boolean) => void) | undefined;
  readonly onFocusGrid: () => void;
}) {
  const dragRef = useRef<DrawingDragState | null>(null);
  const contextMenuRef = useRef<HTMLDivElement>(null);
  const contextSubmenuRef = useRef<HTMLDivElement>(null);
  const groupSubTriggerRef = useRef<HTMLButtonElement>(null);
  const bringSubTriggerRef = useRef<HTMLButtonElement>(null);
  const sendSubTriggerRef = useRef<HTMLButtonElement>(null);
  const submenuCloseTimerRef = useRef<number | undefined>(undefined);
  const changeInputRef = useRef<HTMLInputElement>(null);
  const changeTargetIdRef = useRef<DocumentId | undefined>(undefined);
  const shapeEditorRef = useRef<HTMLDivElement>(null);
  const drawingNodeRefs = useRef<Map<DocumentId, HTMLDivElement>>(new Map());
  const [boxDraft, setBoxDraft] = useState<{ readonly drawingId: DocumentId; readonly box: FigureRect } | undefined>(undefined);
  const [connectorDraft, setConnectorDraft] = useState<{
    readonly drawingId: DocumentId;
    readonly rect: FigureRect;
    readonly startPoint: ConnectorPoint;
    readonly endPoint: ConnectorPoint;
  } | undefined>(undefined);
  const [multiBoxDraft, setMultiBoxDraft] = useState<ReadonlyMap<DocumentId, FigureRect> | undefined>(undefined);
  const [multiRotationDraft, setMultiRotationDraft] = useState<ReadonlyMap<DocumentId, number> | undefined>(undefined);
  const [groupFrameAngle, setGroupFrameAngle] = useState<number>(0);
  const [cropDraft, setCropDraft] = useState<{ readonly drawingId: DocumentId; readonly crop: PictureCrop } | undefined>(undefined);
  const [rotationDraft, setRotationDraft] = useState<{ readonly drawingId: DocumentId; readonly rotation: number } | undefined>(undefined);
  const [adjustmentDraft, setAdjustmentDraft] = useState<{
    readonly drawingId: DocumentId;
    readonly adjustments: Readonly<Record<string, number>>;
  } | undefined>(undefined);
  const [customPathsDraft, setCustomPathsDraft] = useState<{
    readonly drawingId: DocumentId;
    readonly paths: readonly ShapeCustomSubpath[];
  } | undefined>(undefined);
  const [editingShapeId, setEditingShapeId] = useState<DocumentId | undefined>(undefined);
  const [editingDraftText, setEditingDraftText] = useState<string>('');
  const [editingDraftRuns, setEditingDraftRuns] = useState<readonly DrawingTextRun[] | undefined>(undefined);
  const [editorSyncTick, setEditorSyncTick] = useState(0);
  const [editingSelectionTick, setEditingSelectionTick] = useState(0);
  const editingDraftTextRef = useRef<string>('');
  const editingSelectionRef = useRef<{ readonly start: number; readonly end: number }>({ start: 0, end: 0 });
  const skipNextDomSyncRef = useRef<boolean>(false);
  const lastExternalRunsSigRef = useRef<string>('');
  const initialFocusPendingRef = useRef<boolean>(false);
  const [contextSubmenu, setContextSubmenu] = useState<'group' | 'bringToFront' | 'sendToBack' | undefined>(undefined);
  const selectedSet = new Set(selectedDrawingIds);
  const [contextMenu, setContextMenu] = useState<{
    readonly drawing: DrawingObject;
    readonly x: number;
    readonly y: number;
  } | undefined>(undefined);
  const [contextMenuPos, setContextMenuPos] = useState<{
    readonly left: number;
    readonly top: number;
    readonly maxHeight: number;
  } | undefined>(undefined);

  function clearSubmenuCloseTimer() {
    if (submenuCloseTimerRef.current !== undefined) {
      window.clearTimeout(submenuCloseTimerRef.current);
      submenuCloseTimerRef.current = undefined;
    }
  }

  function openContextSubmenu(kind: 'group' | 'bringToFront' | 'sendToBack') {
    clearSubmenuCloseTimer();
    setContextSubmenu(kind);
  }

  function closeContextSubmenuImmediate() {
    clearSubmenuCloseTimer();
    setContextSubmenu(undefined);
  }

  function scheduleSubmenuClose() {
    clearSubmenuCloseTimer();
    submenuCloseTimerRef.current = window.setTimeout(() => {
      submenuCloseTimerRef.current = undefined;
      setContextSubmenu(undefined);
    }, 120);
  }

  useEffect(() => () => clearSubmenuCloseTimer(), []);

  useLayoutEffect(() => {
    if (!contextMenu) {
      clearSubmenuCloseTimer();
      setContextMenuPos(undefined);
      setContextSubmenu(undefined);
      return;
    }
    const node = contextMenuRef.current;
    if (!node) return;
    const margin = 8;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const maxHeight = Math.max(120, vh - margin * 2);
    const rect = node.getBoundingClientRect();
    const width = rect.width;
    const height = Math.min(rect.height, maxHeight);
    const left = contextMenu.x + width <= vw - margin
      ? Math.max(margin, contextMenu.x)
      : Math.max(margin, vw - width - margin);
    let top: number;
    if (contextMenu.y + height <= vh - margin) {
      top = Math.max(margin, contextMenu.y);
    } else if (contextMenu.y - height >= margin) {
      top = contextMenu.y - height;
    } else {
      top = Math.max(margin, vh - height - margin);
    }
    setContextMenuPos({ left, top, maxHeight });
  }, [contextMenu]);

  useLayoutEffect(() => {
    if (!contextMenu || !contextSubmenu || !contextSubmenuRef.current) return;
    const trigger = contextSubmenu === 'group'
      ? groupSubTriggerRef.current
      : contextSubmenu === 'bringToFront'
        ? bringSubTriggerRef.current
        : sendSubTriggerRef.current;
    if (!trigger) return;
    positionRibbonPopup(trigger, contextSubmenuRef.current, true);
  }, [contextMenu, contextSubmenu]);

  useEffect(() => {
    if (!contextMenu) return;
    const dismiss = (event: Event) => {
      const target = event.target as Node;
      if (event.type === 'pointerdown' && (contextMenuRef.current?.contains(target) || contextSubmenuRef.current?.contains(target))) return;
      setContextMenu(undefined);
      setContextSubmenu(undefined);
    };
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key === 'Escape') {
        if (contextSubmenu) setContextSubmenu(undefined);
        else setContextMenu(undefined);
      }
    };
    window.addEventListener('pointerdown', dismiss, true);
    window.addEventListener('blur', dismiss);
    window.addEventListener('keydown', onKey);
    return () => {
      window.removeEventListener('pointerdown', dismiss, true);
      window.removeEventListener('blur', dismiss);
      window.removeEventListener('keydown', onKey);
    };
  }, [contextMenu, contextSubmenu]);

  function logicalFromPointer(clientX: number, clientY: number) {
    const node = scrollContainer();
    if (!node) return { x: 0, y: 0 };
    const bounds = node.getBoundingClientRect();
    const origin = scrollOrigin(node);
    return {
      x: logicalPoint(clientX - bounds.left, headerLeft, columns, origin.x, scale),
      y: logicalPoint(clientY - bounds.top, headerTop, rows, origin.y, scale),
    };
  }

  useEffect(() => {
    if (!autoEditDrawingId) return;
    const target = drawings.find(d => d.id === autoEditDrawingId);
    if (target && target.kind === 'shape') {
      startEditingShape(target);
    }
    onConsumedAutoEdit?.();
  }, [autoEditDrawingId, drawings, onConsumedAutoEdit]);

  useEffect(() => {
    if (editingShapeId && !selectedSet.has(editingShapeId)) {
      const target = drawings.find(d => d.id === editingShapeId);
      if (target && target.kind === 'shape' && editingDraftText !== (target.text ?? '')) {
        onUpdateShapeText?.(target.id, editingDraftText);
      }
      setEditingShapeId(undefined);
      setEditingDraftRuns(undefined);
      onShapeTextSelectionChange?.(undefined);
    }
  }, [editingShapeId, selectedSet, drawings, editingDraftText, onUpdateShapeText, onShapeTextSelectionChange]);

  useEffect(() => {
    if (!editingShapeId) return;
    const target = drawings.find(d => d.id === editingShapeId);
    if (!target || target.kind !== 'shape') return;
    const sig = JSON.stringify(target.textRuns ?? null);
    if (sig !== lastExternalRunsSigRef.current) {
      lastExternalRunsSigRef.current = sig;
      setEditingDraftRuns(target.textRuns);
      setEditorSyncTick(t => t + 1);
    }
  }, [editingShapeId, drawings]);

  useLayoutEffect(() => {
    if (!editingShapeId) return;
    const editor = shapeEditorRef.current;
    if (!editor) return;
    if (skipNextDomSyncRef.current) {
      skipNextDomSyncRef.current = false;
      return;
    }
    const text = editingDraftTextRef.current;
    renderRunsIntoEditorDom(editor, text, editingDraftRuns, scale);
    if (initialFocusPendingRef.current) {
      initialFocusPendingRef.current = false;
      editor.focus({ preventScroll: true });
      const endPos = text.length;
      editingSelectionRef.current = { start: endPos, end: endPos };
      restoreEditorSelectionOffsets(editor, endPos, endPos);
      onShapeTextSelectionChange?.({ drawingId: editingShapeId, text, start: endPos, end: endPos });
    } else if (document.activeElement === editor || editor.contains(document.getSelection()?.anchorNode ?? null)) {
      restoreEditorSelectionOffsets(editor, editingSelectionRef.current.start, editingSelectionRef.current.end);
    }
  }, [editingShapeId, editingDraftRuns, editorSyncTick, scale]);

  function syncEditorSelection(editor: HTMLDivElement) {
    if (!editingShapeId) return;
    const nextSel = readEditorSelectionOffsets(editor);
    if (
      nextSel.start !== editingSelectionRef.current.start ||
      nextSel.end !== editingSelectionRef.current.end
    ) {
      editingSelectionRef.current = nextSel;
      setEditingSelectionTick(t => t + 1);
      onShapeTextSelectionChange?.({
        drawingId: editingShapeId,
        text: editingDraftTextRef.current,
        start: nextSel.start,
        end: nextSel.end,
      });
    }
  }

  useEffect(() => {
    if (!editingShapeId) return;
    const onSelectionChange = () => {
      const editor = shapeEditorRef.current;
      if (!editor || document.activeElement !== editor) return;
      syncEditorSelection(editor);
    };
    document.addEventListener('selectionchange', onSelectionChange);
    return () => document.removeEventListener('selectionchange', onSelectionChange);
  }, [editingShapeId, onShapeTextSelectionChange]);

  function startEditingShape(drawing: ShapeObject) {
    const text = drawing.text ?? '';
    editingDraftTextRef.current = text;
    lastExternalRunsSigRef.current = JSON.stringify(drawing.textRuns ?? null);
    skipNextDomSyncRef.current = false;
    initialFocusPendingRef.current = true;
    editingSelectionRef.current = { start: text.length, end: text.length };
    setEditingShapeId(drawing.id);
    setEditingDraftText(text);
    setEditingDraftRuns(drawing.textRuns);
    setEditorSyncTick(t => t + 1);
  }

  function commitEditingShape(drawing: ShapeObject, restoreShapeFocus = false) {
    const nextText = editingDraftTextRef.current;
    if (nextText !== (drawing.text ?? '')) {
      onUpdateShapeText?.(drawing.id, nextText);
    }
    skipNextDomSyncRef.current = false;
    setEditingShapeId(undefined);
    setEditingDraftRuns(undefined);
    onShapeTextSelectionChange?.(undefined);
    if (restoreShapeFocus) {
      window.requestAnimationFrame(() => {
        drawingNodeRefs.current.get(drawing.id)?.focus({ preventScroll: true });
      });
    }
  }

  function shapeSnapCandidates(excludeId: DocumentId) {
    const xs: { readonly start: number; readonly end: number }[] = [];
    const ys: { readonly start: number; readonly end: number }[] = [];
    for (const item of drawings) {
      if (item.id === excludeId || item.hidden || (item.kind === 'picture' && item.inCell)) continue;
      const rect = drawingLogicalRect(item.placement, rows, columns, scale);
      if (!rect) continue;
      xs.push({ start: rect.x, end: rect.x + rect.width });
      ys.push({ start: rect.y, end: rect.y + rect.height });
    }
    return { xs, ys };
  }

  function resizeBoxForPoint(
    active: Extract<DrawingDragState, { mode: 'move' | 'resize' | 'crop' }>,
    pt: { readonly x: number; readonly y: number },
    shiftKey: boolean,
  ): FigureRect {
    const rawDx = pt.x - active.start.x;
    const rawDy = pt.y - active.start.y;
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    if (active.mode === 'move') {
      const rawX = active.initialRect.x + rawDx;
      const rawY = active.initialRect.y + rawDy;
      let targetX = snapToGrid ? snapLogicalCoord(rawX, columns, scale) : rawX;
      let targetY = snapToGrid ? snapLogicalCoord(rawY, rows, scale) : rawY;
      if (snapToShape) {
        const { xs, ys } = shapeSnapCandidates(active.drawingId);
        targetX = snapToOtherEdges(targetX, active.initialRect.width, xs);
        targetY = snapToOtherEdges(targetY, active.initialRect.height, ys);
      }
      return {
        ...active.initialRect,
        x: clamp(targetX, 0, Math.max(0, maxW - active.initialRect.width)),
        y: clamp(targetY, 0, Math.max(0, maxH - active.initialRect.height)),
      };
    }

    const edge = active.edge!;
    const crop = active.initialCrop;
    const visFracW = Math.max(0.05, 1 - crop.left - crop.right);
    const visFracH = Math.max(0.05, 1 - crop.top - crop.bottom);
    const minVisW = Math.max(12, 24 * visFracW);
    const minVisH = Math.max(12, 24 * visFracH);
    const maxVisW = 4096 * visFracW;
    const maxVisH = 4096 * visFracH;
    const origVisW = active.initialRect.width * visFracW;
    const origVisH = active.initialRect.height * visFracH;

    const normRot = ((active.rotation % 360) + 360) % 360;
    if (normRot !== 0) {
      const localDelta = rotateDeltaToLocal(rawDx, rawDy, active.rotation);
      const cx0 = active.initialRect.x + crop.left * active.initialRect.width + origVisW / 2;
      const cy0 = active.initialRect.y + crop.top * active.initialRect.height + origVisH / 2;
      let localLeft = -origVisW / 2;
      let localRight = origVisW / 2;
      let localTop = -origVisH / 2;
      let localBottom = origVisH / 2;

      if (edge.includes('left')) {
        localLeft = clamp(localLeft + localDelta.dx, localRight - maxVisW, localRight - minVisW);
      }
      if (edge.includes('right')) {
        localRight = clamp(localRight + localDelta.dx, localLeft + minVisW, localLeft + maxVisW);
      }
      if (edge.includes('top')) {
        localTop = clamp(localTop + localDelta.dy, localBottom - maxVisH, localBottom - minVisH);
      }
      if (edge.includes('bottom')) {
        localBottom = clamp(localBottom + localDelta.dy, localTop + minVisH, localTop + maxVisH);
      }

      const keepRatio = edge.includes('-') && (shiftKey ? !active.lockAspect : active.lockAspect);
      if (keepRatio) {
        const ratio = origVisW / Math.max(1, origVisH);
        const rawW = localRight - localLeft;
        const rawH = localBottom - localTop;
        const dw = Math.abs(rawW - origVisW);
        const dh = Math.abs(rawH - origVisH);
        let nextW = rawW;
        let nextH = rawH;
        if (dw >= dh) {
          nextH = clamp(nextW / ratio, minVisH, maxVisH);
          nextW = clamp(nextH * ratio, minVisW, maxVisW);
        } else {
          nextW = clamp(nextH * ratio, minVisW, maxVisW);
          nextH = clamp(nextW / ratio, minVisH, maxVisH);
        }
        if (edge.includes('left')) localLeft = localRight - nextW;
        else localRight = localLeft + nextW;
        if (edge.includes('top')) localTop = localBottom - nextH;
        else localBottom = localTop + nextH;
      }

      const nextVisW = localRight - localLeft;
      const nextVisH = localBottom - localTop;
      const centerShiftWorld = rotateDeltaToWorld(
        (localLeft + localRight) / 2,
        (localTop + localBottom) / 2,
        active.rotation,
      );
      const cxNew = cx0 + centerShiftWorld.dx;
      const cyNew = cy0 + centerShiftWorld.dy;
      const outerW = clamp(nextVisW / visFracW, 24, 4096);
      const outerH = clamp(nextVisH / visFracH, 24, 4096);
      const visLeft = cxNew - nextVisW / 2;
      const visTop = cyNew - nextVisH / 2;
      return {
        x: clamp(visLeft - crop.left * outerW, 0, Math.max(0, maxW - outerW)),
        y: clamp(visTop - crop.top * outerH, 0, Math.max(0, maxH - outerH)),
        width: outerW,
        height: outerH,
      };
    }

    const dx = rawDx;
    const dy = rawDy;
    let x = active.initialRect.x + crop.left * active.initialRect.width;
    let y = active.initialRect.y + crop.top * active.initialRect.height;
    let right = x + origVisW;
    let bottom = y + origVisH;

    if (edge.includes('left')) {
      const nextLeft = snapToGrid ? snapLogicalCoord(x + dx, columns, scale) : x + dx;
      x = clamp(nextLeft, 0, right - minVisW);
    }
    if (edge.includes('right')) {
      const nextRight = snapToGrid ? snapLogicalCoord(right + dx, columns, scale) : right + dx;
      right = clamp(nextRight, x + minVisW, Math.min(maxW, x + maxVisW));
    }
    if (edge.includes('top')) {
      const nextTop = snapToGrid ? snapLogicalCoord(y + dy, rows, scale) : y + dy;
      y = clamp(nextTop, 0, bottom - minVisH);
    }
    if (edge.includes('bottom')) {
      const nextBottom = snapToGrid ? snapLogicalCoord(bottom + dy, rows, scale) : bottom + dy;
      bottom = clamp(nextBottom, y + minVisH, Math.min(maxH, y + maxVisH));
    }

    const keepRatio = edge.includes('-') && (shiftKey ? !active.lockAspect : active.lockAspect);
    if (keepRatio) {
      const ratio = origVisW / Math.max(1, origVisH);
      const rawW = right - x;
      const rawH = bottom - y;
      const dw = Math.abs(rawW - origVisW);
      const dh = Math.abs(rawH - origVisH);
      let nextW = rawW;
      let nextH = rawH;
      if (dw >= dh) {
        nextH = clamp(nextW / ratio, minVisH, maxVisH);
        nextW = clamp(nextH * ratio, minVisW, maxVisW);
      } else {
        nextW = clamp(nextH * ratio, minVisW, maxVisW);
        nextH = clamp(nextW / ratio, minVisH, maxVisH);
      }
      if (edge.includes('left')) x = clamp(right - nextW, 0, right - minVisW);
      else right = clamp(x + nextW, x + minVisW, maxW);
      if (edge.includes('top')) y = clamp(bottom - nextH, 0, bottom - minVisH);
      else bottom = clamp(y + nextH, y + minVisH, maxH);
    }

    const outerW = clamp((right - x) / visFracW, 24, 4096);
    const outerH = clamp((bottom - y) / visFracH, 24, 4096);
    return {
      x: clamp(x - crop.left * outerW, 0, Math.max(0, maxW - outerW)),
      y: clamp(y - crop.top * outerH, 0, Math.max(0, maxH - outerH)),
      width: outerW,
      height: outerH,
    };
  }

  function multiBoxesForPoint(
    initialMap: ReadonlyMap<DocumentId, FigureRect>,
    deltaX: number,
    deltaY: number,
  ): Map<DocumentId, FigureRect> {
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    const rects = [...initialMap.values()];
    const minDx = Math.max(...rects.map(r => -r.x));
    const maxDx = Math.min(...rects.map(r => maxW - r.width - r.x));
    const minDy = Math.max(...rects.map(r => -r.y));
    const maxDy = Math.min(...rects.map(r => maxH - r.height - r.y));
    const clampedDx = clamp(deltaX, minDx, Math.max(minDx, maxDx));
    const clampedDy = clamp(deltaY, minDy, Math.max(minDy, maxDy));
    const next = new Map<DocumentId, FigureRect>();
    for (const [id, rect] of initialMap) {
      next.set(id, { ...rect, x: rect.x + clampedDx, y: rect.y + clampedDy });
    }
    return next;
  }

  function cropForPoint(
    active: Extract<DrawingDragState, { mode: 'move' | 'resize' | 'crop' }>,
    pt: { readonly x: number; readonly y: number },
  ): PictureCrop {
    const rawDx = pt.x - active.start.x;
    const rawDy = pt.y - active.start.y;
    const normRot = ((active.rotation % 360) + 360) % 360;
    const { dx, dy } = normRot !== 0 ? rotateDeltaToLocal(rawDx, rawDy, active.rotation) : { dx: rawDx, dy: rawDy };
    const w = Math.max(24, active.initialRect.width);
    const h = Math.max(24, active.initialRect.height);
    const edge = active.edge!;
    let { top, right, bottom, left } = active.initialCrop;
    if (edge.includes('left')) {
      left = clamp(left + dx / w, 0, Math.min(0.9, 0.95 - right));
    }
    if (edge.includes('right')) {
      right = clamp(right - dx / w, 0, Math.min(0.9, 0.95 - left));
    }
    if (edge.includes('top')) {
      top = clamp(top + dy / h, 0, Math.min(0.9, 0.95 - bottom));
    }
    if (edge.includes('bottom')) {
      bottom = clamp(bottom - dy / h, 0, Math.min(0.9, 0.95 - top));
    }
    return {
      top: Math.round(top * 1000) / 1000,
      right: Math.round(right * 1000) / 1000,
      bottom: Math.round(bottom * 1000) / 1000,
      left: Math.round(left * 1000) / 1000,
    };
  }

  function connectorDraftForPoint(
    active: Extract<DrawingDragState, { mode: 'connectorEndpoint' }>,
    pt: { readonly x: number; readonly y: number },
    shiftKey: boolean,
  ) {
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    let dx = pt.x - active.fixedLogical.x;
    let dy = pt.y - active.fixedLogical.y;
    if (shiftKey) {
      const snapped = snapConnectorAngle(dx, dy);
      dx = snapped.dx;
      dy = snapped.dy;
    }
    const movedX = clamp(active.fixedLogical.x + dx, 0, maxW);
    const movedY = clamp(active.fixedLogical.y + dy, 0, maxH);
    const x1 = active.endpoint === 'start' ? movedX : active.fixedLogical.x;
    const y1 = active.endpoint === 'start' ? movedY : active.fixedLogical.y;
    const x2 = active.endpoint === 'end' ? movedX : active.fixedLogical.x;
    const y2 = active.endpoint === 'end' ? movedY : active.fixedLogical.y;
    return normalizeConnectorEndpoints(x1, y1, x2, y2);
  }

  function beginConnectorEndpointDrag(
    event: PointerEvent<HTMLDivElement>,
    drawing: ConnectorObject,
    endpoint: 'start' | 'end',
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const initialRect = drawingLogicalRect(drawing.placement, rows, columns, scale);
    if (!initialRect) return;
    const startX = initialRect.x + drawing.startPoint.x * initialRect.width;
    const startY = initialRect.y + drawing.startPoint.y * initialRect.height;
    const endX = initialRect.x + drawing.endPoint.x * initialRect.width;
    const endY = initialRect.y + drawing.endPoint.y * initialRect.height;
    const fixedLogical = endpoint === 'start' ? { x: endX, y: endY } : { x: startX, y: startY };
    const initialOther = endpoint === 'start' ? { x: startX, y: startY } : { x: endX, y: endY };
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode: 'connectorEndpoint',
      endpoint,
      fixedLogical,
      initialOther,
    };
    if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
    setConnectorDraft({
      drawingId: drawing.id,
      rect: initialRect,
      startPoint: drawing.startPoint,
      endPoint: drawing.endPoint,
    });
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function beginShapeAdjustDrag(
    event: PointerEvent<HTMLDivElement>,
    drawing: ShapeObject,
    key: string,
    bounds: FigureRect,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const frameNode = event.currentTarget.querySelector('.drawing-selection-frame') ?? event.currentTarget;
    const frameRect = frameNode.getBoundingClientRect();
    const centerClient = {
      x: frameRect.left + frameRect.width / 2,
      y: frameRect.top + frameRect.height / 2,
    };
    const initialAdjustments = drawing.adjustments ?? {};
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode: 'adjustShape',
      key,
      preset: drawing.preset,
      centerClient,
      width: bounds.width,
      height: bounds.height,
      rotation: drawing.placement.rotation ?? 0,
      initialAdjustments,
    };
    if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
    setAdjustmentDraft({ drawingId: drawing.id, adjustments: initialAdjustments });
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function beginConnectorAdjustDrag(
    event: PointerEvent<HTMLDivElement>,
    drawing: ConnectorObject,
    bounds: FigureRect,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const initialRect = drawingLogicalRect(drawing.placement, rows, columns, scale);
    if (!initialRect) return;
    const initialAdjustments = drawing.adjustments ?? {};
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode: 'adjustConnector',
      routing: drawing.routing,
      x1: initialRect.x + drawing.startPoint.x * initialRect.width,
      y1: initialRect.y + drawing.startPoint.y * initialRect.height,
      x2: initialRect.x + drawing.endPoint.x * initialRect.width,
      y2: initialRect.y + drawing.endPoint.y * initialRect.height,
      initialAdjustments,
    };
    void bounds;
    if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
    setAdjustmentDraft({ drawingId: drawing.id, adjustments: initialAdjustments });
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function beginEditPointDrag(
    event: PointerEvent<HTMLDivElement>,
    drawing: ShapeObject,
    subIndex: number,
    pointIndex: number,
    bounds: FigureRect,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const objRect = event.currentTarget.getBoundingClientRect();
    const initialPaths = drawing.customPaths ?? extractCustomPathsFromPreset(drawing.preset, drawing.adjustments);
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode: 'editPoint',
      subIndex,
      pointIndex,
      centerClient: { x: objRect.left + objRect.width / 2, y: objRect.top + objRect.height / 2 },
      width: Math.max(1, bounds.width),
      height: Math.max(1, bounds.height),
      rotation: drawing.placement.rotation ?? 0,
      initialPaths,
    };
    if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
    setCustomPathsDraft({ drawingId: drawing.id, paths: initialPaths });
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function shapeLocalPointForAdjust(
    active: { readonly centerClient: { readonly x: number; readonly y: number }; readonly width: number; readonly height: number; readonly rotation: number },
    clientX: number,
    clientY: number,
  ): { readonly x: number; readonly y: number } {
    const dx = clientX - active.centerClient.x;
    const dy = clientY - active.centerClient.y;
    const rad = (-active.rotation * Math.PI) / 180;
    const cos = Math.cos(rad);
    const sin = Math.sin(rad);
    return {
      x: active.width / 2 + dx * cos - dy * sin,
      y: active.height / 2 + dx * sin + dy * cos,
    };
  }

  function beginDrag(
    event: PointerEvent<HTMLDivElement>,
    drawing: DrawingObject,
    mode: 'move' | 'resize' | 'crop',
    edge?: DrawingEdge,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    if (event.ctrlKey || event.metaKey || event.shiftKey) {
      onSelectDrawing(drawing.id, true);
      event.currentTarget.focus({ preventScroll: true });
      return;
    }
    const alreadySelected = selectedSet.has(drawing.id);
    const activeIds = alreadySelected
      ? selectedDrawingIds
      : drawing.groupId
        ? drawings.filter(d => d.groupId === drawing.groupId && !d.hidden && !(d.kind === 'picture' && d.inCell)).map(d => d.id)
        : [drawing.id];
    if (!alreadySelected) {
      onSelectDrawing(drawing.id, false);
    }

    const initialRect = drawingLogicalRect(drawing.placement, rows, columns, scale);
    if (!initialRect) return;
    const start = logicalFromPointer(event.clientX, event.clientY);
    const initialCrop = drawing.kind === 'picture' ? normalizeCrop(drawing.crop) : emptyCrop;

    const multiMap = new Map<DocumentId, FigureRect>();
    if (mode === 'move' && activeIds.length > 1) {
      for (const id of activeIds) {
        const item = drawings.find(d => d.id === id);
        if (!item || (item.kind === 'picture' && item.inCell)) continue;
        const r = drawingLogicalRect(item.placement, rows, columns, scale);
        if (r) multiMap.set(id, r);
      }
    }

    const defaultLockAspect = drawing.kind === 'picture'
      ? drawing.lockAspectRatio !== false
      : drawing.kind === 'shape'
        ? drawing.lockAspectRatio === true
        : false;

    const useGroupMove = mode === 'move' && alreadySelected && Boolean(onDragFloatingMove);
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode,
      ...(useGroupMove && { groupMove: true }),
      ...(edge && { edge }),
      start,
      initialRect,
      ...(multiMap.size > 1 && { multiInitialRects: multiMap }),
      initialCrop,
      lockAspect: defaultLockAspect,
      rotation: drawing.placement.rotation ?? 0,
    };
    if (mode === 'crop') {
      setCropDraft({ drawingId: drawing.id, crop: initialCrop });
    } else if (useGroupMove) {
      // Handled via live floating group move delta.
    } else if (multiMap.size > 1) {
      setMultiBoxDraft(multiMap);
    } else {
      setBoxDraft({ drawingId: drawing.id, box: initialRect });
    }
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function beginRotate(event: PointerEvent<HTMLDivElement>, drawing: DrawingObject) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const targetBox = event.currentTarget.querySelector('.drawing-selection-frame') ?? event.currentTarget;
    const bounds = targetBox.getBoundingClientRect();
    const center = { x: bounds.left + bounds.width / 2, y: bounds.top + bounds.height / 2 };
    const initialRotation = drawing.placement.rotation ?? 0;
    dragRef.current = {
      pointerId: event.pointerId,
      drawingId: drawing.id,
      mode: 'rotate',
      center,
      initialRotation,
    };
    if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
    setRotationDraft({ drawingId: drawing.id, rotation: initialRotation });
    event.currentTarget.setPointerCapture(event.pointerId);
    event.currentTarget.focus({ preventScroll: true });
  }

  function groupRotationDraftForAngle(
    active: Extract<DrawingDragState, { mode: 'groupRotate' }>,
    deltaDeg: number,
  ) {
    const rad = (deltaDeg * Math.PI) / 180;
    const cos = Math.cos(rad);
    const sin = Math.sin(rad);
    const maxW = columns.total / scale;
    const maxH = rows.total / scale;
    const boxes = new Map<DocumentId, FigureRect>();
    const rots = new Map<DocumentId, number>();
    const rawBoxes: { id: DocumentId; x: number; y: number; width: number; height: number }[] = [];
    for (const member of active.members) {
      const mx = member.rect.x + member.rect.width / 2;
      const my = member.rect.y + member.rect.height / 2;
      const dx = mx - active.centerLogical.x;
      const dy = my - active.centerLogical.y;
      const nextMx = active.centerLogical.x + dx * cos - dy * sin;
      const nextMy = active.centerLogical.y + dx * sin + dy * cos;
      rawBoxes.push({
        id: member.id,
        x: nextMx - member.rect.width / 2,
        y: nextMy - member.rect.height / 2,
        width: member.rect.width,
        height: member.rect.height,
      });
      rots.set(member.id, (((member.initialRotation + deltaDeg) % 360) + 360) % 360);
    }
    const shiftX = Math.max(0, -Math.min(...rawBoxes.map(r => r.x)));
    const shiftY = Math.max(0, -Math.min(...rawBoxes.map(r => r.y)));
    for (const r of rawBoxes) {
      boxes.set(r.id, {
        x: clamp(r.x + shiftX, 0, Math.max(0, maxW - r.width)),
        y: clamp(r.y + shiftY, 0, Math.max(0, maxH - r.height)),
        width: r.width,
        height: r.height,
      });
    }
    return { boxes, rots };
  }

  function beginGroupRotate(
    event: PointerEvent<HTMLButtonElement>,
    members: readonly DrawingObject[],
    groupScreen: FigureRect,
  ) {
    if (event.button !== 0 || !event.isPrimary || rangePicking) return;
    event.preventDefault();
    event.stopPropagation();
    setContextMenu(undefined);
    const memberStates = members
      .map(m => ({
        id: m.id,
        rect: drawingLogicalRect(m.placement, rows, columns, scale),
        initialRotation: m.placement.rotation ?? 0,
      }))
      .filter((entry): entry is { readonly id: DocumentId; readonly rect: FigureRect; readonly initialRotation: number } => entry.rect !== undefined);
    if (memberStates.length < 2) return;
    const minX = Math.min(...memberStates.map(m => m.rect.x));
    const maxRight = Math.max(...memberStates.map(m => m.rect.x + m.rect.width));
    const minY = Math.min(...memberStates.map(m => m.rect.y));
    const maxBottom = Math.max(...memberStates.map(m => m.rect.y + m.rect.height));
    const parentBounds = event.currentTarget.parentElement?.getBoundingClientRect();
    const centerClient = parentBounds
      ? { x: parentBounds.left + parentBounds.width / 2, y: parentBounds.top + parentBounds.height / 2 }
      : { x: groupScreen.x + groupScreen.width / 2, y: groupScreen.y + groupScreen.height / 2 };
    dragRef.current = {
      pointerId: event.pointerId,
      mode: 'groupRotate',
      centerClient,
      centerLogical: { x: (minX + maxRight) / 2, y: (minY + maxBottom) / 2 },
      members: memberStates,
    };
    setGroupFrameAngle(0);
    event.currentTarget.setPointerCapture(event.pointerId);
  }

  function updateDrag(event: PointerEvent<HTMLElement>) {
    const active = dragRef.current;
    if (!active || active.pointerId !== event.pointerId) return;
    if (active.mode === 'groupRotate') {
      const deltaDeg = rotationAngleForEvent(active.centerClient, event.clientX, event.clientY, event.shiftKey);
      const { boxes, rots } = groupRotationDraftForAngle(active, deltaDeg);
      setMultiBoxDraft(boxes);
      setMultiRotationDraft(rots);
      setGroupFrameAngle(deltaDeg);
      return;
    }
    if (active.mode === 'rotate') {
      setRotationDraft({
        drawingId: active.drawingId,
        rotation: rotationAngleForEvent(active.center, event.clientX, event.clientY, event.shiftKey),
      });
      return;
    }
    if (active.mode === 'adjustShape') {
      const local = shapeLocalPointForAdjust(active, event.clientX, event.clientY);
      const nextAdj = updateShapeAdjustmentsFromPoint(
        active.preset,
        active.key,
        local.x,
        local.y,
        active.width,
        active.height,
        active.initialAdjustments,
      );
      setAdjustmentDraft({ drawingId: active.drawingId, adjustments: nextAdj });
      return;
    }
    if (active.mode === 'editPoint') {
      const local = shapeLocalPointForAdjust(active, event.clientX, event.clientY);
      const nextPaths = moveCustomPathVertex(
        active.initialPaths,
        active.subIndex,
        active.pointIndex,
        local.x / active.width,
        local.y / active.height,
      );
      setCustomPathsDraft({ drawingId: active.drawingId, paths: nextPaths });
      return;
    }
    const pt = logicalFromPointer(event.clientX, event.clientY);
    if (active.mode === 'adjustConnector') {
      const nextAdj = updateConnectorAdjustmentFromPoint(
        active.routing,
        pt.x,
        pt.y,
        active.x1,
        active.y1,
        active.x2,
        active.y2,
        active.initialAdjustments,
      );
      setAdjustmentDraft({ drawingId: active.drawingId, adjustments: nextAdj });
      return;
    }
    if (active.mode === 'connectorEndpoint') {
      const next = connectorDraftForPoint(active, pt, event.shiftKey);
      setConnectorDraft({ drawingId: active.drawingId, ...next });
      return;
    }
    if (active.mode === 'crop') {
      setCropDraft({ drawingId: active.drawingId, crop: cropForPoint(active, pt) });
    } else if (active.mode === 'move' && active.groupMove && onDragFloatingMove) {
      onDragFloatingMove(pt.x - active.start.x, pt.y - active.start.y, false);
    } else if (active.mode === 'move' && active.multiInitialRects && active.multiInitialRects.size > 1) {
      setMultiBoxDraft(multiBoxesForPoint(active.multiInitialRects, pt.x - active.start.x, pt.y - active.start.y));
    } else {
      setBoxDraft({ drawingId: active.drawingId, box: resizeBoxForPoint(active, pt, event.shiftKey) });
    }
  }

  function finishDrag(event: PointerEvent<HTMLElement>) {
    const active = dragRef.current;
    if (!active || active.pointerId !== event.pointerId) return;
    if (active.mode === 'groupRotate') {
      const deltaDeg = rotationAngleForEvent(active.centerClient, event.clientX, event.clientY, event.shiftKey);
      if (deltaDeg !== 0) {
        const { boxes, rots } = groupRotationDraftForAngle(active, deltaDeg);
        try {
          const updates = active.members.map(m => {
            const box = boxes.get(m.id) ?? m.rect;
            const rotation = rots.get(m.id) ?? m.initialRotation;
            return {
              id: m.id,
              patch: {
                ...drawingPlacementFromRect(box, rows, columns, scale),
                rotation,
              },
            };
          });
          if (onUpdateDrawingsPlacement) onUpdateDrawingsPlacement(updates);
          else updates.forEach(u => onUpdatePlacement(u.id, u.patch));
        } catch {
          // Ignore out-of-bounds rotation drop
        }
      }
      setMultiBoxDraft(undefined);
      setMultiRotationDraft(undefined);
      setGroupFrameAngle(0);
      dragRef.current = null;
      return;
    }
    if (active.mode === 'rotate') {
      const finalAngle = rotationAngleForEvent(active.center, event.clientX, event.clientY, event.shiftKey);
      if (finalAngle !== Math.round(active.initialRotation)) {
        onUpdatePlacement(active.drawingId, { rotation: finalAngle });
      }
      setRotationDraft(undefined);
      dragRef.current = null;
      return;
    }
    if (active.mode === 'adjustShape') {
      const local = shapeLocalPointForAdjust(active, event.clientX, event.clientY);
      const nextAdj = updateShapeAdjustmentsFromPoint(
        active.preset,
        active.key,
        local.x,
        local.y,
        active.width,
        active.height,
        active.initialAdjustments,
      );
      if (Object.keys(nextAdj).some(k => nextAdj[k] !== active.initialAdjustments[k]) ||
          Object.keys(active.initialAdjustments).some(k => nextAdj[k] !== active.initialAdjustments[k])) {
        onUpdateShapeStyle?.(active.drawingId, { adjustments: nextAdj });
      }
      setAdjustmentDraft(undefined);
      dragRef.current = null;
      return;
    }
    if (active.mode === 'editPoint') {
      const local = shapeLocalPointForAdjust(active, event.clientX, event.clientY);
      const nextPaths = moveCustomPathVertex(
        active.initialPaths,
        active.subIndex,
        active.pointIndex,
        local.x / active.width,
        local.y / active.height,
      );
      onUpdateShapeStyle?.(active.drawingId, { customPaths: nextPaths });
      setCustomPathsDraft(undefined);
      dragRef.current = null;
      return;
    }
    const pt = logicalFromPointer(event.clientX, event.clientY);
    if (active.mode === 'adjustConnector') {
      const nextAdj = updateConnectorAdjustmentFromPoint(
        active.routing,
        pt.x,
        pt.y,
        active.x1,
        active.y1,
        active.x2,
        active.y2,
        active.initialAdjustments,
      );
      if (Object.keys(nextAdj).some(k => nextAdj[k] !== active.initialAdjustments[k]) ||
          Object.keys(active.initialAdjustments).some(k => nextAdj[k] !== active.initialAdjustments[k])) {
        onUpdateConnector?.(active.drawingId, { adjustments: nextAdj });
      }
      setAdjustmentDraft(undefined);
      dragRef.current = null;
      return;
    }
    if (active.mode === 'connectorEndpoint') {
      const next = connectorDraftForPoint(active, pt, event.shiftKey);
      try {
        const nextPlacement = drawingPlacementFromRect(next.rect, rows, columns, scale, 16);
        onUpdateConnector?.(active.drawingId, {
          placement: nextPlacement,
          startPoint: next.startPoint,
          endPoint: next.endPoint,
        });
      } catch {
        // Ignore out-of-bounds connector endpoint drop
      }
      setConnectorDraft(undefined);
      dragRef.current = null;
      return;
    }
    if (active.mode === 'crop') {
      const nextCrop = cropForPoint(active, pt);
      onUpdateStyle(active.drawingId, { crop: isZeroCrop(nextCrop) ? null : nextCrop });
      setCropDraft(undefined);
    } else if (active.mode === 'move' && active.groupMove && onDragFloatingMove) {
      const dx = pt.x - active.start.x;
      const dy = pt.y - active.start.y;
      dragRef.current = null;
      if (Math.hypot(dx, dy) >= 1) {
        onDragFloatingMove(dx, dy, true);
      } else {
        onDragFloatingMove(0, 0, false);
        if (Math.hypot(dx, dy) < 2) {
          onSelectDrawing(active.drawingId, false);
        }
      }
      return;
    } else if (active.mode === 'move' && active.multiInitialRects && active.multiInitialRects.size > 1) {
      const latestMap = multiBoxesForPoint(active.multiInitialRects, pt.x - active.start.x, pt.y - active.start.y);
      const firstOrig = active.multiInitialRects.get(active.drawingId);
      const firstNext = latestMap.get(active.drawingId);
      if (firstOrig && firstNext && Math.hypot(firstNext.x - firstOrig.x, firstNext.y - firstOrig.y) >= 1) {
        try {
          const updates = [...latestMap.entries()].map(([id, box]) => ({
            id,
            patch: drawingPlacementFromRect(box, rows, columns, scale),
          }));
          if (onUpdateDrawingsPlacement) onUpdateDrawingsPlacement(updates);
          else updates.forEach(u => onUpdatePlacement(u.id, u.patch));
        } catch {
          // Ignore out-of-bounds multi drop
        }
      }
      setMultiBoxDraft(undefined);
    } else {
      const latest = resizeBoxForPoint(active, pt, event.shiftKey);
      const moved = active.mode !== 'move' || Math.hypot(latest.x - active.initialRect.x, latest.y - active.initialRect.y) >= 1;
      const resized = active.mode !== 'resize' || Math.hypot(latest.width - active.initialRect.width, latest.height - active.initialRect.height) >= 1;
      if (moved && resized) {
        try {
          const nextPlacement = drawingPlacementFromRect(latest, rows, columns, scale);
          onUpdatePlacement(active.drawingId, nextPlacement);
        } catch {
          // Ignore out-of-bounds drop
        }
      }
      setBoxDraft(undefined);
    }
    dragRef.current = null;
  }

  function cancelDrag(event?: PointerEvent<HTMLElement>) {
    if (event && dragRef.current?.pointerId !== event.pointerId) return;
    dragRef.current = null;
    setBoxDraft(undefined);
    setConnectorDraft(undefined);
    setMultiBoxDraft(undefined);
    setMultiRotationDraft(undefined);
    setGroupFrameAngle(0);
    setCropDraft(undefined);
    setRotationDraft(undefined);
    setAdjustmentDraft(undefined);
    setCustomPathsDraft(undefined);
  }

  function handleChangePictureInput(event: ChangeEvent<HTMLInputElement>) {
    const file = event.currentTarget.files?.[0];
    const targetId = changeTargetIdRef.current;
    event.currentTarget.value = '';
    changeTargetIdRef.current = undefined;
    if (file && targetId) onChangePictureFile?.(targetId, file);
  }

  function handleKeyDown(event: KeyboardEvent<HTMLDivElement>, drawing: DrawingObject) {
    if (editingShapeId === drawing.id) return;
    if (drawing.kind === 'shape' && (event.key === 'Enter' || event.key === 'F2')) {
      event.preventDefault();
      event.stopPropagation();
      startEditingShape(drawing);
      return;
    }
    if (event.key === 'Delete' || event.key === 'Backspace') {
      event.preventDefault();
      event.stopPropagation();
      if (selectedSet.size > 1 && selectedSet.has(drawing.id) && onDeleteDrawings) {
        onDeleteDrawings([...selectedSet]);
      } else {
        onDeleteDrawing(drawing.id);
      }
      onFocusGrid();
      return;
    }
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      if (editPointsDrawingId === drawing.id) {
        onExitEditPoints?.();
        return;
      }
      if (cropMode) {
        onToggleCropMode(false);
        return;
      }
      onSelectDrawing(undefined);
      onFocusGrid();
      return;
    }
    if ((event.ctrlKey || event.metaKey) && !event.altKey) {
      const lower = event.key.toLowerCase();
      if (lower === 'c') {
        event.preventDefault();
        event.stopPropagation();
        onCopyDrawing(drawing.id);
        return;
      }
      if (lower === 'x') {
        event.preventDefault();
        event.stopPropagation();
        onCutDrawing(drawing.id);
        onFocusGrid();
        return;
      }
      if (lower === 'v') {
        event.preventDefault();
        event.stopPropagation();
        onPasteDrawing();
        return;
      }
      if (lower === 'd') {
        event.preventDefault();
        event.stopPropagation();
        onDuplicateDrawing(drawing.id);
        return;
      }
    }

    const step = event.shiftKey ? 10 : 2;
    let dx = 0;
    let dy = 0;
    if (event.key === 'ArrowLeft') dx = -step;
    else if (event.key === 'ArrowRight') dx = step;
    else if (event.key === 'ArrowUp') dy = -step;
    else if (event.key === 'ArrowDown') dy = step;
    if (dx !== 0 || dy !== 0) {
      event.preventDefault();
      event.stopPropagation();
      try {
        if (selectedSet.size > 1 && selectedSet.has(drawing.id) && onUpdateDrawingsPlacement) {
          const updates: { readonly id: DocumentId; readonly patch: Partial<DrawingPlacement> }[] = [];
          for (const id of selectedSet) {
            const target = drawings.find(d => d.id === id);
            if (!target || (target.kind === 'picture' && target.inCell)) continue;
            const rect = drawingLogicalRect(target.placement, rows, columns, scale);
            if (!rect) continue;
            updates.push({
              id,
              patch: drawingPlacementFromRect({ ...rect, x: rect.x + dx, y: rect.y + dy }, rows, columns, scale),
            });
          }
          if (updates.length > 0) onUpdateDrawingsPlacement(updates);
          return;
        }
        const initial = drawingLogicalRect(drawing.placement, rows, columns, scale);
        if (!initial) return;
        const nextPlacement = drawingPlacementFromRect(
          { ...initial, x: initial.x + dx, y: initial.y + dy },
          rows,
          columns,
          scale,
        );
        onUpdatePlacement(drawing.id, nextPlacement);
      } catch {
        // Ignore boundary nudge
      }
    }
  }

  const mediaById = new Map(media.map(asset => [asset.id, asset]));
  const inCellDrawings = drawings.filter(
    (item): item is PictureObject => item.kind === 'picture' && !item.hidden && item.inCell === true,
  );
  const visibleDrawings = [...drawings]
    .filter(item => !item.hidden && !(item.kind === 'picture' && item.inCell === true))
    .sort((a, b) => (a.placement.zIndex ?? 0) - (b.placement.zIndex ?? 0));

  function inCellScreenRect(drawing: PictureObject): FigureRect | undefined {
    const rTrack = rows.track(drawing.placement.row);
    const cTrack = columns.track(drawing.placement.column);
    if (!rTrack || !cTrack) return undefined;
    const merge = merges.find(
      m => m.row === drawing.placement.row && m.column === drawing.placement.column,
    );
    const width = merge
      ? columns.span(merge.column, merge.column + merge.columns - 1)
      : cTrack.size;
    const height = merge
      ? rows.span(merge.row, merge.row + merge.rows - 1)
      : rTrack.size;
    if (width <= 2 || height <= 2) return undefined;
    return {
      x: headerLeft + columns.screen(cTrack, scrollX),
      y: headerTop + rows.screen(rTrack, scrollY),
      width,
      height,
    };
  }

  return (
    <div className="worksheet-drawing-layer" role="group" aria-label="Worksheet pictures and drawings">
      <PictureArtisticSvgFilters />
      {inCellDrawings.map(drawing => {
        const asset = mediaById.get(drawing.mediaId);
        if (!asset) return null;
        const bounds = inCellScreenRect(drawing);
        if (!bounds) return null;
        const isCellActive =
          activeCell !== undefined &&
          activeCell.row === drawing.placement.row &&
          activeCell.column === drawing.placement.column;
        return (
          <div
            key={drawing.id}
            className="drawing-in-cell"
            aria-label={drawing.name}
            data-drawing-id={drawing.id}
            data-in-cell="true"
            style={{
              transform: `translate3d(${bounds.x + 1}px, ${bounds.y + 1}px, 0)`,
              width: Math.max(1, bounds.width - 2),
              height: Math.max(1, bounds.height - 2),
            }}
          >
            <img
              src={`data:${asset.mimeType};base64,${asset.dataBase64}`}
              alt={drawing.decorative ? '' : (drawing.altText ?? drawing.name)}
              aria-hidden={drawing.decorative ? true : undefined}
              draggable={false}
              style={{
                filter: buildPictureVisualStyles(drawing).imgFilter || undefined,
                opacity: drawing.opacity ?? 1,
              }}
            />
            {isCellActive && !rangePicking && (
              <button
                type="button"
                className="drawing-in-cell-popout"
                aria-label="Place over Cells"
                title="Place over Cells"
                onPointerDown={event => {
                  event.preventDefault();
                  event.stopPropagation();
                }}
                onClick={event => {
                  event.stopPropagation();
                  onSetPictureInCell(drawing.id, false);
                }}
              >
                <svg width="11" height="11" viewBox="0 0 12 12" aria-hidden="true">
                  <path d="M2 5 V2 H10 V10 H7 M6 6 L10 2 M6 2 H10 V6" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" strokeLinejoin="round" />
                </svg>
              </button>
            )}
          </div>
        );
      })}
      {visibleDrawings.map(drawing => {
        const asset = drawing.kind === 'picture' ? mediaById.get(drawing.mediaId) : undefined;
        if (drawing.kind === 'picture' && !asset) return null;

        const activeConnectorDraft = drawing.kind === 'connector' && connectorDraft?.drawingId === drawing.id
          ? connectorDraft
          : undefined;
        const multiDraftRect = multiBoxDraft?.get(drawing.id) ?? drawingBoxOverrides?.get(drawing.id);
        const isBoxDraft = boxDraft?.drawingId === drawing.id;
        const displayPlacement: DrawingPlacement = activeConnectorDraft
          ? { ...drawing.placement, ...drawingPlacementFromRect(activeConnectorDraft.rect, rows, columns, scale) }
          : multiDraftRect
            ? { ...drawing.placement, ...drawingPlacementFromRect(multiDraftRect, rows, columns, scale) }
            : isBoxDraft
              ? { ...drawing.placement, ...drawingPlacementFromRect(boxDraft.box, rows, columns, scale) }
              : drawing.placement;
        const bounds = drawingScreenRect(
          displayPlacement,
          rows,
          columns,
          scale,
          scrollX,
          scrollY,
          headerLeft,
          headerTop,
        );
        if (!bounds) return null;

        const selected = selectedSet.has(drawing.id);
        const singleSelected = selected && selectedSet.size === 1;
        const isPicture = drawing.kind === 'picture';
        const isShape = drawing.kind === 'shape';
        const isConnector = drawing.kind === 'connector';
        const isEditingThisShape = isShape && editingShapeId === drawing.id;

        const activeCrop = isPicture && cropDraft?.drawingId === drawing.id
          ? cropDraft.crop
          : isPicture
            ? normalizeCrop(drawing.crop)
            : emptyCrop;
        const visibleW = Math.max(0.05, 1 - activeCrop.left - activeCrop.right);
        const visibleH = Math.max(0.05, 1 - activeCrop.top - activeCrop.bottom);
        const borderWidthPx = isPicture && drawing.border ? Math.max(0, (drawing.border.width ?? 1.5) * scale) : 0;
        const borderColor = applyColorTransparency(
          isPicture && drawing.border?.colorRgb ? `#${drawing.border.colorRgb}` : '#4ea1ff',
          isPicture ? drawing.border?.transparency : undefined,
        );
        const borderDash = isPicture ? (drawing.border?.dash ?? 'solid') : 'solid';
        const visual = isPicture
          ? buildPictureVisualStyles(drawing)
          : drawing.effects
            ? buildPictureVisualStyles({ effects: drawing.effects })
            : undefined;
        const drawingOpacity = drawing.opacity ?? 1;
        const activeRotation = rotationDraft?.drawingId === drawing.id
          ? rotationDraft.rotation
          : (multiRotationDraft?.get(drawing.id) ?? drawingRotationOverrides?.get(drawing.id) ?? (drawing.placement.rotation ?? 0));
        const isTrue3d = hasTrue3dEffects(drawing.effects);
        const flat3dRotationTransform = !isTrue3d && drawing.effects ? (() => {
          const eff = resolveEffective3d(drawing.effects);
          if (eff.rotX || eff.rotY || eff.rotZ || eff.fov > 0.5) {
            const signedX = eff.rotX > 180 ? eff.rotX - 360 : eff.rotX;
            const signedY = eff.rotY > 180 ? eff.rotY - 360 : eff.rotY;
            const signedZ = eff.rotZ > 180 ? eff.rotZ - 360 : eff.rotZ;
            const parts: string[] = [
              `perspective(${Math.round(eff.fov > 0.5 ? Math.max(320, 900 - eff.fov * 6) : 700)}px)`,
            ];
            if (signedX) parts.push(`rotateX(${signedX}deg)`);
            if (signedY) parts.push(`rotateY(${signedY}deg)`);
            if (signedZ) parts.push(`rotateZ(${-signedZ}deg)`);
            return parts.join(' ');
          }
          return visual?.frameStyle.transform;
        })() : undefined;
        const flipParts = [
          ...(drawing.placement.flipH ? ['scaleX(-1)'] : []),
          ...(drawing.placement.flipV ? ['scaleY(-1)'] : []),
          ...(flat3dRotationTransform ? [flat3dRotationTransform] : []),
        ];
        const surfaceStyle: CSSProperties = {
          ...(isShape || isTrue3d ? {} : (visual?.frameStyle ?? {})),
          opacity: drawingOpacity,
          ...(flipParts.length > 0 && { transform: flipParts.join(' ') }),
        };
        const softMask = !isShape && visual && visual.softEdgeBlurPx > 0
          ? `radial-gradient(closest-side, #000 ${Math.max(40, 100 - visual.softEdgeBlurPx * 2)}%, transparent 100%)`
          : undefined;

        const activeAdjustments = adjustmentDraft?.drawingId === drawing.id
          ? adjustmentDraft.adjustments
          : (drawing.kind !== 'picture' ? drawing.adjustments : undefined);
        const activeCustomPaths = isShape
          ? (customPathsDraft?.drawingId === drawing.id ? customPathsDraft.paths : drawing.customPaths)
          : undefined;
        const isEditingPoints = isShape && singleSelected && !rangePicking && editPointsDrawingId === drawing.id;
        const resolvedEditPaths = isEditingPoints
          ? (activeCustomPaths ?? extractCustomPathsFromPreset(drawing.preset, activeAdjustments))
          : undefined;
        const shapeGeom = isShape
          ? buildShapeSvgPaths(drawing.preset, bounds.width, bounds.height, activeAdjustments)
          : undefined;
        const shapePathsToRender = isShape
          ? (activeCustomPaths
            ? buildSvgPathsFromCustomPaths(activeCustomPaths, bounds.width, bounds.height)
            : (shapeGeom?.paths ?? []))
          : [];
        const shapeFilterSpec = isShape ? getShapeSvgFilterSpec(drawing.effects, drawing.outline?.sketch) : { active: false };
        const shapeFilterId = `shape-fx-${drawing.id}`;
        const shapeFillId = `shape-fill-${drawing.id}`;
        const shapeFillAsset = isShape && drawing.fill?.kind === 'picture' && drawing.fill.mediaId
          ? mediaById.get(drawing.fill.mediaId)
          : undefined;
        const hasCustomShapeFill = isShape && (
          drawing.fill?.kind === 'gradient' ||
          drawing.fill?.kind === 'texture' ||
          (drawing.fill?.kind === 'picture' && Boolean(shapeFillAsset))
        );
        const shapeAdjustHandles = isShape && singleSelected && !rangePicking && !isEditingPoints
          ? getShapeAdjustmentHandles(drawing.preset, bounds.width, bounds.height, activeAdjustments)
          : [];
        const shapeFill = isShape
          ? (drawing.fill?.kind === 'none'
            ? 'none'
            : hasCustomShapeFill
              ? `url(#${shapeFillId})`
              : applyColorTransparency(`#${drawing.fill?.colorRgb ?? '4472C4'}`, drawing.fill?.transparency))
          : 'none';
        const shapeStrokeColor = isShape && drawing.outline?.colorRgb
          ? applyColorTransparency(`#${drawing.outline.colorRgb}`, drawing.outline.transparency)
          : 'none';
        const shapeStrokeWidth = isShape && drawing.outline ? (drawing.outline.width ?? 1.5) * scale : 0;
        const shapeStrokeDash = isShape && drawing.outline?.dash ? dashArrayFor(drawing.outline.dash, shapeStrokeWidth) : undefined;
        const shapeInsets = shapeGeom?.textInsets ?? { top: 6, right: 8, bottom: 6, left: 8 };
        const shapePad = isShape && drawing.textStyle?.padding ? drawing.textStyle.padding : undefined;
        const textEffect = isShape ? buildTextEffectStyles(drawing.textStyle, scale) : { style: {} };
        const shape3dTextTransform = isShape && isTrue3d ? (() => {
          const eff = resolveEffective3d(drawing.effects);
          const signedX = eff.rotX > 180 ? eff.rotX - 360 : eff.rotX;
          const signedY = eff.rotY > 180 ? eff.rotY - 360 : eff.rotY;
          const signedZ = eff.rotZ > 180 ? eff.rotZ - 360 : eff.rotZ;
          const parts: string[] = [];
          if (eff.fov > 0.5) parts.push(`perspective(${Math.round(Math.max(320, 900 - eff.fov * 6))}px)`);
          if (signedX) parts.push(`rotateX(${signedX}deg)`);
          if (signedY) parts.push(`rotateY(${signedY}deg)`);
          // Negate Z so CSS clockwise rotateZ matches WebGL2 Y-up counter-clockwise rotateZ.
          if (signedZ) parts.push(`rotateZ(${-signedZ}deg)`);
          return parts.length > 0 ? parts.join(' ') : undefined;
        })() : undefined;
        const textBoxPaddingStyle: CSSProperties = isShape ? {
          paddingTop: (shapePad ? shapePad.top * scale : shapeInsets.top),
          paddingRight: (shapePad ? shapePad.right * scale : shapeInsets.right),
          paddingBottom: (shapePad ? shapePad.bottom * scale : shapeInsets.bottom),
          paddingLeft: (shapePad ? shapePad.left * scale : shapeInsets.left),
          fontFamily: drawing.textStyle?.fontFamily ?? 'Calibri, Segoe UI, sans-serif',
          fontSize: `${(drawing.textStyle?.fontSize ?? 11) * scale}pt`,
          fontWeight: drawing.textStyle?.bold ? 700 : 400,
          fontStyle: drawing.textStyle?.italic ? 'italic' : 'normal',
          textDecoration: drawing.textStyle?.underline ? 'underline' : 'none',
          color: applyColorTransparency(`#${drawing.textStyle?.colorRgb ?? 'FFFFFF'}`, drawing.textStyle?.transparency),
          ...(drawing.textStyle?.outlineColorRgb && {
            WebkitTextStroke: `${Math.max(0.75, scale)}px ${applyColorTransparency(`#${drawing.textStyle.outlineColorRgb}`, drawing.textStyle.outlineTransparency)}`,
          }),
          textAlign: drawing.textStyle?.align ?? 'center',
          justifyContent: drawing.textStyle?.verticalAlign === 'top'
            ? 'flex-start'
            : drawing.textStyle?.verticalAlign === 'bottom'
              ? 'flex-end'
              : 'center',
          ...textEffect.style,
          ...(shape3dTextTransform ? {
            transform: textEffect.style.transform
              ? `${shape3dTextTransform} ${textEffect.style.transform}`
              : shape3dTextTransform,
          } : {}),
        } : {};

        const startPt = isConnector ? (activeConnectorDraft?.startPoint ?? drawing.startPoint) : undefined;
        const endPt = isConnector ? (activeConnectorDraft?.endPoint ?? drawing.endPoint) : undefined;
        const connStrokeColor = isConnector
          ? applyColorTransparency(`#${drawing.outline?.colorRgb ?? '5B9BD5'}`, drawing.outline?.transparency)
          : '#5B9BD5';
        const connStrokeWidth = isConnector ? Math.max(1, (drawing.outline?.width ?? 2) * scale) : 2;
        const connStrokeDash = isConnector && drawing.outline?.dash ? dashArrayFor(drawing.outline.dash, connStrokeWidth) : undefined;
        const connFilterSpec = isConnector ? getShapeSvgFilterSpec(drawing.effects, drawing.outline?.sketch) : { active: false };
        const connFilterId = `conn-fx-${drawing.id}`;
        const startMarkerId = `conn-start-${drawing.id}`;
        const endMarkerId = `conn-end-${drawing.id}`;

        return (
          <div
            key={drawing.id}
            ref={node => {
              if (node) drawingNodeRefs.current.set(drawing.id, node);
              else drawingNodeRefs.current.delete(drawing.id);
            }}
            tabIndex={0}
            role="group"
            aria-label={drawing.name}
            data-drawing-id={drawing.id}
            data-drawing-kind={drawing.kind}
            {...(isShape && { 'data-shape-preset': drawing.preset })}
            className={
              'drawing-object' +
              (isShape ? ' drawing-shape' : '') +
              (isConnector ? ' drawing-connector' : '') +
              (selected ? ' selected' : '') +
              (selected && isPicture && cropMode ? ' cropping' : '') +
              (rangePicking ? ' range-picking' : '')
            }
            style={{
              transform: `translate3d(${bounds.x}px, ${bounds.y}px, 0)${activeRotation ? ` rotate(${activeRotation}deg)` : ''}`,
              transformOrigin: `${(activeCrop.left + visibleW / 2) * 100}% ${(activeCrop.top + visibleH / 2) * 100}%`,
              width: bounds.width,
              height: bounds.height,
              zIndex: 10 + (drawing.placement.zIndex ?? 0),
            }}
            onPointerDown={event => {
              if (rangePicking || isEditingThisShape) return;
              const target = event.target as HTMLElement;
              const editPointAttr = target.closest<HTMLElement>('[data-edit-point]')?.dataset.editPoint;
              if (editPointAttr && isShape) {
                const [subStr, ptStr] = editPointAttr.split(':');
                beginEditPointDrag(event, drawing, Number(subStr), Number(ptStr), bounds);
                return;
              }
              const adjustKey = target.closest<HTMLElement>('[data-drawing-adjust]')?.dataset.drawingAdjust as 'adj1' | 'adj2' | undefined;
              if (adjustKey && isShape) {
                beginShapeAdjustDrag(event, drawing, adjustKey, bounds);
                return;
              }
              if (adjustKey && isConnector) {
                beginConnectorAdjustDrag(event, drawing, bounds);
                return;
              }
              const endpoint = target.closest<HTMLElement>('[data-connector-endpoint]')?.dataset.connectorEndpoint as 'start' | 'end' | undefined;
              if (endpoint && isConnector) {
                beginConnectorEndpointDrag(event as unknown as PointerEvent<HTMLDivElement>, drawing, endpoint);
                return;
              }
              if (target.closest('[data-drawing-rotate]')) {
                beginRotate(event, drawing);
                return;
              }
              const cropEdge = target.closest<HTMLElement>('[data-drawing-crop-edge]')?.dataset.drawingCropEdge as DrawingEdge | undefined;
              if (cropEdge && isPicture) {
                beginDrag(event, drawing, 'crop', cropEdge);
                return;
              }
              const edge = target.closest<HTMLElement>('[data-drawing-edge]')?.dataset.drawingEdge as DrawingEdge | undefined;
              beginDrag(event, drawing, edge ? 'resize' : 'move', edge);
            }}
            onDoubleClick={event => {
              if (rangePicking || !isShape || isEditingThisShape) return;
              event.stopPropagation();
              if (!selectedSet.has(drawing.id)) onSelectDrawing(drawing.id, false);
              startEditingShape(drawing);
            }}
            onPointerMove={updateDrag}
            onPointerUp={finishDrag}
            onPointerCancel={cancelDrag}
            onLostPointerCapture={cancelDrag}
            onKeyDown={event => handleKeyDown(event, drawing)}
            onContextMenu={event => {
              if (rangePicking) return;
              event.preventDefault();
              event.stopPropagation();
              if (!selectedSet.has(drawing.id)) {
                onSelectDrawing(drawing.id, false);
              } else if (onMixedContextMenu) {
                onMixedContextMenu(event.clientX, event.clientY);
                return;
              }
              setContextMenu({ drawing, x: event.clientX, y: event.clientY });
            }}
          >
            {isPicture && asset && singleSelected && !rangePicking && cropMode && visual && (
              <>
                <div className="drawing-crop-ghost" aria-hidden="true">
                  <img
                    src={`data:${asset.mimeType};base64,${asset.dataBase64}`}
                    alt=""
                    draggable={false}
                    style={{ ...(visual.imgFilter && { filter: visual.imgFilter }) }}
                  />
                </div>
                <div
                  className="drawing-crop-box"
                  aria-hidden="true"
                  style={{
                    left: `${activeCrop.left * 100}%`,
                    top: `${activeCrop.top * 100}%`,
                    right: `${activeCrop.right * 100}%`,
                    bottom: `${activeCrop.bottom * 100}%`,
                  }}
                />
              </>
            )}
            <div className="drawing-visual-surface" style={surfaceStyle}>
              {isPicture && asset && visual && isTrue3d && !(singleSelected && !rangePicking && cropMode) && (
                <Drawing3dCanvas
                  width={bounds.width}
                  height={bounds.height}
                  svgPaths={[`M 0 0 L ${bounds.width} 0 L ${bounds.width} ${bounds.height} L 0 ${bounds.height} Z`]}
                  effects={drawing.effects!}
                  opacity={drawingOpacity}
                  asset={asset}
                />
              )}

              {isPicture && asset && visual && (!isTrue3d || (singleSelected && !rangePicking && cropMode)) && (
                <>
                  <div
                    className="drawing-picture-viewport"
                    style={{
                      left: `${activeCrop.left * 100}%`,
                      top: `${activeCrop.top * 100}%`,
                      right: `${activeCrop.right * 100}%`,
                      bottom: `${activeCrop.bottom * 100}%`,
                      ...(visual.borderRadius && { borderRadius: visual.borderRadius }),
                      ...(softMask && { maskImage: softMask, WebkitMaskImage: softMask }),
                    }}
                  >
                    <img
                      src={`data:${asset.mimeType};base64,${asset.dataBase64}`}
                      alt={drawing.decorative ? '' : (drawing.altText ?? drawing.name)}
                      aria-hidden={drawing.decorative ? true : undefined}
                      draggable={false}
                      style={{
                        width: `${(100 / visibleW)}%`,
                        height: `${(100 / visibleH)}%`,
                        transform: `translate(${-activeCrop.left * 100}%, ${-activeCrop.top * 100}%)`,
                        ...(visual.imgFilter && { filter: visual.imgFilter }),
                      }}
                    />
                  </div>

                  {visual.bevelShadow && (
                    <div
                      className="picture-bevel-overlay"
                      aria-hidden="true"
                      style={{
                        left: `${activeCrop.left * 100}%`,
                        top: `${activeCrop.top * 100}%`,
                        right: `${activeCrop.right * 100}%`,
                        bottom: `${activeCrop.bottom * 100}%`,
                        boxShadow: visual.bevelShadow,
                        ...(visual.borderRadius && { borderRadius: visual.borderRadius }),
                      }}
                    />
                  )}

                  {drawing.border && borderWidthPx > 0 && (
                    <svg
                      className="drawing-border-svg"
                      aria-hidden="true"
                      width="100%"
                      height="100%"
                      viewBox={`0 0 ${Math.max(1, bounds.width)} ${Math.max(1, bounds.height)}`}
                      preserveAspectRatio="none"
                    >
                      <rect
                        x={bounds.width * activeCrop.left + borderWidthPx / 2}
                        y={bounds.height * activeCrop.top + borderWidthPx / 2}
                        width={Math.max(1, bounds.width * visibleW - borderWidthPx)}
                        height={Math.max(1, bounds.height * visibleH - borderWidthPx)}
                        rx={visual.borderRadius === '9999px' ? Math.min(bounds.width, bounds.height) / 2 : visual.borderRadius ? 12 : 0}
                        fill="none"
                        stroke={borderColor}
                        strokeWidth={borderWidthPx}
                        strokeDasharray={dashArrayFor(borderDash, borderWidthPx)}
                      />
                    </svg>
                  )}
                </>
              )}

              {isShape && shapeGeom && (
                <>
                  {isTrue3d ? (
                    <Drawing3dCanvas
                      width={bounds.width}
                      height={bounds.height}
                      svgPaths={shapePathsToRender.map(seg => seg.d)}
                      effects={drawing.effects!}
                      {...(drawing.fill?.colorRgb !== undefined ? { baseColorRgb: drawing.fill.colorRgb } : {})}
                      {...(drawing.outline?.colorRgb !== undefined ? { outlineColorRgb: drawing.outline.colorRgb } : {})}
                      {...(shapeStrokeWidth > 0 ? { outlineWidthPx: shapeStrokeWidth } : {})}
                      opacity={drawingOpacity}
                      {...(shapeFillAsset ? { asset: shapeFillAsset } : {})}
                    />
                  ) : (
                    <svg
                      className="drawing-shape-svg"
                      width="100%"
                      height="100%"
                      viewBox={`0 0 ${Math.max(1, bounds.width)} ${Math.max(1, bounds.height)}`}
                      {...(shapeFilterSpec.active && { 'data-shape-filter': 'active' })}
                      aria-hidden="true"
                    >
                      {hasCustomShapeFill && drawing.fill && (
                        <ShapeFillDefs id={shapeFillId} fill={drawing.fill} media={shapeFillAsset} />
                      )}
                      {shapeFilterSpec.active && <ShapeSvgFilterDefs id={shapeFilterId} spec={shapeFilterSpec} />}
                      <g filter={shapeFilterSpec.active ? `url(#${shapeFilterId})` : undefined}>
                        {shapePathsToRender.map((seg, idx) => {
                          const separateCrispStroke = Boolean(
                            shapeFilterSpec.active &&
                            shapeFilterSpec.bevel &&
                            !shapeFilterSpec.sketch &&
                            !shapeFilterSpec.softEdgeBlur &&
                            shapeStrokeColor !== 'none' &&
                            shapeStrokeWidth > 0,
                          );
                          return (
                            <g key={idx}>
                              <path
                                d={seg.d}
                                fill={seg.noFill ? 'none' : shapeFill}
                                fillRule={seg.fillRule}
                                stroke={separateCrispStroke || seg.noStroke ? 'none' : shapeStrokeColor}
                                strokeWidth={separateCrispStroke || seg.noStroke ? 0 : shapeStrokeWidth}
                                strokeDasharray={shapeStrokeDash}
                                strokeLinejoin="round"
                                strokeLinecap="round"
                              />
                              {seg.shade === 'darken' && !seg.noFill && shapeFill !== 'none' && (
                                <path d={seg.d} fill="rgba(0, 0, 0, 0.22)" fillRule={seg.fillRule} stroke="none" />
                              )}
                              {seg.shade === 'lighten' && !seg.noFill && shapeFill !== 'none' && (
                                <path d={seg.d} fill="rgba(255, 255, 255, 0.22)" fillRule={seg.fillRule} stroke="none" />
                              )}
                            </g>
                          );
                        })}
                      </g>
                      {shapeFilterSpec.active && shapeFilterSpec.bevel && !shapeFilterSpec.sketch && !shapeFilterSpec.softEdgeBlur && shapeStrokeColor !== 'none' && shapeStrokeWidth > 0 && (
                        <g>
                          {shapePathsToRender.map((seg, idx) => seg.noStroke ? null : (
                            <path
                              key={idx}
                              d={seg.d}
                              fill="none"
                              stroke={shapeStrokeColor}
                              strokeWidth={shapeStrokeWidth}
                              strokeDasharray={shapeStrokeDash}
                              strokeLinejoin="round"
                              strokeLinecap="round"
                            />
                          ))}
                        </g>
                      )}
                    </svg>
                  )}
                  {isEditingThisShape ? (
                    <div className="drawing-shape-text-wrap" style={textBoxPaddingStyle}>
                      <div
                        ref={shapeEditorRef}
                        role="textbox"
                        aria-multiline="true"
                        contentEditable
                        suppressContentEditableWarning
                        className="drawing-shape-editor"
                        aria-label={`Edit ${drawing.name} text`}
                        style={{
                          textAlign: drawing.textStyle?.align ?? 'center',
                          color: textBoxPaddingStyle.color,
                          fontFamily: textBoxPaddingStyle.fontFamily,
                          fontSize: textBoxPaddingStyle.fontSize,
                          fontWeight: textBoxPaddingStyle.fontWeight,
                          fontStyle: textBoxPaddingStyle.fontStyle,
                          textDecoration: textBoxPaddingStyle.textDecoration,
                          WebkitTextStroke: textBoxPaddingStyle.WebkitTextStroke,
                          textShadow: textBoxPaddingStyle.textShadow,
                        }}
                        onInput={event => {
                          const editor = event.currentTarget;
                          const nextText = readEditorPlainText(editor);
                          const prevText = editingDraftTextRef.current;
                          editingDraftTextRef.current = nextText;
                          setEditingDraftText(nextText);
                          if (editingDraftRuns && editingDraftRuns.length > 0) {
                            const updatedRuns = updateTextPreservingRuns(prevText, editingDraftRuns, nextText);
                            skipNextDomSyncRef.current = true;
                            setEditingDraftRuns(updatedRuns);
                          }
                          const sel = readEditorSelectionOffsets(editor);
                          editingSelectionRef.current = sel;
                          onShapeTextSelectionChange?.({
                            drawingId: drawing.id,
                            text: nextText,
                            start: sel.start,
                            end: sel.end,
                          });
                        }}
                        onPointerDown={event => event.stopPropagation()}
                        onDoubleClick={event => {
                          event.stopPropagation();
                          syncEditorSelection(event.currentTarget);
                        }}
                        onMouseUp={event => {
                          syncEditorSelection(event.currentTarget);
                        }}
                        onKeyUp={event => {
                          syncEditorSelection(event.currentTarget);
                        }}
                        onBlur={event => {
                          const related = event.relatedTarget as HTMLElement | null;
                          if (related?.closest('.shape-mini-toolbar, .shape-mini-color-popover, .ribbon, .ribbon-flyout, .ribbon-palette')) return;
                          commitEditingShape(drawing, false);
                        }}
                        onKeyDown={event => {
                          event.stopPropagation();
                          if (event.key === 'Escape') {
                            event.preventDefault();
                            commitEditingShape(drawing, true);
                          }
                        }}
                      />
                      <ShapeTextMiniToolbar
                        anchorElement={drawingNodeRefs.current.get(drawing.id) ?? null}
                        textStyle={getEffectiveStyleAtRange(
                          editingDraftText,
                          editingDraftRuns,
                          drawing.textStyle,
                          editingSelectionRef.current.start,
                          editingSelectionRef.current.end,
                        )}
                        isTextBox={drawing.preset === 'textBox'}
                        onUpdateTextStyle={patch => {
                          const sel = editingSelectionRef.current;
                          const curText = editingDraftTextRef.current;
                          const paragraphLevel = 'align' in patch || 'verticalAlign' in patch;
                          if (!paragraphLevel && sel.start < sel.end && curText.length > 0) {
                            const nextRuns = applyStyleToTextRange(curText, editingDraftRuns, sel.start, sel.end, patch);
                            lastExternalRunsSigRef.current = JSON.stringify(nextRuns);
                            setEditingDraftRuns(nextRuns);
                            setEditorSyncTick(t => t + 1);
                            onUpdateShapeStyle?.(drawing.id, { text: curText, textRuns: nextRuns });
                          } else {
                            const clearedRuns = clearRunKeysForWholeShapePatch(editingDraftRuns, patch);
                            lastExternalRunsSigRef.current = JSON.stringify(clearedRuns ?? null);
                            setEditingDraftRuns(clearedRuns);
                            setEditorSyncTick(t => t + 1);
                            onUpdateShapeStyle?.(drawing.id, { textStyle: patch });
                          }
                          void editingSelectionTick;
                        }}
                        onStepFontSize={direction => {
                          const sel = editingSelectionRef.current;
                          const curText = editingDraftTextRef.current;
                          if (sel.start < sel.end && curText.length > 0) {
                            const baseSize = drawing.textStyle?.fontSize ?? 11;
                            const nextRuns = stepFontSizeInTextRange(curText, editingDraftRuns, baseSize, sel.start, sel.end, direction);
                            lastExternalRunsSigRef.current = JSON.stringify(nextRuns);
                            setEditingDraftRuns(nextRuns);
                            setEditorSyncTick(t => t + 1);
                            onUpdateShapeStyle?.(drawing.id, { text: curText, textRuns: nextRuns });
                          } else {
                            const stepped = stepWholeShapeFontSize(curText, editingDraftRuns, drawing.textStyle, direction);
                            lastExternalRunsSigRef.current = JSON.stringify(stepped.textRuns ?? null);
                            setEditingDraftRuns(stepped.textRuns);
                            setEditorSyncTick(t => t + 1);
                            onUpdateShapeStyle?.(drawing.id, { textStyle: stepped.textStyle, textRuns: stepped.textRuns ?? null });
                          }
                          void editingSelectionTick;
                        }}
                        onReturnEditorFocus={() => {
                          window.requestAnimationFrame(() => {
                            const editor = shapeEditorRef.current;
                            if (!editor) return;
                            editor.focus({ preventScroll: true });
                            restoreEditorSelectionOffsets(
                              editor,
                              editingSelectionRef.current.start,
                              editingSelectionRef.current.end,
                            );
                          });
                        }}
                        onToolbarBlur={relatedTarget => {
                          const el = relatedTarget as HTMLElement | null;
                          if (el === shapeEditorRef.current || el?.closest('.shape-mini-toolbar, .shape-mini-color-popover, .ribbon, .ribbon-flyout, .ribbon-palette')) {
                            return;
                          }
                          commitEditingShape(drawing, false);
                        }}
                      />
                    </div>
                  ) : drawing.text ? (
                    textEffect.transformPreset?.pathD ? (
                      <div className="drawing-shape-text" style={textBoxPaddingStyle}>
                        <svg className="drawing-shape-text-path-svg" viewBox="0 0 100 100" aria-hidden="true">
                          <defs>
                            <path id={`shape-text-path-${drawing.id}`} d={textEffect.transformPreset.pathD} />
                          </defs>
                          <text
                            fontFamily={textBoxPaddingStyle.fontFamily}
                            fontSize={13 * scale}
                            fontWeight={drawing.textStyle?.bold ? 700 : 400}
                            fontStyle={drawing.textStyle?.italic ? 'italic' : 'normal'}
                            fill={typeof textBoxPaddingStyle.color === 'string' ? textBoxPaddingStyle.color : '#FFFFFF'}
                            stroke={drawing.textStyle?.outlineColorRgb ? `#${drawing.textStyle.outlineColorRgb}` : 'none'}
                            strokeWidth={drawing.textStyle?.outlineColorRgb ? 0.8 : 0}
                          >
                            <textPath href={`#shape-text-path-${drawing.id}`} startOffset={textEffect.transformPreset.startOffset ?? '50%'} textAnchor="middle">
                              {drawing.textRuns && drawing.textRuns.length > 0
                                ? drawing.textRuns.map((run, idx) => (
                                  <tspan
                                    key={idx}
                                    fill={run.style?.colorRgb ? `#${run.style.colorRgb}` : undefined}
                                    fontSize={run.style?.fontSize !== undefined ? `${run.style.fontSize * scale}pt` : undefined}
                                    fontWeight={run.style?.bold !== undefined ? (run.style.bold ? 700 : 400) : undefined}
                                    fontStyle={run.style?.italic !== undefined ? (run.style.italic ? 'italic' : 'normal') : undefined}
                                    fontFamily={run.style?.fontFamily}
                                  >
                                    {run.text}
                                  </tspan>
                                ))
                                : drawing.text}
                            </textPath>
                          </text>
                        </svg>
                      </div>
                    ) : textEffect.transformPreset?.group === 'warp' ? (
                      <div className="drawing-shape-text" style={textBoxPaddingStyle}>
                        <ShapeWarpedTextCanvas
                          width={Math.max(16, bounds.width - (shapePad ? (shapePad.left + shapePad.right) * scale : shapeInsets.left + shapeInsets.right))}
                          height={Math.max(16, bounds.height - (shapePad ? (shapePad.top + shapePad.bottom) * scale : shapeInsets.top + shapeInsets.bottom))}
                          presetId={textEffect.transformPreset.id}
                          text={drawing.text}
                          textStyle={drawing.textStyle}
                          textRuns={drawing.textRuns}
                          scale={scale}
                        />
                      </div>
                    ) : (
                      <div className="drawing-shape-text" style={textBoxPaddingStyle}>
                        <span>
                          {drawing.textRuns && drawing.textRuns.length > 0
                            ? drawing.textRuns.map((run, idx) => (
                              <span key={idx} style={buildTextRunSpanStyle(run.style, scale)}>
                                {run.text}
                              </span>
                            ))
                            : drawing.text}
                        </span>
                        {textEffect.reflection && (
                          <span
                            className="drawing-shape-text-reflection"
                            aria-hidden="true"
                            style={{
                              opacity: textEffect.reflection.startOpacity,
                              marginTop: `${textEffect.reflection.offsetPx}px`,
                            }}
                          >
                            {drawing.text}
                          </span>
                        )}
                      </div>
                    )
                  ) : null}
                </>
              )}

              {isConnector && startPt && endPt && (
                <svg
                  className="drawing-connector-svg"
                  width="100%"
                  height="100%"
                  viewBox={`0 0 ${Math.max(1, bounds.width)} ${Math.max(1, bounds.height)}`}
                  style={{ overflow: 'visible' }}
                  {...(connFilterSpec.active && { 'data-shape-filter': 'active' })}
                  aria-hidden="true"
                >
                  <defs>
                    <ConnectorArrowMarker id={startMarkerId} kind={drawing.startArrow} color={connStrokeColor} />
                    <ConnectorArrowMarker id={endMarkerId} kind={drawing.endArrow} color={connStrokeColor} />
                    {connFilterSpec.active && <ShapeFilterElement id={connFilterId} spec={connFilterSpec} />}
                  </defs>
                  {(() => {
                    const sx = startPt.x * bounds.width;
                    const sy = startPt.y * bounds.height;
                    const ex = endPt.x * bounds.width;
                    const ey = endPt.y * bounds.height;
                    const d = buildConnectorSvgPath(drawing.routing, sx, sy, ex, ey, activeAdjustments);
                    return (
                      <>
                        <path d={d} fill="none" stroke="transparent" strokeWidth={14} className="drawing-connector-hit" />
                        <path
                          d={d}
                          fill="none"
                          stroke={connStrokeColor}
                          strokeWidth={connStrokeWidth}
                          strokeDasharray={connStrokeDash}
                          strokeLinecap="round"
                          strokeLinejoin="round"
                          filter={connFilterSpec.active ? `url(#${connFilterId})` : undefined}
                          markerStart={drawing.startArrow && drawing.startArrow !== 'none' ? `url(#${startMarkerId})` : undefined}
                          markerEnd={drawing.endArrow && drawing.endArrow !== 'none' ? `url(#${endMarkerId})` : undefined}
                        />
                      </>
                    );
                  })()}
                </svg>
              )}
            </div>

            {isPicture && asset && visual?.reflection && (
              <div
                className="picture-reflection-wrap"
                aria-hidden="true"
                style={{
                  top: `calc(100% + ${visual.reflection.offsetPx * scale}px)`,
                  height: `${visual.reflection.heightPct}%`,
                  opacity: visual.reflection.startOpacity * drawingOpacity,
                }}
              >
                <img
                  src={`data:${asset.mimeType};base64,${asset.dataBase64}`}
                  alt=""
                  draggable={false}
                  style={{ ...(visual.imgFilter && { filter: visual.imgFilter }) }}
                />
              </div>
            )}

            {isShape && visual?.reflection && (
              <div
                className="drawing-shape-reflection-wrap"
                aria-hidden="true"
                style={{
                  top: `calc(100% + ${visual.reflection.offsetPx * scale}px)`,
                  opacity: visual.reflection.startOpacity * drawingOpacity,
                }}
              >
                <svg
                  className="drawing-shape-svg"
                  width="100%"
                  height="100%"
                  viewBox={`0 0 ${Math.max(1, bounds.width)} ${Math.max(1, bounds.height)}`}
                >
                  {shapePathsToRender.map((seg, idx) => (
                    <g key={idx}>
                      <path
                        d={seg.d}
                        fill={seg.noFill ? 'none' : shapeFill}
                        fillRule={seg.fillRule}
                        stroke={seg.noStroke ? 'none' : shapeStrokeColor}
                        strokeWidth={seg.noStroke ? 0 : shapeStrokeWidth}
                      />
                      {seg.shade === 'darken' && !seg.noFill && shapeFill !== 'none' && (
                        <path d={seg.d} fill="rgba(0, 0, 0, 0.22)" fillRule={seg.fillRule} stroke="none" />
                      )}
                      {seg.shade === 'lighten' && !seg.noFill && shapeFill !== 'none' && (
                        <path d={seg.d} fill="rgba(255, 255, 255, 0.22)" fillRule={seg.fillRule} stroke="none" />
                      )}
                    </g>
                  ))}
                </svg>
              </div>
            )}

            {isEditingPoints && resolvedEditPaths && (
              <>
                <svg
                  className="drawing-edit-points-svg drawing-edit-points-outline"
                  width="100%"
                  height="100%"
                  viewBox={`0 0 ${Math.max(1, bounds.width)} ${Math.max(1, bounds.height)}`}
                  aria-hidden="true"
                >
                  {shapePathsToRender.map((seg, idx) => (
                    <path
                      key={idx}
                      d={seg.d}
                      fill="none"
                      stroke="#ff0000"
                      strokeWidth={1.5}
                      strokeLinejoin="round"
                      strokeLinecap="round"
                    />
                  ))}
                </svg>
                {resolvedEditPaths.flatMap((sub, subIdx) =>
                  sub.points.map((pt, ptIdx) => (
                    <button
                      key={`${subIdx}:${ptIdx}`}
                      type="button"
                      className="drawing-edit-point-handle"
                      data-edit-point={`${subIdx}:${ptIdx}`}
                      aria-label={`Edit point ${subIdx + 1}-${ptIdx + 1}`}
                      title={`Drag point ${subIdx + 1}-${ptIdx + 1}`}
                      style={{
                        left: `${pt.x * bounds.width}px`,
                        top: `${pt.y * bounds.height}px`,
                      }}
                    />
                  )),
                )}
              </>
            )}

            {isConnector && singleSelected && !rangePicking && startPt && endPt && (() => {
              const connAdj = getConnectorAdjustmentHandle(
                drawing.routing,
                startPt.x * bounds.width,
                startPt.y * bounds.height,
                endPt.x * bounds.width,
                endPt.y * bounds.height,
                activeAdjustments,
              );
              return (
                <>
                  <button
                    type="button"
                    className="drawing-connector-endpoint"
                    data-connector-endpoint="start"
                    aria-label={`Move ${drawing.name} start point`}
                    title="Drag to move start point (hold Shift for 45° snap)"
                    style={{ left: `${startPt.x * 100}%`, top: `${startPt.y * 100}%` }}
                  />
                  <button
                    type="button"
                    className="drawing-connector-endpoint"
                    data-connector-endpoint="end"
                    aria-label={`Move ${drawing.name} end point`}
                    title="Drag to move end point (hold Shift for 45° snap)"
                    style={{ left: `${endPt.x * 100}%`, top: `${endPt.y * 100}%` }}
                  />
                  {connAdj && (
                    <button
                      type="button"
                      className="drawing-adjustment-handle"
                      data-drawing-adjust={connAdj.key}
                      aria-label={connAdj.label}
                      title={connAdj.label}
                      style={{ left: `${connAdj.x}px`, top: `${connAdj.y}px` }}
                    />
                  )}
                </>
              );
            })()}

            {!isConnector && selected && !rangePicking && !(isPicture && cropMode) && !isEditingPoints && (
              <div
                className="drawing-selection-frame"
                style={{
                  left: `${activeCrop.left * 100}%`,
                  top: `${activeCrop.top * 100}%`,
                  right: `${activeCrop.right * 100}%`,
                  bottom: `${activeCrop.bottom * 100}%`,
                }}
              >
                {singleSelected && drawingEdges.map(edge => (
                  <button
                    key={edge}
                    type="button"
                    className={'figure-handle ' + edge}
                    data-drawing-edge={edge}
                    aria-label={`Resize ${drawing.name} ${edge.replace('-', ' ')}`}
                    title={`Resize ${edge.replace('-', ' ')}`}
                    style={{ cursor: rotatedResizeCursor(edge, activeRotation) }}
                  />
                ))}
                {singleSelected && shapeAdjustHandles.map(handle => (
                  <button
                    key={handle.key}
                    type="button"
                    className="drawing-adjustment-handle"
                    data-drawing-adjust={handle.key}
                    aria-label={handle.label}
                    title={handle.label}
                    style={{ left: `${handle.x}px`, top: `${handle.y}px` }}
                  />
                ))}
                {singleSelected && (
                  <>
                    <span className="drawing-rotate-stem" aria-hidden="true" />
                    <button
                      type="button"
                      className="drawing-rotate-handle"
                      data-drawing-rotate="true"
                      aria-label={`Rotate ${drawing.name}`}
                      title={`Rotate ${drawing.name} (hold Shift for 15° steps)`}
                    >
                      <svg width="12" height="12" viewBox="0 0 16 16" aria-hidden="true">
                        <path
                          d="M12.5 5.5 A5 5 0 1 0 13 9 M10.5 5.5 H13.2 V2.8"
                          fill="none"
                          stroke="currentColor"
                          strokeWidth="1.5"
                          strokeLinecap="round"
                          strokeLinejoin="round"
                        />
                      </svg>
                    </button>
                  </>
                )}
              </div>
            )}

            {isPicture && singleSelected && !rangePicking && cropMode && drawingEdges.map(edge => {
              const handleLeft = edge.includes('left')
                ? `${activeCrop.left * 100}%`
                : edge.includes('right')
                  ? `${(1 - activeCrop.right) * 100}%`
                  : `${(activeCrop.left + visibleW / 2) * 100}%`;
              const handleTop = edge.includes('top')
                ? `${activeCrop.top * 100}%`
                : edge.includes('bottom')
                  ? `${(1 - activeCrop.bottom) * 100}%`
                  : `${(activeCrop.top + visibleH / 2) * 100}%`;
              return (
                <button
                  key={edge}
                  type="button"
                  className={'drawing-crop-handle ' + edge}
                  data-drawing-crop-edge={edge}
                  aria-label={`Crop ${drawing.name} ${edge.replace('-', ' ')}`}
                  title={`Crop ${edge.replace('-', ' ')}`}
                  style={{ left: handleLeft, top: handleTop, cursor: rotatedResizeCursor(edge, activeRotation) }}
                >
                  <CropHandleSvg edge={edge} />
                </button>
              );
            })}
          </div>
        );
      })}

      {(() => {
        const selectedVisible = visibleDrawings.filter(d => selectedSet.has(d.id));
        const isSingleGroup = !suppressGroupFrame && !rangePicking && selectedVisible.length >= 2 &&
          selectedVisible.every(d => d.groupId !== undefined && d.groupId === selectedVisible[0]?.groupId);
        if (!isSingleGroup) return null;
        const memberRects = selectedVisible
          .map(d => {
            const draftRect = multiBoxDraft?.get(d.id);
            const placement = draftRect
              ? { ...d.placement, ...drawingPlacementFromRect(draftRect, rows, columns, scale) }
              : d.placement;
            const rect = drawingScreenRect(placement, rows, columns, scale, scrollX, scrollY, headerLeft, headerTop);
            if (!rect) return undefined;
            const crop = d.kind === 'picture' ? normalizeCrop(d.crop) : emptyCrop;
            return {
              x: rect.x + crop.left * rect.width,
              y: rect.y + crop.top * rect.height,
              width: rect.width * Math.max(0.05, 1 - crop.left - crop.right),
              height: rect.height * Math.max(0.05, 1 - crop.top - crop.bottom),
            };
          })
          .filter((r): r is FigureRect => r !== undefined);
        if (memberRects.length < 2) return null;
        const minX = Math.min(...memberRects.map(r => r.x));
        const minY = Math.min(...memberRects.map(r => r.y));
        const maxR = Math.max(...memberRects.map(r => r.x + r.width));
        const maxB = Math.max(...memberRects.map(r => r.y + r.height));
        const groupScreen: FigureRect = { x: minX, y: minY, width: maxR - minX, height: maxB - minY };
        const maxZ = Math.max(...selectedVisible.map(d => 10 + (d.placement.zIndex ?? 0)));
        return (
          <div
            className="drawing-group-frame"
            aria-label="Grouped pictures frame"
            style={{
              transform: `translate3d(${groupScreen.x}px, ${groupScreen.y}px, 0)${groupFrameAngle ? ` rotate(${groupFrameAngle}deg)` : ''}`,
              width: groupScreen.width,
              height: groupScreen.height,
              zIndex: maxZ + 1,
            }}
          >
            <span className="drawing-rotate-stem" aria-hidden="true" />
            <button
              type="button"
              className="drawing-rotate-handle"
              data-drawing-group-rotate="true"
              aria-label="Rotate Group"
              title="Rotate Group (hold Shift for 15° steps)"
              onPointerDown={event => beginGroupRotate(event, selectedVisible, groupScreen)}
              onPointerMove={updateDrag}
              onPointerUp={finishDrag}
              onPointerCancel={cancelDrag}
              onLostPointerCapture={cancelDrag}
            >
              <svg width="12" height="12" viewBox="0 0 16 16" aria-hidden="true">
                <path
                  d="M12.5 5.5 A5 5 0 1 0 13 9 M10.5 5.5 H13.2 V2.8"
                  fill="none"
                  stroke="currentColor"
                  strokeWidth="1.5"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
            </button>
          </div>
        );
      })()}

      <input
        ref={changeInputRef}
        type="file"
        hidden
        style={{ display: 'none' }}
        accept="image/png,image/jpeg,image/webp,image/svg+xml,.png,.jpg,.jpeg,.webp,.svg"
        aria-label="Choose replacement picture from context menu"
        data-testid="context-change-picture-input"
        tabIndex={-1}
        onChange={handleChangePictureInput}
      />

      {contextMenu && createPortal(
        <div
          ref={contextMenuRef}
          className="ribbon-flyout chart-context-menu"
          role="menu"
          aria-label={contextMenu.drawing.kind === 'picture' ? 'Picture context menu' : 'Drawing context menu'}
          style={{
            left: contextMenuPos?.left ?? Math.max(8, Math.min(contextMenu.x, (typeof window !== 'undefined' ? window.innerWidth : 1280) - 220)),
            top: contextMenuPos?.top ?? Math.max(8, Math.min(contextMenu.y, (typeof window !== 'undefined' ? window.innerHeight : 800) - 380)),
            maxHeight: contextMenuPos?.maxHeight ?? (typeof window !== 'undefined' ? Math.max(120, window.innerHeight - 16) : 784),
            overflowY: 'auto',
          }}
          onPointerDown={event => event.stopPropagation()}
        >
          <button
            type="button"
            role="menuitem"
            onMouseEnter={closeContextSubmenuImmediate}
            onClick={() => {
              onCutDrawing(contextMenu.drawing.id);
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="cut" /></span>
            <span className="ribbon-flyout-label">Cut</span>
          </button>
          <button
            type="button"
            role="menuitem"
            onMouseEnter={closeContextSubmenuImmediate}
            onClick={() => {
              onCopyDrawing(contextMenu.drawing.id);
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="copy" /></span>
            <span className="ribbon-flyout-label">Copy</span>
          </button>
          <button
            type="button"
            role="menuitem"
            disabled={!hasClipboardDrawing}
            onMouseEnter={closeContextSubmenuImmediate}
            onClick={() => {
              onPasteDrawing();
              setContextMenu(undefined);
            }}
          >
            <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="paste" /></span>
            <span className="ribbon-flyout-label">Paste</span>
          </button>
          {contextMenu.drawing.kind === 'shape' && (
            <div className="ribbon-flyout-divider" role="none">
              <button
                type="button"
                role="menuitem"
                onMouseEnter={closeContextSubmenuImmediate}
                onClick={() => {
                  const targetShape = contextMenu.drawing;
                  setContextMenu(undefined);
                  if (targetShape.kind === 'shape') startEditingShape(targetShape);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="editText" /></span>
                <span className="ribbon-flyout-label">Edit Text</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onMouseEnter={closeContextSubmenuImmediate}
                onClick={() => {
                  const targetId = contextMenu.drawing.id;
                  setContextMenu(undefined);
                  onEditPoints?.(targetId);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="editPoints" /></span>
                <span className="ribbon-flyout-label">Edit Points</span>
              </button>
            </div>
          )}
          {contextMenu.drawing.kind === 'picture' && (
            <>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onSetPictureInCell(contextMenu.drawing.id, true);
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="inCell" /></span>
                  <span className="ribbon-flyout-label">Place in Cell</span>
                </button>
              </div>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    changeTargetIdRef.current = contextMenu.drawing.id;
                    setContextMenu(undefined);
                    changeInputRef.current?.click();
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="change" /></span>
                  <span className="ribbon-flyout-label">Change Picture</span>
                </button>
              </div>
            </>
          )}
          <div className="ribbon-flyout-divider" role="none">
            <button
              ref={groupSubTriggerRef}
              type="button"
              role="menuitem"
              className="context-menu-submenu-item"
              aria-haspopup="menu"
              aria-expanded={contextSubmenu === 'group'}
              disabled={!canGroup && !canRegroup && !canUngroup}
              onMouseEnter={() => {
                if (canGroup || canRegroup || canUngroup) openContextSubmenu('group');
                else closeContextSubmenuImmediate();
              }}
              onMouseLeave={event => {
                const related = event.relatedTarget;
                if (!(related instanceof Node) || !contextSubmenuRef.current?.contains(related)) {
                  scheduleSubmenuClose();
                }
              }}
              onClick={() => { if (canGroup || canRegroup || canUngroup) openContextSubmenu('group'); }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="group" /></span>
              <span className="ribbon-flyout-label">Group</span>
              <span className="context-menu-arrow-slot" aria-hidden="true">
                <span className="ribbon-submenu-chevron" />
              </span>
            </button>
            <div className="context-menu-split-row" role="none">
              <button
                type="button"
                role="menuitem"
                className="context-menu-split-main"
                onMouseEnter={closeContextSubmenuImmediate}
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'bringToFront');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="bringToFront" /></span>
                <span className="ribbon-flyout-label">Bring to Front</span>
              </button>
              <button
                ref={bringSubTriggerRef}
                type="button"
                role="menuitem"
                className="context-menu-split-arrow"
                aria-label="Bring to Front options"
                aria-haspopup="menu"
                aria-expanded={contextSubmenu === 'bringToFront'}
                onMouseEnter={() => openContextSubmenu('bringToFront')}
                onMouseLeave={event => {
                  const related = event.relatedTarget;
                  if (!(related instanceof Node) || !contextSubmenuRef.current?.contains(related)) {
                    scheduleSubmenuClose();
                  }
                }}
                onClick={() => openContextSubmenu('bringToFront')}
              >
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            </div>
            <div className="context-menu-split-row" role="none">
              <button
                type="button"
                role="menuitem"
                className="context-menu-split-main"
                onMouseEnter={closeContextSubmenuImmediate}
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'sendToBack');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="sendToBack" /></span>
                <span className="ribbon-flyout-label">Send to Back</span>
              </button>
              <button
                ref={sendSubTriggerRef}
                type="button"
                role="menuitem"
                className="context-menu-split-arrow"
                aria-label="Send to Back options"
                aria-haspopup="menu"
                aria-expanded={contextSubmenu === 'sendToBack'}
                onMouseEnter={() => openContextSubmenu('sendToBack')}
                onMouseLeave={event => {
                  const related = event.relatedTarget;
                  if (!(related instanceof Node) || !contextSubmenuRef.current?.contains(related)) {
                    scheduleSubmenuClose();
                  }
                }}
                onClick={() => openContextSubmenu('sendToBack')}
              >
                <span className="ribbon-submenu-chevron" aria-hidden="true" />
              </button>
            </div>
          </div>
          {contextMenu.drawing.kind === 'picture' && (
            <>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    const pic = contextMenu.drawing;
                    const targetAsset = pic.kind === 'picture' ? mediaById.get(pic.mediaId) : undefined;
                    if (pic.kind === 'picture' && targetAsset) savePictureAsFile(pic, targetAsset);
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="save" /></span>
                  <span className="ribbon-flyout-label">Save as Picture...</span>
                </button>
              </div>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onOpenAltText(contextMenu.drawing.id);
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="altText" /></span>
                  <span className="ribbon-flyout-label">View Alt Text...</span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onOpenFormatPane?.(contextMenu.drawing.id, 'sizeProps', 'size');
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="size" /></span>
                  <span className="ribbon-flyout-label">Size and Properties...</span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onOpenFormatPane?.(contextMenu.drawing.id, 'effects', 'shadow');
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="format" /></span>
                  <span className="ribbon-flyout-label">Format Picture...</span>
                </button>
              </div>
            </>
          )}
          {contextMenu.drawing.kind !== 'picture' && (
            <>
              <div className="ribbon-flyout-divider" role="none">
                {!contextMenu.drawing.hyperlink ? (
                  <>
                    <button
                      type="button"
                      role="menuitem"
                      onMouseEnter={closeContextSubmenuImmediate}
                      onClick={() => {
                        const targetId = contextMenu.drawing.id;
                        setContextMenu(undefined);
                        onOpenDrawingHyperlink?.(targetId);
                      }}
                    >
                      <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="link" /></span>
                      <span className="ribbon-flyout-label">Link</span>
                    </button>
                    <button
                      type="button"
                      role="menuitem"
                      disabled
                      onMouseEnter={closeContextSubmenuImmediate}
                    >
                      <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="openLink" /></span>
                      <span className="ribbon-flyout-label">Open Link</span>
                    </button>
                  </>
                ) : (
                  <>
                    <button
                      type="button"
                      role="menuitem"
                      onMouseEnter={closeContextSubmenuImmediate}
                      onClick={() => {
                        const targetId = contextMenu.drawing.id;
                        setContextMenu(undefined);
                        onOpenDrawingHyperlink?.(targetId);
                      }}
                    >
                      <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="link" /></span>
                      <span className="ribbon-flyout-label">Edit Link</span>
                    </button>
                    <button
                      type="button"
                      role="menuitem"
                      onMouseEnter={closeContextSubmenuImmediate}
                      onClick={() => {
                        const targetId = contextMenu.drawing.id;
                        setContextMenu(undefined);
                        onActivateDrawingHyperlink?.(targetId);
                      }}
                    >
                      <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="openLink" /></span>
                      <span className="ribbon-flyout-label">Open Link</span>
                    </button>
                    <button
                      type="button"
                      role="menuitem"
                      onMouseEnter={closeContextSubmenuImmediate}
                      onClick={() => {
                        const targetId = contextMenu.drawing.id;
                        setContextMenu(undefined);
                        onRemoveDrawingHyperlink?.(targetId);
                      }}
                    >
                      <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="removeLink" /></span>
                      <span className="ribbon-flyout-label">Remove Link</span>
                    </button>
                  </>
                )}
              </div>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onOpenAltText(contextMenu.drawing.id);
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="altText" /></span>
                  <span className="ribbon-flyout-label">View Alt Text...</span>
                </button>
                {contextMenu.drawing.kind === 'shape' && onSetDefaultShape && (
                  <button
                    type="button"
                    role="menuitem"
                    onMouseEnter={closeContextSubmenuImmediate}
                    onClick={() => {
                      const targetId = contextMenu.drawing.id;
                      setContextMenu(undefined);
                      onSetDefaultShape(targetId);
                    }}
                  >
                    <span className="ribbon-flyout-glyph" aria-hidden="true" />
                    <span className="ribbon-flyout-label">Set as Default Shape</span>
                  </button>
                )}
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onOpenFormatShapePane?.(contextMenu.drawing.id, 'sizeProps', 'size');
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="size" /></span>
                  <span className="ribbon-flyout-label">Size and Properties...</span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  onMouseEnter={closeContextSubmenuImmediate}
                  onClick={() => {
                    onOpenFormatShapePane?.(contextMenu.drawing.id, 'fillLine', 'line');
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="format" /></span>
                  <span className="ribbon-flyout-label">Format Shape...</span>
                </button>
              </div>
            </>
          )}
          <div className="ribbon-flyout-divider" role="none">
            <button
              type="button"
              role="menuitem"
              onMouseEnter={closeContextSubmenuImmediate}
              onClick={() => {
                if (selectedSet.size > 1 && selectedSet.has(contextMenu.drawing.id) && onDeleteDrawings) {
                  onDeleteDrawings([...selectedSet]);
                } else {
                  onDeleteDrawing(contextMenu.drawing.id);
                }
                setContextMenu(undefined);
              }}
            >
              <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="delete" /></span>
              <span className="ribbon-flyout-label">Delete</span>
            </button>
          </div>
        </div>,
        document.body,
      )}
      {contextMenu && contextSubmenu && createPortal(
        <div
          ref={contextSubmenuRef}
          className="ribbon-flyout chart-context-menu context-menu-submenu"
          role="menu"
          aria-label={
            contextSubmenu === 'group'
              ? 'Group submenu'
              : contextSubmenu === 'bringToFront'
                ? 'Bring to Front submenu'
                : 'Send to Back submenu'
          }
          onPointerDown={event => event.stopPropagation()}
          onMouseEnter={clearSubmenuCloseTimer}
          onMouseLeave={event => {
            const activeTrigger = contextSubmenu === 'group'
              ? groupSubTriggerRef.current
              : contextSubmenu === 'bringToFront'
                ? bringSubTriggerRef.current
                : sendSubTriggerRef.current;
            const related = event.relatedTarget;
            if (!(related instanceof Node) || !activeTrigger?.contains(related)) {
              scheduleSubmenuClose();
            }
          }}
        >
          {contextSubmenu === 'group' && (
            <>
              <button
                type="button"
                role="menuitem"
                disabled={!canGroup}
                onClick={() => {
                  onGroupDrawings?.();
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="group" /></span>
                <span className="ribbon-flyout-label">Group</span>
              </button>
              <button
                type="button"
                role="menuitem"
                disabled={!canRegroup}
                onClick={() => {
                  onRegroupDrawings?.();
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="regroup" /></span>
                <span className="ribbon-flyout-label">Regroup</span>
              </button>
              <div className="ribbon-flyout-divider" role="none">
                <button
                  type="button"
                  role="menuitem"
                  disabled={!canUngroup}
                  onClick={() => {
                    onUngroupDrawings?.();
                    setContextMenu(undefined);
                  }}
                >
                  <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="ungroup" /></span>
                  <span className="ribbon-flyout-label">Ungroup</span>
                </button>
              </div>
            </>
          )}
          {contextSubmenu === 'bringToFront' && (
            <>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'bringToFront');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="bringToFront" /></span>
                <span className="ribbon-flyout-label">Bring to Front</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'bringForward');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="bringForward" /></span>
                <span className="ribbon-flyout-label">Bring Forward</span>
              </button>
            </>
          )}
          {contextSubmenu === 'sendToBack' && (
            <>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'sendToBack');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="sendToBack" /></span>
                <span className="ribbon-flyout-label">Send to Back</span>
              </button>
              <button
                type="button"
                role="menuitem"
                onClick={() => {
                  onReorderDrawing(contextMenu.drawing.id, 'sendBackward');
                  setContextMenu(undefined);
                }}
              >
                <span className="ribbon-flyout-glyph" aria-hidden="true"><DrawingContextIcon kind="sendBackward" /></span>
                <span className="ribbon-flyout-label">Send Backward</span>
              </button>
            </>
          )}
        </div>,
        document.body,
      )}
    </div>
  );
}
