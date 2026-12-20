import { useState, type FormEvent } from 'react';
import type {
  DrawingPlacement,
  DrawingPlacementMode,
  PictureAdjustments,
  PictureObject,
} from '../../core/drawing';
import type { PictureStylePatch } from '../../application/drawing-commands';
import { DialogActions, DialogTabs, ModalDialog } from '../dialogs';
import { artisticEffectPresets, recolorPresets } from './picture-effects';

export type PictureOptionsTab = 'corrections' | 'color' | 'artistic' | 'transparency' | 'size';

const tabs: readonly { readonly id: PictureOptionsTab; readonly label: string }[] = [
  { id: 'corrections', label: 'Corrections' },
  { id: 'color', label: 'Color' },
  { id: 'artistic', label: 'Artistic' },
  { id: 'transparency', label: 'Transparency' },
  { id: 'size', label: 'Size & Rotation' },
];

export function PictureOptionsDialog({
  picture,
  initialTab,
  onApply,
  onApplyPlacement,
  onCancel,
}: {
  readonly picture: PictureObject;
  readonly initialTab: PictureOptionsTab;
  readonly onApply: (patch: PictureStylePatch) => void;
  readonly onApplyPlacement?: (patch: Partial<DrawingPlacement>) => void;
  readonly onCancel: () => void;
}) {
  const [tab, setTab] = useState<PictureOptionsTab>(initialTab);
  const [sharpness, setSharpness] = useState(picture.adjustments?.sharpness ?? 0);
  const [brightness, setBrightness] = useState(picture.adjustments?.brightness ?? 0);
  const [contrast, setContrast] = useState(picture.adjustments?.contrast ?? 0);
  const [saturation, setSaturation] = useState(picture.adjustments?.saturation ?? 100);
  const [temperature, setTemperature] = useState(picture.adjustments?.temperature ?? 6500);
  const [recolor, setRecolor] = useState(picture.adjustments?.recolor ?? 'none');
  const [artisticEffect, setArtisticEffect] = useState(picture.adjustments?.artisticEffect ?? 'none');
  const [transparencyPct, setTransparencyPct] = useState(Math.round((1 - (picture.opacity ?? 1)) * 100));
  const [rotationDeg, setRotationDeg] = useState(Math.round(picture.placement.rotation ?? 0));
  const [widthPx, setWidthPx] = useState(Math.round(picture.placement.width));
  const [heightPx, setHeightPx] = useState(Math.round(picture.placement.height));
  const [lockAspect, setLockAspect] = useState(picture.lockAspectRatio !== false);
  const [placementMode, setPlacementMode] = useState<DrawingPlacementMode>(picture.placement.mode ?? 'moveAndSize');

  const ratio = picture.placement.width / Math.max(1, picture.placement.height);

  function handleWidthChange(nextRaw: number) {
    if (!Number.isFinite(nextRaw)) return;
    const clamped = Math.max(24, Math.min(4096, Math.round(nextRaw)));
    setWidthPx(clamped);
    if (lockAspect) {
      setHeightPx(Math.max(24, Math.min(4096, Math.round(clamped / ratio))));
    }
  }

  function handleHeightChange(nextRaw: number) {
    if (!Number.isFinite(nextRaw)) return;
    const clamped = Math.max(24, Math.min(4096, Math.round(nextRaw)));
    setHeightPx(clamped);
    if (lockAspect) {
      setWidthPx(Math.max(24, Math.min(4096, Math.round(clamped * ratio))));
    }
  }

  function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const adj: PictureAdjustments = {
      ...(sharpness !== 0 && { sharpness }),
      ...(brightness !== 0 && { brightness }),
      ...(contrast !== 0 && { contrast }),
      ...(saturation !== 100 && { saturation }),
      ...(temperature !== 6500 && { temperature }),
      ...(recolor !== 'none' && { recolor }),
      ...(artisticEffect !== 'none' && { artisticEffect }),
    };
    const nextOpacity = Math.max(0.05, Math.min(1, Math.round((1 - transparencyPct / 100) * 100) / 100));
    onApply({
      adjustments: Object.keys(adj).length > 0 ? adj : null,
      opacity: nextOpacity,
      lockAspectRatio: lockAspect,
    });
    if (onApplyPlacement) {
      const normalizedRot = ((Math.round(rotationDeg) % 360) + 360) % 360;
      const clampedW = Math.max(24, Math.min(4096, Math.round(widthPx)));
      const clampedH = Math.max(24, Math.min(4096, Math.round(heightPx)));
      const patch: Partial<DrawingPlacement> = {
        ...(normalizedRot !== Math.round(picture.placement.rotation ?? 0) && { rotation: normalizedRot }),
        ...(clampedW !== Math.round(picture.placement.width) && { width: clampedW }),
        ...(clampedH !== Math.round(picture.placement.height) && { height: clampedH }),
        ...(placementMode !== (picture.placement.mode ?? 'moveAndSize') && { mode: placementMode }),
      };
      if (Object.keys(patch).length > 0) {
        onApplyPlacement(patch);
      }
    }
  }

  return (
    <ModalDialog
      title="Format Picture Options"
      size="sm"
      rawBody
      subHeader={
        <DialogTabs
          ariaLabel="Picture Format Options"
          tabs={tabs}
          activeTab={tab}
          onSelect={id => setTab(id as PictureOptionsTab)}
        />
      }
      onSubmit={handleSubmit}
      onCancel={onCancel}
      footer={<DialogActions confirmLabel="OK" onCancel={onCancel} />}
    >
      <div className="el-dialog-tabpane picture-options-body">
        {tab === 'corrections' && (
          <>
            <label className="picture-option-row">
              <span>{`Sharpness: ${sharpness}%`}</span>
              <input type="range" min={-50} max={50} step={5} value={sharpness} onChange={e => setSharpness(Number(e.currentTarget.value))} />
            </label>
            <label className="picture-option-row">
              <span>{`Brightness: ${brightness}%`}</span>
              <input type="range" min={-100} max={100} step={5} value={brightness} onChange={e => setBrightness(Number(e.currentTarget.value))} />
            </label>
            <label className="picture-option-row">
              <span>{`Contrast: ${contrast}%`}</span>
              <input type="range" min={-100} max={100} step={5} value={contrast} onChange={e => setContrast(Number(e.currentTarget.value))} />
            </label>
          </>
        )}
        {tab === 'color' && (
          <>
            <label className="picture-option-row">
              <span>{`Color Saturation: ${saturation}%`}</span>
              <input type="range" min={0} max={400} step={10} value={saturation} onChange={e => setSaturation(Number(e.currentTarget.value))} />
            </label>
            <label className="picture-option-row">
              <span>{`Color Temperature: ${temperature} K`}</span>
              <input type="range" min={4700} max={11200} step={100} value={temperature} onChange={e => setTemperature(Number(e.currentTarget.value))} />
            </label>
            <label className="picture-option-row">
              <span>Recolor:</span>
              <select value={recolor} onChange={e => setRecolor(e.currentTarget.value)}>
                {recolorPresets.map(p => (
                  <option key={p.id} value={p.id}>{p.label}</option>
                ))}
              </select>
            </label>
          </>
        )}
        {tab === 'artistic' && (
          <label className="picture-option-row">
            <span>Artistic Effect:</span>
            <select value={artisticEffect} onChange={e => setArtisticEffect(e.currentTarget.value)}>
              {artisticEffectPresets.map(p => (
                <option key={p.id} value={p.id}>{p.label}</option>
              ))}
            </select>
          </label>
        )}
        {tab === 'transparency' && (
          <label className="picture-option-row">
            <span>{`Transparency: ${transparencyPct}%`}</span>
            <input type="range" min={0} max={95} step={5} value={transparencyPct} onChange={e => setTransparencyPct(Number(e.currentTarget.value))} />
          </label>
        )}
        {tab === 'size' && (
          <>
            <label className="picture-option-row">
              <span>Rotation (°):</span>
              <input
                type="number"
                min={0}
                max={359}
                step={1}
                value={rotationDeg}
                onChange={e => setRotationDeg(Number(e.currentTarget.value))}
              />
            </label>
            <label className="picture-option-row">
              <span>Height (px):</span>
              <input
                type="number"
                min={24}
                max={4096}
                step={1}
                value={heightPx}
                onChange={e => handleHeightChange(Number(e.currentTarget.value))}
              />
            </label>
            <label className="picture-option-row">
              <span>Width (px):</span>
              <input
                type="number"
                min={24}
                max={4096}
                step={1}
                value={widthPx}
                onChange={e => handleWidthChange(Number(e.currentTarget.value))}
              />
            </label>
            <label className="picture-decorative-check">
              <input
                type="checkbox"
                checked={lockAspect}
                onChange={e => setLockAspect(e.currentTarget.checked)}
              />
              <span>Lock aspect ratio</span>
            </label>
            <label className="picture-option-row">
              <span>Placement:</span>
              <select value={placementMode} onChange={e => setPlacementMode(e.currentTarget.value as DrawingPlacementMode)}>
                <option value="moveAndSize">Move and size</option>
                <option value="moveOnly">Move only</option>
                <option value="freeFloating">Don&apos;t move or size</option>
              </select>
            </label>
          </>
        )}
      </div>
    </ModalDialog>
  );
}
