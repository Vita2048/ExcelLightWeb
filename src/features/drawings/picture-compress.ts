import {
  encodeBase64Bytes,
  type MediaAsset,
  type MediaMimeType,
  type PictureObject,
} from '../../core/drawing';

export interface CompressOptions {
  readonly deleteCropped: boolean;
  readonly targetPpi?: number;
}

export async function compressPictureAsset(
  asset: MediaAsset,
  picture: PictureObject,
  options: CompressOptions,
): Promise<{ readonly mimeType: MediaMimeType; readonly dataBase64: string; readonly width: number; readonly height: number; readonly fileName?: string } | undefined> {
  // SVG vectors are not raster-downscaled
  if (asset.mimeType === 'image/svg+xml') {
    return undefined;
  }

  const crop = options.deleteCropped && picture.crop
    ? picture.crop
    : { top: 0, right: 0, bottom: 0, left: 0 };
  const hasCrop = crop.top > 0.001 || crop.right > 0.001 || crop.bottom > 0.001 || crop.left > 0.001;

  const srcW = asset.width;
  const srcH = asset.height;
  const sx = Math.round(crop.left * srcW);
  const sy = Math.round(crop.top * srcH);
  const sw = Math.max(1, Math.round((1 - crop.left - crop.right) * srcW));
  const sh = Math.max(1, Math.round((1 - crop.top - crop.bottom) * srcH));

  let targetW = sw;
  let targetH = sh;
  if (options.targetPpi !== undefined) {
    // Picture placement width/height are in 96-DPI CSS pixels -> inches = px / 96
    const inchesW = Math.max(0.25, picture.placement.width / 96);
    const inchesH = Math.max(0.25, picture.placement.height / 96);
    const maxW = Math.max(24, Math.round(inchesW * options.targetPpi));
    const maxH = Math.max(24, Math.round(inchesH * options.targetPpi));
    if (sw > maxW || sh > maxH) {
      const ratio = Math.min(maxW / sw, maxH / sh);
      targetW = Math.max(1, Math.round(sw * ratio));
      targetH = Math.max(1, Math.round(sh * ratio));
    }
  }

  if (!hasCrop && targetW === srcW && targetH === srcH) {
    return undefined;
  }

  const dataUrl = `data:${asset.mimeType};base64,${asset.dataBase64}`;
  const img = await new Promise<HTMLImageElement>((resolve, reject) => {
    const el = new Image();
    el.onload = () => resolve(el);
    el.onerror = () => reject(new Error('Could not decode picture for compression.'));
    el.src = dataUrl;
  });

  const canvas = document.createElement('canvas');
  canvas.width = targetW;
  canvas.height = targetH;
  const ctx = canvas.getContext('2d');
  if (!ctx) return undefined;
  ctx.drawImage(img, sx, sy, sw, sh, 0, 0, targetW, targetH);

  const outputMime: MediaMimeType = asset.mimeType === 'image/jpeg' ? 'image/jpeg' : 'image/png';
  const quality = outputMime === 'image/jpeg' ? 0.85 : undefined;
  const blob = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, outputMime, quality));
  if (!blob) return undefined;
  const bytes = new Uint8Array(await blob.arrayBuffer());
  return {
    mimeType: outputMime,
    dataBase64: encodeBase64Bytes(bytes),
    width: targetW,
    height: targetH,
    ...(asset.fileName ? { fileName: asset.fileName } : {}),
  };
}
