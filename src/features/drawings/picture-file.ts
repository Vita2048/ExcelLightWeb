import {
  encodeBase64Bytes,
  inspectMediaBytes,
  mediaLimits,
  mimeForExtension,
  type MediaMimeType,
} from '../../core/drawing';

export interface LoadedPictureFile {
  readonly mimeType: MediaMimeType;
  readonly dataBase64: string;
  readonly width: number;
  readonly height: number;
  readonly fileName: string;
  readonly initialWidth: number;
  readonly initialHeight: number;
}

const allowedMimeByRaw: Readonly<Record<string, MediaMimeType>> = {
  'image/png': 'image/png',
  'image/jpeg': 'image/jpeg',
  'image/jpg': 'image/jpeg',
  'image/webp': 'image/webp',
  'image/svg+xml': 'image/svg+xml',
};

export function resolvePictureMimeType(file: Pick<File, 'type' | 'name'>): MediaMimeType {
  const byType = allowedMimeByRaw[file.type.trim().toLowerCase()];
  if (byType) return byType;
  const dot = file.name.lastIndexOf('.');
  if (dot >= 0) {
    const byExt = mimeForExtension(file.name.slice(dot + 1));
    if (byExt) return byExt;
  }
  throw new Error('Unsupported picture format. Choose a PNG, JPEG, WebP, or SVG image.');
}

export async function readPictureFile(file: File): Promise<LoadedPictureFile> {
  const mimeType = resolvePictureMimeType(file);
  const maxBytes = mimeType === 'image/svg+xml' ? mediaLimits.maxSvgBytes : mediaLimits.maxBytes;
  if (file.size <= 0) {
    throw new Error('Selected picture file is empty.');
  }
  if (file.size > maxBytes) {
    throw new Error(
      mimeType === 'image/svg+xml'
        ? 'SVG picture exceeds the 4 MiB limit.'
        : 'Picture exceeds the 16 MiB limit.',
    );
  }
  const buffer = await file.arrayBuffer();
  const rawBytes = new Uint8Array(buffer);
  const inspected = inspectMediaBytes(mimeType, rawBytes);
  const finalBytes = inspected.sanitizedBytes ?? rawBytes;
  const dataBase64 = encodeBase64Bytes(finalBytes);

  const maxInitialW = 480;
  const maxInitialH = 360;
  const scale = Math.min(1, maxInitialW / Math.max(1, inspected.width), maxInitialH / Math.max(1, inspected.height));
  const initialWidth = Math.max(48, Math.round(inspected.width * scale));
  const initialHeight = Math.max(48, Math.round(inspected.height * scale));

  return {
    mimeType,
    dataBase64,
    width: inspected.width,
    height: inspected.height,
    fileName: file.name.slice(0, 255),
    initialWidth,
    initialHeight,
  };
}
