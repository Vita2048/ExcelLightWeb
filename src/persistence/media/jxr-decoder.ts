import { mediaLimits } from '../../core/drawing';

interface JxrEmscriptenModule {
  HEAPU8: Uint8Array;
  HEAPU32: Uint32Array;
  _malloc(size: number): number;
  _free(ptr: number): void;
  _decode_jxr_rgba(
    dataPtr: number,
    len: number,
    maxPixels: number,
    outWPtr: number,
    outHPtr: number,
  ): number;
}

type JxrModuleFactory = (moduleArg?: Record<string, unknown>) => Promise<JxrEmscriptenModule>;

export interface DecodedJxrImage {
  readonly width: number;
  readonly height: number;
  readonly rgba: Uint8ClampedArray;
}

const jxrExtensions = new Set(['wdp', 'jxr', 'hdp']);

export function isJxrExtension(ext: string): boolean {
  return jxrExtensions.has(ext.toLowerCase().replace(/^\./u, ''));
}

let cachedModulePromise: Promise<JxrEmscriptenModule> | undefined;

async function loadJxrModule(): Promise<JxrEmscriptenModule> {
  if (!cachedModulePromise) {
    cachedModulePromise = (async () => {
      const isNode =
        typeof globalThis.process !== 'undefined' &&
        Boolean(globalThis.process.versions?.node) &&
        (globalThis.process as { type?: string }).type !== 'renderer';

      let scriptUrl: string;
      if (isNode) {
        scriptUrl = new URL('../../../public/wasm/jxr/jxr-decoder.js', import.meta.url).href;
      } else {
        const base =
          typeof import.meta !== 'undefined' &&
          typeof import.meta.env?.BASE_URL === 'string' &&
          import.meta.env.BASE_URL.length > 0
            ? import.meta.env.BASE_URL
            : './';
        scriptUrl = new URL('wasm/jxr/jxr-decoder.js', new URL(base, globalThis.location.href)).href;
      }

      const imported = (await import(/* @vite-ignore */ scriptUrl)) as { default?: JxrModuleFactory };
      if (typeof imported.default !== 'function') {
        throw new Error('JPEG XR WASM module factory is missing.');
      }
      return imported.default({
        print: () => {},
        printErr: () => {},
      });
    })().catch(error => {
      cachedModulePromise = undefined;
      throw error;
    });
  }
  return cachedModulePromise;
}

/**
 * `jxrlib`'s 24bpp RGB → 32bpp RGBA converter leaves the alpha byte at `0x00`
 * for opaque RGB images. When every pixel has alpha `0`, normalize alpha to `255`
 * while preserving real transparency channels.
 */
export function normalizeDecodedRgbaAlpha(rgba: Uint8ClampedArray): Uint8ClampedArray {
  let hasNonZeroAlpha = false;
  for (let i = 3; i < rgba.byteLength; i += 4) {
    if (rgba[i] !== 0) {
      hasNonZeroAlpha = true;
      break;
    }
  }
  if (!hasNonZeroAlpha) {
    for (let i = 3; i < rgba.byteLength; i += 4) {
      rgba[i] = 255;
    }
  }
  return rgba;
}

/**
 * Decodes a JPEG XR (`.wdp`, `.jxr`, `.hdp`) payload to straight 8-bit RGBA pixels
 * using the lazy-loaded `jxrlib` WebAssembly module.
 */
export async function decodeJxrToRgba(
  bytes: Uint8Array,
  maxPixels: number = mediaLimits.maxDimension * mediaLimits.maxDimension,
): Promise<DecodedJxrImage | undefined> {
  if (bytes.byteLength === 0 || bytes.byteLength > mediaLimits.maxBytes) {
    return undefined;
  }

  let mod: JxrEmscriptenModule;
  try {
    mod = await loadJxrModule();
  } catch {
    return undefined;
  }

  const dataPtr = mod._malloc(bytes.byteLength);
  const outWPtr = mod._malloc(4);
  const outHPtr = mod._malloc(4);
  if (!dataPtr || !outWPtr || !outHPtr) {
    if (dataPtr) mod._free(dataPtr);
    if (outWPtr) mod._free(outWPtr);
    if (outHPtr) mod._free(outHPtr);
    return undefined;
  }

  let rgbaPtr = 0;
  try {
    mod.HEAPU8.set(bytes, dataPtr);
    mod.HEAPU32[outWPtr >>> 2] = 0;
    mod.HEAPU32[outHPtr >>> 2] = 0;

    const effectiveMaxPixels = Math.min(
      Math.max(1, Math.floor(maxPixels)),
      mediaLimits.maxDimension * mediaLimits.maxDimension,
    );
    rgbaPtr = mod._decode_jxr_rgba(dataPtr, bytes.byteLength, effectiveMaxPixels, outWPtr, outHPtr);
    if (!rgbaPtr) return undefined;

    const width = mod.HEAPU32[outWPtr >>> 2] ?? 0;
    const height = mod.HEAPU32[outHPtr >>> 2] ?? 0;
    if (
      width < 1 ||
      height < 1 ||
      width > mediaLimits.maxDimension ||
      height > mediaLimits.maxDimension ||
      width * height > effectiveMaxPixels
    ) {
      return undefined;
    }

    const totalBytes = width * height * 4;
    const copy = new Uint8ClampedArray(totalBytes);
    copy.set(mod.HEAPU8.subarray(rgbaPtr, rgbaPtr + totalBytes));
    normalizeDecodedRgbaAlpha(copy);
    return { width, height, rgba: copy };
  } catch {
    return undefined;
  } finally {
    if (rgbaPtr) mod._free(rgbaPtr);
    mod._free(dataPtr);
    mod._free(outWPtr);
    mod._free(outHPtr);
  }
}

const crc32Table = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
  let c = i;
  for (let k = 0; k < 8; k++) {
    c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  crc32Table[i] = c >>> 0;
}

function crc32(bytes: Uint8Array, initial = 0xffffffff): number {
  let c = initial >>> 0;
  for (let i = 0; i < bytes.byteLength; i++) {
    c = crc32Table[(c ^ bytes[i]!) & 0xff]! ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function writeU32BE(target: Uint8Array, offset: number, value: number): void {
  target[offset] = (value >>> 24) & 0xff;
  target[offset + 1] = (value >>> 16) & 0xff;
  target[offset + 2] = (value >>> 8) & 0xff;
  target[offset + 3] = value & 0xff;
}

function makePngChunk(type: string, data: Uint8Array): Uint8Array {
  const chunk = new Uint8Array(12 + data.byteLength);
  writeU32BE(chunk, 0, data.byteLength);
  for (let i = 0; i < 4; i++) {
    chunk[4 + i] = type.charCodeAt(i);
  }
  chunk.set(data, 8);
  const checksum = crc32(chunk.subarray(4, 8 + data.byteLength));
  writeU32BE(chunk, 8 + data.byteLength, checksum);
  return chunk;
}

async function deflateZlib(input: Uint8Array): Promise<Uint8Array> {
  const stream = new CompressionStream('deflate');
  const writer = stream.writable.getWriter();
  const copy = new Uint8Array(input.byteLength);
  copy.set(input);
  void writer.write(copy).then(() => writer.close());

  const reader = stream.readable.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    total += value.byteLength;
  }
  const out = new Uint8Array(total);
  let offset = 0;
  for (const part of chunks) {
    out.set(part, offset);
    offset += part.byteLength;
  }
  return out;
}

const pngSignature = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

/**
 * Pure TypeScript RGBA → PNG encoder (uses standard Web `CompressionStream('deflate')`,
 * no DOM/Canvas dependency so it runs identically in Chromium and Node 22).
 */
export async function encodeRgbaToPng(
  width: number,
  height: number,
  rgba: Uint8ClampedArray,
): Promise<Uint8Array> {
  const stride = width * 4;
  const raw = new Uint8Array((stride + 1) * height);
  for (let y = 0; y < height; y++) {
    const rowStart = y * (stride + 1);
    raw[rowStart] = 0; // Filter type 0 (None)
    raw.set(rgba.subarray(y * stride, (y + 1) * stride), rowStart + 1);
  }

  const ihdr = new Uint8Array(13);
  writeU32BE(ihdr, 0, width);
  writeU32BE(ihdr, 4, height);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 6; // color type RGBA
  ihdr[10] = 0; // compression method
  ihdr[11] = 0; // filter method
  ihdr[12] = 0; // interlace method

  const compressed = await deflateZlib(raw);
  const ihdrChunk = makePngChunk('IHDR', ihdr);
  const idatChunk = makePngChunk('IDAT', compressed);
  const iendChunk = makePngChunk('IEND', new Uint8Array(0));

  const out = new Uint8Array(
    pngSignature.byteLength + ihdrChunk.byteLength + idatChunk.byteLength + iendChunk.byteLength,
  );
  let pos = 0;
  out.set(pngSignature, pos); pos += pngSignature.byteLength;
  out.set(ihdrChunk, pos); pos += ihdrChunk.byteLength;
  out.set(idatChunk, pos); pos += idatChunk.byteLength;
  out.set(iendChunk, pos);
  return out;
}

/**
 * Decodes a JPEG XR (`.wdp`, `.jxr`, `.hdp`) payload directly to standard PNG bytes.
 */
export async function decodeJxrToPngBytes(bytes: Uint8Array): Promise<Uint8Array | undefined> {
  const decoded = await decodeJxrToRgba(bytes);
  if (!decoded) return undefined;
  const png = await encodeRgbaToPng(decoded.width, decoded.height, decoded.rgba);
  if (png.byteLength > mediaLimits.maxBytes) return undefined;
  return png;
}
