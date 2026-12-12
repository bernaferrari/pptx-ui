import { extname } from "node:path";
import {
  isRemoteImageSource,
  matchesImageMediaType,
  readImageSource,
  type ImageSourceOptions,
  type RemoteImagePolicy,
} from "@pptx-ui/core/image-files";
import type { CompatibilityProfile, LayoutDeck, LayoutNode } from "@pptx-ui/core";

export interface PreparedImage {
  /** Intrinsic pixel dimensions used to preserve the aspect ratio of the embedded image. */
  width: number;
  height: number;
  path?: string;
  data?: string;
  converted: boolean;
  source: string;
  /** Safe source descriptor for diagnostics and manifests. */
  manifestSource: string;
  mediaType: string;
}

function isDataUri(value: string): boolean {
  return /^data:/iu.test(value);
}

const supportedDataMediaTypes = new Set([
  "image/png",
  "image/jpeg",
  "image/gif",
  "image/svg+xml",
  "image/webp",
  "image/avif",
]);
const isobmffRiskyBrands = new Set(["avif", "avis", "heic", "heix", "hevc", "hevm", "mif1", "msf1", "jxl "]);
const extensionByMediaType: Readonly<Record<string, string>> = {
  "image/png": ".png",
  "image/jpeg": ".jpg",
  "image/gif": ".gif",
  "image/svg+xml": ".svg",
  "image/webp": ".webp",
  "image/avif": ".avif",
};

interface NormalizedImageSource {
  readonly source: string;
  readonly manifestSource: string;
  readonly extension: string;
  readonly mediaType: string;
  readonly bytes: Uint8Array;
}

function isRiskyImageContainer(prefix: Uint8Array): boolean {
  const ascii = (start: number, end: number): string => Buffer.from(prefix.subarray(start, end)).toString("ascii");
  if (ascii(0, 4) === "icns") return true;
  if (prefix[0] === 0xff && prefix[1] === 0x0a) return true;
  if (
    prefix.length >= 12 &&
    prefix[0] === 0x00 &&
    prefix[1] === 0x00 &&
    prefix[2] === 0x00 &&
    prefix[3] === 0x0c &&
    ascii(4, 8) === "JXL "
  )
    return true;
  return prefix.length >= 12 && ascii(4, 8) === "ftyp" && isobmffRiskyBrands.has(ascii(8, 12));
}

function decodePercentEncoded(payload: string): Buffer {
  const chunks: Buffer[] = [];
  for (let index = 0; index < payload.length;) {
    if (payload[index] === "%") {
      const encodedByte = payload.slice(index + 1, index + 3);
      if (!/^[0-9a-f]{2}$/iu.test(encodedByte)) throw new Error("Image data URI contains malformed percent encoding.");
      chunks.push(Buffer.from([Number.parseInt(encodedByte, 16)]));
      index += 3;
      continue;
    }
    const codePoint = payload.codePointAt(index);
    if (codePoint === undefined) break;
    chunks.push(Buffer.from(String.fromCodePoint(codePoint), "utf8"));
    index += codePoint > 0xffff ? 2 : 1;
  }
  return Buffer.concat(chunks);
}

function decodeDataUri(source: string): NormalizedImageSource {
  const comma = source.indexOf(",");
  if (comma < 0) throw new Error("Image data URI is malformed.");
  const metadata = source.slice(5, comma);
  const metadataParts = metadata.split(";");
  const mediaType = (metadataParts.shift() ?? "").toLowerCase();
  if (!supportedDataMediaTypes.has(mediaType))
    throw new Error(`Unsupported image data media type: ${mediaType || "missing"}.`);
  const extension = extensionByMediaType[mediaType];
  if (!extension) throw new Error(`Unsupported image data media type: ${mediaType}.`);
  const payload = source.slice(comma + 1);
  const bytes = metadataParts.some((part) => part.toLowerCase() === "base64")
    ? Buffer.from(payload, "base64")
    : decodePercentEncoded(payload);
  if (mediaType !== "image/avif" && isRiskyImageContainer(bytes.subarray(0, 16))) {
    throw new Error("ICNS, HEIF, AVIF-container, and JPEG XL bytes are refused before the PPTX dependency boundary.");
  }
  if (!matchesImageMediaType(bytes, mediaType)) throw new Error("Image bytes do not match the data media type.");
  return {
    source,
    manifestSource: `${source.slice(0, comma + 1)}[redacted]`,
    extension,
    mediaType,
    bytes,
  };
}

async function normalizeImageSource(
  source: string,
  cwd: string,
  options: ImageSourceOptions = {},
): Promise<NormalizedImageSource> {
  if (isDataUri(source)) return decodeDataUri(source);
  const { bytes, mediaType } = await readImageSource(cwd, source, options);
  const extension = isRemoteImageSource(source)
    ? (extensionByMediaType[mediaType] ?? "")
    : extname(source).toLowerCase();
  return { source, manifestSource: source, extension, mediaType, bytes };
}

function shouldRasterize(
  extension: string,
  exportAs: "native" | "safe-raster",
  profile: CompatibilityProfile,
): boolean {
  if (extension === ".webp" || extension === ".avif") return true;
  if (exportAs === "safe-raster") return extension === ".svg";
  return profile === "google-slides-safe" || profile === "portable"
    ? extension === ".svg" || extension === ".webp" || extension === ".avif"
    : false;
}

function readPngDimensions(bytes: Uint8Array): { width: number; height: number } | undefined {
  if (bytes.byteLength < 24) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(12) !== 0x49484452) return undefined; // "IHDR"
  const width = view.getUint32(16);
  const height = view.getUint32(20);
  return width > 0 && height > 0 ? { width, height } : undefined;
}

function readGifDimensions(bytes: Uint8Array): { width: number; height: number } | undefined {
  if (bytes.byteLength < 10) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const width = view.getUint16(6, true);
  const height = view.getUint16(8, true);
  return width > 0 && height > 0 ? { width, height } : undefined;
}

function readJpegDimensions(bytes: Uint8Array): { width: number; height: number } | undefined {
  if (bytes.byteLength < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let offset = 2;
  while (offset + 1 < bytes.byteLength) {
    while (offset < bytes.byteLength && bytes[offset] !== 0xff) offset += 1;
    while (offset < bytes.byteLength && bytes[offset] === 0xff) offset += 1;
    if (offset >= bytes.byteLength) break;
    const marker = bytes[offset]!;
    offset += 1;
    if (marker === 0xd9 || marker === 0xda) break; // EOI or SOS
    if (marker === 0x01 || (marker >= 0xd0 && marker <= 0xd8)) continue; // standalone markers
    if (offset + 2 > bytes.byteLength) break;
    const segmentLength = view.getUint16(offset);
    if (segmentLength < 2 || offset + segmentLength > bytes.byteLength) break;
    const isSof =
      (marker >= 0xc0 && marker <= 0xc3) ||
      (marker >= 0xc5 && marker <= 0xc7) ||
      (marker >= 0xc9 && marker <= 0xcb) ||
      (marker >= 0xcd && marker <= 0xcf);
    if (isSof && segmentLength >= 7) {
      const height = view.getUint16(offset + 3);
      const width = view.getUint16(offset + 5);
      return width > 0 && height > 0 ? { width, height } : undefined;
    }
    offset += segmentLength;
  }
  return undefined;
}

function parseSvgLength(value: string | undefined): number | undefined {
  if (!value) return undefined;
  const match = /^\s*([0-9]+(?:\.[0-9]+)?)(px|pt)?\s*$/iu.exec(value);
  if (!match) return undefined;
  const amount = Number(match[1]);
  if (!Number.isFinite(amount) || amount <= 0) return undefined;
  return match[2]?.toLowerCase() === "pt" ? amount * (96 / 72) : amount;
}

function readSvgDimensions(bytes: Uint8Array): { width: number; height: number } | undefined {
  const text = Buffer.from(bytes.subarray(0, Math.min(bytes.byteLength, 65_536))).toString("utf8");
  const tag = /<svg\b[^>]*>/iu.exec(text)?.[0];
  if (!tag) return undefined;
  const widthAttr = /\bwidth\s*=\s*["']([^"']+)["']/iu.exec(tag)?.[1];
  const heightAttr = /\bheight\s*=\s*["']([^"']+)["']/iu.exec(tag)?.[1];
  const width = parseSvgLength(widthAttr);
  const height = parseSvgLength(heightAttr);
  if (width !== undefined && height !== undefined) return { width, height };
  const viewBox = /\bviewBox\s*=\s*["']([^"']+)["']/iu.exec(tag)?.[1];
  if (viewBox) {
    const parts = viewBox
      .trim()
      .split(/[\s,]+/u)
      .map(Number);
    if (
      parts.length === 4 &&
      Number.isFinite(parts[2]) &&
      Number.isFinite(parts[3]) &&
      parts[2]! > 0 &&
      parts[3]! > 0
    ) {
      return { width: width ?? parts[2]!, height: height ?? parts[3]! };
    }
  }
  return undefined;
}

export function readImageDimensions(
  bytes: Uint8Array,
  mediaType: string,
): { width: number; height: number } | undefined {
  switch (mediaType) {
    case "image/png":
      return readPngDimensions(bytes);
    case "image/jpeg":
      return readJpegDimensions(bytes);
    case "image/gif":
      return readGifDimensions(bytes);
    case "image/svg+xml":
      return readSvgDimensions(bytes);
    default:
      return undefined;
  }
}

async function loadSharp(reason: string): Promise<(typeof import("sharp"))["default"]> {
  try {
    const { default: sharp } = await import("sharp");
    return sharp;
  } catch (error) {
    throw new Error(
      `${reason} requires the optional "sharp" dependency. Install "sharp" or provide a PNG/JPEG image.`,
      { cause: error },
    );
  }
}

export async function prepareImage(
  source: string,
  exportAs: "native" | "safe-raster",
  profile: CompatibilityProfile,
  cwd = process.cwd(),
  options: ImageSourceOptions = {},
): Promise<PreparedImage> {
  const normalized = await normalizeImageSource(source, cwd, options);
  if (shouldRasterize(normalized.extension, exportAs, profile)) {
    const sharp = await loadSharp(`Converting ${normalized.extension} images to PNG`);
    const { data, info } = await sharp(normalized.bytes)
      .png({ compressionLevel: 9, palette: false })
      .toBuffer({ resolveWithObject: true });
    return {
      width: info.width,
      height: info.height,
      data: `data:image/png;base64,${data.toString("base64")}`,
      converted: true,
      // Keep manifests portable and avoid leaking the build machine's absolute
      // filesystem path. `path` is the renderer-only resolved location; `source`
      // is the author-provided asset reference.
      source: normalized.source,
      manifestSource: normalized.manifestSource,
      mediaType: "image/png",
    };
  }
  if (isRiskyImageContainer(normalized.bytes.subarray(0, 16))) {
    throw new Error("ICNS, HEIF, AVIF-container, and JPEG XL bytes are refused before the PPTX dependency boundary.");
  }

  let dimensions = readImageDimensions(normalized.bytes, normalized.mediaType);
  if (!dimensions) {
    const sharp = await loadSharp(`Reading ${normalized.mediaType} image dimensions`);
    const meta = await sharp(normalized.bytes).metadata();
    if (!meta.width || !meta.height) {
      throw new Error(`Unable to determine dimensions for ${normalized.manifestSource}.`);
    }
    dimensions = { width: meta.width, height: meta.height };
  }
  return {
    width: dimensions.width,
    height: dimensions.height,
    converted: false,
    source: normalized.source,
    manifestSource: normalized.manifestSource,
    mediaType: normalized.mediaType,
    data: `data:${normalized.mediaType};base64,${Buffer.from(normalized.bytes).toString("base64")}`,
  };
}

/**
 * Decode an image to a small RGBA thumbnail for contrast lint. Returns
 * undefined when the image cannot be read or `sharp` is not installed; lint
 * then reports the contrast as unchecked rather than guessing.
 */
export async function readImagePixels(
  source: string,
  cwd = process.cwd(),
  options: ImageSourceOptions = {},
  maxSide = 96,
): Promise<{ width: number; height: number; data: Uint8Array } | undefined> {
  try {
    const normalized = await normalizeImageSource(source, cwd, options);
    if (isRiskyImageContainer(normalized.bytes.subarray(0, 16))) return undefined;
    const sharp = await loadSharp("Reading image pixels for contrast lint");
    const { data, info } = await sharp(normalized.bytes)
      .resize({ width: maxSide, height: maxSide, fit: "inside", withoutEnlargement: true })
      .ensureAlpha()
      .raw()
      .toBuffer({ resolveWithObject: true });
    return {
      width: info.width,
      height: info.height,
      data: new Uint8Array(data.buffer, data.byteOffset, data.byteLength),
    };
  } catch {
    return undefined;
  }
}

/** Per-source read options for a deck: the host's remote policy plus each image's own integrity pin. */
export function imageSourceOptionsFor(
  deck: LayoutDeck,
  remoteImages: RemoteImagePolicy | undefined,
): (source: string) => ImageSourceOptions {
  const pins = new Map<string, string>();
  const visit = (nodes: readonly LayoutNode[]) => {
    for (const node of nodes) {
      if (node.image?.integrity !== undefined && !pins.has(node.image.src))
        pins.set(node.image.src, node.image.integrity);
      visit(node.children);
    }
  };
  for (const slide of deck.slides) visit(slide.nodes);
  return (source) => {
    const integrity = pins.get(source);
    return {
      ...(remoteImages === undefined ? {} : { remoteImages }),
      ...(integrity === undefined ? {} : { integrity }),
    };
  };
}
