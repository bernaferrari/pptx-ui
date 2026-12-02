import { access, readFile } from "node:fs/promises";
import { extname, resolve } from "node:path";
import type { CompatibilityProfile } from "@pptx-ui/core";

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

const supportedExtensions = new Set([".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".avif"]);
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
  readonly transport: "data" | "file";
  readonly extension: string;
  readonly mediaType: string;
  readonly bytes: Uint8Array;
  readonly path?: string;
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
  return {
    source,
    manifestSource: `${source.slice(0, comma + 1)}[redacted]`,
    transport: "data",
    extension,
    mediaType,
    bytes,
  };
}

function mediaTypeForExtension(extension: string): string {
  if (extension === ".jpg" || extension === ".jpeg") return "image/jpeg";
  if (extension === ".gif") return "image/gif";
  if (extension === ".svg") return "image/svg+xml";
  if (extension === ".webp") return "image/webp";
  if (extension === ".avif") return "image/avif";
  return "image/png";
}

async function normalizeImageSource(source: string, cwd: string): Promise<NormalizedImageSource> {
  if (isDataUri(source)) return decodeDataUri(source);

  const absolute = resolve(cwd, source);
  await access(absolute);
  const extension = extname(absolute).toLowerCase();
  if (!supportedExtensions.has(extension)) throw new Error(`Unsupported image extension: ${extension || "missing"}.`);
  return {
    source,
    manifestSource: source,
    transport: "file",
    extension,
    mediaType: mediaTypeForExtension(extension),
    bytes: await readFile(absolute),
    path: absolute,
  };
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

export async function prepareImage(
  source: string,
  exportAs: "native" | "safe-raster",
  profile: CompatibilityProfile,
  cwd = process.cwd(),
): Promise<PreparedImage> {
  const normalized = await normalizeImageSource(source, cwd);
  const { default: sharp } = await import("sharp");
  if (shouldRasterize(normalized.extension, exportAs, profile)) {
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

  const { width, height } = await sharp(normalized.bytes).metadata();
  const metadata = {
    width,
    height,
    converted: false,
    source: normalized.source,
    manifestSource: normalized.manifestSource,
    mediaType: normalized.mediaType,
  };
  if (normalized.transport === "data" || normalized.extension === ".svg") {
    return {
      ...metadata,
      data: `data:${normalized.mediaType};base64,${Buffer.from(normalized.bytes).toString("base64")}`,
    };
  }

  if (!normalized.path) throw new Error("Normalized file image is missing its resolved path.");
  return { ...metadata, path: normalized.path };
}
