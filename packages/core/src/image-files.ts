import { readFile, realpath, stat } from "node:fs/promises";
import { extname, isAbsolute, relative, resolve, sep } from "node:path";

const imageTypes = new Map([
  [".png", "image/png"],
  [".jpg", "image/jpeg"],
  [".jpeg", "image/jpeg"],
  [".gif", "image/gif"],
  [".svg", "image/svg+xml"],
  [".webp", "image/webp"],
  [".avif", "image/avif"],
]);

const MAX_IMAGE_BYTES = 25 * 1024 * 1024;

/** Resolve and read a regular image within the renderer's project directory. */
export async function readImageFile(root: string, source: string) {
  const directory = await realpath(root);
  const path = await realpath(resolve(directory, source));
  const local = relative(directory, path);
  if (isAbsolute(local) || local === ".." || local.startsWith(`..${sep}`)) {
    throw new Error("Image file is outside the project directory.");
  }
  const mediaType = imageTypes.get(extname(path).toLowerCase());
  if (!mediaType) throw new Error("Unsupported image file extension.");
  const info = await stat(path);
  if (!info.isFile()) throw new Error("Image source must be a regular file.");
  if (info.size > MAX_IMAGE_BYTES) {
    throw new Error(`Image file exceeds the ${MAX_IMAGE_BYTES}-byte safety limit.`);
  }
  const bytes = await readFile(path);
  if (bytes.byteLength > MAX_IMAGE_BYTES) {
    throw new Error(`Image file exceeds the ${MAX_IMAGE_BYTES}-byte safety limit.`);
  }
  if (!matchesImageMediaType(bytes, mediaType)) throw new Error("Image bytes do not match the file extension.");
  return { bytes, mediaType };
}

export function matchesImageMediaType(bytes: Buffer, mediaType: string): boolean {
  switch (mediaType) {
    case "image/png":
      return bytes.subarray(0, 8).equals(Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]));
    case "image/jpeg":
      return bytes[0] === 255 && bytes[1] === 216 && bytes[2] === 255;
    case "image/gif":
      return /^GIF8[79]a/u.test(bytes.toString("ascii", 0, 6));
    case "image/webp":
      return bytes.toString("ascii", 0, 4) === "RIFF" && bytes.toString("ascii", 8, 12) === "WEBP";
    case "image/avif":
      return bytes.toString("ascii", 4, 8) === "ftyp" && /avif|avis/u.test(bytes.toString("ascii", 8, 32));
    case "image/svg+xml":
      return /^\s*(?:(?:<\?xml\b[^?]*\?>|<!--[\s\S]*?-->|<!DOCTYPE\s+svg\b[^[>]*>)\s*)*<svg(?:\s|\/?>)/iu.test(
        bytes.toString("utf8"),
      );
    default:
      return false;
  }
}

/**
 * Host policy for `https:` image sources. Remote images are refused unless the
 * code that runs the build (not the deck source) allows their host, so an
 * untrusted deck cannot make a build server fetch arbitrary URLs.
 */
export interface RemoteImagePolicy {
  /** Exact host names, or `*.example.com` for any subdomain of example.com. */
  readonly allow: readonly string[];
  /** Per-request time limit in milliseconds. Defaults to 15 000. */
  readonly timeoutMs?: number;
}

export interface ImageSourceOptions {
  readonly remoteImages?: RemoteImagePolicy;
  /** Subresource-integrity pin such as `sha256-…` (base64). Checked for remote sources. */
  readonly integrity?: string;
}

export type RemoteImageFetcher = (url: URL, signal: AbortSignal) => Promise<Response>;

export function isRemoteImageSource(source: string): boolean {
  return /^https?:\/\//iu.test(source);
}

function hostAllowed(host: string, allow: readonly string[]): boolean {
  const name = host.toLowerCase();
  return allow.some((entry) => {
    const pattern = entry.trim().toLowerCase();
    if (pattern.startsWith("*.")) return name.endsWith(pattern.slice(1)) && name.length > pattern.length - 1;
    return name === pattern;
  });
}

function privateAddress(address: string): boolean {
  const v4 = /^(\d+)\.(\d+)\.(\d+)\.(\d+)$/u.exec(address.replace(/^::ffff:/iu, ""));
  if (v4) {
    const [a, b] = [Number(v4[1]), Number(v4[2])];
    return (
      a === 0 ||
      a === 10 ||
      a === 127 ||
      (a === 100 && b >= 64 && b <= 127) ||
      (a === 169 && b === 254) ||
      (a === 172 && b >= 16 && b <= 31) ||
      (a === 192 && b === 168) ||
      a >= 224
    );
  }
  const v6 = address.toLowerCase();
  return v6 === "::" || v6 === "::1" || /^f[cd]/u.test(v6) || /^fe[89ab]/u.test(v6);
}

/** Default fetcher: refuses hosts that resolve to loopback, private or link-local addresses. */
const guardedFetch: RemoteImageFetcher = async (url, signal) => {
  const { lookup } = await import("node:dns/promises");
  const addresses = await lookup(url.hostname, { all: true });
  if (addresses.length === 0 || addresses.some(({ address }) => privateAddress(address))) {
    throw new Error(`Remote image host ${url.hostname} resolves to a private or local address.`);
  }
  return fetch(url, { signal, redirect: "manual", headers: { accept: "image/*" } });
};

let remoteFetcher: RemoteImageFetcher = guardedFetch;

/** Internal: replace the network fetcher (tests). Returns the previous one. */
export function setRemoteImageFetcher(fetcher: RemoteImageFetcher | undefined): RemoteImageFetcher {
  const previous = remoteFetcher;
  remoteFetcher = fetcher ?? guardedFetch;
  return previous;
}

function sniffMediaType(bytes: Buffer): string | undefined {
  for (const mediaType of new Set(imageTypes.values())) {
    if (matchesImageMediaType(bytes, mediaType)) return mediaType;
  }
  return undefined;
}

async function verifyIntegrity(bytes: Buffer, integrity: string, source: string): Promise<void> {
  const match = /^(sha256|sha384|sha512)-([A-Za-z0-9+/=]+)$/u.exec(integrity.trim());
  if (!match) throw new Error(`Image integrity for ${source} must look like "sha256-<base64 digest>".`);
  const { createHash } = await import("node:crypto");
  const digest = createHash(match[1]!).update(bytes).digest("base64");
  if (digest !== match[2])
    throw new Error(`Image ${source} does not match its integrity pin (got ${match[1]}-${digest}).`);
}

const remoteCache = new Map<string, Promise<{ bytes: Buffer; mediaType: string }>>();

async function fetchRemoteImage(source: string, policy: RemoteImagePolicy | undefined) {
  const url = new URL(source);
  if (url.protocol !== "https:")
    throw new Error(`Image ${source} uses ${url.protocol}; only https: images are fetched.`);
  if (url.username || url.password) throw new Error("Remote image URLs must not contain credentials.");
  if (!policy || !hostAllowed(url.hostname, policy.allow)) {
    throw new Error(
      `Remote image host ${url.hostname} is not allowed. Pass remoteImages: { allow: ["${url.hostname}"] } to the build, or download the image into the project.`,
    );
  }
  const cached = remoteCache.get(url.href);
  if (cached) return cached;
  const pending = (async () => {
    const response = await remoteFetcher(url, AbortSignal.timeout(policy.timeoutMs ?? 15_000));
    if (response.status >= 300 && response.status < 400) {
      throw new Error(`Image ${source} redirects; use the final URL so the allowed host is the one served.`);
    }
    if (!response.ok) throw new Error(`Image ${source} returned HTTP ${response.status}.`);
    const declared = Number(response.headers.get("content-length") ?? "0");
    if (declared > MAX_IMAGE_BYTES)
      throw new Error(`Image ${source} exceeds the ${MAX_IMAGE_BYTES}-byte safety limit.`);
    const chunks: Buffer[] = [];
    let total = 0;
    for await (const chunk of response.body ?? []) {
      total += chunk.byteLength;
      if (total > MAX_IMAGE_BYTES) throw new Error(`Image ${source} exceeds the ${MAX_IMAGE_BYTES}-byte safety limit.`);
      chunks.push(Buffer.from(chunk));
    }
    const bytes = Buffer.concat(chunks);
    const mediaType = sniffMediaType(bytes);
    if (!mediaType) throw new Error(`Image ${source} is not a PNG, JPEG, GIF, SVG, WebP or AVIF file.`);
    return { bytes, mediaType };
  })();
  remoteCache.set(url.href, pending);
  pending.catch(() => remoteCache.delete(url.href));
  return pending;
}

/** Read a project-relative image file or, under `remoteImages`, an allowed https: image. */
export async function readImageSource(
  root: string,
  source: string,
  options: ImageSourceOptions = {},
): Promise<{ bytes: Buffer; mediaType: string }> {
  if (!isRemoteImageSource(source)) return readImageFile(root, source);
  const image = await fetchRemoteImage(source, options.remoteImages);
  if (options.integrity !== undefined) await verifyIntegrity(image.bytes, options.integrity, source);
  return image;
}
