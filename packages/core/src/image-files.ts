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
