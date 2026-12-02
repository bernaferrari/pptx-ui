import { createHash, randomBytes } from "node:crypto";
import { realpathSync } from "node:fs";
import { lstat, mkdir, readFile, realpath, rename, rm, stat, writeFile } from "node:fs/promises";
import { basename, dirname, isAbsolute, relative, resolve, sep } from "node:path";

/**
 * Every MCP file operation is confined to one workspace directory. Paths may be
 * relative (preferred) or absolute, but must resolve inside the workspace both
 * lexically and after symbolic links are followed.
 */
export class Workspace {
  /** Canonical (symlink-free) absolute root. */
  readonly root: string;

  constructor(root: string) {
    if (!isAbsolute(root)) throw new Error("Workspace root must be absolute.");
    this.root = realpathSync.native(resolve(root));
  }

  /** Workspace-relative display path with forward slashes. */
  display(absolute: string): string {
    return relative(this.root, absolute).split(sep).join("/");
  }

  async resolve(input: unknown, field: string, extensions: readonly string[]): Promise<string> {
    if (typeof input !== "string" || input.trim().length === 0 || input.includes("\0")) {
      throw new Error(`${field} must be a non-empty path string.`);
    }
    const absolute = resolve(this.root, input);
    const fromRoot = relative(this.root, absolute);
    if (fromRoot === "" || fromRoot === ".." || fromRoot.startsWith(`..${sep}`) || isAbsolute(fromRoot)) {
      throw new Error(`${field} must point inside the workspace ${this.root}. Received ${JSON.stringify(input)}.`);
    }
    const lower = absolute.toLowerCase();
    if (!extensions.some((extension) => lower.endsWith(extension))) {
      throw new Error(`${field} must end with ${extensions.join(", ")}. Received ${JSON.stringify(input)}.`);
    }
    // Follow links on the closest existing ancestor so a symlinked directory
    // cannot redirect reads or writes outside the workspace.
    const rootReal = this.root;
    let probe = absolute;
    for (;;) {
      try {
        const real = await realpath(probe);
        const fromRealRoot = relative(rootReal, real);
        if (fromRealRoot.startsWith(`..${sep}`) || fromRealRoot === ".." || isAbsolute(fromRealRoot)) {
          throw new Error(`${field} resolves outside the workspace through a symbolic link.`);
        }
        break;
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== "ENOENT") throw error;
        const parent = dirname(probe);
        if (parent === probe) break;
        probe = parent;
      }
    }
    return absolute;
  }

  async exists(path: string): Promise<boolean> {
    try {
      await lstat(path);
      return true;
    } catch {
      return false;
    }
  }

  /** Refuses symlinked targets and, unless `overwrite`, any existing file. */
  async assertWritable(path: string, overwrite: boolean): Promise<void> {
    let existing;
    try {
      existing = await lstat(path);
    } catch {
      return;
    }
    if (existing.isSymbolicLink()) throw new Error(`Refusing to write through a symbolic link: ${this.display(path)}.`);
    if (!existing.isFile()) throw new Error(`Refusing to replace a non-file: ${this.display(path)}.`);
    if (!overwrite) throw new Error(`${this.display(path)} already exists. Pass overwrite: true to replace it.`);
  }

  /** Atomic same-directory replace that preserves the file mode. */
  async writeAtomic(path: string, contents: string | Uint8Array, expectedHash?: string): Promise<void> {
    await mkdir(dirname(path), { recursive: true });
    if (expectedHash !== undefined) {
      const current = await readFile(path).catch(() => undefined);
      if (current === undefined || sha256(current) !== expectedHash) {
        throw new Error(
          `STALE_SOURCE: ${this.display(path)} changed on disk after it was opened. Re-open the deck and repeat the edit.`,
        );
      }
    }
    const mode = await stat(path)
      .then((value) => value.mode)
      .catch(() => 0o644);
    const temporary = resolve(dirname(path), `.pptx-ui-mcp-${randomBytes(6).toString("hex")}-${basename(path)}`);
    try {
      await writeFile(temporary, contents, { flag: "wx", mode });
      await rename(temporary, path);
    } finally {
      await rm(temporary, { force: true });
    }
  }
}

export function sha256(value: string | Uint8Array): string {
  return createHash("sha256").update(value).digest("hex");
}
