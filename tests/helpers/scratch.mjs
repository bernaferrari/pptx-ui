import { mkdir, mkdtemp } from "node:fs/promises";
import { tmpdir } from "node:os";
import { isAbsolute, join, resolve } from "node:path";

/**
 * Allocate a portable directory for optional test evidence.
 *
 * An operator-supplied PPTX_UI_SCRATCH directory is retained. Otherwise each
 * test module receives an isolated temporary directory outside the repository.
 */
export async function createScratchDirectory(label) {
  const override = process.env.PPTX_UI_SCRATCH?.trim();
  if (override) {
    const directory = isAbsolute(override) ? override : resolve(override);
    await mkdir(directory, { recursive: true });
    return directory;
  }

  const safeLabel = label.replace(/[^a-z0-9-]+/giu, "-").replace(/^-+|-+$/gu, "") || "test";
  return mkdtemp(join(tmpdir(), `pptx-ui-${safeLabel}-`));
}
