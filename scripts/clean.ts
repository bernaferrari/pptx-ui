import { mkdir, readdir, rm, writeFile } from "node:fs/promises";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(dirname(fileURLToPath(import.meta.url)), "..");
for (const parent of ["packages", "examples"]) {
  const parentPath = resolve(root, parent);
  let entries: import("node:fs").Dirent[] = [];
  try {
    entries = await readdir(parentPath, { withFileTypes: true });
  } catch {}
  for (const entry of entries) {
    if (!entry.isDirectory()) continue;
    await rm(resolve(parentPath, entry.name, "dist"), { recursive: true, force: true });
  }
}
await rm(resolve(root, "artifacts"), { recursive: true, force: true });
await mkdir(resolve(root, "artifacts"), { recursive: true });
await writeFile(resolve(root, "artifacts/.gitkeep"), "", "utf8");
await rm(resolve(root, "tests/.tmp"), { recursive: true, force: true });
console.log("Removed build outputs and generated artifacts.");
