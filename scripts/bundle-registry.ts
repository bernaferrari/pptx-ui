import { createHash } from "node:crypto";
import { copyFile, mkdir, readFile, writeFile } from "node:fs/promises";
import { basename, dirname, isAbsolute, relative, resolve, sep } from "node:path";
import type { RegistryIndex, RegistryItem } from "@pptx-ui/cli/registry";

const root = resolve(import.meta.dirname, "..");
const catalog = resolve(root, "registry/registry.json");
const destination = resolve(root, "packages/cli/dist/registry");
const index: RegistryIndex = JSON.parse(await readFile(catalog, "utf8"));
await mkdir(destination, { recursive: true });
for (const entry of index.items) {
  const itemFile = resolve(dirname(catalog), entry.path);
  const item: RegistryItem = JSON.parse(await readFile(itemFile, "utf8"));
  const output = resolve(destination, entry.path);
  const assets = resolve(dirname(output), "files");
  await mkdir(assets, { recursive: true });
  const files = await Promise.all(
    item.files.map(async (file) => {
      const source = resolve(dirname(itemFile), file.path);
      const local = relative(root, source);
      if (local === ".." || local.startsWith(`..${sep}`) || isAbsolute(local)) {
        throw new Error(`Registry source escaped the repository: ${file.path}`);
      }
      const hash = createHash("sha256").update(local).digest("hex").slice(0, 16);
      const name = `${hash}-${basename(source)}`;
      const outputFile = resolve(assets, name);
      if (local.startsWith(`examples${sep}gallery${sep}`) && source.endsWith(".tsx")) {
        const contents = await readFile(source, "utf8");
        await writeFile(outputFile, contents.replace(/(["']\.\.\/\.\.\/themes\/[^"']+?)\.ts(["'])/gu, "$1.js$2"));
      } else {
        await copyFile(source, outputFile);
      }
      return { ...file, path: `files/${name}` };
    }),
  );
  await writeFile(output, JSON.stringify({ ...item, files }, null, 2) + "\n");
}
await copyFile(catalog, resolve(destination, "registry.json"));
await copyFile(resolve(root, "registry/schema.json"), resolve(destination, "schema.json"));
