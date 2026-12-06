import { execFile } from "node:child_process";
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";
import JSZip from "jszip";

const root = fileURLToPath(new URL("..", import.meta.url));
const work = await mkdtemp(join(tmpdir(), "pptx-ui-review-"));
const run = promisify(execFile);
try {
  const names = new Set(["@pptx-ui/cli", "@pptx-ui/core/jsx", "@pptx-ui/core"]);
  const dependencies: Record<string, string> = {};
  const archive = new JSZip();
  const date = new Date("1980-01-01T00:00:00Z");
  for (const name of names) {
    const directory = join(root, "packages", name.includes("/") ? name.split("/")[1]! : name);
    const manifest = JSON.parse(await readFile(join(directory, "package.json"), "utf8"));
    for (const dep of Object.keys(manifest.dependencies ?? {}))
      if (dep === "pptx-ui" || dep.startsWith("@pptx-ui/")) names.add(dep);
    await run("pnpm", ["--dir", directory, "pack", "--pack-destination", work]);
    const filename = (await readdir(work)).find((file) => file.endsWith(".tgz"));
    if (!filename) throw new Error("Missing packed dependency " + name);
    archive.file("vendor/" + filename, await readFile(join(work, filename)), { date, createFolders: false });
    dependencies[name] = "file:vendor/" + filename;
    await rm(join(work, filename));
  }
  archive.file(
    "package.json",
    JSON.stringify(
      {
        name: "quarterly-review",
        private: true,
        type: "module",
        engines: { node: ">=24.15" },
        scripts: { build: "pptx-ui build deck.tsx --out dist", preview: "pptx-ui preview deck.tsx" },
        dependencies,
      },
      null,
      2,
    ),
    { date },
  );
  archive.file("deck.tsx", await readFile(join(root, "examples/gallery/quarterly-review/deck.tsx")), { date });
  archive.file(
    "README.md",
    "# Quarterly review\n\nWith Node.js 24.15+ installed, run `npm install` and `npm run build`. Open the PPTX in dist. Edit deck.tsx to change the data, or replace it with a TSX download from the playground. Run `npm run preview` to open the local preview.\n",
    { date },
  );
  const output = join(root, "website/public/gallery/quarterly-review");
  await mkdir(output, { recursive: true });
  await writeFile(join(output, "starter.zip"), await archive.generateAsync({ type: "nodebuffer" }));
} finally {
  await rm(work, { recursive: true, force: true });
}
