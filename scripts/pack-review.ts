import { execFile } from "node:child_process";
import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";
import { templates } from "../examples/gallery/templates.ts";
import JSZip from "jszip";

const root = fileURLToPath(new URL("..", import.meta.url));
const work = await mkdtemp(join(tmpdir(), "pptx-ui-review-"));
const run = promisify(execFile);
try {
  const names = new Set(["@pptx-ui/cli", "@pptx-ui/core", "pptx-ui", "@pptx-ui/react"]);
  const dependencies: Record<string, string> = {};
  const tarballs = new Map<string, Buffer>();
  const date = new Date("1980-01-01T00:00:00Z");
  for (const name of names) {
    const directory = join(root, "packages", name === "create-pptx-ui" ? "create" : name.split("/").at(-1)!);
    const manifest = JSON.parse(await readFile(join(directory, "package.json"), "utf8"));
    for (const dep of Object.keys(manifest.dependencies ?? {}))
      if (dep === "create-pptx-ui" || dep === "pptx-ui" || dep.startsWith("@pptx-ui/")) names.add(dep);
    await run("pnpm", ["--dir", directory, "pack", "--pack-destination", work]);
    const filename = (await readdir(work)).find((file) => file.endsWith(".tgz"));
    if (!filename) throw new Error("Missing packed dependency " + name);
    tarballs.set("vendor/" + filename, await readFile(join(work, filename)));
    dependencies[name] = "file:vendor/" + filename;
    await rm(join(work, filename));
  }
  const collection = new JSZip();
  const shared = {
    private: true,
    type: "module",
    engines: { node: ">=22.15" },
    dependencies: { ...dependencies, react: "^19.0.0", "react-dom": "^19.0.0" },
  };
  for (const [file, bytes] of tarballs) collection.file(file, bytes, { date, createFolders: false });
  const gallery = join(root, "website/public/gallery");
  for (const project of ["quarterly-review", "showcase", ...templates.map((t) => t.deck)]) {
    const starter = new JSZip();
    for (const [file, bytes] of tarballs) starter.file(file, bytes, { date, createFolders: false });
    const template = templates.find((t) => t.deck === project);
    const showcase = project === "showcase";
    if (template) {
      collection.file(
        "powerpoint/" + template.slug + ".pptx",
        await readFile(join(gallery, project, project + ".pptx")),
        { date, createFolders: false },
      );
      collection.file(
        "templates/" + template.slug + ".tsx",
        await readFile(join(root, "examples/gallery", project, "deck.tsx")),
        { date, createFolders: false },
      );
    }
    if (showcase) {
      for (const file of ["src/deck.tsx", "src/showcase.tsx", "src/theme.ts", "assets/compatibility-mark.svg"]) {
        starter.file(file.replace(/^src\//u, ""), await readFile(join(root, "examples/research-deck", file)), {
          date,
          createFolders: false,
        });
      }
    } else {
      starter.file("deck.tsx", await readFile(join(root, "examples/gallery", project, "deck.tsx")), { date });
    }
    starter.file(
      "package.json",
      JSON.stringify(
        {
          name: project,
          ...shared,
          scripts: { build: "pptx-ui build deck.tsx --out dist", preview: "pptx-ui preview deck.tsx" },
        },
        null,
        2,
      ),
      { date },
    );
    starter.file(
      "README.md",
      [
        template ? "# " + template.title : showcase ? "# The editable slide" : "# Quarterly review",
        "",
        "With Node.js 22.15+ installed, run `npm install` and `npm run build`. Open the PPTX in dist. Run `npm run preview` for the local preview.",
        template
          ? "Edit deck.tsx to change the sample content. Import the named components into other decks to reuse individual elements."
          : showcase
            ? "Edit deck.tsx for the story, showcase.tsx for the figures and theme.ts for the palette."
            : "Edit deck.tsx to change the data, or replace it with a TSX download from the playground.",
        "",
      ].join("\n"),
      { date },
    );
    const output = join(root, "website/public/gallery", project);
    await mkdir(output, { recursive: true });
    await writeFile(join(output, "starter.zip"), await starter.generateAsync({ type: "nodebuffer" }));
  }
  collection.file("LICENSE", await readFile(join(root, "LICENSE")), { date });
  collection.file("README.md", await readFile(join(root, "docs/TEMPLATES.md")), { date });
  collection.file(
    "package.json",
    JSON.stringify(
      {
        name: "pptx-ui-templates",
        ...shared,
        scripts: {
          build: templates
            .map(({ slug }) => "pptx-ui build templates/" + slug + ".tsx --out dist/" + slug)
            .join(" && "),
        },
      },
      null,
      2,
    ) + "\n",
    { date },
  );
  await writeFile(
    join(gallery, "templates.zip"),
    await collection.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }),
  );
} finally {
  await rm(work, { recursive: true, force: true });
}
