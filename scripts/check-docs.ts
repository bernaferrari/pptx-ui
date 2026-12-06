import { readFile, readdir, stat } from "node:fs/promises";
import { createHash } from "node:crypto";
import { dirname, extname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));

async function markdownFiles(directory: string): Promise<string[]> {
  const files = [];
  for (const entry of await readdir(directory, { withFileTypes: true })) {
    const path = resolve(directory, entry.name);
    if (entry.isSymbolicLink()) await stat(path);
    if (entry.isDirectory()) files.push(...(await markdownFiles(path)));
    else if (entry.isFile() && extname(entry.name) === ".md") files.push(path);
  }
  return files;
}

const files = [resolve(root, "README.md"), ...(await markdownFiles(resolve(root, "docs")))];
const failures = [];
for (const file of files) {
  const source = await readFile(file, "utf8");
  for (const match of source.matchAll(/\[[^\]]*\]\(([^)]+)\)/gu)) {
    const raw = match[1]?.trim();
    if (!raw || /^(?:https?:|mailto:|#)/u.test(raw)) continue;
    const targetText = raw.startsWith("<") && raw.endsWith(">") ? raw.slice(1, -1) : raw;
    const target = decodeURIComponent(targetText.split(/[?#]/u, 1)[0] ?? "");
    if (!target) continue;
    try {
      await stat(resolve(dirname(file), target));
    } catch {
      failures.push(`${file.slice(root.length + 1)} -> ${raw}`);
    }
  }
}

const websiteFiles = [resolve(root, "website/src/App.tsx"), resolve(root, "website/src/editor.tsx")];
for (const file of websiteFiles) {
  const source = await readFile(file, "utf8");
  for (const claim of [
    /import any PowerPoint/iu,
    /pixel[- ]perfect everywhere/iu,
    /arbitrary PowerPoint round[- ]trip/iu,
  ]) {
    if (claim.test(source))
      failures.push(`${file.slice(root.length + 1)} contains prohibited unqualified claim ${claim}.`);
  }
}

const indexHtml = await readFile(resolve(root, "website/index.html"), "utf8");
const jsonLd = /<script type="application\/ld\+json">([\s\S]*?)<\/script>/u.exec(indexHtml)?.[1];
if (!jsonLd) failures.push("website/index.html has no JSON-LD software metadata.");
else {
  const hash = createHash("sha256").update(jsonLd).digest("base64");
  const viteConfig = await readFile(resolve(root, "website/vite.config.ts"), "utf8");
  if (!viteConfig.includes(`'sha256-${hash}'`))
    failures.push("website JSON-LD CSP hash is stale; update website/vite.config.ts.");
}

if (failures.length > 0)
  throw new Error(`Documentation check failed:\n${failures.map((item) => `- ${item}`).join("\n")}`);
console.log(
  `Documentation check passed: ${files.length} Markdown files and ${websiteFiles.length} product-copy files.`,
);
