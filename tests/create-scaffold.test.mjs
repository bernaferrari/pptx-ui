import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { mkdtemp, readFile, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { PPTX_UI_ELEMENT } from "@pptx-ui/core";
import { loadDeckModule } from "@pptx-ui/cli";
import { compilePresentation } from "pptx-ui";
import { scaffoldDeckProject } from "create-pptx-ui";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));

const release = JSON.parse(await readFile(resolve(root, "packages/create/package.json"), "utf8")).version;
const EXPECTED_FILES = ["package.json", "deck.tsx", "tsconfig.json", ".gitignore", "README.md", "AGENTS.md"];

test("scaffoldDeckProject creates the full project surface outside the workspace", async () => {
  const parent = await mkdtemp(resolve(tmpdir(), "pptx-ui-create-"));
  try {
    const directory = resolve(parent, "my-deck");
    const result = await scaffoldDeckProject({ name: "my-deck", directory });
    assert.equal(result.files.length, EXPECTED_FILES.length);
    for (const file of result.files) await stat(file);

    const packageJson = JSON.parse(await readFile(resolve(directory, "package.json"), "utf8"));
    assert.equal(packageJson.name, "my-deck");
    assert.equal(packageJson.type, "module");
    assert.match(packageJson.scripts.build, /pptx-ui build deck\.tsx --out dist/u);
    assert.match(packageJson.scripts.preview, /pptx-ui preview deck\.tsx/u);
    assert.equal(packageJson.scripts.typecheck, "tsc --noEmit");
    assert.ok(packageJson.devDependencies.typescript);
    assert.ok(packageJson.devDependencies["@types/react"]);
    for (const dependency of ["@pptx-ui/cli", "pptx-ui"]) {
      assert.equal(packageJson.dependencies[dependency], "^" + release);
    }
    assert.equal(packageJson.dependencies.react, "^19.3.1");
    assert.equal(packageJson.dependencies["react-dom"], "^19.3.1");
    assert.deepEqual(Object.keys(packageJson.dependencies).sort(), ["@pptx-ui/cli", "pptx-ui", "react", "react-dom"]);

    const deckSource = await readFile(resolve(directory, "deck.tsx"), "utf8");
    assert.doesNotMatch(deckSource, /workspace:/u);
    assert.doesNotMatch(deckSource, /@jsxImportSource/u);
    assert.match(deckSource, /from "pptx-ui"/u);
    assert.match(deckSource, /<Split\b/u);
    assert.match(deckSource, /<Kpi\b/u);
    for (const id of ["title-slide", "title-headline", "content-slide", "content-row", "overview-heading"]) {
      assert.match(deckSource, new RegExp(`id="${id}"`, "u"));
    }

    const readme = await readFile(resolve(directory, "README.md"), "utf8");
    assert.match(readme, /npm install/u);
    assert.match(readme, /npm run preview/u);
    assert.match(readme, /npm run build/u);
    assert.match(readme, /PowerPoint rendering may differ/u);

    const gitignore = await readFile(resolve(directory, ".gitignore"), "utf8");
    assert.match(gitignore, /dist\//u);

    const tsconfig = JSON.parse(await readFile(resolve(directory, "tsconfig.json"), "utf8"));
    assert.ok(tsconfig.include.includes("**/*.tsx"));
    assert.equal(tsconfig.compilerOptions.jsx, "react-jsx");
    assert.match(tsconfig.compilerOptions.moduleResolution, /NodeNext/u);
  } finally {
    await rm(parent, { recursive: true, force: true });
  }
});

test("scaffoldDeckProject refuses to overwrite existing files without force", async () => {
  const parent = await mkdtemp(resolve(tmpdir(), "pptx-ui-create-"));
  try {
    const directory = resolve(parent, "existing");
    await scaffoldDeckProject({ name: "existing", directory });
    await assert.rejects(() => scaffoldDeckProject({ name: "existing", directory }), /Refusing to overwrite/u);
    const instructions = "Use the existing quarterly review workflow.";
    await writeFile(resolve(directory, "AGENTS.md"), instructions);
    const forced = await scaffoldDeckProject({ name: "existing", directory, force: true });
    assert.equal(await readFile(resolve(directory, "AGENTS.md"), "utf8"), instructions);
    assert.ok(!forced.files.includes(resolve(directory, "AGENTS.md")));
  } finally {
    await rm(parent, { recursive: true, force: true });
  }
});

test("workspace flavor writes workspace:* dependency versions and README guidance", async () => {
  const parent = await mkdtemp(resolve(tmpdir(), "pptx-ui-create-"));
  try {
    const directory = resolve(parent, "ws-deck");
    const result = await scaffoldDeckProject({ name: "ws-deck", directory, workspace: true });
    const packageJson = JSON.parse(await readFile(resolve(directory, "package.json"), "utf8"));
    assert.equal(packageJson.dependencies["@pptx-ui/cli"], "workspace:*");
    assert.equal(packageJson.dependencies["pptx-ui"], "workspace:*");
    assert.equal(packageJson.dependencies.react, "^19.3.1");
    const readme = await readFile(resolve(directory, "README.md"), "utf8");
    assert.match(readme, /workspace:\*/u);
    assert.match(readme, /pnpm install/u);
    assert.doesNotMatch(readme, /(?<!p)npm install/u);
    assert.ok(result.files.length > 0);
  } finally {
    await rm(parent, { recursive: true, force: true });
  }
});

test("generated deck compiles through the single-file source loader", async () => {
  const parent = await mkdtemp(resolve(tmpdir(), "pptx-ui-create-"));
  try {
    const directory = resolve(parent, "compiled");
    await scaffoldDeckProject({ name: "compiled", directory });
    const element = await loadDeckModule(resolve(directory, "deck.tsx"));
    assert.equal(element.$$typeof, PPTX_UI_ELEMENT);
    assert.equal(element.type, "deck");
    assert.equal(element.children.length, 2);
    const [titleSlide, contentSlide] = element.children;
    assert.equal(titleSlide.props.id, "title-slide");
    assert.equal(contentSlide.props.id, "content-slide");
    const compiled = await compilePresentation(element);
    assert.deepEqual(
      compiled.diagnostics.filter((d) => d.severity !== "info"),
      [],
    );
    const nodes = new Map();
    function visit(items) {
      for (const item of items) {
        nodes.set(item.id, item);
        visit(item.children);
      }
    }
    for (const slide of compiled.deck.slides) visit(slide.nodes);
    assert.equal(nodes.get("title-headline").text.text, "After hours");
    assert.equal(nodes.get("moon").type, "shape");
    assert.equal(nodes.get("overview-metric--value").text.text, "108");
    assert.equal(nodes.get("overview-metric--trend").children.length, 6);
    assert.ok(nodes.get("content-row--left").frame.width > nodes.get("content-row--right").frame.width);
  } finally {
    await rm(parent, { recursive: true, force: true });
  }
});

test("create-pptx-ui bin scaffolds a directory end to end", async () => {
  const parent = await mkdtemp(resolve(tmpdir(), "pptx-ui-create-"));
  try {
    const bin = resolve(root, "packages/create/bin.mjs");
    execFileSync(process.execPath, [bin, "binned-deck"], { cwd: parent, encoding: "utf8" });
    const refused = spawnSync(process.execPath, [bin, "binned-deck"], { cwd: parent, encoding: "utf8" });
    assert.notEqual(refused.status, 0);
    assert.match(refused.stderr, /Refusing to overwrite/u);
  } finally {
    await rm(parent, { recursive: true, force: true });
  }
});

test("init chooses package versions from the destination and uses its directory name", async (t) => {
  const parent = await mkdtemp(resolve(tmpdir(), "pptx-ui-init-"));
  t.after(() => rm(parent, { recursive: true, force: true }));
  await writeFile(
    resolve(parent, "package.json"),
    JSON.stringify({ name: "pptx-ui-monorepo", workspaces: ["examples/*"] }),
  );
  for (const [location, version] of [
    ["examples", "workspace:*"],
    ["standalone", "^" + release],
  ]) {
    const dest = resolve(parent, location, "spring-review");
    execFileSync(process.execPath, [resolve(root, "packages/cli/bin.mjs"), "init", dest], { cwd: root });
    const manifest = JSON.parse(await readFile(resolve(dest, "package.json"), "utf8"));
    assert.equal(manifest.name, "spring-review");
    assert.equal(manifest.dependencies["pptx-ui"], version);
  }
});

test("both CLIs list the same editable templates and build a selected starter with defaults", async (t) => {
  const cwd = await mkdtemp(resolve(tmpdir(), "pptx-ui-first-run-"));
  t.after(() => rm(cwd, { recursive: true, force: true }));
  const cli = resolve(root, "packages/cli/bin.mjs");
  const create = resolve(root, "packages/create/bin.mjs");
  const run = (...args) => execFileSync(process.execPath, args, { cwd, encoding: "utf8" });
  const catalog = run(cli, "init", "--list");
  assert.equal(catalog, run(create, "--list"));
  assert.match(catalog, /swiss/u);
  const missing = spawnSync(process.execPath, [cli, "build"], { cwd, encoding: "utf8" });
  assert.notEqual(missing.status, 0);
  assert.match(missing.stderr, /No deck\.tsx.*init my-deck/u);
  const invalid = spawnSync(process.execPath, [cli, "init", "unused", "--template", "typo"], { cwd, encoding: "utf8" });
  assert.notEqual(invalid.status, 0);
  assert.match(invalid.stderr, /Unknown template.*swiss/u);
  await assert.rejects(stat(resolve(cwd, "unused")), { code: "ENOENT" });
  const output = run(cli, "init", ".", "--template", "Swiss");
  assert.match(output, /npm install\nnpm run dev/u);
  const manifest = JSON.parse(await readFile(resolve(cwd, "package.json"), "utf8"));
  assert.match(manifest.scripts.check, /tsc --noEmit && pptx-ui lint/u);
  assert.doesNotMatch(await readFile(resolve(cwd, "README.md"), "utf8"), /title-headline/u);
  run(cli, "lint");
  run(cli, "build");
  assert.ok((await stat(resolve(cwd, "dist/deck.pptx"))).size > 0);
  run(create, "other", "--template", "swiss-template");
  assert.equal(
    await readFile(resolve(cwd, "other/deck.tsx"), "utf8"),
    await readFile(resolve(cwd, "deck.tsx"), "utf8"),
  );
});

test("each listed template scaffolds a standalone, compilable deck", async (t) => {
  const cwd = await mkdtemp(resolve(tmpdir(), "pptx-ui-templates-"));
  t.after(() => rm(cwd, { recursive: true, force: true }));
  const { listTemplates } = await import("create-pptx-ui");
  const names = (await listTemplates()).split("\n").map((line) => line.split(" ")[0]);
  assert.ok(names.length >= 10);
  for (const name of names) {
    const directory = resolve(cwd, name);
    await scaffoldDeckProject({ name, directory, template: name });
    const compiled = await compilePresentation(await loadDeckModule(resolve(directory, "deck.tsx")));
    assert.ok(compiled.deck.slides.length >= 2, name);
    assert.deepEqual(
      compiled.diagnostics.filter((d) => d.severity === "error"),
      [],
      name,
    );
  }
});

test("command-specific help and missing source errors point to a useful next step", () => {
  const bin = resolve(root, "packages/cli/bin.mjs");
  const run = (...args) => spawnSync(process.execPath, [bin, ...args], { cwd: root, encoding: "utf8" });
  const help = run("build", "--help");
  assert.equal(help.status, 0);
  assert.match(help.stdout, /deck\.tsx by default.*dist\//u);
  assert.doesNotMatch(help.stdout, /pptx-ui patch/u);
  assert.equal(run("help", "build").stdout, help.stdout);
  assert.match(run("init", "--help").stdout, /--template swiss/u);
  assert.match(run("build", "no-such-deck.tsx").stderr, /Cannot find.*no-such-deck.*deck\.tsx/u);
});
