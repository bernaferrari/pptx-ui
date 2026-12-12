import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdir, mkdtemp, readFile, readdir, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { doctor, setupAgents, scaffoldDeckProject, templateCatalog, templateSource } from "create-pptx-ui";

const both = { agents: true, skill: true };
const skill = ".agents/skills/pptx-ui/SKILL.md";
const check = (report, id) => report.checks.find((item) => item.id === id);
const contents = (root, file) => readFile(join(root, file), "utf8");
async function fixture(t) {
  const root = await mkdtemp(join(tmpdir(), "pptx-ui-agents-"));
  t.after(() => rm(root, { recursive: true, force: true }));
  return root;
}

test("setup plans changes without writes and restores user content exactly", async (t) => {
  const root = await fixture(t);
  const files = {
    "AGENTS.md": "# Notes\r\n\r\nUse the review deck.",
    "CLAUDE.md": "Local guidance.\n",
    [skill]: "---\nname: pptx-ui\ndescription: Our workflow\n---\n\nRetain this paragraph.\n",
  };
  await mkdir(join(root, ".agents/skills/pptx-ui"), { recursive: true });
  for (const [name, source] of Object.entries(files)) await writeFile(join(root, name), source);
  const plan = await setupAgents(root, { ...both, dryRun: true });
  assert.deepEqual(
    plan.files.map((file) => file.action),
    ["update", "update", "update"],
  );
  for (const [name, source] of Object.entries(files)) assert.equal(await contents(root, name), source);
  const applied = await setupAgents(root, both);
  assert.deepEqual(applied.files, plan.files);
  for (const [name, source] of Object.entries(files)) {
    const text = await contents(root, name);
    assert.ok(text.startsWith(source));
    assert.equal(text.match(/pptx-ui:begin/gu).length, 1);
    assert.match(text, /pptx-ui guide components/u);
    for (const example of [
      "pptx-ui search",
      "pptx-ui plan",
      "component Kpi --detail full",
      "preview --contact-sheet",
      "pptx-ui review",
      "audit --json",
      "fix --dry-run",
      "plan_deck",
      "search_library",
      "component_reference",
      "contact_sheet",
      "review_deck",
    ]) {
      assert.ok(text.includes(example), `${name} lacks ${example}`);
    }
  }
  assert.doesNotMatch(await contents(root, "AGENTS.md"), /(?<!\r)\n/u);
  assert.ok((await setupAgents(root, both)).files.every((file) => file.action === "unchanged"));
  await setupAgents(root, { ...both, remove: true });
  for (const [name, source] of Object.entries(files)) assert.equal(await contents(root, name), source);
  assert.ok((await setupAgents(root, { ...both, remove: true })).files.every((file) => file.action === "unchanged"));
});

test("default, skill-only and removal modes leave unrelated files alone", async (t) => {
  const root = await fixture(t);
  const plan = await setupAgents(root, { skill: true, dryRun: true });
  assert.deepEqual(await readdir(root), []);
  assert.deepEqual(plan.files, [{ path: join(root, skill), action: "create" }]);
  await setupAgents(root, { skill: true });
  assert.match(await contents(root, skill), /^---\nname: pptx-ui\ndescription:/u);
  await writeFile(join(root, "CLAUDE.md"), "");
  assert.deepEqual(
    (await setupAgents(root)).files.map((file) => file.action),
    ["create", "update"],
  );
  const remove = await setupAgents(root, { ...both, remove: true, dryRun: true });
  assert.deepEqual(
    remove.files.map((file) => file.action),
    ["remove", "update", "remove"],
  );
  assert.match(await contents(root, skill), /pptx-ui guide editing/u);
  await setupAgents(root, { ...both, remove: true });
  assert.equal(await contents(root, "CLAUDE.md"), "");
  for (const file of ["AGENTS.md", skill]) await assert.rejects(contents(root, file), { code: "ENOENT" });
});

test("doctor identifies stale instructions, preserving edits outside the block during upgrade", async (t) => {
  const root = await fixture(t);
  await scaffoldDeckProject({ name: "field", directory: root, workspace: true });
  const original = await contents(root, "AGENTS.md");
  assert.match(original, /pnpm exec pptx-ui guide/u);
  assert.equal(check(await doctor(root, true), "AGENTS.md").status, "ok");
  const stale = "Before\n" + original.replace(/create-pptx-ui@[^ ]+/u, "create-pptx-ui@0.0.0") + "After\n";
  await writeFile(join(root, "AGENTS.md"), stale);
  const report = await doctor(root, true);
  assert.equal(check(report, "AGENTS.md").status, "warning");
  assert.match(check(report, "AGENTS.md").fix, /setup --agents/u);
  assert.equal(check(report, "entry"), undefined);
  assert.equal(await contents(root, "AGENTS.md"), stale);
  await setupAgents(root);
  assert.equal(await contents(root, "AGENTS.md"), "Before\n" + original + "After\n");
  await setupAgents(root, { remove: true });
  assert.equal(await contents(root, "AGENTS.md"), "Before\nAfter\n");
});

test("malformed or duplicated markers and linked parents stop the entire plan", async (t) => {
  const root = await fixture(t);
  const start = "<!-- pptx-ui:begin new -->\n";
  const end = "<!-- pptx-ui:end -->\n";
  for (const source of [start, end, end + start, (start + end).repeat(2)]) {
    await writeFile(join(root, "CLAUDE.md"), source);
    await assert.rejects(setupAgents(root), /Malformed PPTX UI markers/u);
    await assert.rejects(contents(root, "AGENTS.md"), { code: "ENOENT" });
  }
  await rm(join(root, "CLAUDE.md"));
  const outside = await fixture(t);
  await symlink(outside, join(root, ".agents"), process.platform === "win32" ? "junction" : "dir");
  await assert.rejects(setupAgents(root, both), /regular project path/u);
  assert.deepEqual(await readdir(outside), []);
  await assert.rejects(contents(root, "AGENTS.md"), { code: "ENOENT" });
  assert.equal(check(await doctor(root, true), skill).status, "error");
});

test("project checks use local package versions, JSX settings and font paths without evaluating deck code", async (t) => {
  const root = await fixture(t);
  const empty = await doctor(root);
  assert.equal(empty.ok, false);
  assert.match(check(empty, "project").fix, /init/u);
  await scaffoldDeckProject({ name: "test", directory: root });
  await setupAgents(root, both);
  const missing = await doctor(root);
  assert.equal(check(missing, "package:pptx-ui").status, "error");
  assert.equal(check(missing, "typescript").status, "ok");
  assert.equal(check(missing, "entry").status, "ok");
  assert.ok(check(missing, "libreoffice"));
  const pkg = async (name, version) => {
    const folder = join(root, "node_modules", name);
    await mkdir(folder, { recursive: true });
    await writeFile(join(folder, "package.json"), JSON.stringify({ name, version }));
  };
  for (const name of ["react", "react-dom", "pptx-ui", "@pptx-ui/cli"])
    await pkg(name, name.startsWith("react") ? "19.3.1" : missing.version);
  await writeFile(
    join(root, "deck.tsx"),
    'throw new Error("Never evaluate the deck"); const fonts = [{ path: "./missing.ttf" }];',
  );
  const clean = await doctor(root);
  assert.equal(clean.ok, true);
  assert.equal(check(clean, "versions").status, "ok");
  assert.equal(check(clean, "font:./missing.ttf").status, "warning");
  await pkg("pptx-ui", "9.9.9");
  const drift = await doctor(root);
  assert.equal(drift.ok, false);
  assert.match(check(drift, "versions").fix, /Align/u);
  assert.deepEqual(JSON.parse(JSON.stringify(drift)), drift);
});

test("only explicit user scope targets an isolated home", async (t) => {
  const root = await fixture(t),
    home = await fixture(t);
  const entry = new URL("../packages/create/dist/index.js", import.meta.url).href;
  const script = `import { homedir } from "node:os"; import { setupAgents } from ${JSON.stringify(entry)};
 if (homedir() !== process.env.HOME) throw new Error("Test home was not isolated.");
 await setupAgents(process.cwd(), {skill:true,user:true});`;
  execFileSync(process.execPath, ["--input-type=module", "-e", script], {
    cwd: root,
    env: { ...process.env, HOME: home, USERPROFILE: home },
  });
  assert.match(await contents(home, skill), /pptx-ui guide authoring/u);
  assert.deepEqual(await readdir(root), []);
});

test("create flags and template discovery share the scaffold source", async (t) => {
  const root = await fixture(t);
  const [first] = await templateCatalog();
  assert.ok(first.description);
  assert.equal(first.source, undefined);
  const bin = fileURLToPath(new URL("../packages/create/bin.mjs", import.meta.url));
  execFileSync(process.execPath, [bin, ".", "--agents", "--skill", "--template", first.name], { cwd: root });
  assert.equal(await contents(root, "deck.tsx"), await templateSource(first.name.toUpperCase() + "-template"));
  await assert.rejects(templateSource("constructor"), /Unknown template/u);
  for (const file of ["AGENTS.md", "CLAUDE.md", skill])
    assert.equal(check(await doctor(resolve(root), true), file).status, "ok");
});

test("doctor reports invalid config and ignores commented-out JSX settings", async (t) => {
  const root = await fixture(t);
  await writeFile(
    join(root, "tsconfig.json"),
    `{
   // "jsx": "react"
   "compilerOptions": {
     "baseUrl": "https://example.com/",
     /* old setting */ "jsx": "react-jsx",
   },
 }`,
  );
  assert.equal(check(await doctor(root), "typescript").status, "ok");
  await writeFile(join(root, "tsconfig.json"), '{"compilerOptions":{"jsx": "react-jsx"');
  assert.equal(check(await doctor(root), "typescript").status, "error");
  await mkdir(join(root, "deck.tsx"));
  assert.equal(check(await doctor(root), "entry").status, "error");
});

test("removal keeps user notes added after an originally unterminated file on their own line", async (t) => {
  const root = await fixture(t);
  await writeFile(join(root, "AGENTS.md"), "First note");
  await setupAgents(root);
  await writeFile(join(root, "AGENTS.md"), (await contents(root, "AGENTS.md")) + "Last note");
  await setupAgents(root, { remove: true });
  assert.equal(await contents(root, "AGENTS.md"), "First note\nLast note");
});
