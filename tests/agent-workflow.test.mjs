import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtemp, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { McpToolHost, listMcpTools } from "@pptx-ui/mcp";
import { DeckSourceLoader } from "@pptx-ui/cli";

const bin = fileURLToPath(new URL("../packages/cli/dist/bin.js", import.meta.url));

async function project(t) {
  const cwd = await mkdtemp(join(tmpdir(), "agent-flow-"));
  t.after(() => rm(cwd, { recursive: true, force: true }));
  const loader = new DeckSourceLoader();
  const host = new McpToolHost({ root: cwd, loadSource: (...args) => loader.load(...args) });
  function invoke(expected, ...args) {
    const r = spawnSync(process.execPath, [bin, ...args, "--json"], {
      cwd,
      encoding: "utf8",
      maxBuffer: 8 * 1024 * 1024,
    });
    assert.equal(r.status, expected, r.stderr + r.stdout.substring(0, 500));
    const value = JSON.parse(r.stdout);
    assert.equal(value.apiVersion, 1);
    if (!expected) assert.equal(value.type, args[0]);
    return value;
  }
  return { cwd, host, cli: (...args) => invoke(0, ...args).data, problem: (...args) => invoke(1, ...args) };
}

test("installed command discovery mirrors MCP and handles unknown requests with structured recovery", async (t) => {
  const { cli, problem, host } = await project(t);
  const manifest = cli("manifest");
  assert.deepEqual(
    manifest.tools.map((t) => t.name),
    listMcpTools().map((t) => t.name),
  );
  assert.equal(manifest.commands.find((c) => c.name === "component").options.detail, "string");
  assert.ok(manifest.commands.every((c) => Object.values(c.options).every(Boolean)));
  for (const [command, argv, tool, args] of [
    ["plan", ["quarterly board review"], "plan_deck", { query: "quarterly board review" }],
    ["search", ["team structure", "--limit", "3"], "search_library", { query: "team structure", limit: 3 }],
    ["component", ["Kpi", "--detail", "full"], "component_reference", { name: "Kpi", detail: "full" }],
    ["template", ["swiss"], "read_template", { name: "swiss" }],
  ]) {
    const result = await host.call(tool, args);
    assert.ok(!result.isError);
    assert.deepEqual(cli(command, ...argv), JSON.parse(JSON.stringify(result.structuredContent)));
  }
  const typo = problem("component", "KPIChart");
  assert.equal(typo.code, "UNKNOWN_COMPONENT");
  assert.ok(typo.suggestions.includes("Kpi"));
  const mcpTypo = await host.call("component_reference", { name: "KPIChart" });
  assert.equal(mcpTypo.structuredContent.code, typo.code);
  assert.ok(mcpTypo.structuredContent.suggestions.includes("Kpi"));
  assert.equal(problem("component", "UnknownWidget").code, "UNKNOWN_COMPONENT");
  assert.equal(problem("bad-command").code, "UNKNOWN_COMMAND");
  assert.equal(problem("template", "bad-name").code, "UNKNOWN_TEMPLATE");
  assert.match(problem("fix").error, /--dry-run/u);
  assert.match(problem("plan", "brief", "--force").error, /Unexpected/u);
  assert.match(problem("search", "team", "--limit", "2x").error, /integer/u);
  assert.equal((await host.call("search_library", { query: "x", limit: -1 })).isError, true);
  assert.equal((await host.call("doctor", { root: ".." })).isError, true);
});

test("project setup is explicit and deck review returns validated proposals without writing", async (t) => {
  const { cwd, cli, host } = await project(t);
  const files = cli("setup", "--agents", "--skill", "--dry-run").files;
  assert.equal(files.length, 3);
  assert.deepEqual(await readdir(cwd), []);
  cli("init", "--agents", "--skill");
  assert.ok((await readFile(join(cwd, "AGENTS.md"), "utf8")).includes("pptx-ui"));
  const source =
    'import {Deck,Slide,Heading} from "pptx-ui"; export default <Deck id="report"><Slide id="cover"><Heading id="h">Quarterly results</Heading></Slide></Deck>';
  const path = join(cwd, "deck.tsx");
  await writeFile(path, source);
  const patch = cli("fix", "--dry-run").patches[0];
  assert.ok(patch.baseRevision);
  const { deck, revision } = (await host.call("open_deck", { path: "deck.tsx" })).structuredContent;
  const result = await host.call("review_deck", { deck, mode: "fix" });
  assert.equal(result.structuredContent.revision, revision);
  assert.deepEqual(result.structuredContent.patches[0], patch);
  assert.equal((await host.call("inspect_deck", { deck })).structuredContent.revision, revision);
  assert.equal(await readFile(path, "utf8"), source);
  assert.equal(cli("explain", "--node", "h").slides[0].nodes[0].id, "h");
  const png = cli("preview", "--contact-sheet");
  assert.equal(png.slides[0].id, "cover");
  assert.equal((await readFile(png.path)).subarray(1, 4).toString(), "PNG");
  assert.equal(cli("build").stats.slideCount, 1);
  assert.equal(cli("lint").stats.slideCount, 1);
  assert.equal(cli("source", "deck.tsx").provenance.revision, revision);
});

test("contact sheets page visible slides in order, preserve IDs and return a PNG", async (t) => {
  const { host } = await project(t);
  const tree = {
    type: "deck",
    props: { id: "deck" },
    children: Array.from({ length: 14 }, (_, i) => ({
      type: "slide",
      props: { id: "s" + i, hidden: i === 1, title: "Test" },
      children: [],
    })),
  };
  const { deck } = (await host.call("open_deck", { tree })).structuredContent;
  const result = await host.call("contact_sheet", { deck, page: 2 });
  assert.ok(!result.isError, JSON.stringify(result.structuredContent));
  assert.equal(result.content[0].mimeType, "image/png");
  assert.equal(result.structuredContent.total, 13);
  assert.equal(result.structuredContent.slides[0].id, "s13");
  assert.equal((await host.call("contact_sheet", { deck, page: 3 })).isError, true);
});

test("a template becomes editable source through MCP with no overwrite", async (t) => {
  const { host, cwd } = await project(t);
  const args = { name: "executive", path: "reports/board.tsx" };
  const created = await host.call("create_from_template", args);
  assert.equal(created.structuredContent.path, args.path);
  assert.equal((await host.call("create_from_template", args)).isError, true);
  const source = await readFile(join(cwd, args.path), "utf8");
  assert.equal(source, (await host.call("read_template", { name: args.name })).structuredContent.source);
  const result = await host.call("open_deck", { path: args.path });
  assert.ok(result.structuredContent.slides.length > 1);
});

test("initialize a template with managed project instructions and a local skill in one command", async (t) => {
  const { cli, cwd } = await project(t);
  const result = cli("init", "brief", "--template", "venture", "--agents", "--skill");
  assert.equal(result.setup.files.length, 3);
  for (const file of ["deck.tsx", "AGENTS.md", "CLAUDE.md", ".agents/skills/pptx-ui/SKILL.md"]) {
    assert.ok((await readFile(join(cwd, "brief", file), "utf8")).includes("pptx-ui"));
  }
});
