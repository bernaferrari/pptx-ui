import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";
import { McpToolHost } from "@pptx-ui/mcp";
import { DeckSourceLoader } from "@pptx-ui/cli";
import { normalizeDeck } from "@pptx-ui/core";
import { Chart, Deck, Slide, Text } from "@pptx-ui/core/jsx";

const bin = fileURLToPath(new URL("../packages/cli/dist/bin.js", import.meta.url));
const cli = (...args) => execFileSync(process.execPath, [bin, ...args], { encoding: "utf8" });

test("authoring mistakes identify the unsupported prop or role before rendering", () => {
  const deck = (child, theme) => Deck({ theme, children: Slide({ children: child }) });
  const data = { id: "trend", categories: ["June"], series: [{ name: "Visits", values: [192] }] };
  assert.throws(() => normalizeDeck(deck(Chart({ ...data, type: "line" }))), /trend.*kind prop|kind prop.*trend/u);
  assert.throws(() => normalizeDeck(deck(Chart({ ...data, kind: "column" }))), /Unknown Chart kind "column"/u);
  const caption = Text({ id: "threshold", style: { margin: { left: 60 } }, children: "25 seconds" });
  assert.throws(() => normalizeDeck(deck(caption)), /threshold.*style.margin|style.margin.*threshold/u);
  assert.throws(
    () => normalizeDeck(Deck({ children: Slide({ id: "intro", style: { padding: [10, 20, 30] } }) })),
    /style.padding/u,
  );
  const eyebrow = Text({ id: "section", role: "eyebrow", children: "Results" });
  assert.throws(() => normalizeDeck(deck(eyebrow)), /Unknown Text role "eyebrow".*label/u);
  assert.doesNotThrow(() =>
    normalizeDeck(
      deck(eyebrow, {
        typography: {
          eyebrow: { fontFamily: "Arial", fontSize: 14, fontWeight: 600, lineHeight: 1.1 },
        },
      }),
    ),
  );
});

test("the installed guides take an author from TSX to a scoped edit, a source save, export and undo", async () => {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-agent-guide-"));
  const previous = process.cwd();
  try {
    const index = cli("guide");
    for (const topic of ["authoring", "editing"]) assert.ok(index.includes(`./${topic}.md`));
    const blocks = [...cli("guide", "authoring").matchAll(/```tsx\n([\s\S]+?)\n```/gu)].map((match) => match[1]);
    // Pick the minimal deck and the chart example by content, so new sections can sit anywhere.
    const source = blocks.find((block) => block.includes("<Deck") && block.includes("MetricGridSlide"));
    const chart = blocks.find((block) => block.includes("<Chart") && !block.includes("<Deck"));
    const example = JSON.parse(cli("guide", "editing").match(/```json\n([\s\S]+?)\n```/u)?.[1] ?? "null");
    assert.ok(source && chart && example);
    const entry = join(directory, "deck.tsx");
    await writeFile(
      entry,
      source
        .replace("Deck, MetricGridSlide", "Deck, MetricGridSlide, Chart, Slide, Text")
        .replace("</Deck>", `${chart}\n</Deck>`),
    );
    process.chdir(directory);
    const loader = new DeckSourceLoader();
    const host = new McpToolHost({ root: directory, loadSource: (path, onSource) => loader.load(path, onSource) });
    const call = async (name, args) => {
      const result = await host.call(name, args);
      assert.ok(!result.isError, `${name}: ${JSON.stringify(result.structuredContent)}`);
      return result.structuredContent;
    };

    const opened = await call("open_deck", { path: "deck.tsx" });
    assert.deepEqual(
      opened.slides.map((slide) => slide.id),
      ["results", "requests"],
    );
    const { nodes, revision } = await call("inspect_deck", { deck: "deck.tsx", slideId: "results" });
    const target = example.operations[0].targetId;
    assert.equal(nodes.find((node) => node.id === target)?.text, "82%");
    assert.equal(nodes[0].id, "results");
    assert.ok(!nodes.some((node) => node.id === "requests-chart"));
    assert.equal((await host.call("inspect_deck", { deck: "deck.tsx", slideId: target })).isError, true);

    const edited = await call("edit_deck", { ...example, baseRevision: revision });
    assert.deepEqual(edited.affectedSlides, ["results"]);
    assert.equal(
      (await host.call("edit_deck", { ...example, baseRevision: revision })).isError,
      true,
      "a stale revision must be refused",
    );
    const png = await host.call("render_slide", { deck: "deck.tsx", slideId: "results" });
    assert.equal(png.content[0].type, "image");

    const saved = await call("save_deck", { deck: "deck.tsx" });
    assert.equal(saved.saved, true, JSON.stringify(saved));
    assert.equal(JSON.parse(cli("source", entry)).data[target], "85%");

    const exported = await call("export_deck", { deck: "deck.tsx", outputPath: "edited.pptx" });
    assert.deepEqual(
      exported.diagnostics.filter((d) => d.severity !== "info"),
      [],
    );
    assert.equal((await readFile(join(directory, "edited.pptx"))).subarray(0, 2).toString(), "PK");

    const undone = await call("undo_edit", { deck: "deck.tsx" });
    assert.equal(undone.revision, revision);

    // The CLI applies the same operations to an exported DeckSpec file.
    const output = join(directory, "spec", "deck.json");
    cli("source", entry, "--out", output);
    const spec = JSON.parse(await readFile(output, "utf8"));
    const patchFile = join(directory, "patch.json");
    await writeFile(
      patchFile,
      JSON.stringify({
        schemaVersion: 1,
        id: "revert",
        baseRevision: spec.provenance.revision,
        operations: [{ type: "set-text", targetId: target, text: "82%" }],
      }),
    );
    const local = JSON.parse(cli("patch", output, patchFile));
    assert.equal(local.document.provenance.revision, revision);
    await writeFile(output, JSON.stringify(local.document));
    assert.throws(() => cli("patch", output, patchFile), /revision conflict/u);
  } finally {
    process.chdir(previous);
    await rm(directory, { recursive: true, force: true });
  }
});

test("the worked briefing from the CLI builds as a three-slide editable deck", async () => {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-briefing-"));
  try {
    assert.match(cli("guide"), /pptx-ui guide example/u);
    const entry = join(directory, "deck.tsx");
    await writeFile(entry, cli("guide", "example"));
    cli("build", entry, "--out", directory);
    const diagnostics = JSON.parse(await readFile(join(directory, "deck.diagnostics.json"), "utf8"));
    assert.equal(diagnostics.stats.slideCount, 3);
    assert.equal(diagnostics.stats.overflowCount, 0);
    assert.deepEqual(diagnostics.diagnostics, []);
    const spec = JSON.parse(cli("source", entry));
    assert.equal(spec.data["handoff-count"], "12 trays");
    assert.equal(spec.structure.nodes["counts-table"].type, "table");
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test("CLI, library and MCP share the same drawable illustration example", async () => {
  const { SHAPE_KINDS } = await import("pptx-ui");
  const { readGuide } = await import("pptx-ui/node");
  const source = cli("guide", "illustration");
  const catalog = JSON.parse(cli("guide", "capabilities"));
  const mcp = new McpToolHost();
  assert.deepEqual((await mcp.call("read_guide", { topic: "capabilities" })).structuredContent.catalog, catalog);
  assert.deepEqual(catalog.variantGroups.find((variant) => variant.property === "shape.kind").values, [...SHAPE_KINDS]);
  assert.equal(source, await readGuide("illustration"));
  assert.equal(source, (await mcp.call("read_guide", { topic: "illustration" })).structuredContent.text);
  for (const kind of SHAPE_KINDS) assert.ok((await readGuide("authoring")).includes(`\`${kind}\``));
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-illustration-"));
  try {
    const entry = join(directory, "deck.tsx");
    await writeFile(entry, source);
    cli("build", entry, "--out", directory);
    const diagnostics = JSON.parse(await readFile(join(directory, "deck.diagnostics.json"), "utf8"));
    assert.deepEqual(diagnostics.diagnostics, []);
    const spec = JSON.parse(cli("source", entry));
    assert.equal(spec.structure.nodes["beat-1-circle"].props.kind, "ellipse");
    assert.equal(spec.data["beat-2-action"], "Rest");
    const snapshot = JSON.parse(await readFile(join(directory, "deck.layout.json"), "utf8"));
    const activity = snapshot.slides[0].nodes.find((node) => node.id === "activity");
    const counts = activity.children.find((node) => node.id === "counts");
    for (const beat of counts.children) {
      const caption = beat.children.find((node) => node.id === `${beat.id}-action`);
      assert.equal(caption.frame.width, beat.frame.width, "viewer-rendered captions need the full column width");
    }
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test("the installed typography example exports its named roles as editable type", async (t) => {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-type-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const guide = cli("guide", "typography");
  const source = guide.match(/```tsx\n([\s\S]+?)\n```/u)?.[1];
  assert.ok(source);
  const entry = join(directory, "proof.tsx");
  await writeFile(entry, source);
  cli("build", entry, "--out", directory, "--name", "proof");
  const xml = execFileSync("unzip", ["-p", join(directory, "proof.pptx"), "ppt/slides/slide1.xml"], {
    encoding: "utf8",
  });
  const shapes = xml.match(/<p:sp>[\s\S]*?<\/p:sp>/gu);
  const snapshot = JSON.parse(await readFile(join(directory, "proof.layout.json"), "utf8"));
  function exportedText(phrase) {
    const node = snapshot.slides[0].nodes.find((node) => node.text?.lines.join(" ").includes(phrase));
    assert.ok(node?.id, phrase);
    const shape = shapes.find((shape) => shape.includes(`name="${node.id}"`));
    assert.ok(shape, node.id);
    return { shape, lines: node.text.lines };
  }
  const { shape: quote } = exportedText("space between the words");
  assert.match(quote, /typeface="Georgia"/u);
  assert.match(quote, /sz="3200"/u);
  assert.match(quote, /i="1"/u);
  assert.match(quote, /space between the words/u);
  assert.ok(exportedText("LETTERPRESS WORKSHOP").shape.includes("LETTERPRESS WORKSHOP"));
  const html = await readFile(join(directory, "proof.html"), "utf8");
  assert.match(html, /font-style:italic/u);
  const { shape: instruction, lines } = exportedText("Pull one sheet");
  assert.equal(lines.length, 2);
  assert.ok(lines[1].split(" ").length > 1, "the last line should carry more than a stranded word");
  assert.deepEqual(
    Array.from(instruction.matchAll(/<a:t>([^<]*)<\/a:t>/gu), (match) => match[1]),
    lines,
  );
  assert.ok(html.includes(lines.join("\n")));
});

test("discover components and export the same complete example from CLI and MCP", async () => {
  const { readGuide } = await import("pptx-ui/guide");
  const catalog = cli("guide", "components");
  assert.equal(catalog, await readGuide("components"));
  for (const name of ["Split", "Kpi", "Gantt", "OrgChart"]) assert.ok(catalog.includes(name + "  "));
  const example = cli("guide", "components", "kpi");
  assert.match(example, /export default \(/u);
  assert.match(example, /<Kpi/u);
  const host = new McpToolHost();
  const result = await host.call("read_guide", { topic: "components", component: "Kpi" });
  assert.equal(result.structuredContent.text, example);
  await assert.rejects(readGuide("components", "constructor"), /Unknown component/u);
  await assert.rejects(readGuide("example", "Kpi"), /components topic/u);
  assert.match(cli("add", "--list"), /swiss-template/u);
});
