import test from "node:test";
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdir, mkdtemp, readFile, realpath, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { DeckSourceLoader } from "@pptx-ui/cli";
import { createMcpServer, listMcpTools, McpToolHost, SUPPORTED_PROTOCOL_VERSIONS } from "@pptx-ui/mcp";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));

const tempDirs = [];
test.after(() => Promise.all(tempDirs.map((directory) => rm(directory, { recursive: true, force: true }))));

async function workspace() {
  const dir = await realpath(await mkdtemp(join(tmpdir(), "pptx-ui-mcp-")));
  tempDirs.push(dir);
  return dir;
}

const tree = {
  type: "deck",
  props: { id: "workshop", layout: { width: 480, height: 270 } },
  children: [
    {
      type: "slide",
      props: { id: "welcome", style: { padding: 24, gap: 12 } },
      children: [
        { type: "text", props: { id: "headline", role: "title" }, children: ["Welcome to the workshop."] },
        { type: "text", props: { id: "detail", role: "body" }, children: ["Bring a laptop."] },
      ],
    },
  ],
};

function data(result) {
  assert.ok(!result.isError, JSON.stringify(result.structuredContent));
  return result.structuredContent;
}

function error(result) {
  assert.equal(result.isError, true, JSON.stringify(result.structuredContent));
  return result.structuredContent.error;
}

test("tools advertise titles, safety annotations and typed patch operations", () => {
  const tools = listMcpTools();
  assert.deepEqual(
    tools.map((tool) => tool.name),
    [
      "read_guide",
      "open_deck",
      "inspect_deck",
      "check_deck",
      "edit_deck",
      "undo_edit",
      "render_slide",
      "save_deck",
      "export_deck",
      "search_library",
      "plan_deck",
      "component_reference",
      "read_template",
      "create_from_template",
      "doctor",
      "review_deck",
      "contact_sheet",
    ],
  );
  for (const tool of tools) {
    assert.ok(tool.title && tool.annotations.title, `${tool.name} needs a title`);
    assert.equal(tool.annotations.openWorldHint, false);
    assert.equal(tool.inputSchema.additionalProperties, false, `${tool.name} must reject unknown arguments`);
  }
  const byName = Object.fromEntries(tools.map((tool) => [tool.name, tool]));
  assert.equal(byName.export_deck.annotations.destructiveHint, true);
  assert.equal(byName.save_deck.annotations.destructiveHint, true);
  assert.equal(byName.render_slide.annotations.readOnlyHint, true);
  const operations = byName.edit_deck.inputSchema.$defs.operation.oneOf;
  const setText = operations.find((operation) => operation.title === "set-text");
  assert.deepEqual(setText.required, ["type", "targetId", "text"]);
  assert.deepEqual(setText.properties.type, { const: "set-text" });
  assert.deepEqual(
    operations.map((operation) => operation.title),
    ["set-text", "set-props", "replace-node", "remove-node", "insert-child"],
  );
});

test("open_deck requires explicit unique IDs on every tree node", async () => {
  const host = new McpToolHost({ root: await workspace() });
  const missing = structuredClone(tree);
  delete missing.props.layout;
  missing.children[0].children.push({ type: "text", props: { role: "caption" }, children: ["No id"] });
  assert.match(
    error(await host.call("open_deck", { tree: missing })),
    /tree\.children\[0\]\.children\[2\] \(text\) needs props\.id/u,
  );

  const duplicate = structuredClone(tree);
  duplicate.children[0].children[1].props.id = "headline";
  assert.match(error(await host.call("open_deck", { tree: duplicate })), /Duplicate ID "headline"/u);

  assert.match(error(await host.call("open_deck", {})), /exactly one of path, tree or document/u);
  assert.match(error(await host.call("open_deck", { tree, spec: {} })), /Unknown argument: spec/u);
});

test("an agent can open, inspect, edit, see, check, undo and export a deck by handle", async () => {
  const dir = await workspace();
  const host = new McpToolHost({ root: dir });
  const opened = data(await host.call("open_deck", { tree }));
  assert.equal(opened.deck, "deck:workshop");
  assert.equal(opened.slides[0].title, "Welcome to the workshop.");
  assert.equal(opened.source.saveable, false);

  const inspected = data(await host.call("inspect_deck", { deck: "deck:workshop", slideId: "welcome" }));
  assert.deepEqual(
    inspected.nodes.map((node) => node.id),
    ["welcome", "headline", "detail"],
  );
  assert.equal(inspected.nodes[1].text, "Welcome to the workshop.");
  assert.equal(inspected.nodes[1].parentId, "welcome");
  assert.equal(inspected.nodes[0].textEdit, undefined);
  assert.deepEqual(inspected.nodes[1].textEdit, { operation: "set-text", writeback: { kind: "save-as-deckspec" } });

  const stale = await host.call("edit_deck", {
    deck: "deck:workshop",
    baseRevision: "sha256:stale",
    operations: [{ type: "set-text", targetId: "headline", text: "x" }],
  });
  assert.match(error(stale), /baseRevision is stale/u);
  assert.match(
    error(
      await host.call("edit_deck", {
        deck: "deck:workshop",
        baseRevision: opened.revision,
        operations: [{ type: "insert-child", parentId: "welcome", node: { type: "text", props: {}, children: ["x"] } }],
      }),
    ),
    /operations\[0\]\.node \(text\) needs props\.id/u,
  );

  const edited = data(
    await host.call("edit_deck", {
      deck: "deck:workshop",
      baseRevision: opened.revision,
      reason: "Shorter headline",
      operations: [{ type: "set-text", targetId: "headline", text: "Welcome!" }],
    }),
  );
  assert.notEqual(edited.revision, opened.revision);
  assert.deepEqual(edited.affectedSlides, ["welcome"]);
  assert.equal(edited.undoDepth, 1);
  assert.ok(Array.isArray(edited.diagnostics));

  const png = await host.call("render_slide", { deck: "deck:workshop", slideId: "welcome" });
  const image = png.content.find((item) => item.type === "image");
  assert.equal(image.mimeType, "image/png");
  const bytes = Buffer.from(image.data, "base64");
  assert.deepEqual([...bytes.subarray(1, 4)], [0x50, 0x4e, 0x47]);
  assert.equal(data(png).width, 480);

  const layout = data(await host.call("render_slide", { deck: "deck:workshop", slideId: "welcome", format: "layout" }));
  assert.deepEqual(layout.nodes[0].lines, ["Welcome!"]);
  const html = data(await host.call("render_slide", { deck: "deck:workshop", slideId: "welcome", format: "html" }));
  assert.match(html.html, /data-node-id="headline"/u);

  const crowded = data(
    await host.call("edit_deck", {
      deck: "deck:workshop",
      baseRevision: edited.revision,
      operations: [{ type: "set-text", targetId: "detail", text: "Bring a laptop. ".repeat(80) }],
    }),
  );
  assert.ok(
    crowded.diagnostics.some((item) => item.code === "text/overflow" && item.nodeId === "detail"),
    JSON.stringify(crowded.diagnostics),
  );
  const checked = data(await host.call("check_deck", { deck: "deck:workshop" }));
  assert.deepEqual(checked.measurement, { text: "skia", layout: "yoga" });
  assert.ok(checked.errors + checked.warnings > 0);

  const undone = data(await host.call("undo_edit", { deck: "deck:workshop" }));
  assert.equal(undone.revision, edited.revision);
  assert.match(error(await host.call("undo_edit", { deck: "deck:workshop", steps: 5 })), /Only 1 edit can be undone/u);

  const exported = data(await host.call("export_deck", { deck: "deck:workshop", outputPath: "out/workshop.pptx" }));
  assert.equal(exported.outputPath, "out/workshop.pptx");
  assert.deepEqual(exported.files, ["out/workshop.pptx"]);
  const zip = await readFile(join(dir, "out/workshop.pptx"));
  assert.equal(zip.subarray(0, 2).toString("latin1"), "PK");
});

test("export and save are confined to the workspace and never overwrite silently", async () => {
  const dir = await workspace();
  const outside = await workspace();
  await symlink(outside, join(dir, "escape"));
  const host = new McpToolHost({ root: dir });
  data(await host.call("open_deck", { tree }));
  const deck = "deck:workshop";

  assert.match(error(await host.call("export_deck", { deck, outputPath: "../stolen.pptx" })), /inside the workspace/u);
  assert.match(
    error(await host.call("export_deck", { deck, outputPath: join(outside, "abs.pptx") })),
    /inside the workspace/u,
  );
  assert.match(error(await host.call("export_deck", { deck, outputPath: "escape/linked.pptx" })), /symbolic link/u);
  assert.match(error(await host.call("export_deck", { deck, outputPath: "deck.txt" })), /must end with \.pptx/u);

  data(await host.call("export_deck", { deck, outputPath: "deck.pptx" }));
  assert.match(
    error(await host.call("export_deck", { deck, outputPath: "deck.pptx" })),
    /already exists\. Pass overwrite: true/u,
  );
  data(await host.call("export_deck", { deck, outputPath: "deck.pptx", overwrite: true }));
  const withSidecars = data(await host.call("export_deck", { deck, outputPath: "full.pptx", sidecars: true }));
  assert.deepEqual(withSidecars.files.sort(), [
    "full.diagnostics.json",
    "full.html",
    "full.layout.json",
    "full.manifest.json",
    "full.pptx",
  ]);

  assert.match(error(await host.call("save_deck", { deck })), /no source file/u);
  const saved = data(await host.call("save_deck", { deck, path: "decks/workshop.json" }));
  assert.equal(saved.deck, "decks/workshop.json");
  assert.match(error(await host.call("inspect_deck", { deck })), /No open deck "deck:workshop"/u);

  const reopened = data(await host.call("open_deck", { path: "decks/workshop.json" }));
  const inspection = data(await host.call("inspect_deck", { deck: reopened.deck, slideId: "welcome" }));
  assert.deepEqual(inspection.nodes[1].textEdit.writeback, { kind: "deckspec" });
  const edit = data(
    await host.call("edit_deck", {
      deck: "decks/workshop.json",
      baseRevision: reopened.revision,
      operations: [{ type: "set-text", targetId: "detail", text: "Bring water." }],
    }),
  );
  assert.equal(edit.unsavedEdits, 1);
  data(await host.call("save_deck", { deck: "decks/workshop.json" }));
  const onDisk = JSON.parse(await readFile(join(dir, "decks/workshop.json"), "utf8"));
  assert.equal(onDisk.data.detail, "Bring water.");

  await writeFile(join(dir, "decks/workshop.json"), JSON.stringify(onDisk), "utf8");
  data(
    await host.call("edit_deck", {
      deck: "decks/workshop.json",
      baseRevision: edit.revision,
      operations: [{ type: "set-text", targetId: "detail", text: "Changed elsewhere." }],
    }),
  );
  assert.match(error(await host.call("save_deck", { deck: "decks/workshop.json" })), /STALE_SOURCE/u);
});

test("TSX decks round-trip literal edits into the source file and refuse structural ones", async () => {
  const dir = await workspace();
  const previous = process.cwd();
  process.chdir(dir);
  try {
    const source = `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";

import { MetricGridSlide } from "pptx-ui/components";
export const deck = (
  <Deck id="plan" layout="wide">
    <Slide id="intro" style={{ padding: 48, gap: 16 }}>
      <Text id="title" role="title">Plan the spring trial</Text>
      <Text id="note" role="body">Sow on Monday.</Text>
      <Text id="computed" role="body">{["Sow", "on", "Monday."].join(" ")}</Text>
    </Slide>
    <MetricGridSlide id="metrics" eyebrow="BOARD" title="Metrics" metrics={[{ id: "a", value: "1", label: "Alpha" }, { id: "b", value: "2", label: "Beta" }]} />
  </Deck>
);
`;
    await writeFile(join(dir, "deck.tsx"), source, "utf8");
    const loader = new DeckSourceLoader();
    const host = new McpToolHost({ root: dir, loadSource: (path, onSource) => loader.load(path, onSource) });
    const opened = data(await host.call("open_deck", { path: "deck.tsx" }));
    assert.deepEqual(opened.source, { kind: "tsx", path: "deck.tsx", saveable: true });

    const metricSlide = data(await host.call("inspect_deck", { deck: opened.deck, slideId: "metrics" }));
    assert.deepEqual(metricSlide.nodes.find((node) => node.id === "metrics--metric-a--value").textEdit.writeback, {
      kind: "pattern-adapter",
    });
    const inspectText = async () => {
      const snapshot = data(await host.call("inspect_deck", { deck: opened.deck, slideId: "intro" }));
      return Object.fromEntries(snapshot.nodes.map((node) => [node.id, node.textEdit?.writeback]));
    };
    const capabilities = await inspectText();
    assert.deepEqual(capabilities.note, { kind: "literal" });
    assert.equal(capabilities.computed.kind, "unavailable");
    assert.equal(capabilities.computed.reason, "NON_LITERAL");
    const computedEdit = data(
      await host.call("edit_deck", {
        deck: opened.deck,
        baseRevision: opened.revision,
        operations: [{ type: "set-text", targetId: "computed", text: "Different" }],
      }),
    );
    assert.equal(data(await host.call("save_deck", { deck: opened.deck })).reason, capabilities.computed.reason);
    assert.notEqual(computedEdit.revision, opened.revision);
    data(await host.call("undo_edit", { deck: opened.deck }));
    await writeFile(join(dir, "deck.tsx"), source + "\n");
    assert.equal((await inspectText()).note.reason, "STALE_SOURCE");
    await writeFile(join(dir, "deck.tsx"), source);

    const edited = data(
      await host.call("edit_deck", {
        deck: "deck.tsx",
        baseRevision: opened.revision,
        operations: [{ type: "set-text", targetId: "note", text: "Sow on Tuesday." }],
      }),
    );
    const preview = data(await host.call("save_deck", { deck: "deck.tsx", dryRun: true }));
    assert.match(preview.diff, /-\s+<Text id="note" role="body">Sow on Monday\.<\/Text>/u);
    assert.match(preview.diff, /\+.*Sow on Tuesday\./u);
    assert.equal(await readFile(join(dir, "deck.tsx"), "utf8"), source);

    const saved = data(await host.call("save_deck", { deck: "deck.tsx" }));
    assert.equal(saved.saved, true);
    assert.equal(saved.revision, edited.revision);
    assert.match(await readFile(join(dir, "deck.tsx"), "utf8"), /Sow on Tuesday\./u);
    assert.equal(saved.unsavedEdits, 0);

    const structural = data(
      await host.call("edit_deck", {
        deck: "deck.tsx",
        baseRevision: saved.revision,
        operations: [{ type: "remove-node", targetId: "note" }],
      }),
    );
    const refused = data(await host.call("save_deck", { deck: "deck.tsx" }));
    assert.equal(refused.saved, false);
    assert.equal(refused.reason, "UNSUPPORTED_OPERATION");
    assert.equal(structural.unsavedEdits, 1);

    const reverted = data(await host.call("undo_edit", { deck: "deck.tsx" }));
    assert.equal(reverted.revision, saved.revision);
    assert.equal(data(await host.call("save_deck", { deck: "deck.tsx" })).saved, false);

    const outsideHost = new McpToolHost({ root: dir });
    assert.match(error(await outsideHost.call("open_deck", { path: "deck.tsx" })), /pptx-ui mcp/u);
  } finally {
    process.chdir(previous);
  }
});

test("read_guide serves the installed guide and rejects unknown topics", async () => {
  const host = new McpToolHost({ root: await workspace() });
  const index = data(await host.call("read_guide", {}));
  assert.match(index.text, /open_deck/u);
  const catalog = data(await host.call("read_guide", { topic: "capabilities" })).catalog;
  assert.equal(catalog.format, "pptx-ui-renderer-conformance/v1");
  assert.match(error(await host.call("read_guide", { topic: "../secret" })), /topic must be one of/u);
});

test("the guide's MCP example opens as written", async () => {
  const host = new McpToolHost({ root: await workspace() });
  const guide = data(await host.call("read_guide", { topic: "index" })).text;
  const example = JSON.parse(guide.match(/```json\n([\s\S]+?)\n```/u)[1]);
  const opened = data(await host.call("open_deck", example));
  const slide = opened.slides[0].id;
  const png = await host.call("render_slide", { deck: opened.deck, slideId: slide });
  assert.ok(png.content.some((item) => item.type === "image"));
});

test("the JSON-RPC server negotiates versions, serializes pipelined calls and reports protocol errors", async () => {
  const server = createMcpServer({ root: await workspace() });
  const init = await server.handle({
    jsonrpc: "2.0",
    id: 1,
    method: "initialize",
    params: { protocolVersion: "2025-03-26" },
  });
  assert.equal(init.result.protocolVersion, "2025-03-26");
  assert.match(init.result.instructions, /open_deck/u);
  const future = await server.handle({
    jsonrpc: "2.0",
    id: 2,
    method: "initialize",
    params: { protocolVersion: "2099-01-01" },
  });
  assert.equal(future.result.protocolVersion, SUPPORTED_PROTOCOL_VERSIONS[0]);
  assert.equal(await server.handle({ jsonrpc: "2.0", method: "notifications/initialized" }), undefined);
  assert.equal(
    (await server.handle({ jsonrpc: "2.0", id: 3, method: "tools/call", params: { name: "nope" } })).error.code,
    -32602,
  );
  assert.equal((await server.handle({ jsonrpc: "2.0", id: 4, method: "resources/list" })).error.code, -32601);

  const opened = server.handle({
    jsonrpc: "2.0",
    id: 5,
    method: "tools/call",
    params: { name: "open_deck", arguments: { tree } },
  });
  const inspected = server.handle({
    jsonrpc: "2.0",
    id: 6,
    method: "tools/call",
    params: { name: "inspect_deck", arguments: { deck: "deck:workshop" } },
  });
  const [first, second] = await Promise.all([opened, inspected]);
  assert.equal(first.result.isError, undefined);
  assert.equal(second.result.structuredContent.slides[0].id, "welcome", "pipelined calls must run in order");

  const batch = await server.handle([
    { jsonrpc: "2.0", id: 7, method: "ping" },
    { jsonrpc: "2.0", method: "notifications/cancelled" },
  ]);
  assert.deepEqual(batch, [{ jsonrpc: "2.0", id: 7, result: {} }]);
});

test("`pptx-ui mcp` speaks MCP over stdio and opens TSX from its working directory", async () => {
  const dir = await workspace();
  await mkdir(join(dir, "slides"));
  await writeFile(
    join(dir, "slides/deck.tsx"),
    `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
export const deck = <Deck id="stdio"><Slide id="only"><Text id="t" role="title">Over stdio</Text></Slide></Deck>;
`,
    "utf8",
  );
  const child = spawn(process.execPath, [resolve(root, "packages/cli/dist/bin.js"), "mcp"], {
    cwd: dir,
    stdio: ["pipe", "pipe", "pipe"],
  });
  const responses = new Map();
  let buffer = "";
  let stderr = "";
  child.stderr.on("data", (chunk) => {
    stderr += chunk;
  });
  const done = new Promise((resolveDone, reject) => {
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error(`MCP stdio stopped responding after replies [${[...responses.keys()].join(", ")}]\n${stderr}`));
    }, 20_000);
    child.stdout.on("data", (chunk) => {
      buffer += chunk;
      const lines = buffer.split("\n");
      buffer = lines.pop();
      for (const line of lines.filter(Boolean)) {
        const message = JSON.parse(line);
        responses.set(message.id, message);
        timer.refresh();
      }
      if (responses.size >= 4) {
        clearTimeout(timer);
        resolveDone();
      }
    });
  });
  const send = (message) => child.stdin.write(`${JSON.stringify(message)}\n`);
  send({
    jsonrpc: "2.0",
    id: 1,
    method: "initialize",
    params: { protocolVersion: "2025-06-18", capabilities: {}, clientInfo: { name: "test", version: "1" } },
  });
  send({ jsonrpc: "2.0", method: "notifications/initialized" });
  send({ jsonrpc: "2.0", id: 2, method: "tools/list" });
  send({
    jsonrpc: "2.0",
    id: 3,
    method: "tools/call",
    params: { name: "open_deck", arguments: { path: "slides/deck.tsx" } },
  });
  send({
    jsonrpc: "2.0",
    id: 4,
    method: "tools/call",
    params: { name: "render_slide", arguments: { deck: "slides/deck.tsx", slideId: "only" } },
  });
  await done;
  child.stdin.end();
  assert.equal(responses.get(1).result.protocolVersion, "2025-06-18");
  assert.equal(responses.get(2).result.tools.length, listMcpTools().length);
  assert.equal(
    responses.get(3).result.structuredContent.slides[0].title,
    "Over stdio",
    JSON.stringify(responses.get(3)),
  );
  assert.equal(responses.get(4).result.content[0].type, "image");
});
