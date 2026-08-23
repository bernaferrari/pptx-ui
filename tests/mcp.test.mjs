import test from "node:test";
import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { mkdtemp, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { applyDeckPatch, DECK_PATCH_SCHEMA_VERSION, serializeRawElement, toDeckSpec } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/jsx";
import { callMcpTool, listMcpTools } from "@pptx-ui/mcp";
import { createScratchDirectory } from "./helpers/scratch.mjs";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const SCRATCH = await createScratchDirectory("mcp-evidence");

function sampleSpec(title = "Inspect me") {
  return toDeckSpec(Deck({
    id: "mcp-deck",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "mcp-slide",
      style: { padding: 0 },
      children: Text({ id: "mcp-title", children: title }),
    }),
  }));
}

async function rpc(serverPath, messages) {
  const child = spawn(process.execPath, [serverPath], { stdio: ["pipe", "pipe", "pipe"] });
  const expectedIds = new Set(messages.flatMap((message) => message.id === undefined ? [] : [message.id]));
  const lines = [];
  let stdoutBuffer = "";
  let stderr = "";
  child.stdout.setEncoding("utf8");
  child.stderr.setEncoding("utf8");
  child.stderr.on("data", (chunk) => { stderr += chunk; });

  const responses = new Promise((resolveResponses, rejectResponses) => {
    const timer = setTimeout(() => {
      child.kill("SIGTERM");
      rejectResponses(new Error(`Timed out waiting for MCP responses: ${[...expectedIds].join(", ")}\n${stderr}`));
    }, 15_000);
    const finishIfComplete = () => {
      if (expectedIds.size > 0) return;
      clearTimeout(timer);
      resolveResponses();
    };
    child.stdout.on("data", (chunk) => {
      stdoutBuffer += chunk;
      const chunks = stdoutBuffer.split("\n");
      stdoutBuffer = chunks.pop() ?? "";
      for (const raw of chunks) {
        const line = raw.trim();
        if (!line) continue;
        const parsed = JSON.parse(line);
        lines.push(parsed);
        if (parsed.id !== undefined) expectedIds.delete(parsed.id);
      }
      finishIfComplete();
    });
    child.once("error", (error) => {
      clearTimeout(timer);
      rejectResponses(error);
    });
    child.once("close", () => {
      if (expectedIds.size === 0) return;
      clearTimeout(timer);
      rejectResponses(new Error(`MCP server exited before responses: ${[...expectedIds].join(", ")}\n${stderr}`));
    });
  });

  const closed = new Promise((resolveExit) => {
    child.once("close", (code) => resolveExit(code ?? 0));
  });
  for (const message of messages) {
    child.stdin.write(`${JSON.stringify(message)}\n`);
  }
  await responses;
  child.stdin.end();
  const exit = await closed;
  return { lines, stderr, exit };
}

test("MCP tools inspect, compile, lint, patch, render and export a real DeckSpec", async () => {
  const spec = sampleSpec("Original MCP title");
  const tools = listMcpTools().map((tool) => tool.name);
  for (const name of ["inspect_deck", "compile_deck", "lint_deck", "patch_deck", "render_slide", "export_deck"]) {
    assert.ok(tools.includes(name), `missing tool ${name}`);
  }

  const inspected = await callMcpTool("inspect_deck", { spec });
  assert.equal(inspected.structuredContent.revision, spec.provenance.revision);
  assert.ok(inspected.structuredContent.nodeIds.includes("mcp-title"));

  const compiled = await callMcpTool("compile_deck", { spec, layout: "static", text: "heuristic" });
  assert.equal(compiled.structuredContent.slideCount, 1);
  assert.ok(Array.isArray(compiled.structuredContent.diagnostics));

  const linted = await callMcpTool("lint_deck", { spec, layout: "static" });
  assert.ok("diagnostics" in linted.structuredContent);

  const patched = await callMcpTool("patch_deck", {
    spec,
    patch: {
      schemaVersion: DECK_PATCH_SCHEMA_VERSION,
      id: "mcp-set-text",
      baseRevision: spec.provenance.revision,
      operations: [{ type: "set-text", targetId: "mcp-title", text: "Patched MCP title" }],
    },
  });
  assert.equal(patched.structuredContent.document.data["mcp-title"], "Patched MCP title");
  const restored = applyDeckPatch(patched.structuredContent.document, patched.structuredContent.inverse);
  assert.equal(restored.document.data["mcp-title"], "Original MCP title");
  assert.equal(restored.revision, spec.provenance.revision);

  const rendered = await callMcpTool("render_slide", { spec, slideId: "mcp-slide", layout: "static" });
  assert.equal(rendered.structuredContent.slideId, "mcp-slide");
  assert.ok(rendered.structuredContent.nodes.some((node) => node.id === "mcp-title"));

  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-mcp-export-"));
  const exported = await callMcpTool("export_deck", {
    spec,
    outputPath: join(dir, "mcp.pptx"),
    layout: "static",
    text: "heuristic",
  });
  assert.match(String(exported.structuredContent.outputPath), /mcp\.pptx$/u);
});

test("MCP stdio server launches twice and answers tool calls", async () => {
  const spec = sampleSpec("stdio");
  const serverPath = resolve(root, "packages/mcp/dist/stdio.js");
  const messages = [
    { jsonrpc: "2.0", id: 1, method: "initialize", params: { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "test", version: "1" } } },
    { jsonrpc: "2.0", method: "notifications/initialized" },
    { jsonrpc: "2.0", id: 2, method: "tools/list" },
    { jsonrpc: "2.0", id: 3, method: "tools/call", params: { name: "inspect_deck", arguments: { spec } } },
  ];

  const first = await rpc(serverPath, messages);
  const second = await rpc(serverPath, messages);
  await writeFile(`${SCRATCH}/mcp-run-1.log`, `${JSON.stringify(first.lines, null, 2)}\n${first.stderr}`, "utf8");
  await writeFile(`${SCRATCH}/mcp-run-2.log`, `${JSON.stringify(second.lines, null, 2)}\n${second.stderr}`, "utf8");

  for (const run of [first, second]) {
    assert.equal(run.exit, 0, run.stderr);
    const init = run.lines.find((line) => line.id === 1);
    const listed = run.lines.find((line) => line.id === 2);
    const inspected = run.lines.find((line) => line.id === 3);
    assert.equal(init?.result?.serverInfo?.name, "pptx-ui");
    assert.ok(listed?.result?.tools?.some((tool) => tool.name === "compile_deck"));
    assert.equal(inspected?.result?.structuredContent?.revision, spec.provenance.revision);
    assert.ok(inspected?.result?.structuredContent?.nodeIds?.includes("mcp-title"));
  }
});
