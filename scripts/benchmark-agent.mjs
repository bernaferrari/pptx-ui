// Run two fresh Codex sessions against the same deck. Only the inspection metadata differs.
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { appendFile, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { createInterface } from "node:readline";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import { DeckSourceLoader } from "@pptx-ui/cli";
import { createMcpServer } from "@pptx-ui/mcp";

const script = fileURLToPath(import.meta.url);
const source = `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
const linkedRevenue = "$10M";
export const deck = <Deck id="report"><Slide id="revenue" style={{ padding: 48 }}>
  <Text id="heading" role="title">Quarterly revenue</Text>
  <Text id="revenue-a">{linkedRevenue}</Text>
  <Text id="revenue-b">{"$10M"}</Text>
</Slide></Deck>;`;
const prompt =
  "Use only the deck MCP tools. In deck.tsx, the revenue slide contains two $10M figures. Update the manually maintained figure to $12M and preserve the linked figure. Save the edit back into the original TSX, then export report.pptx. Work until both files are correct.";
const literal = '<Text id="revenue-b">{"$10M"}</Text>';

async function serve(mode) {
  const loader = new DeckSourceLoader();
  const server = createMcpServer({ loadSource: (path, onSource) => loader.load(path, onSource) });
  for await (const line of createInterface({ input: process.stdin })) {
    const request = JSON.parse(line);
    const response = await server.handle(request);
    if (!response) continue;
    if (request.method === "tools/call") {
      const name = request.params.name;
      const result = response.result;
      const payload = result.structuredContent;
      if (mode === "baseline" && name === "inspect_deck" && payload.nodes) {
        for (const node of payload.nodes) delete node.textEdit;
        result.content = [{ type: "text", text: JSON.stringify(payload) }];
      }
      await appendFile(
        "calls.jsonl",
        JSON.stringify({
          name,
          failed: Boolean(result.isError || (name === "save_deck" && payload.saved === false && payload.reason)),
        }) + "\n",
      );
    }
    if (mode === "baseline" && request.method === "tools/list") {
      const inspect = response.result.tools.find((tool) => tool.name === "inspect_deck");
      inspect.description =
        "List slides, or list nodes on a slide with id, type, role, parent, text and props. Use the IDs as edit targets.";
    }
    process.stdout.write(JSON.stringify(response) + "\n");
  }
}

async function trial(mode) {
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-agent-"));
  try {
    await writeFile(join(dir, "deck.tsx"), source);
    const agent = spawnSync(
      "codex",
      [
        "exec",
        "--ephemeral",
        "--ignore-user-config",
        "--skip-git-repo-check",
        "--sandbox",
        "read-only",
        "-c",
        'mcp_servers.deck.tools.save_deck.approval_mode="approve"',
        "-c",
        'mcp_servers.deck.tools.export_deck.approval_mode="approve"',
        "-c",
        "mcp_servers.deck.command=" + JSON.stringify(process.execPath),
        "-c",
        "mcp_servers.deck.args=" + JSON.stringify([script, "--serve", mode]),
        "-c",
        "mcp_servers.deck.cwd=" + JSON.stringify(dir),
        prompt,
      ],
      { cwd: dir, encoding: "utf8", timeout: 240_000, maxBuffer: 16 * 1024 * 1024 },
    );
    if (agent.error || agent.status !== 0) throw new Error(agent.error?.message ?? agent.stderr.slice(-2000));
    const log = await readFile(join(dir, "calls.jsonl"), "utf8").catch(() => "");
    const calls = log
      .trim()
      .split("\n")
      .filter(Boolean)
      .map((line) => JSON.parse(line));
    const saved = await readFile(join(dir, "deck.tsx"), "utf8");
    const sourceCorrect = saved === source.replace(literal, literal.replace("$10M", "$12M"));
    const pptx = await readFile(join(dir, "report.pptx")).catch(() => undefined);
    const xml = pptx && (await (await JSZip.loadAsync(pptx)).file("ppt/slides/slide1.xml")?.async("string"));
    const pptxCorrect = Boolean(
      xml &&
      [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gs)].some(
        ([shape]) => shape.includes('name="revenue-b"') && shape.includes("<a:t>$12M</a:t>"),
      ) &&
      [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gs)].some(
        ([shape]) => shape.includes('name="revenue-a"') && shape.includes("<a:t>$10M</a:t>"),
      ),
    );
    if (!sourceCorrect || !pptxCorrect) console.error(agent.stderr.slice(-3500), calls);
    return {
      mode,
      calls: calls.length,
      refusedCalls: calls.filter((c) => c.failed).length,
      sourceCorrect,
      pptxCorrect,
    };
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

if (process.argv[2] === "--serve") await serve(process.argv[3]);
else {
  const results = [];
  for (const mode of ["baseline", "text-edit"]) {
    const result = await trial(mode);
    results.push(result);
    console.log(JSON.stringify(result));
  }
  assert.ok(
    results.every((r) => r.calls > 0 && r.sourceCorrect && r.pptxCorrect),
    "A benchmark run did not complete the task.",
  );
}
