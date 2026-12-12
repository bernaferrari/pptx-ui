// Opt-in live Codex benchmark. Importing the scorers never starts a session.
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { appendFile, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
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

const tasks = {
  discovery: {
    source,
    tools: ["search_library", "component_reference"],
    prompt:
      'Use only the deck MCP tools. Search the installed library for a scheduling diagram with task bars spanning inclusive months, then look up its component reference. Return only JSON {"component":"...","required":["..."]} with all required top-level prop names. Do not edit files.',
  },
  planning: {
    source,
    tools: ["plan_deck"],
    prompt:
      'Use only the deck MCP tools. Plan a budget proposal with the exact query "executive board budget". Return its recommended template and all slide components in order, as JSON only: {"template":"...","components":["..."]}. Do not edit files.',
  },
  review: {
    source: source.replace('role="title"', 'role="heading"'),
    tools: ["open_deck", "review_deck"],
    prompt:
      'Use only the deck MCP tools. Review deck.tsx for a missing accessibility title. Request a proposed fix without applying it. Return only JSON {"code":"...","targetId":"...","title":"..."} using the diagnostic code, patch target and proposed title. Do not edit or export.',
  },
  editing: { source, prompt, tools: ["edit_deck", "save_deck", "export_deck"] },
};

export function summarizeCalls(calls) {
  const pending = new Set();
  let retries = 0;
  for (const call of calls) {
    if (pending.delete(call.name)) retries++;
    if (call.failed) pending.add(call.name);
  }
  return { calls: calls.length, refusedCalls: calls.filter((call) => call.failed).length, retries };
}

export function sessionEvents(stdout) {
  let answer = "";
  let tokens = null;
  for (const line of stdout.split("\n")) {
    let event;
    try {
      event = JSON.parse(line);
    } catch {
      continue;
    }
    if (event?.type === "item.completed" && event.item?.type === "agent_message") answer = event.item.text;
    const usage = event?.usage;
    if (
      event?.type !== "turn.completed" ||
      !Number.isFinite(usage?.input_tokens) ||
      !Number.isFinite(usage?.output_tokens)
    )
      continue;
    tokens ??= { input: 0, output: 0 };
    tokens.input += usage.input_tokens;
    tokens.output += usage.output_tokens;
  }
  return { answer, tokens };
}

function answerCorrect(task, answer) {
  let value;
  try {
    value = JSON.parse(answer);
  } catch {
    return false;
  }
  if (!value || typeof value !== "object") return false;
  switch (task) {
    case "discovery":
      return (
        value.component === "Gantt" &&
        Array.isArray(value.required) &&
        JSON.stringify(value.required.sort()) === '["id","periods","tasks"]'
      );
    case "planning":
      return (
        value.template === "executive" &&
        JSON.stringify(value.components) ===
          JSON.stringify(["TitleSlide", "MetricGridSlide", "ComparisonSlide", "Table", "BulletsSlide"])
      );
    case "review":
      return (
        value.code === "a11y/missing-slide-title" && value.targetId === "revenue" && value.title === "Quarterly revenue"
      );
    default:
      return false;
  }
}

async function nativeRevenue(pptx) {
  if (!pptx) return false;
  try {
    const zip = await JSZip.loadAsync(pptx);
    const xml = await zip.file("ppt/slides/slide1.xml")?.async("string");
    if (!xml || zip.file(/^ppt\/slides\/slide\d+\.xml$/).length !== 1 || xml.includes("<p:pic>")) return false;
    const shapes = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gs)].map((match) => match[0]);
    return [
      ["heading", "Quarterly revenue"],
      ["revenue-a", "$10M"],
      ["revenue-b", "$12M"],
    ].every(([id, text]) => {
      const matches = shapes.filter((shape) => shape.includes('name="' + id + '"'));
      return matches.length === 1 && [...matches[0].matchAll(/<a:t>(.*?)<\/a:t>/gs)].map((m) => m[1]).join("") === text;
    });
  } catch {
    return false;
  }
}

export async function scoreTask(task, { calls, answer, saved, pptx }) {
  const fixture = tasks[task];
  const toolsCorrect = fixture.tools.every((name) =>
    calls.some((call) => {
      if (call.name !== name || call.failed) return false;
      if (name === "review_deck") return call.mode === "fix";
      if (name === "component_reference") return call.component === "Gantt";
      return true;
    }),
  );
  if (task === "editing") {
    const sourceCorrect = saved === source.replace(literal, literal.replace("$10M", "$12M"));
    const pptxCorrect = await nativeRevenue(pptx);
    return { toolsCorrect, sourceCorrect, pptxCorrect, correct: toolsCorrect && sourceCorrect && pptxCorrect };
  }
  const sourceCorrect =
    saved === fixture.source &&
    pptx === undefined &&
    !calls.some((c) => ["save_deck", "edit_deck", "export_deck", "undo_edit"].includes(c.name));
  const responseCorrect = answerCorrect(task, answer);
  return { toolsCorrect, sourceCorrect, responseCorrect, correct: toolsCorrect && sourceCorrect && responseCorrect };
}

export function taskSource(task) {
  return tasks[task].source;
}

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
      const payload = result?.structuredContent;
      if (mode === "baseline" && name === "inspect_deck" && payload?.nodes) {
        for (const node of payload.nodes) delete node.textEdit;
        result.content = [{ type: "text", text: JSON.stringify(payload) }];
      }
      await appendFile(
        "calls.jsonl",
        JSON.stringify({
          name,
          ...(name === "review_deck" && { mode: payload?.mode }),
          ...(name === "component_reference" && { component: payload?.name }),
          failed: Boolean(
            !result || result.isError || (name === "save_deck" && payload?.saved === false && payload.reason),
          ),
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

async function trial(mode, task) {
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-agent-"));
  try {
    await writeFile(join(dir, "deck.tsx"), tasks[task].source);
    const started = performance.now();
    const agent = spawnSync(
      "codex",
      [
        "exec",
        "--ephemeral",
        "--json",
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
        tasks[task].prompt,
      ],
      { cwd: dir, encoding: "utf8", timeout: 240_000, maxBuffer: 16 * 1024 * 1024 },
    );
    const elapsedMs = Math.round(performance.now() - started);
    const { answer, tokens } = sessionEvents(agent.stdout ?? "");
    const log = await readFile(join(dir, "calls.jsonl"), "utf8").catch(() => "");
    const calls = log
      .trim()
      .split("\n")
      .filter(Boolean)
      .map((line) => JSON.parse(line));
    const saved = await readFile(join(dir, "deck.tsx"), "utf8");
    const pptx = await readFile(join(dir, "report.pptx")).catch(() => undefined);
    const score = await scoreTask(task, { calls, answer, saved, pptx });
    const failure = agent.error?.code ?? (agent.status !== 0 ? (agent.signal ?? "exit-" + agent.status) : undefined);
    return {
      mode,
      task,
      elapsedMs,
      tokens,
      ...summarizeCalls(calls),
      ...score,
      ...(failure && { failure, correct: false }),
    };
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

async function main(args) {
  if (args[0] === "--serve") return serve(args[1]);
  const suite = args.length === 1 && args[0] === "--suite";
  if (args.length && !suite) throw new Error("Usage: node scripts/benchmark-agent.mjs [--suite]");
  const trials = suite
    ? Object.keys(tasks).map((task) => ["suite", task])
    : [
        ["baseline", "editing"],
        ["text-edit", "editing"],
      ];
  const results = [];
  for (const [mode, task] of trials) {
    const result = await trial(mode, task);
    results.push(result);
    console.log(JSON.stringify(result));
    if (result.failure) break;
  }
  assert.ok(
    results.every((r) => r.correct),
    "A benchmark run did not complete the task.",
  );
}

if (process.argv[1] && resolve(process.argv[1]) === script) await main(process.argv.slice(2));
