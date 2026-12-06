import test from "node:test";
import assert from "node:assert/strict";
import { mkdir, mkdtemp, rename, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import { request } from "node:http";
import { startDevServer } from "@pptx-ui/cli";

const twoSlideDeck = `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";

export const deck = (
  <Deck id="workbench" title="Workbench" layout="wide">
    <Slide id="first-slide">
      <Text id="headline" role="title">First slide</Text>
    </Slide>
    <Slide id="second-slide">
      <Text id="detail" role="title">Second slide</Text>
    </Slide>
  </Deck>
);
`;

/** Collects the next SSE event of the given name from a live /events stream. */
async function nextSseEvent(handle, eventName) {
  return new Promise((resolveEvent, rejectEvent) => {
    const request_ = request(`${handle.url}/events`, (response) => {
      let buffer = "";
      response.setEncoding("utf8");
      response.on("data", (chunk) => {
        buffer += chunk;
        const marker = `event: ${eventName}\ndata: `;
        const start = buffer.indexOf(marker);
        if (start < 0) return;
        const end = buffer.indexOf("\n\n", start);
        if (end < 0) return;
        resolveEvent(JSON.parse(buffer.slice(start + marker.length, end)));
      });
      response.on("error", rejectEvent);
    });
    request_.on("error", rejectEvent);
    request_.end();
  });
}

test("preview workbench renders one section per slide plus pager markup", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-"));
  const deckPath = resolve(directory, "deck.tsx");
  await writeFile(deckPath, twoSlideDeck, "utf8");
  const handle = await startDevServer({
    modulePath: deckPath,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const html = await (await fetch(`${handle.url}/`)).text();
    const slideSections = html.match(/<section class="slide-card/gu) ?? [];
    assert.equal(slideSections.length, 2);
    assert.match(html, /id="pptx-ui-pager"/u);
    assert.match(html, /data-slides="2"/u);
    assert.match(html, /id="pptx-ui-prev"/u);
    assert.match(html, /id="pptx-ui-next"/u);
    assert.match(html, /id="pptx-ui-count"/u);
    assert.match(html, /ArrowLeft/u);
    assert.match(html, /ArrowRight/u);
    // Stage chrome ships in the page: centering/scale rules plus the fit script.
    assert.match(html, /\.pptx-ui-stage\{[^}]*place-items:center/u);
    assert.match(html, /\.pptx-ui-stage>\.slide-card\{[^}]*transform:scale\(var\(--pptx-ui-scale/u);
    assert.match(html, /body\.classList\.add\("pptx-ui-ready"\)/u);
    assert.match(html, /aria-label="Go to slide 2"/u);
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

test("preview workbench stage shows deck title in bar and hides dots for large decks", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-stage-"));
  const slideLines = Array.from(
    { length: 13 },
    (_, index) => `    <Slide id={"slide-${index}"}><Text id={"t-${index}"} role="title">Slide ${index}</Text></Slide>`,
  ).join("\n");
  const manySlides = `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";

export const deck = (
  <Deck id="big" title="Big deck" layout="wide">
${slideLines}
  </Deck>
);
`;
  await writeFile(resolve(directory, "deck.tsx"), manySlides, "utf8");
  const handle = await startDevServer({
    modulePath: resolve(directory, "deck.tsx"),
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const html = await pageHtml(handle);
    // Deck title extracted from <title> into the bar, badge kept.
    assert.match(html, /<span class="pptx-ui-badge">PPTX UI<\/span>/u);
    assert.match(html, /<strong>[^<]*Big deck[^<]*<\/strong>/u);
    // 13 slides: dot indicators suppressed beyond twelve slides.
    assert.doesNotMatch(html, /<button type="button" class="pptx-ui-dot"/u);
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

test("preview workbench artifact bar links every route and carries the diagnostics pill", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-bar-"));
  const deckPath = resolve(directory, "deck.tsx");
  await writeFile(deckPath, twoSlideDeck, "utf8");
  const handle = await startDevServer({
    modulePath: deckPath,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const html = await (await fetch(`${handle.url}/`)).text();
    assert.match(html, /href="\/deck\.pptx" download/u);
    assert.match(html, /href="\/manifest\.json"/u);
    assert.match(html, /href="\/diagnostics\.json"/u);
    assert.match(html, /href="\/layout\.json"/u);
    const pill = html.match(/<a id="pptx-ui-pill" class="(ok|bad)"[^>]*>([^<]+)<\/a>/u);
    assert.ok(pill, "diagnostics pill present");
    assert.equal(pill[1], "ok");
    assert.equal(pill[2], "0 issues");
    assert.match(html, /HTML preview shares compiled geometry with PPTX; PowerPoint rendering may differ\./u);
    // All four artifact routes actually serve bytes.
    for (const route of ["/deck.pptx", "/manifest.json", "/diagnostics.json", "/layout.json"]) {
      const response = await fetch(`${handle.url}${route}`);
      assert.equal(response.status, 200, route);
    }
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

test("SSE built event carries rebuild latency in milliseconds", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-ms-"));
  const deckPath = resolve(directory, "deck.tsx");
  await writeFile(deckPath, twoSlideDeck, "utf8");
  const handle = await startDevServer({
    modulePath: deckPath,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const builtPromise = nextSseEvent(handle, "built");
    // Give the HTTP request a moment to attach before forcing the rebuild.
    await new Promise((resolveWait) => setTimeout(resolveWait, 50));
    await handle.rebuild();
    const payload = await Promise.race([
      builtPromise,
      new Promise((_, rejectTimeout) => setTimeout(() => rejectTimeout(new Error("no built event within 5s")), 5000)),
    ]);
    assert.ok(payload.ms >= 0);
    const html = await pageHtml(handle);
    assert.match(html, /id="pptx-ui-latency"/u);
    assert.match(html, /showLatency/u);
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

async function waitForHealth(handle, status, minGeneration = 0) {
  const deadline = Date.now() + 10_000;
  let health;
  do {
    health = await (await fetch(`${handle.url}/health`)).json();
    if (health.status === status && health.generation >= minGeneration) return;
    await new Promise((done) => setTimeout(done, 40));
  } while (Date.now() < deadline);
  assert.fail(`preview did not automatically reach ${status}: ${JSON.stringify(health)}`);
}

async function pageHtml(handle) {
  return (await fetch(`${handle.url}/`)).text();
}

test("build-error event carries structured diagnostics with file and line", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-err-"));
  const deckPath = resolve(directory, "deck.tsx");
  await writeFile(deckPath, twoSlideDeck, "utf8");
  const handle = await startDevServer({
    modulePath: deckPath,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const errorPromise = nextSseEvent(handle, "build-error");
    await new Promise((resolveWait) => setTimeout(resolveWait, 50));
    // Force a rebuild that fails at transpile time.
    const broken = twoSlideDeck.replace(
      "export const deck =",
      "export const deckBroken =\nconst x: : 1;\nexport const deck =",
    );
    await writeFile(deckPath, broken, "utf8");
    await handle.rebuild();
    const payload = await Promise.race([
      errorPromise,
      new Promise((_, rejectTimeout) =>
        setTimeout(() => rejectTimeout(new Error("no build-error event within 5s")), 5000),
      ),
    ]);
    assert.equal(typeof payload.message, "string");
    assert.ok(Array.isArray(payload.diagnostics));
    assert.ok(payload.diagnostics.length > 0);
    const entry = payload.diagnostics[0];
    assert.equal(typeof entry.message, "string");
    assert.match(entry.file, /deck\.tsx$/u);
    assert.equal(typeof entry.line, "number");
    assert.ok(entry.line >= 1);
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

test("assets watcher survives rebuilds: image edits keep triggering rebuilds", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-assets-"));
  const assetsDir = resolve(directory, "assets");
  await mkdir(assetsDir, { recursive: true });
  const svg = (fill) =>
    `<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64"><rect width="64" height="64" fill="${fill}"/></svg>`;
  await writeFile(resolve(assetsDir, "mark.svg"), svg("#176B68"), "utf8");
  const deckPath = resolve(directory, "deck.tsx");
  await writeFile(
    deckPath,
    `/** @jsxImportSource @pptx-ui/core */
import { Deck, Image, Slide } from "@pptx-ui/core/jsx";

export const deck = (
  <Deck id="asset-deck" title="Assets" layout="wide">
    <Slide id="image-slide">
      <Image id="mark" src="assets/mark.svg" alt="Mark" fit="contain" style={{ width: 120, height: 120 }} />
    </Slide>
  </Deck>
);
`,
    "utf8",
  );
  const handle = await startDevServer({
    modulePath: deckPath,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    assert.equal((await (await fetch(`${handle.url}/health`)).json()).status, "ok");
    // One forced rebuild tears down and re-arms the graph watchers; the
    // assets watcher must survive it so a later asset write still rebuilds.
    await handle.rebuild();
    const builtPromise = nextSseEvent(handle, "built");
    await writeFile(resolve(assetsDir, "mark.svg"), svg("#0F4C48"), "utf8");
    const payload = await Promise.race([
      builtPromise,
      new Promise((_, rejectTimeout) =>
        setTimeout(() => rejectTimeout(new Error("no built event within 5s after asset change")), 5000),
      ),
    ]);
    assert.ok(payload.generation >= 2);
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

test("first-run compile failure serves a structured error page instead of crashing", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-first-"));
  const deckPath = resolve(directory, "deck.tsx");
  const broken = twoSlideDeck.replace(
    "export const deck =",
    "export const deckBroken =\nconst x: : 1;\nexport const deck =",
  );
  await writeFile(deckPath, broken, "utf8");
  // Before the fix this rejected: the server never opened on first-run errors.
  const handle = await startDevServer({
    modulePath: deckPath,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const html = await pageHtml(handle);
    assert.match(html, /pptx-ui-build-error/u);
    assert.match(html, /deck\.tsx:\d+/u);
    assert.doesNotMatch(html, /at /u);
    const health = await (await fetch(`${handle.url}/health`)).json();
    assert.equal(health.status, "degraded");
    assert.match(html, /new EventSource\("\/events"\)/u);
    assert.match(html, /events.addEventListener\("built", reload\)/u);
    // Simulate an editor's atomic save. Recovery must happen with no manual rebuild.
    await writeFile(resolve(directory, "corrected.tsx"), twoSlideDeck, "utf8");
    await rename(resolve(directory, "corrected.tsx"), deckPath);
    await waitForHealth(handle, "ok", 1);
    const recovered = await pageHtml(handle);
    assert.match(recovered, /<section class="slide-card/gu);
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

test("new preview clients receive the latest initial build failure over SSE", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-replay-"));
  const deckPath = resolve(directory, "deck.tsx");
  const broken = twoSlideDeck.replace(
    "export const deck =",
    "export const deckBroken =\nconst x: : 1;\nexport const deck =",
  );
  await writeFile(deckPath, broken, "utf8");
  const handle = await startDevServer({
    modulePath: deckPath,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const payload = await Promise.race([
      nextSseEvent(handle, "build-error"),
      new Promise((_, reject) => setTimeout(() => reject(new Error("latest build-error was not replayed")), 3000)),
    ]);
    assert.ok(Array.isArray(payload.diagnostics));
    assert.ok(payload.diagnostics.length > 0);
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

test("SSE endpoint rejects clients beyond the concurrency cap with 429", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-sse-"));
  const deckPath = resolve(directory, "deck.tsx");
  await writeFile(deckPath, twoSlideDeck, "utf8");
  const handle = await startDevServer({
    modulePath: deckPath,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const sockets = [];
    for (let index = 0; index < 34; index += 1) {
      sockets.push(
        await new Promise((resolveSocket, rejectSocket) => {
          const request_ = request(`${handle.url}/events`, (response) => {
            const status = response.statusCode;
            if (status === 429) {
              response.resume();
              resolveSocket({ req: request_, status });
              return;
            }
            // A 200 stream never ends on its own; the ready event confirms it.
            let body = "";
            response.setEncoding("utf8");
            response.on("data", (chunk) => {
              body += chunk;
              if (body.includes("event: ready")) {
                resolveSocket({ req: request_, status });
              }
            });
            response.on("error", rejectSocket);
          });
          request_.on("error", rejectSocket);
          request_.end();
        }),
      );
    }
    const statuses = sockets.map((socket) => socket.status);
    assert.equal(statuses.filter((status) => status === 200).length, 32);
    assert.equal(statuses.filter((status) => status === 429).length, 2);
    for (const socket of sockets) socket.req.destroy();
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

test("fallback error page escapes HTML and health reports message-only errors", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-workbench-esc-"));
  const deckPath = resolve(directory, "deck.tsx");
  // Hostile markup plus a fake stack frame in the thrown message.
  await writeFile(
    deckPath,
    twoSlideDeck.replace(
      "export const deck =",
      'throw new Error("<script>alert(1)</script>\\nat sneaky (evil.js:1:1)");\nexport const deck =',
    ),
    "utf8",
  );
  const handle = await startDevServer({
    modulePath: deckPath,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  try {
    const fallback = await pageHtml(handle);
    assert.match(fallback, /&lt;script&gt;/u);
    assert.doesNotMatch(fallback, /<script>alert/u);
    const health = await (await fetch(`${handle.url}/health`)).json();
    assert.equal(health.status, "degraded");
    const stackLines = String(health.error)
      .split("\n")
      .filter((line) => line.trimStart().startsWith("at "));
    assert.equal(stackLines.length, 0);
    assert.ok(String(health.error).length <= 200);
  } finally {
    await handle.close();
    await rm(directory, { recursive: true, force: true });
  }
});

test("preview watches a new dependency through a syntax error and an atomic save", async (t) => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-preview-recovery-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const entry = resolve(directory, "deck.tsx");
  await writeFile(entry, twoSlideDeck);
  const handle = await startDevServer({
    modulePath: entry,
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
  });
  t.after(() => handle.close());
  const dependency = resolve(directory, "labels.ts");
  await writeFile(dependency, "export const title: : 1;");
  await writeFile(
    entry,
    twoSlideDeck
      .replace("export const deck", 'import { title } from "./labels.ts";\nexport const deck')
      .replace("First slide", "{title}"),
  );
  await waitForHealth(handle, "degraded", 1);
  const replacement = resolve(directory, "replacement.ts");
  await writeFile(replacement, 'export const title = "Recovered dependency";');
  await rename(replacement, dependency);
  await waitForHealth(handle, "ok", 2);
  assert.match(await pageHtml(handle), /Recovered dependency/u);
});
