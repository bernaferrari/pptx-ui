import test from "node:test";
import assert from "node:assert/strict";
import { EventEmitter, once } from "node:events";
import { readdir, stat } from "node:fs/promises";
import { setTimeout as delay } from "node:timers/promises";
import { createConnection } from "node:net";
import { applyDeckPatch, toDeckSpec } from "@pptx-ui/core";
import { Deck, Image, Slide, Text } from "@pptx-ui/core/jsx";
import { startStudioServer } from "@pptx-ui/cli";
import { startStudioServerForTesting } from "../packages/cli/dist/studio-server.js";

const origin = "http://studio-test.local";

function sourceDocument(options = {}) {
  const children = [
    Text({
      id: "studio-title",
      role: "title",
      style: { width: 400, height: 80 },
      children: options.title ?? "A compiler-backed Studio",
    }),
  ];
  if (options.asset)
    children.push(
      Image({
        id: "studio-asset",
        src: options.asset,
        alt: "Embedded test asset",
        style: { width: 24, height: 24 },
      }),
    );
  return toDeckSpec(
    Deck({
      id: options.deckId ?? "studio-server-deck",
      layout: { width: 960, height: 540 },
      theme: { slide: { padding: 32 } },
      children: Slide({ id: "studio-slide", children }),
    }),
    { source: "studio-server-test" },
  );
}

function compileRequest(target = "wide", options = {}) {
  const document = options.document ?? sourceDocument(options);
  return {
    schemaVersion: 1,
    document,
    target,
    sourceRevision: document.provenance.revision,
    strict: true,
  };
}

function mutableRequest(target = "wide", options = {}) {
  return JSON.parse(JSON.stringify(compileRequest(target, options)));
}

function keyedRequest(documentKey, options = {}) {
  return {
    ...compileRequest("wide", options),
    documentKey,
    ...(options.strict === undefined ? {} : { strict: options.strict }),
  };
}

function headers(handle, extras = {}) {
  return {
    origin,
    authorization: `Bearer ${handle.token}`,
    ...extras,
  };
}

async function createRun(handle, request) {
  return fetch(`${handle.url}/api/studio/runs`, {
    method: "POST",
    headers: { ...headers(handle), "content-type": "application/json" },
    body: JSON.stringify(request),
  });
}

async function within(promise, milliseconds, message) {
  let timeout;
  try {
    return await Promise.race([
      promise,
      new Promise((_, reject) => {
        timeout = setTimeout(() => reject(new Error(message)), milliseconds);
      }),
    ]);
  } finally {
    clearTimeout(timeout);
  }
}

async function start(options = {}) {
  return startStudioServer({
    allowedOrigins: [origin],
    port: 0,
    ...options,
  });
}

test("Studio compiles wide, standard, and portrait DeckSpec documents and serves only fixed artifacts", async () => {
  const handle = await start();
  try {
    const health = await fetch(`${handle.url}/api/studio/health`);
    assert.equal(health.status, 200);
    assert.deepEqual(await health.json(), { status: "ok" });

    for (const target of ["wide", "standard", "portrait"]) {
      const response = await createRun(handle, compileRequest(target));
      assert.equal(response.status, 201);
      const result = await response.json();
      assert.equal(result.ok, true);
      assert.equal(result.target, target);
      assert.equal(result.sourceRevision, compileRequest(target).sourceRevision);
      assert.deepEqual(result.artifacts.map((artifact) => artifact.kind).sort(), [
        "deckspec",
        "diagnostics",
        "html",
        "layout",
        "manifest",
        "pptx",
      ]);

      for (const artifact of result.artifacts) {
        assert.match(artifact.url, new RegExp(`^/api/studio/runs/${result.runId}/artifacts/`, "u"));
        const artifactResponse = await fetch(`${handle.url}${artifact.url}`, { headers: headers(handle) });
        assert.equal(artifactResponse.status, 200);
        assert.equal(artifactResponse.headers.get("cache-control"), "no-store, max-age=0");
        assert.equal(artifactResponse.headers.get("x-content-type-options"), "nosniff");
        assert.equal(artifactResponse.headers.get("referrer-policy"), "no-referrer");
        assert.match(
          artifactResponse.headers.get("content-security-policy") ?? "",
          /default-src 'none'.*script-src 'none'.*object-src 'none'.*frame-ancestors 'none'/u,
        );
        assert.ok((await artifactResponse.arrayBuffer()).byteLength > 0);
      }
      const head = await fetch(`${handle.url}/api/studio/runs/${result.runId}/artifacts/pptx`, {
        method: "HEAD",
        headers: headers(handle),
      });
      assert.equal(head.status, 200);
      assert.match(head.headers.get("content-disposition") ?? "", /attachment/u);
    }
  } finally {
    await handle.close();
  }
});

test("Studio requires a token and configured Origin for authenticated routes", async () => {
  const handle = await start();
  try {
    const missingToken = await fetch(`${handle.url}/api/studio/runs`, {
      method: "POST",
      headers: { origin, "content-type": "application/json" },
      body: JSON.stringify(compileRequest()),
    });
    assert.equal(missingToken.status, 401);
    assert.equal((await missingToken.json()).code, "UNAUTHORIZED");

    const badOrigin = await fetch(`${handle.url}/api/studio/runs`, {
      method: "POST",
      headers: { ...headers(handle, { origin: "http://untrusted.local" }), "content-type": "application/json" },
      body: JSON.stringify(compileRequest()),
    });
    assert.equal(badOrigin.status, 403);

    const preflight = await fetch(`${handle.url}/api/studio/runs`, {
      method: "OPTIONS",
      headers: { origin },
    });
    assert.equal(preflight.status, 204);
    assert.equal(preflight.headers.get("access-control-allow-origin"), origin);
  } finally {
    await handle.close();
  }
});

test("Studio rejects invalid methods, content, syntax, limits, revisions, and malformed graphs without leaking paths", async () => {
  const handle = await start({ limits: { maxBodyBytes: 1_024, maxStringLength: 256 } });
  try {
    const getCreate = await fetch(`${handle.url}/api/studio/runs`, { headers: headers(handle) });
    assert.equal(getCreate.status, 405);

    const contentType = await fetch(`${handle.url}/api/studio/runs`, {
      method: "POST",
      headers: headers(handle),
      body: "not json",
    });
    assert.equal(contentType.status, 415);
    assert.equal(contentType.headers.get("access-control-allow-origin"), origin);

    const syntax = await fetch(`${handle.url}/api/studio/runs`, {
      method: "POST",
      headers: { ...headers(handle), "content-type": "application/json" },
      body: "{",
    });
    assert.equal(syntax.status, 400);

    const largeBody = await fetch(`${handle.url}/api/studio/runs`, {
      method: "POST",
      headers: { ...headers(handle), "content-type": "application/json" },
      body: "x".repeat(2_000),
    });
    assert.equal(largeBody.status, 413);
    assert.equal((await largeBody.json()).code, "LIMIT_EXCEEDED");

    const mismatch = mutableRequest();
    mismatch.sourceRevision = "fnv1a64:wrong";
    const mismatchResponse = await createRun(handle, mismatch);
    assert.equal(mismatchResponse.status, 400);
    assert.equal((await mismatchResponse.json()).code, "REVISION_MISMATCH");

    const malformed = mutableRequest();
    malformed.document.structure.nodes["studio-slide"].childIds = ["missing-node"];
    const malformedResponse = await createRun(handle, malformed);
    assert.equal(malformedResponse.status, 400);

    const compilerFailure = mutableRequest();
    compilerFailure.document.structure.nodes["studio-title"].props.className = "browser-only";
    const compilerResponse = await createRun(handle, compilerFailure);
    assert.equal(compilerResponse.status, 422);
    const body = JSON.stringify(await compilerResponse.json());
    assert.equal(body.includes(handle.sessionDirectory), false);
    assert.equal(body.includes("Error:"), false);
  } finally {
    await handle.close();
  }
});

test("Studio enforces node, slide, and embedded asset limits before compilation", async () => {
  const nodeHandle = await start({ limits: { maxNodes: 2 } });
  try {
    const response = await createRun(nodeHandle, compileRequest());
    assert.equal(response.status, 413);
  } finally {
    await nodeHandle.close();
  }

  const slideDocument = toDeckSpec(
    Deck({
      id: "two-slide-deck",
      layout: { width: 960, height: 540 },
      children: [
        Slide({ id: "first-slide", children: Text({ id: "first-text", children: "One" }) }),
        Slide({ id: "second-slide", children: Text({ id: "second-text", children: "Two" }) }),
      ],
    }),
  );
  const slideHandle = await start({ limits: { maxSlides: 1 } });
  try {
    const response = await createRun(slideHandle, compileRequest("wide", { document: slideDocument }));
    assert.equal(response.status, 413);
  } finally {
    await slideHandle.close();
  }

  const assetHandle = await start({ limits: { maxEmbeddedAssetBytes: 1 } });
  try {
    const response = await createRun(assetHandle, compileRequest("wide", { asset: "data:image/png;base64,AAAA" }));
    assert.equal(response.status, 413);
  } finally {
    await assetHandle.close();
  }

  const remoteAssetHandle = await start();
  try {
    for (const asset of ["https://example.test/remote.png", "../local-file.png"]) {
      const response = await createRun(remoteAssetHandle, compileRequest("wide", { asset }));
      assert.equal(response.status, 400);
      assert.equal((await response.json()).code, "INVALID_REQUEST");
    }
  } finally {
    await remoteAssetHandle.close();
  }
});

test("Studio rejects traversal and guessed artifact routes and never exposes an arbitrary path route", async () => {
  const handle = await start();
  try {
    const created = await createRun(handle, compileRequest());
    const result = await created.json();
    assert.equal(created.status, 201);
    for (const path of [
      `/api/studio/runs/${result.runId}/artifacts/../pptx`,
      `/api/studio/runs/${result.runId}/artifacts/%2e%2e%2fpptx`,
      `/api/studio/runs/${result.runId}/artifacts/unknown`,
      "/api/studio/runs/r-not-a-real-run/artifacts/pptx",
      "/api/studio/runs/../../../../etc/passwd",
    ]) {
      const response = await fetch(`${handle.url}${path}`, { headers: headers(handle) });
      assert.equal(response.status, 404);
      const body = JSON.stringify(await response.json());
      assert.equal(body.includes(handle.sessionDirectory), false);
    }
  } finally {
    await handle.close();
  }
});

test("Studio publishes only the newest rapid revision and evicts expired completed runs", async () => {
  const handle = await start({ limits: { maxCompletedRuns: 1, runTtlMs: 1_000 } });
  try {
    const source = sourceDocument();
    const second = applyDeckPatch(source, {
      schemaVersion: 1,
      id: "second-title",
      baseRevision: source.provenance.revision,
      operations: [{ type: "set-text", targetId: "studio-title", text: "Second revision" }],
    }).document;
    const third = applyDeckPatch(second, {
      schemaVersion: 1,
      id: "third-title",
      baseRevision: second.provenance.revision,
      operations: [{ type: "set-text", targetId: "studio-title", text: "Third revision" }],
    }).document;
    const responses = await Promise.all([
      createRun(handle, compileRequest("wide", { document: source })),
      createRun(handle, compileRequest("wide", { document: second })),
      createRun(handle, compileRequest("wide", { document: third })),
    ]);
    const payloads = await Promise.all(responses.map((response) => response.json()));
    const successful = payloads.filter((payload) => payload.ok === true);
    assert.equal(successful.length, 1);
    assert.equal(successful[0].sourceRevision, third.provenance.revision);
    assert.deepEqual(responses.map((response) => response.status).sort(), [201, 409, 409]);

    const status = await fetch(`${handle.url}/api/studio/runs/${successful[0].runId}`, { headers: headers(handle) });
    assert.equal(status.status, 200);
    assert.equal((await status.json()).current, true);

    await delay(1_100);
    const expired = await fetch(`${handle.url}/api/studio/runs/${successful[0].runId}`, { headers: headers(handle) });
    assert.equal(expired.status, 404);
  } finally {
    await handle.close();
  }
});

test("Studio isolates concurrent clients that share the same semantic root id", async () => {
  const handle = await start();
  try {
    const first = compileRequest();
    const second = compileRequest();
    first.documentKey = "client-one-draft";
    second.documentKey = "client-two-draft";
    const responses = await Promise.all([createRun(handle, first), createRun(handle, second)]);
    assert.deepEqual(
      responses.map((response) => response.status),
      [201, 201],
    );
    const results = await Promise.all(responses.map((response) => response.json()));
    assert.equal(
      results.every((result) => result.ok),
      true,
    );
    assert.equal(results[0].sourceRevision, results[1].sourceRevision);
    assert.notEqual(results[0].runId, results[1].runId);
  } finally {
    await handle.close();
  }
});

test("Studio evicts least-recent completed runs above the configured bound", async () => {
  const handle = await start({ limits: { maxCompletedRuns: 1, runTtlMs: 60_000 } });
  try {
    const first = await createRun(handle, compileRequest("wide", { deckId: "first-lru-deck" }));
    const firstResult = await first.json();
    assert.equal(first.status, 201);
    const second = await createRun(handle, compileRequest("wide", { deckId: "second-lru-deck" }));
    assert.equal(second.status, 201);
    const evicted = await fetch(`${handle.url}/api/studio/runs/${firstResult.runId}`, { headers: headers(handle) });
    assert.equal(evicted.status, 404);
  } finally {
    await handle.close();
  }
});

// Hold the first job while requests enter the real HTTP queue. Record the
// scheduler's start order independently of client response delivery.
async function controlledQueue(maxPendingJobs, maxQueueWaitMs = 120_000) {
  const started = Promise.withResolvers();
  const gate = Promise.withResolvers();
  const pending = new EventEmitter();
  const order = [];
  const handle = await startStudioServerForTesting(
    {
      allowedOrigins: [origin],
      port: 0,
      limits: { maxPendingJobs, maxQueueWaitMs, requestTimeoutMs: 120_000 },
    },
    {
      async beforeRender(documentId) {
        order.push(documentId);
        if (order.length === 1) {
          started.resolve();
          await gate.promise;
        }
      },
      onPendingJobCount: (count) => pending.emit(String(count)),
    },
  );
  return {
    handle,
    order,
    started: started.promise,
    release: gate.resolve,
    queued: (count) => once(pending, String(count)),
  };
}

test("Studio bounds distinct pending jobs and preserves FIFO order", async () => {
  await assert.rejects(start({ limits: { maxPendingJobs: 0 } }), /maxPendingJobs.*positive integer/u);
  await assert.rejects(start({ limits: { maxQueueWaitMs: 0 } }), /maxQueueWaitMs.*positive integer/u);
  const queue = await controlledQueue(2);
  const { handle } = queue;
  try {
    const first = createRun(handle, keyedRequest("queue-a"));
    await queue.started;
    const second = createRun(handle, keyedRequest("queue-b"));
    await queue.queued(1);
    const third = createRun(handle, keyedRequest("queue-c"));
    await queue.queued(2);
    const overCapacity = await createRun(handle, keyedRequest("queue-d"));
    assert.equal(overCapacity.status, 413);
    assert.equal((await overCapacity.json()).code, "LIMIT_EXCEEDED");

    queue.release();
    const accepted = await Promise.all([first, second, third]);
    assert.deepEqual(
      accepted.map((response) => response.status),
      [201, 201, 201],
    );
    assert.deepEqual(queue.order, ["queue-a", "queue-b", "queue-c"]);
  } finally {
    queue.release();
    await handle.close();
  }
});

test("Studio replaces the same pending document even when the queue is full", async () => {
  const queue = await controlledQueue(1);
  const { handle } = queue;
  try {
    const active = createRun(handle, keyedRequest("replacement-active"));
    await queue.started;
    const originalDocument = sourceDocument({ title: "Original pending revision" });
    const replacementDocument = applyDeckPatch(originalDocument, {
      schemaVersion: 1,
      id: "replace-pending-title",
      baseRevision: originalDocument.provenance.revision,
      operations: [{ type: "set-text", targetId: "studio-title", text: "Replacement pending revision" }],
    }).document;
    const original = createRun(handle, keyedRequest("replacement-pending", { document: originalDocument }));
    await queue.queued(1);
    const replacement = createRun(handle, keyedRequest("replacement-pending", { document: replacementDocument }));
    await queue.queued(1);
    const distinct = await createRun(handle, keyedRequest("replacement-distinct"));
    queue.release();

    assert.equal(distinct.status, 413);
    assert.equal((await distinct.json()).code, "LIMIT_EXCEEDED");
    const [activeResponse, originalResponse, replacementResponse] = await Promise.all([active, original, replacement]);
    assert.equal(activeResponse.status, 201);
    assert.equal(originalResponse.status, 409);
    assert.equal(replacementResponse.status, 201);
    assert.equal((await replacementResponse.json()).sourceRevision, replacementDocument.provenance.revision);
  } finally {
    queue.release();
    await handle.close();
  }
});

test("Studio coalesces identical active work into one render", async () => {
  let markWorkerReady;
  const workerReady = new Promise((resolve) => {
    markWorkerReady = resolve;
  });
  const handle = await startStudioServerForTesting(
    {
      allowedOrigins: [origin],
      port: 0,
      limits: { requestTimeoutMs: 10_000, maxQueueWaitMs: 10_000 },
    },
    {
      hangFirstRender: { timeoutMs: 200 },
      onWorkerReady: () => markWorkerReady(),
    },
  );
  try {
    const request = keyedRequest("coalesced-document");
    const first = createRun(handle, request);
    await workerReady;
    const second = createRun(handle, request);
    const responses = await Promise.all([first, second]);
    assert.deepEqual(
      responses.map((response) => response.status),
      [413, 413],
    );
    const payloads = await Promise.all(responses.map((response) => response.json()));
    assert.deepEqual(payloads, [payloads[0], payloads[0]]);
  } finally {
    await handle.close();
  }
});

test("Studio terminates superseded active work and does not retain its partial run", async () => {
  let markWorkerReady;
  const workerReady = new Promise((resolve) => {
    markWorkerReady = resolve;
  });
  const handle = await startStudioServerForTesting(
    {
      allowedOrigins: [origin],
      port: 0,
      limits: { requestTimeoutMs: 120_000, maxQueueWaitMs: 120_000 },
    },
    {
      hangFirstRender: { timeoutMs: 30_000 },
      onWorkerReady: () => markWorkerReady(),
    },
  );
  try {
    const original = sourceDocument();
    const next = applyDeckPatch(original, {
      schemaVersion: 1,
      id: "supersede-active-title",
      baseRevision: original.provenance.revision,
      operations: [{ type: "set-text", targetId: "studio-title", text: "Newest revision" }],
    }).document;
    const first = createRun(handle, keyedRequest("superseded-document", { document: original }));
    await workerReady;
    const second = createRun(handle, keyedRequest("superseded-document", { document: next }));
    // The hung worker cannot complete. A 409 before its own timeout
    // demonstrates cancellation; its deadline would yield 413.
    const firstResponse = await first;
    assert.equal(firstResponse.status, 409);
    const secondResponse = await second;
    assert.equal(secondResponse.status, 201);
    assert.equal((await secondResponse.json()).sourceRevision, next.provenance.revision);
    assert.equal(
      (await readdir(handle.sessionDirectory)).length,
      1,
      "Only the current completed run should be retained.",
    );
  } finally {
    await handle.close();
  }
});

test("Studio expires queued work before it starts and continues serving later work", async () => {
  const queue = await controlledQueue(1, 100);
  const { handle } = queue;
  try {
    const active = createRun(handle, keyedRequest("queue-expiry-active"));
    await queue.started;
    const expired = await createRun(handle, keyedRequest("queue-expiry-pending"));
    assert.equal(expired.status, 413);
    assert.equal((await expired.json()).code, "LIMIT_EXCEEDED");
    queue.release();
    assert.equal((await active).status, 201);
    const recovered = await createRun(handle, keyedRequest("queue-expiry-recovered"));
    assert.equal(recovered.status, 201);
  } finally {
    queue.release();
    await handle.close();
  }
});

test("Studio terminates timed-out rendering, removes partial output, and recovers", async () => {
  let markWorkerReady;
  const workerReady = new Promise((resolve) => {
    markWorkerReady = resolve;
  });
  const handle = await startStudioServerForTesting(
    {
      allowedOrigins: [origin],
      port: 0,
      limits: { requestTimeoutMs: 120_000, maxQueueWaitMs: 120_000 },
    },
    {
      hangFirstRender: { timeoutMs: 250 },
      onWorkerReady: () => markWorkerReady(),
    },
  );
  try {
    const timeoutRequest = createRun(handle, keyedRequest("timeout-controlled"));
    await workerReady;
    assert.equal(
      (await readdir(handle.sessionDirectory)).length,
      1,
      "Controlled worker must leave one partial direct-child run before termination.",
    );
    const timedOut = await timeoutRequest;
    assert.equal(timedOut.status, 413);
    assert.equal((await timedOut.json()).code, "LIMIT_EXCEEDED");
    assert.deepEqual(await readdir(handle.sessionDirectory), []);

    const recovered = await createRun(handle, keyedRequest("timeout-recovered"));
    assert.equal(recovered.status, 201);
  } finally {
    await handle.close();
  }
});

test("Studio close terminates active rendering and settles active and pending requests", async () => {
  let activeWorkerReady = false;
  let markWorkerReady;
  let markPendingQueued;
  const workerReady = new Promise((resolve) => {
    markWorkerReady = resolve;
  });
  const pendingQueued = new Promise((resolve) => {
    markPendingQueued = resolve;
  });
  const handle = await startStudioServerForTesting(
    {
      allowedOrigins: [origin],
      port: 0,
      limits: { requestTimeoutMs: 30_000, maxPendingJobs: 1, maxQueueWaitMs: 30_000 },
    },
    {
      hangFirstRender: { timeoutMs: 30_000 },
      onWorkerReady: () => {
        activeWorkerReady = true;
        markWorkerReady();
      },
      onPendingJobCount: (count) => {
        if (activeWorkerReady && count === 1) markPendingQueued();
      },
    },
  );
  const directory = handle.sessionDirectory;
  const active = createRun(handle, keyedRequest("close-active"));
  await workerReady;
  const pending = createRun(handle, keyedRequest("close-pending"));
  await pendingQueued;
  await handle.close();
  const [activeResponse, pendingResponse] = await Promise.all([active, pending]);
  assert.equal(activeResponse.status, 413);
  assert.equal(pendingResponse.status, 413);
  await assert.rejects(stat(directory));
});

test("Studio close removes exactly its session directory", async () => {
  const handle = await start();
  const directory = handle.sessionDirectory;
  await stat(directory);
  await handle.close();
  await handle.close();
  await assert.rejects(stat(directory));
});

test("Studio close bounds incomplete connections with closeTimeoutMs", async () => {
  const handle = await start({ limits: { closeTimeoutMs: 50 } });
  const socket = createConnection({ host: handle.host, port: handle.port });
  await new Promise((resolve, reject) => {
    socket.once("connect", resolve);
    socket.once("error", reject);
  });
  socket.write("POST /api/studio/runs HTTP/1.1\r\nHost: studio.local\r\nContent-Length: 100\r\n");
  // The connection deadline covers the socket. Filesystem cleanup can finish later.
  const disconnected = new Promise((resolve) => socket.once("close", resolve));
  const closed = handle.close();
  try {
    await within(disconnected, 2000, "Studio left an incomplete connection open during shutdown.");
  } finally {
    socket.destroy();
    await closed;
  }
  assert.equal(socket.destroyed, true);
});
