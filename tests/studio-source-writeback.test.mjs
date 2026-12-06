import test from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { toDeckSpec } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { startStudioServer } from "@pptx-ui/cli";

const origin = "http://source-writeback.test";
const relativeFile = "src/deck.tsx";
const source = `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
export const deck = <Deck id="server-deck"><Slide id="server-slide"><Text id="server-title">Before</Text></Slide></Deck>;
`;

function fixture(sourceText = source) {
  const document = toDeckSpec(
    Deck({
      id: "server-deck",
      children: Slide({ id: "server-slide", children: Text({ id: "server-title", children: "Before" }) }),
    }),
  );
  const fileHash = createHash("sha256").update(sourceText).digest("hex");
  const sourceMap = {
    schemaVersion: 1,
    format: "pptx-ui-source-map/v1",
    deckRevision: document.provenance.revision,
    sources: {
      "server-title": {
        authored: { file: relativeFile, startLine: 3, startColumn: 70, kind: "primitive", fileHash },
      },
    },
  };
  const patch = {
    schemaVersion: 1,
    id: "server-writeback",
    baseRevision: document.provenance.revision,
    operations: [{ type: "set-text", targetId: "server-title", text: "After" }],
  };
  return { document, sourceMap, patch };
}

function headers(handle) {
  return { origin, authorization: `Bearer ${handle.token}`, "content-type": "application/json" };
}

async function post(handle, path, body) {
  return fetch(`${handle.url}${path}`, { method: "POST", headers: headers(handle), body: JSON.stringify(body) });
}

test("Studio source routes analyze, preview, cancel and hash-bound apply without accepting a browser path", async (t) => {
  const projectRoot = await mkdtemp(join(tmpdir(), "pptx-ui-studio-source-"));
  t.after(() => rm(projectRoot, { recursive: true, force: true }));
  await mkdir(join(projectRoot, "src"));
  const sourceFile = join(projectRoot, relativeFile);
  await writeFile(sourceFile, source, "utf8");
  const handle = await startStudioServer({
    port: 0,
    allowedOrigins: [origin],
    sourceWriteback: { projectRoot },
  });
  try {
    const request = fixture();
    const generated = await post(handle, "/api/studio/generated-tsx", { document: request.document });
    assert.equal(generated.status, 200);
    assert.equal((await generated.json()).ok, true);

    const analyzed = await post(handle, "/api/studio/source-writeback/analyze", request);
    assert.equal(analyzed.status, 200);
    const capability = await analyzed.json();
    assert.equal(capability.supported, true);
    assert.equal("token" in capability, false);
    assert.equal(await readFile(sourceFile, "utf8"), source);

    const previewed = await post(handle, "/api/studio/source-writeback/preview", request);
    assert.equal(previewed.status, 200);
    const preview = await previewed.json();
    assert.equal(preview.supported, true);
    assert.match(preview.diff, /^--- a\/src\/deck\.tsx/mu);
    assert.equal(await readFile(sourceFile, "utf8"), source);

    const cancelled = await post(handle, "/api/studio/source-writeback/apply", {
      token: preview.token,
      confirmed: false,
    });
    assert.equal(cancelled.status, 200);
    assert.deepEqual(await cancelled.json(), { applied: false, cancelled: true });
    assert.equal(await readFile(sourceFile, "utf8"), source);

    const secondPreview = await post(handle, "/api/studio/source-writeback/preview", request);
    const second = await secondPreview.json();
    const applied = await post(handle, "/api/studio/source-writeback/apply", { token: second.token, confirmed: true });
    assert.equal(applied.status, 200);
    assert.equal((await applied.json()).applied, true);
    assert.match(await readFile(sourceFile, "utf8"), /\{"After"\}/u);

    const injectedPath = await post(handle, "/api/studio/source-writeback/analyze", {
      ...request,
      relativeFile: "../escape.tsx",
    });
    assert.equal(injectedPath.status, 400);
  } finally {
    await handle.close();
  }
});

test("Studio source routes reject disabled access, computed source, stale tokens and path escapes", async (t) => {
  const projectRoot = await mkdtemp(join(tmpdir(), "pptx-ui-studio-source-refusal-"));
  t.after(() => rm(projectRoot, { recursive: true, force: true }));
  await mkdir(join(projectRoot, "src"));
  const sourceFile = join(projectRoot, relativeFile);
  await writeFile(sourceFile, source, "utf8");
  const disabled = await startStudioServer({ port: 0, allowedOrigins: [origin] });
  try {
    const response = await post(disabled, "/api/studio/source-writeback/analyze", fixture());
    assert.equal(response.status, 403);
  } finally {
    await disabled.close();
  }

  const handle = await startStudioServer({ port: 0, allowedOrigins: [origin], sourceWriteback: { projectRoot } });
  try {
    const request = fixture();
    const previewResponse = await post(handle, "/api/studio/source-writeback/preview", request);
    const preview = await previewResponse.json();
    await writeFile(sourceFile, `${source}// concurrent change\n`, "utf8");
    const stale = await post(handle, "/api/studio/source-writeback/apply", { token: preview.token, confirmed: true });
    assert.equal(stale.status, 409);
    assert.equal((await stale.json()).reason, "STALE_SOURCE");
    assert.match(await readFile(sourceFile, "utf8"), /concurrent change/u);

    const computedSource = source.replace("Before", "{computedTitle}");
    await writeFile(sourceFile, computedSource, "utf8");
    const computed = fixture(computedSource);
    const unsupported = await post(handle, "/api/studio/source-writeback/analyze", computed);
    assert.equal(unsupported.status, 200);
    assert.equal((await unsupported.json()).reason, "NON_LITERAL");

    const unmapped = fixture(computedSource);
    unmapped.sourceMap.sources = {};
    const noMapping = await post(handle, "/api/studio/source-writeback/analyze", unmapped);
    assert.equal(noMapping.status, 200);
    assert.equal((await noMapping.json()).reason, "NO_SOURCE_MAPPING");

    const missing = fixture(computedSource);
    missing.sourceMap.sources["server-title"].authored.file = "src/missing.tsx";
    const missingFile = await post(handle, "/api/studio/source-writeback/analyze", missing);
    assert.equal(missingFile.status, 200);
    assert.equal((await missingFile.json()).reason, "STALE_SOURCE");

    const escaped = fixture(computedSource);
    escaped.sourceMap.sources["server-title"].authored.file = "../outside.tsx";
    const escapeResponse = await post(handle, "/api/studio/source-writeback/analyze", escaped);
    assert.equal(escapeResponse.status, 400);
  } finally {
    await handle.close();
  }
});
