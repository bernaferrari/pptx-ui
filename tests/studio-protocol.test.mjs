import test from "node:test";
import assert from "node:assert/strict";
import { toDeckSpec } from "@pptx-ui/core";
import {
  isStudioArtifactDescriptor,
  isStudioArtifactUrl,
  isStudioCompileRequest,
  isStudioCompileResponse,
  parseStudioCompileRequest,
  StudioProtocolValidationError,
} from "pptx-ui/studio-protocol";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";

function document() {
  return toDeckSpec(
    Deck({
      id: "protocol-deck",
      layout: { width: 320, height: 180 },
      theme: { slide: { padding: 0 } },
      children: Slide({
        id: "protocol-slide",
        style: { padding: 0 },
        children: Text({ id: "protocol-title", children: "Protocol-safe deck" }),
      }),
    }),
  );
}

function request(target = "wide") {
  const spec = document();
  return {
    schemaVersion: 1,
    document: spec,
    target,
    sourceRevision: spec.provenance.revision,
    strict: true,
  };
}

function mutableRequest(target = "wide") {
  return JSON.parse(JSON.stringify(request(target)));
}

function expectInvalid(value) {
  assert.equal(isStudioCompileRequest(value), false);
  assert.throws(() => parseStudioCompileRequest(value), StudioProtocolValidationError);
}

test("Studio accepts one valid JSON-safe compile request for every named target", () => {
  for (const target of ["wide", "standard", "portrait"]) {
    const transported = JSON.parse(JSON.stringify(request(target)));
    const parsed = parseStudioCompileRequest(transported);
    assert.equal(parsed.target, target);
    assert.equal(parsed.sourceRevision, parsed.document.provenance.revision);
  }
});

test("Studio rejects mismatched revisions, unknown request fields, and non-finite values", () => {
  const revisionMismatch = mutableRequest();
  revisionMismatch.sourceRevision = "fnv1a64:not-the-document";
  expectInvalid(revisionMismatch);

  expectInvalid({ ...request(), outputPath: "/tmp/unsafe.pptx" });
  expectInvalid({ ...request(), target: "mobile" });

  const nonFinite = mutableRequest();
  nonFinite.document.structure.nodes["protocol-title"].props.style = { width: Number.POSITIVE_INFINITY };
  expectInvalid(nonFinite);

  const cyclic = mutableRequest();
  const loop = [];
  loop.push(loop);
  cyclic.document.structure.nodes["protocol-title"].props.loop = loop;
  expectInvalid(cyclic);
});

test("Studio rejects malformed DeckSpec roots, references, and node IDs", () => {
  const missingRoot = mutableRequest();
  missingRoot.document.structure.rootId = "missing-root";
  expectInvalid(missingRoot);

  const unknownChild = mutableRequest();
  unknownChild.document.structure.nodes["protocol-slide"].childIds = ["missing-child"];
  expectInvalid(unknownChild);

  const duplicateNodeId = mutableRequest();
  duplicateNodeId.document.structure.nodes["protocol-title"].id = "protocol-slide";
  expectInvalid(duplicateNodeId);

  const invalidNodeId = mutableRequest();
  invalidNodeId.document.structure.nodes["protocol-title"].id = "";
  expectInvalid(invalidNodeId);
});

test("Studio artifact descriptors reject absolute and traversal URLs", () => {
  for (const url of [
    "https://example.test/deck.pptx",
    "file:///tmp/deck.pptx",
    "/api/studio/runs/run-1/artifacts/../pptx",
    "/api/studio/runs/run-1/artifacts/html?path=/tmp/deck.html",
  ]) {
    assert.equal(isStudioArtifactUrl(url), false);
  }
  const descriptor = {
    kind: "html",
    url: "/api/studio/runs/run-1/artifacts/html",
    mediaType: "text/html",
    bytes: 42,
  };
  assert.equal(isStudioArtifactDescriptor(descriptor), true);
});

test("Studio success and failure payloads survive JSON transport", () => {
  const sourceRevision = document().provenance.revision;
  const success = {
    ok: true,
    runId: "run-1",
    sourceRevision,
    compiledRevision: sourceRevision,
    target: "wide",
    artifacts: [
      {
        kind: "html",
        url: "/api/studio/runs/run-1/artifacts/html",
        mediaType: "text/html",
        bytes: 42,
      },
    ],
    diagnostics: [],
    stats: { slideCount: 1, nodeCount: 3, textNodeCount: 1, overflowCount: 0 },
  };
  const failure = {
    ok: false,
    sourceRevision,
    code: "COMPILE_FAILED",
    message: "Compilation failed.",
    diagnostics: [],
  };
  assert.equal(isStudioCompileResponse(JSON.parse(JSON.stringify(success))), true);
  assert.equal(isStudioCompileResponse(JSON.parse(JSON.stringify(failure))), true);
  assert.equal(isStudioCompileResponse({ ...success, runId: 42 }), false);
});

test("website package stays browser-safe", async () => {
  const packageUrl = new URL("../website/package.json", import.meta.url);
  const packageJson = JSON.parse(await (await import("node:fs/promises")).readFile(packageUrl, "utf8"));
  const dependencies = { ...packageJson.dependencies, ...packageJson.devDependencies };
  assert.equal(dependencies["@pptx-ui/cli"], undefined);
  // pptx-ui itself is browser-safe through its `browser` export; its Node-only subpaths are not.
  const { execFileSync } = await import("node:child_process");
  let nodeOnly = "";
  try {
    nodeOnly = execFileSync("git", ["grep", "-n", "-E", 'from "pptx-ui/(node|studio)"', "--", "website/src"], {
      cwd: new URL("..", import.meta.url),
      encoding: "utf8",
    }).trim();
  } catch (error) {
    if (error.status !== 1) throw error; // 1 means no match
  }
  assert.equal(nodeOnly, "");
});
