import {
  TEMPLATE_BINDING_FORMAT,
  TEMPLATE_BINDING_SCHEMA_VERSION,
  type StudioCompileSuccess,
  type StudioTemplateInspectSuccess,
} from "pptx-ui/studio-protocol";
import { describe, expect, it, vi } from "vitest";
import { createStudioClient, StudioClientError } from "./client";
import { createSetTextPatch } from "./patches";
import { studioTestDocument } from "./test-fixture";

function success(sourceRevision: string): StudioCompileSuccess {
  return {
    ok: true,
    runId: "run-1",
    sourceRevision,
    compiledRevision: `${sourceRevision}:wide`,
    target: "wide",
    artifacts: [{ kind: "html", url: "/api/studio/runs/run-1/artifacts/html", mediaType: "text/html" }],
    diagnostics: [],
    stats: { slideCount: 2, nodeCount: 11, textNodeCount: 5, overflowCount: 0 },
  };
}

// Depending on the Node version, the client's Blob is either Node's own (which
// jsdom's FileReader rejects) or jsdom's (which has no text() method).
function blobText(blob: Blob): Promise<string> {
  if (typeof blob.text === "function") return blob.text();
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener("load", () => resolve(String(reader.result)), { once: true });
    reader.addEventListener("error", () => reject(reader.error), { once: true });
    reader.readAsText(blob);
  });
}

describe("Studio protocol client", () => {
  it("sends canonical source and bearer token without putting secrets in the URL", async () => {
    const document = studioTestDocument();
    const fetch = vi.fn<typeof globalThis.fetch>(async (input, init) => {
      expect(input).toBe("/api/studio/runs");
      expect(String(input)).not.toContain("secret-token");
      expect(new Headers(init?.headers).get("Authorization")).toBe("Bearer secret-token");
      const body = JSON.parse(String(init?.body)) as { documentKey?: string; sourceRevision: string; target: string };
      expect(body.sourceRevision).toBe(document.provenance.revision);
      expect(body.target).toBe("wide");
      expect(body.documentKey).toBe("editor_alpha");
      return new Response(JSON.stringify(success(document.provenance.revision)), {
        status: 201,
        headers: { "content-type": "application/json" },
      });
    });
    const client = createStudioClient({ token: "secret-token", fetch });
    await expect(client.compile(document, "wide", { documentKey: "editor_alpha" })).resolves.toMatchObject({
      ok: true,
      runId: "run-1",
    });
  });

  it("fetches authenticated artifacts as blobs for sandboxed previews", async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(async (input, init) => {
      expect(input).toBe("/api/studio/runs/run-1/artifacts/html");
      expect(new Headers(init?.headers).get("Authorization")).toBe("Bearer secret-token");
      return new Response("<!doctype html><title>Preview</title>", { headers: { "content-type": "text/html" } });
    });
    const client = createStudioClient({ token: "secret-token", fetch });
    const artifact = await client.artifact({
      kind: "html",
      url: "/api/studio/runs/run-1/artifacts/html",
      mediaType: "text/html",
    });
    expect(await blobText(artifact)).toContain("Preview");
  });

  it("uses fixed source routes and never accepts a browser-selected filesystem path", async () => {
    const document = studioTestDocument();
    const sourceMap = {
      schemaVersion: 1 as const,
      format: "pptx-ui-source-map/v1" as const,
      deckRevision: document.provenance.revision,
      sources: {
        "slide-one--header--title": {
          authored: {
            file: "src/deck.tsx",
            startLine: 8,
            startColumn: 4,
            kind: "primitive" as const,
            fileHash: "a".repeat(64),
          },
        },
      },
    };
    const patch = createSetTextPatch(document, "slide-one--header--title", "Updated", "Update source test");
    const fetch = vi.fn<typeof globalThis.fetch>(async (input, init) => {
      const path = String(input);
      const body = JSON.parse(String(init?.body)) as Record<string, unknown>;
      expect(path).toMatch(/^\/api\/studio\/(?:generated-tsx|source-writeback\/(?:analyze|preview|apply))$/u);
      expect(body).not.toHaveProperty("relativeFile");
      expect(body).not.toHaveProperty("path");
      expect(body).not.toHaveProperty("outputPath");
      if (path.endsWith("generated-tsx"))
        return new Response(JSON.stringify({ ok: true, code: "export const deck = null;", diagnostics: [] }));
      if (path.endsWith("analyze"))
        return new Response(
          JSON.stringify({
            supported: true,
            file: "src/deck.tsx",
            fileHash: "a".repeat(64),
            edits: [],
            explanation: "Safe.",
          }),
        );
      if (path.endsWith("preview"))
        return new Response(
          JSON.stringify({
            supported: true,
            file: "src/deck.tsx",
            fileHash: "a".repeat(64),
            edits: [],
            explanation: "Safe.",
            token: "0123456789abcdef",
            diff: "--- a/src/deck.tsx\n+++ b/src/deck.tsx\n",
          }),
        );
      return new Response(JSON.stringify({ applied: false, cancelled: true }));
    });
    const client = createStudioClient({ token: "secret-token", fetch });
    await expect(client.generatedTsx(document)).resolves.toMatchObject({ ok: true });
    await expect(client.analyzeSourceWriteback({ document, sourceMap, patch })).resolves.toMatchObject({
      supported: true,
    });
    await expect(client.previewSourceWriteback({ document, sourceMap, patch })).resolves.toMatchObject({
      supported: true,
      token: "0123456789abcdef",
    });
    await expect(client.applySourceWriteback("0123456789abcdef", false)).resolves.toEqual({
      applied: false,
      cancelled: true,
    });
    expect(fetch).toHaveBeenCalledTimes(4);
  });

  it("uploads PPTX bytes to the bounded owned-import route", async () => {
    const document = studioTestDocument();
    const fetch = vi.fn<typeof globalThis.fetch>(async (input, init) => {
      expect(input).toBe("/api/studio/imports/owned-pptx");
      expect(init?.method).toBe("POST");
      expect(new Headers(init?.headers).get("Content-Type")).toContain("presentationml.presentation");
      expect(init?.body).toBeInstanceOf(Blob);
      return new Response(
        JSON.stringify({
          ok: true,
          tier: "owned-pptx",
          message: "PPTX UI-owned PPTX — lossless source round trip",
          document,
          target: "portrait",
          revision: document.provenance.revision,
          generator: { package: "pptx-ui/render-pptx", version: "0.0.0-alpha.3" },
          slideCount: 2,
        }),
        { status: 200, headers: { "content-type": "application/json" } },
      );
    });
    const client = createStudioClient({ token: "secret-token", fetch });
    await expect(client.importOwnedPptx(new Blob(["pptx bytes"]))).resolves.toMatchObject({
      ok: true,
      tier: "owned-pptx",
      target: "portrait",
    });
  });

  it("inspects a template, posts an explicit binding, and downloads only fixed template artifacts", async () => {
    const document = studioTestDocument();
    const inspected: StudioTemplateInspectSuccess = {
      ok: true,
      tier: "template-bridge",
      message: "PowerPoint template bridge — themes, layouts, and placeholders",
      templateId: "template-1",
      spec: {
        schemaVersion: 1,
        format: "pptx-ui-template/v1",
        templateHash: `sha256:${"a".repeat(64)}`,
        document: { slideCount: 1, sourceBytes: 4 },
        slideSize: { width: 960, height: 540 },
        theme: null,
        fonts: [],
        masters: [{ id: "master-1", name: "Master", layoutIds: ["layout-1"] }],
        layouts: [
          {
            id: "layout-1",
            masterId: "master-1",
            name: "Title",
            type: "title",
            background: { kind: "none" },
            placeholderIds: ["placeholder-1"],
            support: "supported",
          },
        ],
        placeholders: [
          {
            id: "placeholder-1",
            masterId: "master-1",
            layoutId: "layout-1",
            name: "Title",
            type: "title",
            bounds: { x: 40, y: 40, width: 880, height: 100 },
            acceptedContentKinds: ["text"],
            support: "supported",
            required: false,
            sourceIndex: 1,
          },
        ],
        diagnostics: [],
      },
      previewSvg: '<svg xmlns="http://www.w3.org/2000/svg"/>',
      originalUrl: "/api/studio/templates/template-1/original",
      adapter: { package: "@office-kit/pptx", version: "0.30.0" },
    };
    const fetch = vi.fn<typeof globalThis.fetch>(async (input, init) => {
      if (input === "/api/studio/templates/inspect") return new Response(JSON.stringify(inspected), { status: 201 });
      if (input === "/api/studio/templates/template-1/export") {
        const body = JSON.parse(String(init?.body)) as { binding: { layoutId: string } };
        expect(body.binding.layoutId).toBe("layout-1");
        return new Response(
          JSON.stringify({
            ok: false,
            tier: "template-bridge",
            code: "MISSING_PLACEHOLDER",
            message: "fixture",
            diagnostics: [],
          }),
          { status: 422 },
        );
      }
      expect(input).toBe("/api/studio/templates/template-1/original");
      return new Response(Uint8Array.from([0x50, 0x4b]));
    });
    const client = createStudioClient({ token: "secret-token", fetch });
    await expect(client.inspectTemplate(new Blob(["pptx"]))).resolves.toMatchObject({
      ok: true,
      templateId: "template-1",
    });
    const binding = {
      schemaVersion: TEMPLATE_BINDING_SCHEMA_VERSION,
      format: TEMPLATE_BINDING_FORMAT,
      templateHash: inspected.spec.templateHash,
      sourceRevision: document.provenance.revision,
      layoutId: "layout-1",
      bindings: [],
    };
    await expect(client.exportTemplate("template-1", { document, binding })).resolves.toMatchObject({
      ok: false,
      tier: "template-bridge",
    });
    await expect(client.templateArtifact(inspected.originalUrl)).resolves.toMatchObject({ size: 2 });
    await expect(client.templateArtifact("https://example.test/original.pptx")).rejects.toMatchObject({
      kind: "protocol",
    });
    expect(fetch).toHaveBeenCalledTimes(3);
  });

  it("rejects malformed service responses instead of trusting them", async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(
      async () => new Response(JSON.stringify({ ok: true, path: "/tmp/deck.pptx" })),
    );
    const client = createStudioClient({ fetch });
    await expect(client.compile(studioTestDocument(), "wide")).rejects.toMatchObject({
      kind: "protocol",
    } satisfies Partial<StudioClientError>);
  });

  it("bounds requests with a timeout", async () => {
    const fetch = vi.fn<typeof globalThis.fetch>(
      (_input, init) =>
        new Promise((_resolve, reject) => {
          init?.signal?.addEventListener("abort", () => reject(init.signal?.reason), { once: true });
        }),
    );
    const client = createStudioClient({ fetch, timeoutMs: 5 });
    await expect(client.compile(studioTestDocument(), "wide")).rejects.toMatchObject({
      kind: "timeout",
    } satisfies Partial<StudioClientError>);
  });

  it("refuses absolute or traversal-prone base paths", () => {
    expect(() => createStudioClient({ basePath: "https://example.com/api/studio" })).toThrow(/root-relative/i);
    expect(() => createStudioClient({ basePath: "/api/studio/../files" })).toThrow(/root-relative/i);
  });
});
