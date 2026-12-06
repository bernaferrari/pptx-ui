import { composeDocumentForTarget } from "pptx-ui/components";
import { studioStarterDeckSpec } from "pptx-ui/components/studio-starter";
import { applyDeckPatch, type DeckSpec, type SourceMapSpec } from "@pptx-ui/core";
import {
  createMemoryStudioMetricsSink,
  type StudioCompileSuccess,
  type StudioTemplateInspectSuccess,
} from "@pptx-ui/core/studio";
import { IDBFactory } from "fake-indexeddb";
import { act, fireEvent, render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { EditorStudio, persistParentIndex } from "./editor";
import type { StudioClient } from "./studio/client";

import { serializeDeckSpecSubtree } from "./studio/nodes";
import { createInsertChildPatch, createSetPropsPatch } from "./studio/patches";
import { FLOW_BANNER_STORAGE_KEY, SEMANTIC_CANVAS_STORAGE_KEY } from "./studio/flags";
import { createIndexedDbDraftRepository, createStudioDraft } from "./studio/drafts";
import { serializeDeckSpec } from "./studio/serialization";
import { parentIndex } from "./studio/selectors";
import { studioMetricGridBudgetDocument, studioTestDocument } from "./studio/test-fixture";

let objectUrlSequence = 0;

beforeEach(() => {
  window.localStorage.removeItem(SEMANTIC_CANVAS_STORAGE_KEY);
  window.localStorage.setItem(FLOW_BANNER_STORAGE_KEY, "1");
  objectUrlSequence = 0;
  Object.defineProperty(URL, "createObjectURL", {
    configurable: true,
    value: vi.fn(() => `blob:studio-preview-${++objectUrlSequence}`),
  });
  Object.defineProperty(URL, "revokeObjectURL", { configurable: true, value: vi.fn() });
});

function compiled(sourceRevision: string, target: StudioCompileSuccess["target"]): StudioCompileSuccess {
  return {
    ok: true,
    runId: `run-${target}`,
    sourceRevision,
    compiledRevision: `${sourceRevision}-${target}`,
    target,
    artifacts: [
      { kind: "html", url: `/api/studio/runs/run-${target}/artifacts/html`, mediaType: "text/html" },
      {
        kind: "pptx",
        url: `/api/studio/runs/run-${target}/artifacts/pptx`,
        mediaType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      },
      { kind: "layout", url: `/api/studio/runs/run-${target}/artifacts/layout`, mediaType: "application/json" },
    ],
    diagnostics: [],
    stats: { slideCount: 2, nodeCount: 11, textNodeCount: 5, overflowCount: 0 },
  };
}

function withPlacedStyle(document: DeckSpec, nodeId: string, style: Readonly<Record<string, unknown>>): DeckSpec {
  const current = document.structure.nodes[nodeId]?.props.style;
  const currentStyle =
    typeof current === "object" && current !== null ? (current as Readonly<Record<string, unknown>>) : {};
  return applyDeckPatch(document, createSetPropsPatch(document, nodeId, { style: { ...currentStyle, ...style } }))
    .document;
}

function layoutSnapshotBlob(
  nodes: readonly {
    readonly id: string;
    readonly x: number;
    readonly y: number;
    readonly width: number;
    readonly height: number;
  }[],
  size = { width: 960, height: 540 },
) {
  return new Blob(
    [
      JSON.stringify({
        format: "pptx-ui-layout-snapshot/v0.1",
        deckId: "deck",
        sourceRevision: "test",
        size,
        compatibility: "native",
        slides: [
          {
            id: "slide",
            background: "FFFFFF",
            nodes: nodes.map((node) => ({
              id: node.id,
              type: "box",
              frame: { x: node.x, y: node.y, width: node.width, height: node.height },
              children: [],
            })),
          },
        ],
      }),
    ],
    { type: "application/json" },
  );
}

function client(
  previewHtml = "<!doctype html><title>Real preview</title>",
  layoutBlob?: Blob,
): StudioClient & { compile: ReturnType<typeof vi.fn<StudioClient["compile"]>> } {
  const compile = vi.fn<StudioClient["compile"]>(async (document, target) =>
    compiled(document.provenance.revision, target),
  );
  return {
    compile,
    health: vi.fn(async () => true),
    artifact: vi.fn(async (descriptor) =>
      descriptor.kind === "layout"
        ? (layoutBlob ?? layoutSnapshotBlob([]))
        : new Blob([previewHtml], { type: "text/html" }),
    ),
    importOwnedPptx: vi.fn(async () => ({
      ok: false as const,
      tier: "invalid" as const,
      code: "INVALID_PPTX",
      message: "Not used in this test.",
    })),
    inspectTemplate: vi.fn(async () => ({
      ok: false as const,
      tier: "template-bridge" as const,
      code: "MALFORMED_TEMPLATE" as const,
      message: "Not used in this test.",
      diagnostics: [],
    })),
    exportTemplate: vi.fn(async () => ({
      ok: false as const,
      tier: "template-bridge" as const,
      code: "MALFORMED_TEMPLATE" as const,
      message: "Not used in this test.",
      diagnostics: [],
    })),
    templateArtifact: vi.fn(
      async () =>
        new Blob([Uint8Array.from([0x50, 0x4b, 1, 2])], {
          type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        }),
    ),
    generatedTsx: vi.fn(async () => ({ ok: true, code: "", diagnostics: [] })),
    analyzeSourceWriteback: vi.fn(async () => ({
      supported: false as const,
      reason: "NO_SOURCE_MAPPING" as const,
      explanation: "Not used in this test.",
    })),
    previewSourceWriteback: vi.fn(async () => ({
      supported: false as const,
      reason: "NO_SOURCE_MAPPING" as const,
      explanation: "Not used in this test.",
    })),
    applySourceWriteback: vi.fn(async () => ({ applied: false as const, cancelled: true as const })),
  };
}

function stubRect(
  element: HTMLElement,
  box: { readonly left: number; readonly top: number; readonly width: number; readonly height: number },
): void {
  element.getBoundingClientRect = () =>
    ({
      x: box.left,
      y: box.top,
      left: box.left,
      top: box.top,
      right: box.left + box.width,
      bottom: box.top + box.height,
      width: box.width,
      height: box.height,
      toJSON() {
        return this;
      },
    }) as DOMRect;
}

function pointer(target: Element | Document, type: string, clientX: number, clientY: number): void {
  const event = new Event(type, { bubbles: true, cancelable: true });
  Object.defineProperties(event, {
    button: { value: 0 },
    clientX: { value: clientX },
    clientY: { value: clientY },
    pointerId: { value: 1 },
  });
  fireEvent(target, event);
}

function mappedSource(document = studioTestDocument()): SourceMapSpec {
  return {
    schemaVersion: 1,
    format: "pptx-ui-source-map/v1",
    deckRevision: document.provenance.revision,
    sources: {
      "slide-one--header--title": {
        authored: { file: "src/deck.tsx", startLine: 8, startColumn: 4, kind: "primitive", fileHash: "a".repeat(64) },
      },
      "slide-one--metric-revenue--value": {
        authored: { file: "src/deck.tsx", startLine: 12, startColumn: 8, kind: "primitive", fileHash: "a".repeat(64) },
      },
    },
  };
}

function templateInspection(): StudioTemplateInspectSuccess {
  return {
    ok: true,
    tier: "template-bridge",
    message: "PowerPoint template bridge — themes, layouts, and placeholders",
    templateId: "template-1",
    spec: {
      schemaVersion: 1,
      format: "pptx-ui-template/v1",
      templateHash: `sha256:${"a".repeat(64)}`,
      document: { title: "Corporate template", slideCount: 1, sourceBytes: 1024 },
      slideSize: { width: 960, height: 540 },
      theme: { name: "Corporate", colors: { accent1: "#176B68" } },
      fonts: [],
      masters: [{ id: "master-1", name: "Corporate", layoutIds: ["layout-1"] }],
      layouts: [
        {
          id: "layout-1",
          masterId: "master-1",
          name: "Corporate title",
          type: "title",
          background: { kind: "solid", color: "#FFFFFF" },
          placeholderIds: ["placeholder-title", "placeholder-chart"],
          support: "supported",
        },
      ],
      placeholders: [
        {
          id: "placeholder-title",
          masterId: "master-1",
          layoutId: "layout-1",
          name: "Corporate Title",
          type: "title",
          bounds: { x: 40, y: 40, width: 880, height: 100 },
          acceptedContentKinds: ["text"],
          support: "supported",
          required: false,
          maxCharacters: 120,
          sourceIndex: 1,
        },
        {
          id: "placeholder-chart",
          masterId: "master-1",
          layoutId: "layout-1",
          name: "Existing SmartArt",
          type: "chart",
          bounds: { x: 80, y: 180, width: 800, height: 300 },
          acceptedContentKinds: ["chart"],
          support: "metadata-only",
          required: false,
          sourceIndex: 2,
        },
      ],
      diagnostics: [{ code: "UNKNOWN_CONTENT_PRESERVED", severity: "info", message: "Unknown content is preserved." }],
    },
    previewSvg: '<svg xmlns="http://www.w3.org/2000/svg"/>',
    originalUrl: "/api/studio/templates/template-1/original",
    adapter: { package: "@office-kit/pptx", version: "0.30.0" },
  };
}

describe("DeckSpec-backed editor", () => {
  it("emits only the opt-in content-free activation schema", async () => {
    const sink = createMemoryStudioMetricsSink();
    const studioClient = client();
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
        metricsSink={sink}
      />,
    );

    await waitFor(() => expect(sink.events.some((event) => event.name === "compile")).toBe(true));
    const title = screen.getByLabelText("Title");
    await user.clear(title);
    await user.paste("A measured semantic edit");
    await user.tab();
    await waitFor(() => expect(sink.events.some((event) => event.name === "first-patch")).toBe(true));
    expect(sink.events.filter((event) => event.name === "first-patch")).toHaveLength(1);
    for (const event of sink.events) {
      expect(
        Object.keys(event).every((key) =>
          [
            "schemaVersion",
            "name",
            "productVersion",
            "stage",
            "outcome",
            "target",
            "patternId",
            "diagnosticCodeCounts",
          ].includes(key),
        ),
      ).toBe(true);
      expect(JSON.stringify(event)).not.toMatch(/measured semantic edit|slide-one|fnv1a64|file|path|url/iu);
    }
  });

  it("edits through a semantic patch, recompiles, and undoes without a second slide model", async () => {
    const studioClient = client();
    const user = userEvent.setup();
    const repository = createIndexedDbDraftRepository({ indexedDB: new IDBFactory() });
    render(
      <EditorStudio
        draftRepository={repository}
        autosaveDelayMs={0}
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    await waitFor(() => expect(studioClient.compile).toHaveBeenCalled());
    const preview = await screen.findByTitle("A semantic first slide");
    await waitFor(() => expect(preview.getAttribute("srcdoc")).toContain("Real preview"));
    const srcdoc = preview.getAttribute("srcdoc") ?? "";
    const srcStart = srcdoc.trimStart().toLowerCase();
    expect(srcStart.startsWith("<!doctype html") || srcStart.startsWith("<html")).toBe(true);
    expect(srcdoc).not.toContain("<script");
    expect(preview).toHaveAttribute("sandbox", "allow-same-origin");
    expect(preview.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
    expect(preview).not.toHaveAttribute("src");
    const title = screen.getByLabelText("Title");
    await user.clear(title);
    await user.paste("A verified title");
    await user.tab();
    expect(title).toHaveValue("A verified title");
    await waitFor(() =>
      expect(studioClient.compile).toHaveBeenLastCalledWith(
        expect.objectContaining({ data: expect.objectContaining({ "slide-one--header--title": "A verified title" }) }),
        "wide",
        expect.any(Object),
      ),
    );

    await waitFor(async () =>
      expect((await repository.list())[0]?.document.data["slide-one--header--title"]).toBe("A verified title"),
    );
    await user.click(screen.getByRole("button", { name: "Undo last semantic change" }));
    expect(screen.getByLabelText("Title")).toHaveValue("A semantic first slide");
    await waitFor(async () =>
      expect((await repository.list())[0]?.document.data["slide-one--header--title"]).toBe("A semantic first slide"),
    );
  });

  it("does not treat Cmd/Ctrl+Z from editable content or an open modal as a global semantic undo", async () => {
    const studioClient = client();
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );
    const title = screen.getByLabelText("Title");
    await user.clear(title);
    await user.paste("Keep this edit");
    await user.tab();

    const editable = document.createElement("div");
    editable.contentEditable = "true";
    document.body.append(editable);
    fireEvent.keyDown(editable, { key: "z", metaKey: true });
    expect(screen.getByLabelText("Title")).toHaveValue("Keep this edit");
    editable.remove();

    const modal = document.createElement("dialog");
    modal.setAttribute("open", "");
    const modalButton = document.createElement("button");
    modal.append(modalButton);
    document.body.append(modal);
    fireEvent.keyDown(modalButton, { key: "z", ctrlKey: true });
    expect(screen.getByLabelText("Title")).toHaveValue("Keep this edit");
    modal.remove();
  });

  it("keeps the last verified preview visible while the replacement artifact loads", async () => {
    const studioClient = client();
    let artifactCalls = 0;
    let resolveReplacement: ((blob: Blob) => void) | undefined;
    const fetchArtifact = vi.fn(async (descriptor: { readonly kind: string }) => {
      if (descriptor.kind === "layout") return layoutSnapshotBlob([]);
      artifactCalls += 1;
      if (artifactCalls === 1) return new Blob(["<!doctype html><title>Stable preview</title>"], { type: "text/html" });
      return await new Promise<Blob>((resolve) => {
        resolveReplacement = resolve;
      });
    });
    studioClient.artifact = fetchArtifact;
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const preview = await screen.findByTitle("A semantic first slide");
    await waitFor(() => expect(preview.getAttribute("srcdoc")).toContain("Stable preview"));
    const title = screen.getByLabelText("Title");
    await user.clear(title);
    await user.paste("A replacement preview");
    await user.tab();
    await waitFor(() =>
      expect(fetchArtifact.mock.calls.filter(([descriptor]) => descriptor.kind === "html")).toHaveLength(2),
    );

    expect(preview.getAttribute("srcdoc")).toContain("Stable preview");
    expect(screen.getAllByText("Updating preview…").length).toBeGreaterThan(0);
    await act(async () =>
      resolveReplacement?.(new Blob(["<!doctype html><title>Updated preview</title>"], { type: "text/html" })),
    );
    await waitFor(() => expect(preview.getAttribute("srcdoc")).toContain("Updated preview"));
  });

  it("fades the old slide and swaps target geometry only with the new compiled content", async () => {
    const studioClient = client();
    let artifactCalls = 0;
    let resolvePortrait: ((blob: Blob) => void) | undefined;
    const fetchArtifact = vi.fn(async (descriptor: { readonly kind: string }) => {
      if (descriptor.kind === "layout") return layoutSnapshotBlob([]);
      artifactCalls += 1;
      if (artifactCalls === 1) return new Blob(["<!doctype html><title>Wide content</title>"], { type: "text/html" });
      return await new Promise<Blob>((resolve) => {
        resolvePortrait = resolve;
      });
    });
    studioClient.artifact = fetchArtifact;
    const user = userEvent.setup();
    const { container } = render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const preview = await screen.findByTitle("A semantic first slide");
    await waitFor(() => expect(preview.getAttribute("srcdoc")).toContain("Wide content"));
    await user.click(screen.getByRole("combobox", { name: "Slide size" }));
    await user.click(await screen.findByRole("option", { name: /Portrait 9:16/u }));
    await waitFor(() =>
      expect(fetchArtifact.mock.calls.filter(([descriptor]) => descriptor.kind === "html")).toHaveLength(2),
    );

    const studio = container.querySelector<HTMLElement>(".studio");
    const canvas = container.querySelector<HTMLElement>(".slide-canvas");
    expect(studio).toHaveAttribute("data-target", "portrait");
    expect(studio).toHaveAttribute("data-canvas-target", "wide");
    expect(canvas).toHaveClass("is-target-transitioning");
    expect(preview.getAttribute("srcdoc")).toContain("Wide content");

    await act(async () =>
      resolvePortrait?.(new Blob(["<!doctype html><title>Portrait content</title>"], { type: "text/html" })),
    );
    await waitFor(() => expect(studio).toHaveAttribute("data-canvas-target", "portrait"));
    await waitFor(() => expect(canvas).not.toHaveClass("is-target-transitioning"));
    expect(preview.getAttribute("srcdoc")).toContain("Portrait content");
  });

  it("switches target without adding history and shows artifact-backed proof", async () => {
    const studioClient = client();
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );
    await waitFor(() => expect(studioClient.compile).toHaveBeenCalled());
    const documentKey = studioClient.compile.mock.calls.at(-1)?.[2]?.documentKey;
    expect(documentKey).toMatch(/^website_[a-z0-9]+_[a-z0-9]+$/u);
    const preview = await screen.findByTitle("A semantic first slide");
    await waitFor(() => expect(preview.getAttribute("srcdoc")).toContain("Real preview"));

    await user.click(screen.getByRole("combobox", { name: "Slide size" }));
    await user.click(await screen.findByRole("option", { name: /Portrait 9:16/u }));
    await waitFor(() =>
      expect(studioClient.compile).toHaveBeenLastCalledWith(expect.any(Object), "portrait", expect.any(Object)),
    );
    await user.click(screen.getByRole("tab", { name: "Code" }));
    await screen.findByRole("region", { name: "Canonical source" });
    expect(screen.getByRole("tab", { name: "Code" })).toHaveAttribute("aria-selected", "true");
    expect(studioClient.compile.mock.calls.at(-1)?.[2]?.documentKey).toBe(documentKey);
    expect(screen.getByRole("button", { name: "Undo last semantic change" })).toBeDisabled();

    await user.click(screen.getByRole("button", { name: "View compiler proof" }));
    expect(await screen.findByText("Proof from the compiler.")).toBeVisible();
    expect(screen.getByText("No diagnostics for this source revision and target.")).toBeVisible();
    expect(screen.getByRole("button", { name: "Download native .pptx" })).toBeEnabled();
  });

  it("adds a slide as a serialized semantic subtree with a fresh namespace", async () => {
    const studioClient = client();
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );
    await waitFor(() => expect(studioClient.compile).toHaveBeenCalled());

    await user.click(screen.getByRole("button", { name: "Add slide" }));
    expect(screen.getByText("03")).toBeVisible();
    expect(screen.getByLabelText("Title")).toHaveValue("Make the next point unmistakable.");
    expect(screen.getByLabelText("Eyebrow")).toHaveValue("NEW");
  });

  it("keeps destructive slide actions in an accessible, dismissible overflow menu", async () => {
    const studioClient = client();
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );
    await waitFor(() => expect(studioClient.compile).toHaveBeenCalled());

    const trigger = screen.getByRole("button", { name: "Slide actions" });
    await user.click(trigger);
    const menu = screen.getByRole("menu", { name: "Slide actions" });
    expect(menu).toBeVisible();
    expect(screen.getByRole("menuitem", { name: /Duplicate/u })).toBeVisible();
    expect(screen.getByRole("menuitem", { name: /Delete/u })).toBeVisible();

    await user.keyboard("{Escape}");
    expect(screen.queryByRole("menu", { name: "Slide actions" })).not.toBeInTheDocument();
    expect(trigger).toHaveFocus();
  });

  it("gives each editor instance its own compiler scheduling identity", async () => {
    const firstClient = client();
    const first = render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={firstClient}
        compileDelayMs={0}
      />,
    );
    await waitFor(() => expect(firstClient.compile).toHaveBeenCalled());
    const firstKey = firstClient.compile.mock.calls[0]?.[2]?.documentKey;
    first.unmount();

    const secondClient = client();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={secondClient}
        compileDelayMs={0}
      />,
    );
    await waitFor(() => expect(secondClient.compile).toHaveBeenCalled());
    const secondKey = secondClient.compile.mock.calls[0]?.[2]?.documentKey;

    expect(firstKey).toBeTruthy();
    expect(secondKey).toBeTruthy();
    expect(secondKey).not.toBe(firstKey);
  });

  it("imports a PPTX UI-owned file as a clean semantic draft", async () => {
    const studioClient = client();
    const document = studioTestDocument();
    studioClient.importOwnedPptx = vi.fn(async () => ({
      ok: true as const,
      tier: "owned-pptx" as const,
      message: "PPTX UI-owned PPTX — lossless source round trip" as const,
      document,
      target: "portrait" as const,
      revision: document.provenance.revision,
      generator: { package: "pptx-ui/render-pptx", version: "0.0.0-alpha.3" },
      slideCount: 2,
    }));
    const onToast = vi.fn();
    const user = userEvent.setup();
    const view = render(
      <EditorStudio onToast={onToast} initialDocument={document} client={studioClient} compileDelayMs={0} />,
    );
    await waitFor(() => expect(studioClient.compile).toHaveBeenCalled());
    const fileInput = view.container.querySelector<HTMLInputElement>('input[type="file"]');
    expect(fileInput).not.toBeNull();
    await user.upload(
      fileInput!,
      new File(["pptx bytes"], "owned.pptx", {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      }),
    );

    await screen.findByText(/PPTX UI-owned PPTX — lossless source round trip · 2 slides/u);
    expect(onToast).toHaveBeenCalledWith("PPTX UI-owned PPTX — lossless source round trip");
    await waitFor(() =>
      expect(studioClient.compile).toHaveBeenLastCalledWith(document, "portrait", expect.any(Object)),
    );
    expect(screen.getByRole("button", { name: "Undo last semantic change" })).toBeDisabled();
  });

  it("keeps foreign PowerPoint separate, previews explicit mappings, and exports a preserved copy", async () => {
    const studioClient = client();
    studioClient.inspectTemplate = vi.fn(async () => templateInspection());
    studioClient.exportTemplate = vi.fn(async () => ({
      ok: true as const,
      tier: "template-bridge" as const,
      message: "Template bridge export — preserved copy" as const,
      templateId: "template-1",
      artifactUrl: "/api/studio/templates/template-1/artifact",
      originalUrl: "/api/studio/templates/template-1/original",
      report: {
        sourceHash: templateInspection().spec.templateHash,
        outputHash: `sha256:${"b".repeat(64)}`,
        changed: [],
        added: [{ name: "ppt/slides/slide2.xml", afterSha256: "c".repeat(64) }],
        removed: [],
        untouched: [{ name: "customXml/opaque.xml", beforeSha256: "d".repeat(64), afterSha256: "d".repeat(64) }],
      },
      diagnostics: [],
    }));
    const user = userEvent.setup();
    const view = render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );
    await waitFor(() => expect(studioClient.compile).toHaveBeenCalled());
    const inputs = view.container.querySelectorAll<HTMLInputElement>('input[accept^=".pptx,"]');
    expect(inputs).toHaveLength(2);
    await user.upload(
      inputs[1]!,
      new File(["foreign pptx"], "corporate.pptx", {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      }),
    );

    const dialog = await screen.findByRole("dialog", { name: "Use a PowerPoint template" });
    expect(dialog).toHaveTextContent("Made here");
    expect(dialog).toHaveTextContent("Template");
    expect(dialog).toHaveTextContent("Other content");
    expect(dialog).toHaveTextContent("responsive presentation stays editable");
    expect(screen.getByLabelText("Bind Existing SmartArt")).toBeDisabled();
    await user.click(screen.getByRole("button", { name: "Download untouched original" }));
    expect(screen.getByRole("dialog", { name: "Use a PowerPoint template" })).toBeVisible();
    await user.selectOptions(screen.getByLabelText("Bind Corporate Title"), "slide-one--header--title");
    expect(screen.getByRole("img", { name: "Corporate title layout mapping preview" })).toHaveTextContent("Title");
    await user.click(screen.getByRole("button", { name: "Export preserved copy" }));
    await screen.findByText("Template bridge export — preserved copy");
    expect(studioClient.exportTemplate).toHaveBeenCalledWith(
      "template-1",
      expect.objectContaining({
        binding: expect.objectContaining({
          bindings: [
            expect.objectContaining({
              nodeId: "slide-one--header--title",
              placeholderId: "placeholder-title",
              operation: "set-text",
            }),
          ],
        }),
      }),
    );
    expect(screen.getByRole("button", { name: "Download new copy" })).toBeEnabled();
    await user.keyboard("{Escape}");
    expect(screen.queryByRole("dialog")).not.toBeInTheDocument();
    expect(screen.getByRole("button", { name: "More ways to open" })).toHaveFocus();
  });

  it("keeps the studio mounted when target composition rejects a Metric Grid budget", async () => {
    const document = studioMetricGridBudgetDocument();
    expect(() => composeDocumentForTarget(document, "wide")).toThrow(/2–4 metrics/u);
    expect(persistParentIndex(document, "wide").get("slide-one--metric-revenue")?.parentId).toBe(
      "slide-one--metrics--layout-wide",
    );
    expect(persistParentIndex(studioStarterDeckSpec, "portrait").get("studio-metrics--metric-revenue")?.parentId).toBe(
      "studio-metrics--metrics-row-1--layout-portrait",
    );
    render(<EditorStudio onToast={() => undefined} initialDocument={document} client={client()} compileDelayMs={0} />);
    expect(await screen.findByLabelText("Presentation editor")).toBeVisible();
    expect(screen.getByText("A budget-breaking grid")).toBeVisible();
  });

  it("is honest and actionable when the compiler runtime is unavailable", async () => {
    render(<EditorStudio onToast={() => undefined} initialDocument={studioTestDocument()} compileDelayMs={0} />);

    expect(await screen.findByText("Start the local compiler to render and export this deck.")).toBeVisible();
    expect(screen.getByText("pnpm website:dev")).toBeVisible();
    expect(screen.queryByTitle(/preview/u)).not.toBeInTheDocument();
  });

  it("rejects an empty or non-HTML preview artifact instead of showing a blank iframe", async () => {
    const studioClient = client("not html");
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    expect(await screen.findByText("The compiler returned an invalid HTML preview artifact.")).toBeVisible();
    expect(screen.queryByTitle("A semantic first slide")).not.toBeInTheDocument();
  });

  it("keeps the embedded preview inert without changing the downloadable HTML artifact", async () => {
    const studioClient = client(
      '<!doctype html><html><body><button onclick="console.warn(1)">Safe preview</button><script>console.warn("must not run")</script></body></html>',
    );
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const preview = await screen.findByTitle("A semantic first slide");
    await waitFor(() => expect(preview.getAttribute("srcdoc")).toContain("Safe preview"));
    expect(preview.getAttribute("srcdoc")).not.toContain("<script");
    expect(preview.getAttribute("srcdoc")).not.toContain("onclick");
    expect(preview).toHaveAttribute("sandbox", "allow-same-origin");
    expect(preview.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("selects semantic nodes directly from the scriptless compiler canvas and keeps one view-only outline style", async () => {
    const baseDocument = studioTestDocument();
    const retention = serializeDeckSpecSubtree(baseDocument, "slide-one--metric-revenue", {
      rootId: "slide-one--metric-retention",
      text: {
        "slide-one--metric-revenue--value": "96%",
        "slide-one--metric-revenue--label": "Retention",
      },
    });
    const document = applyDeckPatch(
      baseDocument,
      createInsertChildPatch(baseDocument, "slide-one--metrics", retention),
    ).document;
    const previewMarkup =
      '<article class="slide-card" id="preview-slide-one"><div class="slide" style="width:1000px;height:562px"><h1 data-node-id="slide-one--header--title" data-node-type="text"><span>Title</span></h1><section data-node-id="slide-one--metric-revenue" data-node-type="box"></section><strong data-node-id="slide-one--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong><section data-node-id="slide-one--metric-retention" data-node-type="box"></section><strong data-node-id="slide-one--metric-retention--value" data-node-type="text"><span>96%</span></strong></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    const onToast = vi.fn();
    render(<EditorStudio onToast={onToast} initialDocument={document} client={studioClient} compileDelayMs={0} />);

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("data-node-id"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    fireEvent.load(iframe);
    fireEvent.click(iframeDocument.querySelector('[data-node-id="slide-one--header--title"]')!);
    await waitFor(() => expect(screen.getByLabelText("Title").closest("form")).toHaveClass("is-selected"));
    expect(screen.queryByRole("region", { name: "Theme" })).not.toBeInTheDocument();
    expect(screen.queryByRole("region", { name: "Metrics" })).not.toBeInTheDocument();
    expect(iframeDocument.querySelector('[data-node-id="slide-one--header--title"]')).toHaveAttribute(
      "data-pptx-ui-studio-selected",
      "true",
    );

    fireEvent.click(iframeDocument.querySelector('[data-node-id="slide-one--metric-revenue--value"]')!);
    await waitFor(() => expect(screen.getByLabelText("Value").closest("form")).toHaveClass("is-selected"));
    expect(screen.getByRole("heading", { name: "Revenue" })).toBeVisible();
    expect(screen.queryByLabelText("Title")).not.toBeInTheDocument();
    expect(screen.queryByRole("region", { name: "Theme" })).not.toBeInTheDocument();
    expect(iframeDocument.querySelector('[data-node-id="slide-one--metric-revenue"]')).toHaveAttribute(
      "data-pptx-ui-studio-context",
      "true",
    );
    expect(iframeDocument.querySelector(".pptx-ui-drag-handle")).toBeNull();
    const selectedCard = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-revenue"]')!;
    const selectedValue = iframeDocument.querySelector<HTMLElement>(
      '[data-node-id="slide-one--metric-revenue--value"]',
    )!;
    const unselectedCard = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-retention"]')!;
    const unselectedValue = iframeDocument.querySelector<HTMLElement>(
      '[data-node-id="slide-one--metric-retention--value"]',
    )!;
    expect(selectedCard).toHaveAttribute("data-pptx-ui-studio-reorder", "true");
    expect(unselectedCard).toHaveAttribute("data-pptx-ui-studio-reorder", "true");
    expect(selectedCard).not.toHaveAttribute("draggable", "true");
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(selectedCard, { left: 100, top: 60, width: 40, height: 60 });
    stubRect(unselectedCard, { left: 160, top: 60, width: 40, height: 60 });
    stubRect(unselectedValue, { left: 164, top: 64, width: 32, height: 20 });
    const restingShadow = iframeDocument.defaultView?.getComputedStyle(unselectedValue).boxShadow;
    pointer(unselectedValue, "pointerdown", 180, 80);
    pointer(iframeDocument, "pointermove", 168, 80);
    expect(unselectedCard).toHaveAttribute("data-pptx-ui-studio-dragging", "true");
    expect(unselectedCard).toHaveAttribute("data-pptx-ui-studio-selected", "true");
    expect(unselectedValue).toHaveAttribute("data-pptx-ui-studio-lift", "true");
    expect(unselectedValue).not.toHaveAttribute("data-pptx-ui-studio-dragging");
    pointer(iframeDocument, "pointermove", 120, 80);
    expect(unselectedCard.style.transform).toContain("-120px");
    expect(unselectedValue.style.transform).toBe(unselectedCard.style.transform);
    expect(selectedValue.style.transform).toBe(selectedCard.style.transform);
    expect(selectedValue.style.transform).toMatch(/translate\(/u);
    const view = iframeDocument.defaultView;
    const liftedZ = Number.parseFloat(view?.getComputedStyle(unselectedValue).zIndex ?? "");
    const targetZ = Number.parseFloat(view?.getComputedStyle(selectedCard).zIndex ?? "");
    expect(liftedZ).toBeGreaterThan(Number.isFinite(targetZ) ? targetZ : 0);
    expect(view?.getComputedStyle(unselectedValue).boxShadow).toBe(restingShadow);
    expect(selectedCard).toHaveAttribute("data-pptx-ui-studio-drop-target", "true");
    expect(selectedCard.querySelector(".pptx-ui-drop-indicator")).not.toBeNull();
    pointer(iframeDocument, "pointerup", 120, 80);
    await waitFor(() => expect(onToast).toHaveBeenCalledWith("Metric reordered in auto layout."));
    expect(iframeDocument.querySelectorAll("style[data-pptx-ui-studio-selection]")).toHaveLength(1);
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("drags a semantic section gap and recompiles the responsive source", async () => {
    const previewMarkup =
      '<main><article class="slide-card" id="preview-slide-one"><div class="slide" data-node-id="slide-one" style="width:1000px;height:562px"><section data-node-id="slide-one--header"></section><section data-node-id="slide-one--metrics--layout-wide"></section></div></article></main>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    const onToast = vi.fn();
    render(
      <EditorStudio
        onToast={onToast}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("slide-one--metrics--layout-wide"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    fireEvent.load(iframe);
    const handle = await waitFor(() => {
      const item = iframeDocument.querySelector<HTMLElement>(".pptx-ui-gap-handle");
      expect(item).not.toBeNull();
      return item!;
    });
    expect(handle).toHaveAttribute("role", "separator");
    expect(handle).toHaveAttribute("aria-valuenow", "22");
    expect(handle).not.toHaveAttribute("data-hover");
    expect(handle).not.toHaveAttribute("data-dragging");
    expect(handle).not.toHaveAttribute("data-gap-chrome");
    expect(handle.querySelector(".pptx-ui-gap-band")).toHaveAttribute("hidden");
    expect(handle.querySelector(".pptx-ui-gap-label")).toHaveAttribute("hidden");
    fireEvent.mouseEnter(handle);
    expect(handle).toHaveAttribute("data-hover");
    expect(handle).toHaveAttribute("data-gap-chrome", "true");
    expect(handle.querySelector(".pptx-ui-gap-band")).not.toHaveAttribute("hidden");
    expect(handle.querySelector(".pptx-ui-gap-label")).not.toHaveAttribute("hidden");
    expect(handle.querySelector(".pptx-ui-gap-label")).toHaveTextContent("22");
    fireEvent.focus(handle);
    expect(handle).toHaveAttribute("data-focus");
    expect(handle).toHaveAttribute("data-gap-chrome", "true");
    pointer(handle, "pointerdown", 0, 100);
    expect(handle).toHaveAttribute("data-dragging", "true");
    pointer(handle, "pointermove", 0, 112);
    expect(handle).toHaveAttribute("aria-valuenow", "34");
    expect(handle).toHaveAttribute("data-gap-label", "34");
    expect(iframeDocument.querySelector('[data-node-id="slide-one--metrics--layout-wide"]')).toHaveStyle({
      translate: "0 12px",
    });
    pointer(handle, "pointerup", 0, 112);
    expect(handle).not.toHaveAttribute("data-dragging");

    await waitFor(() => expect(onToast).toHaveBeenCalledWith("Section spacing set to 34."));
    await waitFor(() =>
      expect(studioClient.compile).toHaveBeenLastCalledWith(
        expect.objectContaining({
          structure: expect.objectContaining({
            nodes: expect.objectContaining({
              "slide-one": expect.objectContaining({
                props: expect.objectContaining({ style: expect.objectContaining({ gap: 34 }) }),
              }),
            }),
          }),
        }),
        "wide",
        expect.any(Object),
      ),
    );
  });

  it("reveals padding on the selected auto-layout card and commits a semantic padding patch", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-slide-one"><div class="slide" style="width:1000px;height:562px"><section data-node-id="slide-one--metric-revenue" data-node-type="box"></section><strong data-node-id="slide-one--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("slide-one--metric-revenue"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const card = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-revenue"]')!;
    const value = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-revenue--value"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 0, top: 0, width: 1000, height: 562 });
    stubRect(card, { left: 40, top: 40, width: 200, height: 180 });
    stubRect(value, { left: 62, top: 62, width: 156, height: 50 });
    fireEvent.load(iframe);
    expect(iframeDocument.querySelector('[data-measure="padding"]')).toBeNull();
    fireEvent.click(card);
    const handle = await waitFor(() => {
      const item = iframeDocument.querySelector<HTMLElement>('[data-measure="padding"][data-edge="top"]');
      expect(item).not.toBeNull();
      return item!;
    });
    expect(handle.querySelector(".pptx-ui-gap-band")).toHaveAttribute("hidden");
    fireEvent.mouseEnter(handle);
    expect(handle).toHaveAttribute("data-gap-chrome", "true");
    expect(handle.querySelector(".pptx-ui-gap-band")).not.toHaveAttribute("hidden");
    pointer(handle, "pointerdown", 0, 62);
    pointer(handle, "pointermove", 0, 50);
    pointer(handle, "pointerup", 0, 50);
    await waitFor(() =>
      expect(studioClient.compile).toHaveBeenLastCalledWith(
        expect.objectContaining({
          structure: expect.objectContaining({
            nodes: expect.objectContaining({
              "slide-one--metric-revenue": expect.objectContaining({
                props: expect.objectContaining({ style: expect.objectContaining({ padding: expect.any(Array) }) }),
              }),
            }),
          }),
        }),
        "wide",
        expect.any(Object),
      ),
    );
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("cancels an in-flight card lift when the overlay reconnects", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-slide-one"><div class="slide" style="width:1000px;height:562px"><section data-node-id="slide-one--metric-revenue" data-node-type="box"></section><strong data-node-id="slide-one--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong><section data-node-id="slide-one--metric-retention" data-node-type="box"></section></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );
    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("data-node-id"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    fireEvent.load(iframe);
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const card = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-revenue"]')!;
    const value = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-revenue--value"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(card, { left: 100, top: 60, width: 40, height: 60 });
    stubRect(value, { left: 104, top: 64, width: 32, height: 20 });
    pointer(value, "pointerdown", 120, 74);
    pointer(iframeDocument, "pointermove", 140, 74);
    expect(card).toHaveAttribute("data-pptx-ui-studio-dragging", "true");
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    fireEvent.load(iframe);
    expect(iframeDocument.querySelector("[data-pptx-ui-studio-dragging]")).toBeNull();
    expect(iframeDocument.querySelector("[data-pptx-ui-studio-lift]")).toBeNull();
    expect(iframeDocument.querySelector('[data-node-id="slide-one--metric-revenue"]')).not.toHaveStyle({
      transform: expect.stringContaining("translate"),
    });
  });

  it("refuses an in-flow header place from flattened title drag", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-slide-one"><div class="slide" data-node-id="slide-one" style="width:1000px;height:562px"><section data-node-id="slide-one--header" data-node-type="box"></section><h1 data-node-id="slide-one--header--title" data-node-type="text"><span>Title</span></h1><p data-node-id="slide-one--header--eyebrow" data-node-type="text"><span>Eyebrow</span></p></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("slide-one--header--title"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const header = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--header"]')!;
    const title = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--header--title"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(header, { left: 100, top: 60, width: 80, height: 40 });
    stubRect(title, { left: 104, top: 64, width: 32, height: 16 });
    fireEvent.load(iframe);
    const compiles = studioClient.compile.mock.calls.length;

    pointer(title, "pointerdown", 120, 72);
    pointer(iframeDocument, "pointermove", 160, 92);
    expect(title.style.transform).not.toMatch(/translate\(/u);
    pointer(iframeDocument, "pointerup", 160, 92);

    await act(async () => {
      await Promise.resolve();
    });
    expect(studioClient.compile.mock.calls.length).toBe(compiles);
    const latest = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
    expect(latest.structure.nodes["slide-one--header"]?.props.style).not.toEqual(
      expect.objectContaining({ position: "absolute" }),
    );
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("moves an already-placed header from flattened child text and keeps left/top after compose", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-slide-one"><div class="slide" data-node-id="slide-one" style="width:1000px;height:562px"><section data-node-id="slide-one--header" data-node-type="box"></section><h1 data-node-id="slide-one--header--title" data-node-type="text"><span>Title</span></h1><p data-node-id="slide-one--header--eyebrow" data-node-type="text"><span>Eyebrow</span></p></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    const seeded = withPlacedStyle(studioTestDocument(), "slide-one--header", {
      position: "absolute",
      left: 40,
      top: 20,
      width: 160,
      height: 80,
    });
    render(
      <EditorStudio onToast={() => undefined} initialDocument={seeded} client={studioClient} compileDelayMs={0} />,
    );

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("slide-one--header--title"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const header = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--header"]')!;
    const title = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--header--title"]')!;
    const eyebrow = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--header--eyebrow"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(header, { left: 100, top: 60, width: 80, height: 40 });
    stubRect(title, { left: 104, top: 64, width: 32, height: 16 });
    stubRect(eyebrow, { left: 104, top: 82, width: 48, height: 12 });
    fireEvent.load(iframe);

    pointer(title, "pointerdown", 120, 72);
    pointer(iframeDocument, "pointermove", 160, 92);
    expect(title.style.transform).toMatch(/translate\(/u);
    expect(header.style.transform).toBe(title.style.transform);
    expect(eyebrow.style.transform).toBe(title.style.transform);
    pointer(iframeDocument, "pointerup", 160, 92);

    await waitFor(() => {
      const patched = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
      expect(patched.structure.nodes["slide-one--header"]?.props.style).toEqual(
        expect.objectContaining({
          position: "absolute",
          left: 120,
          top: 80,
          width: 160,
          height: 80,
        }),
      );
      const composed = composeDocumentForTarget(patched, "wide").compiledDocument;
      expect(composed.structure.nodes["slide-one--header"]?.props.style).toEqual(
        expect.objectContaining({
          position: "absolute",
          left: 120,
          top: 80,
          width: 160,
          height: 80,
        }),
      );
    });
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("does not place an in-flow metric card from an off-axis drag", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-slide-one"><div class="slide" data-node-id="slide-one" style="width:1000px;height:562px"><section data-node-id="slide-one--metrics" data-node-type="box"></section><section data-node-id="slide-one--metric-revenue" data-node-type="box"></section><strong data-node-id="slide-one--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("slide-one--metric-revenue--value"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const card = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-revenue"]')!;
    const value = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-revenue--value"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(card, { left: 100, top: 60, width: 40, height: 60 });
    stubRect(value, { left: 104, top: 64, width: 32, height: 20 });
    fireEvent.load(iframe);
    const compiles = studioClient.compile.mock.calls.length;

    pointer(value, "pointerdown", 120, 74);
    pointer(iframeDocument, "pointermove", 160, 110);
    expect(card.style.transform).not.toMatch(/translate\(/u);
    pointer(iframeDocument, "pointerup", 160, 110);

    await act(async () => {
      await Promise.resolve();
    });
    expect(studioClient.compile.mock.calls.length).toBe(compiles);
    const latest = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
    expect(latest.structure.nodes["slide-one--metric-revenue"]?.props.style).not.toEqual(
      expect.objectContaining({ position: "absolute" }),
    );
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
  });

  it("commits an already-placed metric-card move from flattened value text through compile", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-slide-one"><div class="slide" data-node-id="slide-one" style="width:1000px;height:562px"><section data-node-id="slide-one--metrics" data-node-type="box"></section><section data-node-id="slide-one--metric-revenue" data-node-type="box"></section><strong data-node-id="slide-one--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    const seeded = withPlacedStyle(studioTestDocument(), "slide-one--metric-revenue", {
      position: "absolute",
      left: 40,
      top: 20,
      width: 80,
      height: 120,
    });
    render(
      <EditorStudio onToast={() => undefined} initialDocument={seeded} client={studioClient} compileDelayMs={0} />,
    );

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("slide-one--metric-revenue--value"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const metrics = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metrics"]')!;
    const card = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-revenue"]')!;
    const value = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--metric-revenue--value"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(metrics, { left: 100, top: 60, width: 200, height: 180 });
    stubRect(card, { left: 100, top: 60, width: 40, height: 60 });
    stubRect(value, { left: 104, top: 64, width: 32, height: 20 });
    fireEvent.load(iframe);

    pointer(value, "pointerdown", 120, 74);
    pointer(iframeDocument, "pointermove", 160, 110);
    expect(card.style.transform).toMatch(/translate\(/u);
    expect(value.style.transform).toBe(card.style.transform);
    pointer(iframeDocument, "pointerup", 160, 110);

    await waitFor(() => {
      const patched = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
      expect(patched.structure.nodes["slide-one--metric-revenue"]?.props.style).toEqual(
        expect.objectContaining({
          position: "absolute",
          left: 80,
          top: 72,
          width: 80,
          height: 120,
        }),
      );
      const composed = composeDocumentForTarget(patched, "wide").compiledDocument;
      expect(composed.structure.nodes["slide-one--metric-revenue"]?.props.style).toEqual(
        expect.objectContaining({
          position: "absolute",
          left: 80,
          top: 72,
          width: 80,
          height: 120,
        }),
      );
    });
    expect(await screen.findByRole("button", { name: "Return to flow" })).toBeDisabled();
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("places a metric card relative to the composed portrait parent, not the wide wrapper", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-studio-metrics"><div class="slide" data-node-id="studio-metrics" style="width:1000px;height:562px"><section data-node-id="studio-metrics--metrics--layout-portrait"></section><section data-node-id="studio-metrics--metrics-row-1--layout-portrait"></section><section data-node-id="studio-metrics--metric-revenue" data-node-type="box"></section><strong data-node-id="studio-metrics--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    const user = userEvent.setup();
    const seeded = withPlacedStyle(studioStarterDeckSpec, "studio-metrics--metric-revenue", {
      position: "absolute",
      left: 20,
      top: 20,
      width: 80,
      height: 120,
    });
    render(
      <EditorStudio onToast={() => undefined} initialDocument={seeded} client={studioClient} compileDelayMs={0} />,
    );

    const iframe = (await screen.findByTitle(
      "A responsive source with native PowerPoint output.",
    )) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("studio-metrics--metric-revenue"));
    await user.click(screen.getByRole("combobox", { name: "Slide size" }));
    await user.click(await screen.findByRole("option", { name: /Portrait 9:16/u }));
    await waitFor(() =>
      expect(studioClient.compile).toHaveBeenLastCalledWith(expect.any(Object), "portrait", expect.any(Object)),
    );
    expect(
      composeDocumentForTarget(studioStarterDeckSpec, "portrait").compiledDocument.structure.nodes[
        "studio-metrics--metric-revenue"
      ],
    ).toBeDefined();
    expect(
      parentIndex(composeDocumentForTarget(studioStarterDeckSpec, "portrait").compiledDocument).get(
        "studio-metrics--metric-revenue",
      )?.parentId,
    ).toBe("studio-metrics--metrics-row-1--layout-portrait");

    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const row = iframeDocument.querySelector<HTMLElement>(
      '[data-node-id="studio-metrics--metrics-row-1--layout-portrait"]',
    )!;
    const card = iframeDocument.querySelector<HTMLElement>('[data-node-id="studio-metrics--metric-revenue"]')!;
    const value = iframeDocument.querySelector<HTMLElement>('[data-node-id="studio-metrics--metric-revenue--value"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(row, { left: 100, top: 80, width: 200, height: 180 });
    stubRect(card, { left: 100, top: 80, width: 40, height: 60 });
    stubRect(value, { left: 104, top: 84, width: 32, height: 20 });
    fireEvent.load(iframe);

    pointer(value, "pointerdown", 120, 94);
    pointer(iframeDocument, "pointermove", 160, 130);
    expect(card.style.transform).toMatch(/translate\(/u);
    expect(value.style.transform).toBe(card.style.transform);
    pointer(iframeDocument, "pointerup", 160, 130);

    await waitFor(() => {
      const patched = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
      expect(patched.structure.nodes["studio-metrics--metric-revenue"]?.props.style).toEqual(
        expect.objectContaining({
          position: "absolute",
          left: 80,
          top: 72,
          width: 80,
          height: 120,
        }),
      );
      const composed = composeDocumentForTarget(patched, "portrait").compiledDocument;
      expect(composed.structure.nodes["studio-metrics--metric-revenue"]?.props.style).toEqual(
        expect.objectContaining({
          position: "absolute",
          left: 80,
          top: 72,
        }),
      );
    });
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("does not show selection resize handles on an in-flow title", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-slide-one"><div class="slide" data-node-id="slide-one" style="width:1000px;height:562px"><section data-node-id="slide-one--header" data-node-type="box"></section><h1 data-node-id="slide-one--header--title" data-node-type="text"><span>Title</span></h1></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("slide-one--header--title"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const title = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--header--title"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(title, { left: 100, top: 60, width: 80, height: 40 });
    fireEvent.load(iframe);
    fireEvent.click(title);
    await waitFor(() => expect(title).toHaveAttribute("data-pptx-ui-studio-selected", "true"));
    expect(iframeDocument.querySelector(".pptx-ui-resize-handle")).toBeNull();
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
  });

  it("shows selection resize handles on an already-placed title and commits width/height from a scaled slide", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-slide-one"><div class="slide" data-node-id="slide-one" style="width:1000px;height:562px"><section data-node-id="slide-one--header" data-node-type="box"></section><h1 data-node-id="slide-one--header--title" data-node-type="text"><span>Title</span></h1></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    const seeded = withPlacedStyle(studioTestDocument(), "slide-one--header--title", {
      position: "absolute",
      left: 0,
      top: 0,
      width: 160,
      height: 80,
    });
    render(
      <EditorStudio onToast={() => undefined} initialDocument={seeded} client={studioClient} compileDelayMs={0} />,
    );

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("slide-one--header--title"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const header = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--header"]')!;
    const title = iframeDocument.querySelector<HTMLElement>('[data-node-id="slide-one--header--title"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(header, { left: 100, top: 60, width: 200, height: 200 });
    stubRect(title, { left: 100, top: 60, width: 80, height: 40 });
    fireEvent.load(iframe);
    fireEvent.click(title);

    const handle = await waitFor(() => {
      const item = iframeDocument.querySelector<HTMLElement>('.pptx-ui-resize-handle[data-anchor="se"]');
      expect(item).not.toBeNull();
      return item!;
    });
    expect(iframeDocument.querySelectorAll(".pptx-ui-resize-handle").length).toBeGreaterThanOrEqual(4);
    expect(handle).toHaveAttribute("aria-label", "Resize from the bottom-right");
    pointer(handle, "pointerdown", 180, 100);
    pointer(handle, "pointermove", 200, 116);
    pointer(handle, "pointerup", 200, 116);

    await waitFor(() => {
      const patched = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
      expect(patched.structure.nodes["slide-one--header--title"]?.props.style).toEqual(
        expect.objectContaining({
          position: "absolute",
          left: 0,
          top: 0,
          width: 200,
          height: 112,
        }),
      );
      const composed = composeDocumentForTarget(patched, "wide").compiledDocument;
      expect(composed.structure.nodes["slide-one--header--title"]?.props.style).toEqual(
        expect.objectContaining({
          left: 0,
          top: 0,
          width: 200,
          height: 112,
        }),
      );
    });
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("does not offer Metric Grid padding handles and keeps authored slide gap after compose", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-studio-metrics"><div class="slide" data-node-id="studio-metrics" style="width:1000px;height:562px"><section data-node-id="studio-metrics--header"></section><section data-node-id="studio-metrics--metrics--layout-wide" data-role="pptx-ui.pattern/metric-grid@1"></section><section data-node-id="studio-metrics--metric-revenue" data-node-type="box"></section><strong data-node-id="studio-metrics--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong></div></article>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioStarterDeckSpec}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const iframe = (await screen.findByTitle(
      "A responsive source with native PowerPoint output.",
    )) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("studio-metrics--metrics--layout-wide"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const card = iframeDocument.querySelector<HTMLElement>('[data-node-id="studio-metrics--metric-revenue"]')!;
    const value = iframeDocument.querySelector<HTMLElement>('[data-node-id="studio-metrics--metric-revenue--value"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 0, top: 0, width: 1000, height: 562 });
    stubRect(card, { left: 40, top: 160, width: 200, height: 180 });
    stubRect(value, { left: 62, top: 182, width: 156, height: 50 });
    fireEvent.load(iframe);

    expect(iframeDocument.querySelector('[data-section-gap="true"]')).not.toBeNull();
    fireEvent.click(value, { clientX: 140, clientY: 200 });
    await waitFor(() =>
      expect(iframeDocument.querySelector('[data-node-id="studio-metrics--metric-revenue--value"]')).toHaveAttribute(
        "data-pptx-ui-studio-selected",
        "true",
      ),
    );
    expect(iframeDocument.querySelector('[data-node-id="studio-metrics--metric-revenue"]')).toHaveAttribute(
      "data-pptx-ui-studio-context",
      "true",
    );
    expect(iframeDocument.querySelector('[data-measure="padding"]')).toBeNull();
    expect(iframeDocument.querySelector(".pptx-ui-gap-handle:not([data-section-gap])")).toBeNull();

    const handle = iframeDocument.querySelector<HTMLElement>('[data-section-gap="true"]')!;
    pointer(handle, "pointerdown", 0, 100);
    pointer(handle, "pointermove", 0, 112);
    pointer(handle, "pointerup", 0, 112);
    await waitFor(() => {
      const patched = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
      expect(patched.structure.nodes["studio-metrics"]?.props.style).toEqual(expect.objectContaining({ gap: 40 }));
      const composed = composeDocumentForTarget(patched, "wide").compiledDocument;
      expect(composed.structure.nodes["studio-metrics"]?.props.style).toEqual(expect.objectContaining({ gap: 40 }));
    });
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("edits canvas text inline from a scriptless iframe and ignores cancel or unchanged blur", async () => {
    const previewMarkup = '<h1 data-node-id="slide-one--header--title" data-node-type="text"><span>Title</span></h1>';
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("data-node-id"));
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    fireEvent.load(iframe);

    const textNode = iframeDocument.querySelector<HTMLElement>('[data-node-type="text"]')!;
    fireEvent.dblClick(textNode);
    const host = textNode.querySelector<HTMLElement>("span")!;
    expect(host.getAttribute("contenteditable")).toMatch(/true|plaintext-only/u);
    expect(textNode).toHaveAttribute("data-pptx-ui-studio-editing", "true");

    host.textContent = "Canvas title";
    fireEvent.keyDown(host, { key: "Enter" });
    expect(host).toHaveTextContent("Canvas title");
    expect(textNode).toHaveAttribute("data-pptx-ui-studio-selected", "true");
    expect(textNode).not.toHaveAttribute("data-pptx-ui-studio-editing");
    await waitFor(() =>
      expect(studioClient.compile).toHaveBeenLastCalledWith(
        expect.objectContaining({ data: expect.objectContaining({ "slide-one--header--title": "Canvas title" }) }),
        "wide",
        expect.any(Object),
      ),
    );
    const afterCommit = studioClient.compile.mock.calls.length;

    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML =
      '<h1 data-node-id="slide-one--header--title" data-node-type="text"><span>Canvas title</span></h1>';
    fireEvent.load(iframe);
    const edited = iframeDocument.querySelector<HTMLElement>('[data-node-type="text"]')!;
    expect(edited).toHaveAttribute("data-pptx-ui-studio-selected", "true");
    fireEvent.dblClick(edited);
    const cancelHost = edited.querySelector<HTMLElement>("span")!;
    expect(cancelHost.getAttribute("contenteditable")).toMatch(/true|plaintext-only/u);
    cancelHost.textContent = "Would cancel";
    fireEvent.keyDown(cancelHost, { key: "Escape" });
    expect(cancelHost).toHaveTextContent("Canvas title");
    expect(["true", "plaintext-only"]).not.toContain(cancelHost.getAttribute("contenteditable"));
    expect(studioClient.compile.mock.calls.length).toBe(afterCommit);

    fireEvent.dblClick(edited);
    const blurHost = edited.querySelector<HTMLElement>("span")!;
    fireEvent.blur(blurHost);
    expect(studioClient.compile.mock.calls.length).toBe(afterCommit);
    expect(iframe).toHaveAttribute("sandbox", "allow-same-origin");
    expect(iframe.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  });

  it("checks a literal capability once, previews a hash-bound diff, cancels safely, then applies explicitly", async () => {
    const document = studioTestDocument();
    const studioClient = client();
    studioClient.analyzeSourceWriteback = vi.fn(async () => ({
      supported: true as const,
      file: "src/deck.tsx",
      fileHash: "a".repeat(64),
      edits: [],
      explanation: "One literal source edit can be previewed safely.",
    }));
    studioClient.previewSourceWriteback = vi.fn(async () => ({
      supported: true as const,
      file: "src/deck.tsx",
      fileHash: "a".repeat(64),
      edits: [],
      explanation: "Safe.",
      token: "0123456789abcdef",
      diff: "--- a/src/deck.tsx\n+++ b/src/deck.tsx\n-Before\n+After\n",
    }));
    studioClient.applySourceWriteback = vi.fn(async (_token, confirmed) =>
      confirmed
        ? { applied: true as const, fileHash: "b".repeat(64) }
        : { applied: false as const, cancelled: true as const },
    );
    const onToast = vi.fn();
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={onToast}
        initialDocument={document}
        sourceMap={mappedSource(document)}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const title = screen.getByLabelText("Title");
    await user.click(title);
    await screen.findByText(/Can write back to/u);
    expect(studioClient.analyzeSourceWriteback).toHaveBeenCalledTimes(1);
    await user.clear(title);
    await user.paste("After");
    await user.tab();
    await waitFor(() => expect(studioClient.analyzeSourceWriteback).toHaveBeenCalledTimes(2));
    const previewButton = screen.getByRole("button", { name: "Preview source diff" });
    await waitFor(() => expect(previewButton).toBeEnabled());
    await user.click(previewButton);
    expect(await screen.findByRole("dialog", { name: "Apply source diff?" })).toHaveTextContent("-Before");
    expect(screen.getByRole("button", { name: "Cancel, keep edit" })).toHaveFocus();
    await user.click(screen.getByRole("button", { name: "Cancel, keep edit" }));
    await waitFor(() => expect(screen.queryByRole("dialog", { name: "Apply source diff?" })).not.toBeInTheDocument());
    expect(studioClient.applySourceWriteback).toHaveBeenLastCalledWith("0123456789abcdef", false);
    expect(previewButton).toHaveFocus();

    await user.click(previewButton);
    await user.click(await screen.findByRole("button", { name: "Apply displayed diff" }));
    await waitFor(() => expect(studioClient.applySourceWriteback).toHaveBeenLastCalledWith("0123456789abcdef", true));
    expect(onToast).toHaveBeenCalledWith(expect.stringMatching(/^Source applied\./u));
    expect(screen.getByLabelText("Title")).toHaveValue("After");
  });

  it("invalidates a source diff modal when the semantic revision changes", async () => {
    const document = studioTestDocument();
    const studioClient = client();
    studioClient.analyzeSourceWriteback = vi.fn(async () => ({
      supported: true as const,
      file: "src/deck.tsx",
      fileHash: "a".repeat(64),
      edits: [],
      explanation: "Safe.",
    }));
    studioClient.previewSourceWriteback = vi.fn(async () => ({
      supported: true as const,
      file: "src/deck.tsx",
      fileHash: "a".repeat(64),
      edits: [],
      explanation: "Safe.",
      token: "0123456789abcdef",
      diff: "--- a/src/deck.tsx\n+++ b/src/deck.tsx\n",
    }));
    studioClient.applySourceWriteback = vi.fn(async () => ({ applied: true as const, fileHash: "b".repeat(64) }));
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={document}
        sourceMap={mappedSource(document)}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const title = screen.getByLabelText("Title");
    await user.click(title);
    await screen.findByText(/Can write back to/u);
    await user.clear(title);
    await user.paste("Pending source edit");
    await user.tab();
    const previewButton = screen.getByRole("button", { name: "Preview source diff" });
    await waitFor(() => expect(previewButton).toBeEnabled());
    await user.click(previewButton);
    expect(await screen.findByRole("dialog", { name: "Apply source diff?" })).toBeVisible();

    fireEvent.click(screen.getByRole("button", { name: "Undo last semantic change" }));
    await waitFor(() => expect(screen.queryByRole("dialog", { name: "Apply source diff?" })).not.toBeInTheDocument());
    expect(studioClient.applySourceWriteback).not.toHaveBeenCalled();
    expect(screen.getByLabelText("Title")).toHaveValue("A semantic first slide");
  });

  it("names unsupported source expressions without blocking generated TSX or DeckSpec", async () => {
    const document = studioTestDocument();
    const studioClient = client();
    studioClient.analyzeSourceWriteback = vi.fn(async () => ({
      supported: false as const,
      reason: "NON_LITERAL" as const,
      explanation: "The selected JSX child is computed.",
    }));
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={document}
        sourceMap={mappedSource(document)}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    await user.click(screen.getByLabelText("Title"));
    expect(await screen.findByText(/Generated TSX only —/u)).toHaveTextContent("NON_LITERAL");
    await user.click(screen.getByRole("tab", { name: "Code" }));
    await user.click(await screen.findByRole("button", { name: "React" }));
    expect(screen.getByLabelText("Generated React source")).toHaveTextContent('from "@pptx-ui/core/jsx"');
    expect(screen.getByRole("button", { name: "Data" })).toBeEnabled();
  });

  it.each([
    ["STALE_SOURCE", "Source changed after diff analysis."],
    ["VALIDATION_FAILED", "Source validation failed; the original file was preserved."],
  ] as const)("surfaces %s after confirmation while preserving the semantic edit", async (reason, explanation) => {
    const document = studioTestDocument();
    const studioClient = client();
    studioClient.analyzeSourceWriteback = vi.fn(async () => ({
      supported: true as const,
      file: "src/deck.tsx",
      fileHash: "a".repeat(64),
      edits: [],
      explanation: "Safe.",
    }));
    studioClient.previewSourceWriteback = vi.fn(async () => ({
      supported: true as const,
      file: "src/deck.tsx",
      fileHash: "a".repeat(64),
      edits: [],
      explanation: "Safe.",
      token: "0123456789abcdef",
      diff: "--- a/src/deck.tsx\n+++ b/src/deck.tsx\n",
    }));
    studioClient.applySourceWriteback = vi.fn(async () => ({ applied: false as const, reason, explanation }));
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={document}
        sourceMap={mappedSource(document)}
        client={studioClient}
        compileDelayMs={0}
      />,
    );

    const title = screen.getByLabelText("Title");
    await user.click(title);
    await screen.findByText(/Can write back to/u);
    await user.clear(title);
    await user.paste("Semantic edit survives");
    await user.tab();
    const previewButton = screen.getByRole("button", { name: "Preview source diff" });
    await waitFor(() => expect(previewButton).toBeEnabled());
    await user.click(previewButton);
    await user.click(await screen.findByRole("button", { name: "Apply displayed diff" }));
    expect(await screen.findByText(new RegExp(reason, "u"))).toBeVisible();
    expect(screen.getByLabelText("Title")).toHaveValue("Semantic edit survives");
  });

  it("previews DeckSpec import, keeps the current draft on cancel, and opens a confirmed import with fresh history", async () => {
    const studioClient = client();
    const user = userEvent.setup();
    const original = studioTestDocument();
    const imported = structuredClone(original);
    const view = render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={original}
        client={studioClient}
        compileDelayMs={0}
        autosaveDelayMs={0}
      />,
    );
    await waitFor(() => expect(studioClient.compile).toHaveBeenCalled());
    const input = view.container.querySelector<HTMLInputElement>('input[accept*=".json"]');
    expect(input).not.toBeNull();

    await user.upload(
      input!,
      new File([serializeDeckSpec(imported)], "recovery.pptx-ui.json", { type: "application/json" }),
    );
    const dialog = await screen.findByRole("dialog", { name: "Open presentation source?" });
    expect(dialog).toHaveTextContent("2 slides");
    expect(dialog).toHaveTextContent(original.provenance.revision);
    expect(screen.getByLabelText("Title")).toHaveValue("A semantic first slide");
    await user.click(screen.getByRole("button", { name: "Keep current draft" }));
    expect(screen.queryByRole("dialog")).not.toBeInTheDocument();
    expect(screen.getByLabelText("Title")).toHaveValue("A semantic first slide");

    await user.upload(
      input!,
      new File([serializeDeckSpec(imported)], "recovery.pptx-ui.json", { type: "application/json" }),
    );
    await user.click(await screen.findByRole("button", { name: "Open as new draft" }));
    expect(
      await screen.findByText(new RegExp(`Presentation source opened · revision ${original.provenance.revision}`, "u")),
    ).toBeVisible();
    expect(screen.getByRole("button", { name: "Undo last semantic change" })).toBeDisabled();
  });

  it("autosaves a semantic edit and offers explicit recovery after a reload", async () => {
    const repository = createIndexedDbDraftRepository({
      indexedDB: new IDBFactory(),
      databaseName: `editor-recovery-${crypto.randomUUID()}`,
    });
    const studioClient = client();
    const user = userEvent.setup();
    const first = render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={studioClient}
        compileDelayMs={0}
        draftRepository={repository}
        autosaveDelayMs={0}
      />,
    );
    await waitFor(() => expect(studioClient.compile).toHaveBeenCalled());
    const title = screen.getByLabelText("Title");
    await user.clear(title);
    await user.paste("Recovered after reload");
    await user.tab();
    await screen.findByRole("button", { name: "Saved" });
    await waitFor(async () =>
      expect((await repository.list())[0]?.document.data["slide-one--header--title"]).toBe("Recovered after reload"),
    );
    first.unmount();

    const reloadedClient = client();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioTestDocument()}
        client={reloadedClient}
        compileDelayMs={0}
        draftRepository={repository}
        autosaveDelayMs={0}
      />,
    );
    const draftsButton = await screen.findByRole("button", { name: "Drafts" });
    expect(screen.getByLabelText("Title")).toHaveValue("A semantic first slide");
    await user.click(draftsButton);
    await user.click(await screen.findByRole("button", { name: /Board update/u }));
    await waitFor(() => expect(screen.getByLabelText("Title")).toHaveValue("Recovered after reload"));
    expect(screen.getByRole("button", { name: "Undo last semantic change" })).toBeDisabled();
  });

  it("reloads a draft with a placed card unchanged and still movable, and refuses in-flow sibling place", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-studio-metrics"><div class="slide" data-node-id="studio-metrics" style="width:1000px;height:562px"><section data-node-id="studio-metrics--metric-revenue" data-node-type="box"></section><strong data-node-id="studio-metrics--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong><section data-node-id="studio-metrics--metric-retention" data-node-type="box"></section><strong data-node-id="studio-metrics--metric-retention--value" data-node-type="text"><span>96%</span></strong></div></article>';
    const placed = withPlacedStyle(studioStarterDeckSpec, "studio-metrics--metric-revenue", {
      position: "absolute",
      left: 48,
      top: 80,
      width: 120,
      height: 80,
    });
    const repository = createIndexedDbDraftRepository({
      indexedDB: new IDBFactory(),
      databaseName: `placed-draft-${crypto.randomUUID()}`,
    });
    await repository.put(
      createStudioDraft({ id: "placed_card", name: "Placed card", target: "wide", document: placed }),
    );
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioStarterDeckSpec}
        client={studioClient}
        compileDelayMs={0}
        draftRepository={repository}
        autosaveDelayMs={0}
      />,
    );
    await user.click(await screen.findByRole("button", { name: "Drafts" }));
    await user.click(await screen.findByRole("button", { name: /Placed card/u }));
    await waitFor(() => {
      const restored = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
      expect(restored.structure.nodes["studio-metrics--metric-revenue"]?.props.style).toEqual(
        expect.objectContaining({
          position: "absolute",
          left: 48,
          top: 80,
        }),
      );
    });
    const iframe = (await screen.findByTitle(
      "A responsive source with native PowerPoint output.",
    )) as HTMLIFrameElement;
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    const slide = iframeDocument.querySelector<HTMLElement>(".slide")!;
    const placedCard = iframeDocument.querySelector<HTMLElement>('[data-node-id="studio-metrics--metric-revenue"]')!;
    const sibling = iframeDocument.querySelector<HTMLElement>('[data-node-id="studio-metrics--metric-retention"]')!;
    Object.defineProperty(slide, "offsetWidth", { configurable: true, value: 1000 });
    Object.defineProperty(slide, "offsetHeight", { configurable: true, value: 562 });
    stubRect(slide, { left: 80, top: 40, width: 500, height: 281 });
    stubRect(placedCard, { left: 100, top: 60, width: 40, height: 60 });
    stubRect(sibling, { left: 180, top: 60, width: 40, height: 60 });
    fireEvent.load(iframe);
    const afterRestore = studioClient.compile.mock.calls.length;
    pointer(sibling, "pointerdown", 200, 90);
    pointer(iframeDocument, "pointermove", 200, 140);
    pointer(iframeDocument, "pointerup", 200, 140);
    await act(async () => {
      await Promise.resolve();
    });
    expect(studioClient.compile.mock.calls.length).toBe(afterRestore);
    pointer(placedCard, "pointerdown", 120, 90);
    pointer(iframeDocument, "pointermove", 160, 120);
    pointer(iframeDocument, "pointerup", 160, 120);
    await waitFor(() => {
      const moved = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
      expect(moved.structure.nodes["studio-metrics--metric-revenue"]?.props.style).toEqual(
        expect.objectContaining({
          position: "absolute",
        }),
      );
      expect(moved.structure.nodes["studio-metrics--metric-revenue"]?.props.style).not.toEqual(
        expect.objectContaining({ left: 48, top: 80 }),
      );
    });
  });

  it("announces portrait composition and warns when a placed card overflows even with allowOutside", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-studio-metrics"><div class="slide" data-node-id="studio-metrics" style="width:540px;height:960px"><section data-node-id="studio-metrics--metric-revenue" data-node-type="box"></section></div></article>';
    const seeded = withPlacedStyle(studioStarterDeckSpec, "studio-metrics--metric-revenue", {
      position: "absolute",
      left: 700,
      top: 80,
      width: 120,
      height: 80,
      allowOutside: true,
    });
    const studioClient = client(
      `<!doctype html><html><head></head><body>${previewMarkup}</body></html>`,
      layoutSnapshotBlob([{ id: "studio-metrics--metric-revenue", x: 700, y: 80, width: 120, height: 80 }], {
        width: 540,
        height: 960,
      }),
    );
    const user = userEvent.setup();
    render(
      <EditorStudio onToast={() => undefined} initialDocument={seeded} client={studioClient} compileDelayMs={0} />,
    );
    await waitFor(() => expect(studioClient.compile).toHaveBeenCalled());
    await user.click(screen.getByRole("combobox", { name: "Slide size" }));
    await user.click(await screen.findByRole("option", { name: /Portrait 9:16/u }));
    expect(await screen.findByText(/Composing Portrait 9:16/u)).toBeInTheDocument();
    expect(await screen.findByText(/Portrait recomposed/u)).toBeInTheDocument();
    expect(screen.getByRole("button", { name: "Keep placed" })).toBeVisible();
    await user.click(screen.getByRole("button", { name: "Keep placed" }));
    expect(screen.queryByText(/Portrait recomposed/u)).not.toBeInTheDocument();
    fireEvent.load(await screen.findByTitle("A responsive source with native PowerPoint output."));
    await act(async () => {
      await Promise.resolve();
    });
    expect(screen.queryByText(/Portrait recomposed/u)).not.toBeInTheDocument();
  });

  it("warns when parent-relative placed geometry overflows the portrait slide", async () => {
    const previewMarkup =
      '<article class="slide-card" id="preview-studio-metrics"><div class="slide" data-node-id="studio-metrics" style="width:540px;height:960px"><section data-node-id="studio-metrics--metric-revenue" data-node-type="box"></section></div></article>';
    const seeded = withPlacedStyle(studioStarterDeckSpec, "studio-metrics--metric-revenue", {
      position: "absolute",
      left: 20,
      top: 20,
      width: 80,
      height: 40,
      allowOutside: true,
    });
    const studioClient = client(
      `<!doctype html><html><head></head><body>${previewMarkup}</body></html>`,
      layoutSnapshotBlob([{ id: "studio-metrics--metric-revenue", x: 480, y: 80, width: 80, height: 40 }], {
        width: 540,
        height: 960,
      }),
    );
    const user = userEvent.setup();
    render(
      <EditorStudio onToast={() => undefined} initialDocument={seeded} client={studioClient} compileDelayMs={0} />,
    );
    await user.click(await screen.findByRole("combobox", { name: "Slide size" }));
    await user.click(await screen.findByRole("option", { name: /Portrait 9:16/u }));
    expect(await screen.findByText(/Portrait recomposed/u)).toBeInTheDocument();
  });

  it("maps a missing wide metric wrapper selection to a flow metric after portrait is ready", async () => {
    const wideMarkup =
      '<article class="slide-card" id="preview-studio-metrics"><div class="slide" data-node-id="studio-metrics" style="width:1000px;height:562px"><section data-node-id="studio-metrics--metrics--layout-wide" data-role="pptx-ui.pattern/metric-grid@1"></section><section data-node-id="studio-metrics--metric-revenue" data-node-type="box"></section><strong data-node-id="studio-metrics--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong></div></article>';
    const portraitMarkup =
      '<article class="slide-card" id="preview-studio-metrics"><div class="slide" data-node-id="studio-metrics" style="width:540px;height:960px"><section data-node-id="studio-metrics--metrics--layout-portrait"></section><section data-node-id="studio-metrics--metric-revenue" data-node-type="box"></section><strong data-node-id="studio-metrics--metric-revenue--value" data-node-type="text"><span>$4.2M</span></strong></div></article>';
    const studioClient = client();
    studioClient.artifact = vi.fn(async (descriptor) => {
      if (descriptor.kind === "layout") return layoutSnapshotBlob([]);
      const markup = descriptor.url.includes("portrait") ? portraitMarkup : wideMarkup;
      return new Blob([`<!doctype html><html><head></head><body>${markup}</body></html>`], { type: "text/html" });
    });
    const user = userEvent.setup();
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={studioStarterDeckSpec}
        client={studioClient}
        compileDelayMs={0}
      />,
    );
    const iframe = (await screen.findByTitle(
      "A responsive source with native PowerPoint output.",
    )) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("studio-metrics--metrics--layout-wide"));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = wideMarkup;
    fireEvent.load(iframe);
    const wideWrapper = iframeDocument.querySelector<HTMLElement>(
      '[data-node-id="studio-metrics--metrics--layout-wide"]',
    );
    expect(wideWrapper).not.toBeNull();
    fireEvent.click(wideWrapper!);
    await waitFor(() => expect(wideWrapper).toHaveAttribute("data-pptx-ui-studio-selected", "true"));
    await user.click(screen.getByRole("combobox", { name: "Slide size" }));
    await user.click(await screen.findByRole("option", { name: /Portrait 9:16/u }));
    await waitFor(() =>
      expect(studioClient.compile).toHaveBeenLastCalledWith(expect.any(Object), "portrait", expect.any(Object)),
    );
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("studio-metrics--metrics--layout-portrait"));
    const portraitDocument = iframe.contentDocument!;
    portraitDocument.head.innerHTML = "";
    portraitDocument.body.innerHTML = portraitMarkup;
    fireEvent.load(iframe);
    await waitFor(() => {
      const selected = iframe.contentDocument?.querySelector("[data-pptx-ui-studio-selected='true']");
      const selectedId = selected?.getAttribute("data-node-id") ?? "";
      expect(selectedId).toMatch(/studio-metrics--metric-/u);
      expect(selectedId).not.toContain("--layout-wide");
      expect(iframe.contentDocument?.querySelector('[data-node-id="studio-metrics--metrics--layout-wide"]')).toBeNull();
    });
  });

  it("restores narrative heading height from placement memory and disables Return without a snapshot", async () => {
    const heading = "studio-narrative--copy--heading";
    const original = studioStarterDeckSpec;
    expect((original.structure.nodes[heading]!.props.style as { height?: number }).height).toBe(42);
    const placed = withPlacedStyle(original, heading, {
      position: "absolute",
      left: 40,
      top: 80,
      width: 200,
      height: 42,
    });
    const previewMarkup =
      '<article class="slide-card" id="preview-studio-narrative"><div class="slide" data-node-id="studio-narrative" style="width:1000px;height:562px"><h2 data-node-id="studio-narrative--copy--heading" data-node-type="text"><span>Heading</span></h2></div></article>';
    const repository = createIndexedDbDraftRepository({
      indexedDB: new IDBFactory(),
      databaseName: `return-flow-${crypto.randomUUID()}`,
    });
    await repository.put(
      createStudioDraft({ id: "narrative_place", name: "Narrative place", target: "wide", document: placed }),
    );
    await repository.putPlacementMemory({
      draftId: "narrative_place",
      snapshots: { [heading]: original.structure.nodes[heading]?.props.style as Readonly<Record<string, unknown>> },
    });
    const studioClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    const user = userEvent.setup();
    const first = render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={original}
        client={studioClient}
        compileDelayMs={0}
        draftRepository={repository}
        autosaveDelayMs={0}
      />,
    );
    await user.click(await screen.findByRole("button", { name: "Drafts" }));
    await user.click(await screen.findByRole("button", { name: /Narrative place/u }));
    await user.click(await screen.findByRole("button", { name: /Slide 2/u }));
    const iframe = (await screen.findByTitle("The semantic document stays canonical.")) as HTMLIFrameElement;
    await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain(heading));
    const iframeDocument = iframe.contentDocument!;
    iframeDocument.head.innerHTML = "";
    iframeDocument.body.innerHTML = previewMarkup;
    fireEvent.load(iframe);
    fireEvent.click(iframeDocument.querySelector(`[data-node-id="${heading}"]`)!);
    const returnButton = await screen.findByRole("button", { name: "Return to flow" });
    expect(returnButton).toBeEnabled();
    await user.click(returnButton);
    await waitFor(() => {
      const restored = studioClient.compile.mock.calls.at(-1)?.[0] as DeckSpec;
      expect((restored.structure.nodes[heading]!.props.style as { height?: number }).height).toBe(42);
      expect(restored.structure.nodes[heading]?.props.style).not.toEqual(
        expect.objectContaining({ position: "absolute" }),
      );
    });

    first.unmount();

    const missing = createIndexedDbDraftRepository({
      indexedDB: new IDBFactory(),
      databaseName: `return-missing-${crypto.randomUUID()}`,
    });
    await missing.put(
      createStudioDraft({ id: "narrative_missing", name: "Narrative missing", target: "wide", document: placed }),
    );
    const missingClient = client(`<!doctype html><html><head></head><body>${previewMarkup}</body></html>`);
    render(
      <EditorStudio
        onToast={() => undefined}
        initialDocument={original}
        client={missingClient}
        compileDelayMs={0}
        draftRepository={missing}
        autosaveDelayMs={0}
      />,
    );
    await user.click(await screen.findByRole("button", { name: "Drafts" }));
    await user.click(await screen.findByRole("button", { name: /Narrative missing/u }));
    await user.click(await screen.findByRole("button", { name: /Slide 2/u }));
    const missingFrame = (await screen.findByTitle("The semantic document stays canonical.")) as HTMLIFrameElement;
    const missingDocument = missingFrame.contentDocument!;
    missingDocument.head.innerHTML = "";
    missingDocument.body.innerHTML = previewMarkup;
    fireEvent.load(missingFrame);
    fireEvent.click(missingDocument.querySelector(`[data-node-id="${heading}"]`)!);
    expect(await screen.findByRole("button", { name: "Return to flow" })).toBeDisabled();
  });

  it("strips dangerous URL attributes from preview HTML and shows a view-only outline when semanticCanvas is disabled", async () => {
    window.localStorage.setItem("pptx-ui.studio.semanticCanvas", "0");
    try {
      const dangerousPreview =
        '<!doctype html><html><body><article class="slide-card" id="preview-slide-one"><div class="slide"><a id="bad-link" href="javascript:alert(1)">Link</a><img id="bad-img" src="data:text/html,<script>alert(1)</script>" /><div id="bad-srcdoc" srcdoc="<script>1</script>"></div><h1 data-node-id="slide-one--header--title"><span>Title</span></h1></div></article></body></html>';
      const studioClient = client(dangerousPreview);
      render(
        <EditorStudio
          onToast={() => undefined}
          initialDocument={studioTestDocument()}
          client={studioClient}
          compileDelayMs={0}
        />,
      );
      const iframe = (await screen.findByTitle("A semantic first slide")) as HTMLIFrameElement;
      await waitFor(() => expect(iframe.getAttribute("srcdoc")).toContain("slide-one--header--title"));
      const srcdoc = iframe.getAttribute("srcdoc") ?? "";
      expect(srcdoc).not.toContain("javascript:alert");
      expect(srcdoc).not.toContain("data:text/html");
      expect(srcdoc).not.toContain("srcdoc=");
      expect(screen.getByText("Slide outline (view-only)")).toBeVisible();
      const outlineButton = screen.getByRole("button", { name: /slide-one--header--title/u });
      expect(outlineButton).toBeVisible();
      fireEvent.click(outlineButton);
      expect(outlineButton).toHaveAttribute("aria-current", "true");
    } finally {
      window.localStorage.removeItem("pptx-ui.studio.semanticCanvas");
    }
  });
});
