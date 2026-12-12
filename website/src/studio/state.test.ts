import type { StudioCompileSuccess } from "pptx-ui/studio-protocol";
import { describe, expect, it } from "vitest";
import { createInsertChildPatch, createRemoveNodePatch, createReorderPatch, createSetTextPatch } from "./patches";
import { serializeDeckSpecSubtree } from "./nodes";
import { boundText } from "./selectors";
import { parseDeckSpec, serializeDeckSpec } from "./serialization";
import { createStudioState, studioReducer } from "./state";
import { studioTestDocument } from "./test-fixture";

function success(sourceRevision: string, target: StudioCompileSuccess["target"]): StudioCompileSuccess {
  return {
    ok: true,
    runId: "run-1",
    sourceRevision,
    compiledRevision: `${sourceRevision}:compiled`,
    target,
    artifacts: [
      {
        kind: "html",
        url: "/api/studio/runs/run-1/artifacts/html",
        mediaType: "text/html",
      },
    ],
    diagnostics: [],
    stats: { slideCount: 2, nodeCount: 11, textNodeCount: 5, overflowCount: 0 },
  };
}

describe("Studio reducer", () => {
  it("remaps connector endpoints on duplicate and preserves arbitrary descendant IDs on reorder", () => {
    const original = studioTestDocument();
    const state = studioReducer(createStudioState(original), {
      type: "apply-patch",
      patch: createInsertChildPatch(original, "slide-one", {
        type: "group",
        props: { id: "diagram" },
        children: [
          { type: "box", props: { id: "start" }, children: [] },
          {
            type: "connector",
            props: { id: "edge", from: { node: "start", point: "right" }, to: { node: "slide-one--header" } },
            children: [],
          },
        ],
      }),
    });
    const copy = serializeDeckSpecSubtree(state.document, "diagram", { rootId: "copy" });
    const duplicated = studioReducer(state, {
      type: "apply-patch",
      patch: createInsertChildPatch(state.document, "slide-one", copy),
    });
    expect(duplicated.document.structure.nodes["copy--edge"]?.props).toMatchObject({
      from: { node: "copy--start", point: "right" },
      to: { node: "slide-one--header" },
    });
    const reordered = studioReducer(state, {
      type: "apply-patch",
      patch: createReorderPatch(state.document, "diagram", "slide-one--header"),
    });
    expect(reordered.document.structure.nodes.diagram?.childIds).toEqual(["start", "edge"]);
    expect(reordered.document.structure.nodes.edge?.props).toEqual(state.document.structure.nodes.edge?.props);
  });

  it("applies revision-checked patches and preserves reversible undo/redo", () => {
    const document = studioTestDocument();
    const patch = createSetTextPatch(document, "slide-one--header--title", "A better title");
    expect(patch.actor).toBe("studio-user");
    expect(patch.baseRevision).toBe(document.provenance.revision);

    const edited = studioReducer(createStudioState(document), { type: "apply-patch", patch });
    expect(boundText(edited.document, "slide-one--header--title")).toBe("A better title");
    expect(edited.undo).toHaveLength(1);
    expect(edited.redo).toHaveLength(0);

    const undone = studioReducer(edited, { type: "undo" });
    expect(boundText(undone.document, "slide-one--header--title")).toBe("A semantic first slide");
    expect(undone.redo).toHaveLength(1);

    const redone = studioReducer(undone, { type: "redo" });
    expect(boundText(redone.document, "slide-one--header--title")).toBe("A better title");
    expect(redone.undo).toHaveLength(1);
  });

  it("rejects stale patches and clears redo after a new forward edit", () => {
    const document = studioTestDocument();
    const stale = createSetTextPatch(document, "slide-one--header--title", "Stale edit");
    const first = studioReducer(createStudioState(document), {
      type: "apply-patch",
      patch: createSetTextPatch(document, "slide-one--header--title", "First edit"),
    });
    expect(() => studioReducer(first, { type: "apply-patch", patch: stale })).toThrow(/revision conflict/i);

    const undone = studioReducer(first, { type: "undo" });
    const fresh = createSetTextPatch(undone.document, "slide-one--header--title", "New branch");
    expect(studioReducer(undone, { type: "apply-patch", patch: fresh }).redo).toHaveLength(0);
  });

  it("moves selection to the nearest parent when a selected node is removed", () => {
    const document = studioTestDocument();
    const selected = studioReducer(createStudioState(document), {
      type: "select",
      selection: { nodeId: "slide-one--header--title", kind: "node" },
    });
    const removed = studioReducer(selected, {
      type: "apply-patch",
      patch: createRemoveNodePatch(document, "slide-one--header--title"),
    });
    expect(removed.selection).toEqual({ nodeId: "slide-one--header", kind: "node" });
  });

  it("keeps target changes out of document bytes and history", () => {
    const initial = createStudioState(studioTestDocument());
    const before = serializeDeckSpec(initial.document);
    const portrait = studioReducer(initial, { type: "set-target", target: "portrait" });
    expect(serializeDeckSpec(portrait.document)).toBe(before);
    expect(portrait.undo).toHaveLength(0);
    expect(portrait.target).toBe("portrait");
  });

  it("opens an imported document as a clean draft", () => {
    const document = studioTestDocument();
    const edited = studioReducer(createStudioState(document), {
      type: "apply-patch",
      patch: createSetTextPatch(document, "slide-one--header--title", "Unsaved local edit"),
    });
    const opened = studioReducer(edited, { type: "open-document", document, target: "portrait" });

    expect(opened.document).toBe(document);
    expect(opened.target).toBe("portrait");
    expect(opened.selection).toBeUndefined();
    expect(opened.undo).toHaveLength(0);
    expect(opened.redo).toHaveLength(0);
    expect(opened.compile.status).toBe("idle");
    expect(opened.currentRun).toBeUndefined();
  });

  it("accepts only the latest matching compile response", () => {
    const document = studioTestDocument();
    const queued = studioReducer(createStudioState(document), {
      type: "compile-queued",
      requestId: "request-1",
      sourceRevision: document.provenance.revision,
      target: "wide",
    });
    const running = studioReducer(queued, { type: "compile-started", requestId: "request-1" });
    expect(
      studioReducer(running, {
        type: "compile-succeeded",
        requestId: "older-request",
        response: success(document.provenance.revision, "wide"),
      }),
    ).toBe(running);
    const ready = studioReducer(running, {
      type: "compile-succeeded",
      requestId: "request-1",
      response: success(document.provenance.revision, "wide"),
    });
    expect(ready.compile.status).toBe("ready");
    expect(ready.currentRun?.runId).toBe("run-1");
  });

  it("round-trips canonical documents through validated JSON", () => {
    const document = studioTestDocument();
    expect(parseDeckSpec(serializeDeckSpec(document))).toEqual(document);
    expect(() => parseDeckSpec("{not json}")).toThrow(/invalid/i);
  });
});
