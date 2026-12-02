import {
  DECK_PATCH_SCHEMA_VERSION,
  type DeckOperation,
  type DeckPatch,
  type DeckSpec,
  type PatchNode,
} from "@pptx-ui/core";
import { parentRelativeBox, stylePatchForFreeform, type FreeformBox } from "./canvas-overlay";
import { serializeDeckSpecSubtree } from "./nodes";
import { childrenOf, nodeById, parentIndex } from "./selectors";

export interface StudioPatchOptions {
  readonly id?: string;
  readonly actor?: string;
}

let fallbackPatchSequence = 0;

function patchId(): string {
  if (typeof globalThis.crypto?.randomUUID === "function") return `studio:${globalThis.crypto.randomUUID()}`;
  fallbackPatchSequence += 1;
  return `studio:${Date.now().toString(36)}:${fallbackPatchSequence.toString(36)}`;
}

export function createStudioPatch(
  document: DeckSpec,
  operations: readonly DeckOperation[],
  reason: string,
  options: StudioPatchOptions = {},
): DeckPatch {
  if (operations.length === 0) throw new Error("A Studio patch must contain at least one operation.");
  if (!reason.trim()) throw new Error("A Studio patch needs a concise reason.");
  return Object.freeze({
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: options.id ?? patchId(),
    baseRevision: document.provenance.revision,
    actor: options.actor ?? "studio-user",
    reason,
    operations: Object.freeze([...operations]),
  });
}

export function createSetTextPatch(
  document: DeckSpec,
  targetId: string,
  text: string,
  reason = `Edit ${targetId}`,
): DeckPatch {
  return createStudioPatch(document, [{ type: "set-text", targetId, text }], reason);
}

export function createSetPropsPatch(
  document: DeckSpec,
  targetId: string,
  props: Readonly<Record<string, unknown>>,
  unset: readonly string[] = [],
  reason = `Edit ${targetId} properties`,
): DeckPatch {
  return createStudioPatch(
    document,
    [
      {
        type: "set-props",
        targetId,
        ...(Object.keys(props).length === 0 ? {} : { props }),
        ...(unset.length === 0 ? {} : { unset }),
      },
    ],
    reason,
  );
}

export function createInsertChildPatch(
  document: DeckSpec,
  parentId: string,
  node: PatchNode,
  index?: number,
  reason = `Insert content into ${parentId}`,
): DeckPatch {
  return createStudioPatch(
    document,
    [
      {
        type: "insert-child",
        parentId,
        node,
        ...(index === undefined ? {} : { index }),
      },
    ],
    reason,
  );
}

export function createRemoveNodePatch(document: DeckSpec, targetId: string, reason = `Remove ${targetId}`): DeckPatch {
  return createStudioPatch(document, [{ type: "remove-node", targetId }], reason);
}

export function createReplaceNodePatch(
  document: DeckSpec,
  targetId: string,
  node: PatchNode,
  reason = `Replace ${targetId}`,
): DeckPatch {
  return createStudioPatch(document, [{ type: "replace-node", targetId, node }], reason);
}

export function createReorderPatch(document: DeckSpec, sourceId: string, targetId: string, reason?: string): DeckPatch {
  const sourcePlacement = parentIndex(document).get(sourceId);
  const targetPlacement = parentIndex(document).get(targetId);
  if (!sourcePlacement || !targetPlacement || sourcePlacement.parentId !== targetPlacement.parentId) {
    throw new Error("Reorder requires siblings of the same semantic parent.");
  }
  const siblings = childrenOf(document, sourcePlacement.parentId);
  const targetIndex = siblings.findIndex((node) => node.id === targetId);
  if (targetIndex < 0) throw new Error("Reorder target is not a sibling.");
  return createStudioPatch(
    document,
    [
      { type: "remove-node", targetId: sourceId },
      {
        type: "insert-child",
        parentId: sourcePlacement.parentId,
        index: targetIndex,
        node: serializeDeckSpecSubtree(document, sourceId),
      },
    ],
    reason ?? `Reorder ${sourceId}`,
  );
}

export function createPlacePatch(
  document: DeckSpec,
  targetId: string,
  box: FreeformBox,
  parentOrigin?: Pick<FreeformBox, "left" | "top">,
): DeckPatch {
  const node = nodeById(document, targetId);
  const currentStyle =
    typeof node?.props.style === "object" && node.props.style !== null
      ? (node.props.style as Readonly<Record<string, unknown>>)
      : {};
  return createSetPropsPatch(
    document,
    targetId,
    { style: { ...currentStyle, ...stylePatchForFreeform(parentRelativeBox(box, parentOrigin)) } },
    [],
    `Place ${targetId}`,
  );
}

export function createReturnToFlowPatch(
  document: DeckSpec,
  targetId: string,
  priorStyle: Readonly<Record<string, unknown>>,
): DeckPatch {
  return createSetPropsPatch(document, targetId, { style: priorStyle }, [], `Return ${targetId} to flow`);
}
