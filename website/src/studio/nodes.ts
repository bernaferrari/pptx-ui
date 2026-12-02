import type { DeckSpec, DeckSpecNode, SerializedRawChild, SerializedRawElement } from "@pptx-ui/core";
import { childrenOf, nodeById } from "./selectors";

function safeIdSegment(value: string): string {
  return (
    value
      .replaceAll(/[^A-Za-z0-9_-]/gu, "-")
      .replaceAll(/-+/gu, "-")
      .replaceAll(/^-|-$/gu, "") || "node"
  );
}

function subtreeIds(document: DeckSpec, rootId: string): readonly string[] {
  const ids: string[] = [];
  const pending = [rootId];
  while (pending.length > 0) {
    const id = pending.pop();
    if (!id) continue;
    const node = nodeById(document, id);
    if (!node) continue;
    ids.push(id);
    for (const childId of [...node.childIds].reverse()) pending.push(childId);
  }
  return ids;
}

function remapEndpoint(endpoint: unknown, mapped: ReadonlyMap<string, string>): unknown {
  if (typeof endpoint !== "object" || endpoint === null || !("node" in endpoint) || typeof endpoint.node !== "string")
    return endpoint;
  return { ...endpoint, node: mapped.get(endpoint.node) ?? endpoint.node };
}

function serializedProps(
  document: DeckSpec,
  node: DeckSpecNode,
  id: string,
  mapped: ReadonlyMap<string, string>,
): Readonly<Record<string, unknown>> {
  const asset = document.assets[node.id];
  return Object.freeze({
    ...node.props,
    id,
    ...(node.type === "connector"
      ? {
          from: remapEndpoint(node.props.from, mapped),
          to: remapEndpoint(node.props.to, mapped),
        }
      : {}),
    ...(asset === undefined
      ? {}
      : {
          src: asset.src,
          ...(asset.alt === undefined ? {} : { alt: asset.alt }),
          ...(asset.fit === undefined ? {} : { fit: asset.fit }),
          ...(asset.exportAs === undefined ? {} : { exportAs: asset.exportAs }),
        }),
  });
}

export interface CloneSubtreeOptions {
  readonly rootId?: string;
  readonly text?: Readonly<Record<string, string>>;
}

/** Serializes one semantic subtree and can remap its complete explicit ID namespace. */
export function serializeDeckSpecSubtree(
  document: DeckSpec,
  sourceRootId: string,
  options: CloneSubtreeOptions = {},
): SerializedRawElement {
  const sourceRoot = nodeById(document, sourceRootId);
  if (!sourceRoot) throw new Error(`DeckSpec subtree root not found: ${sourceRootId}`);
  const targetRootId = options.rootId ?? sourceRootId;
  const ids = subtreeIds(document, sourceRootId);
  const mapped = new Map(
    ids.map((id) => {
      if (targetRootId === sourceRootId) return [id, id] as const;
      if (id === sourceRootId) return [id, targetRootId] as const;
      if (id.startsWith(`${sourceRootId}--`)) return [id, `${targetRootId}${id.slice(sourceRootId.length)}`] as const;
      return [id, `${targetRootId}--${safeIdSegment(id)}`] as const;
    }),
  );

  function serialize(node: DeckSpecNode): SerializedRawElement {
    const id = mapped.get(node.id);
    if (!id) throw new Error(`DeckSpec clone is missing an ID mapping for ${node.id}.`);
    const children: SerializedRawChild[] = [];
    const replacementText = options.text?.[node.id];
    const sourceText = document.data[node.id];
    if (node.type === "text" || node.type === "notes") {
      if (replacementText !== undefined) children.push(replacementText);
      else if (typeof sourceText === "string") children.push(sourceText);
    }
    for (const child of childrenOf(document, node.id)) children.push(serialize(child));
    return Object.freeze({
      type: node.type,
      props: serializedProps(document, node, id, mapped),
      children: Object.freeze(children),
      ...(node.key === undefined ? {} : { key: node.key }),
    });
  }

  return serialize(sourceRoot);
}
