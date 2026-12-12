# Presentations for agents

PPTX UI treats agent operation as a first-class compiler use case, not as “ask an LLM to write coordinates.”

## Agent model

An agent works against four representations:

1. **source tree** — human-owned JSX and components;
2. **semantic tree** — stable IDs, roles and theme scopes;
3. **layout tree** — fixed frames and measured text;
4. **artifacts** — PPTX, HTML preview, manifest and diagnostics.

The agent should edit the highest-level representation that can express the requested change.

## Stable IDs

Meaningful nodes need explicit IDs:

```tsx
<Slide id="results">
  <Text id="results-title" role="title">
    Results
  </Text>
  <Box id="results-metrics">…</Box>
</Slide>
```

Generated IDs are valid for diagnostics but are not a durable editing API.

Recommended ID rules:

- lowercase kebab case;
- meaning rather than position;
- unique across the whole deck;
- preserved when a component is replaced;
- include a stable item key for repeated content.

## Typed patch envelope

```ts
interface DeckPatch {
  schemaVersion: 1;
  id: string;
  baseRevision?: string;
  actor?: string;
  reason?: string;
  operations: DeckOperation[];
}
```

Supported operations:

### `set-text`

```ts
{
  type: "set-text",
  targetId: "results-title",
  text: "The strongest result is reliability, not raw volume.",
}
```

Only targets `<Text>`.

### `set-props`

```ts
{
  type: "set-props",
  targetId: "results-metrics",
  props: {
    theme: { colors: { primary: "#176B68" } },
  },
  unset: ["role"],
}
```

IDs and structural children cannot be changed through `set-props`.

### `replace-node`

The replacement must preserve the target ID. This prevents accidental identity loss in manifests, diffs and subsequent patches.

### `remove-node`

The parent also needs an explicit ID so the compiler can generate a reversible insertion operation.

### `insert-child`

The inserted node needs an explicit ID. The inverse patch removes it by that ID.

## Optimistic concurrency

```ts
const baseRevision = computeDeckRevision(deck);
```

`applyDeckPatch` rejects a patch whose `baseRevision` does not match the current source tree. This prevents an autonomous agent from silently overwriting a human or another agent's changes.

The current FNV-1a revision is deterministic and lightweight. It is not a signature. Enterprise automation should sign an external patch envelope and retain the source revision, actor, model/provider metadata and approval state in its audit log.

## Undo and audit

Every successful application returns:

```ts
{
  root,
  previousRevision,
  revision,
  inverse,
  audit,
}
```

`inverse` is a valid patch whose base revision is the new deck revision. `audit` contains one entry per applied operation.

This is the foundation for:

- human approval;
- undo/redo;
- provider-independent audit logs;
- semantic diffs;
- replayable automation;
- policy enforcement.

## Recommended agent loop

```text
inspect source + manifest
        ↓
propose semantic patch
        ↓
validate revision and policy
        ↓
apply to an immutable tree
        ↓
compile + lint
        ↓
render affected slides
        ↓
visual and structural evaluation
        ↓
approve, revise or apply inverse
```

An agent should never stop at “the PPTX file was written.” Success requires diagnostics and a render check.

## MCP surface

`pptx-ui mcp` starts a stdio server with narrow tools: `read_guide`, `open_deck`, `inspect_deck`, `check_deck`, `edit_deck`, `undo_edit`, `render_slide`, `save_deck` and `export_deck`. See the [MCP package README](../packages/mcp/README.md) for what each does and a typical loop.

Tool results return semantic IDs, revisions and diagnostics. The server writes only inside its workspace, refuses to overwrite an export unless asked, and never exposes raw PowerPoint XML.

## Policy layer

Before a patch applies, an enterprise policy engine should be able to reject:

- edits to locked legal text;
- removal of sources or disclaimers;
- colors outside brand tokens;
- fonts outside the approved set;
- text below minimum size;
- rasterization of meaningful content;
- unapproved external asset URLs;
- slides that fail compatibility targets.

This policy should be deterministic and provider-independent. The model proposes; the compiler and policy layer decide whether the proposal is valid.

## Source-level versus IR-level edits

The alpha patch protocol operates on the raw semantic element tree. Long term, the project should support source maps between:

- JSX source ranges;
- semantic IDs;
- layout nodes;
- PPTX object names.

That enables an agent to patch source code while using rendered-object feedback. Direct patching of layout frames should remain an expert escape hatch, not the default agent behavior.

## Serialization contract

JSX elements contain an internal symbol marker that cannot be transported through
JSON directly. Patch payloads therefore use a serializable node representation for
`insert-child` and `replace-node`:

```ts
import { serializeRawElement } from "@pptx-ui/core";

const patch = {
  schemaVersion: 1,
  id: "insert-source-note",
  baseRevision,
  operations: [
    {
      type: "insert-child",
      parentId: "results",
      index: 2,
      node: serializeRawElement(sourceNote),
    },
  ],
};

const transported = JSON.parse(JSON.stringify(patch));
const applied = applyDeckPatch(deck, transported);
```

The generated inverse uses the same serialized form. This makes patches suitable
for queues, approvals, databases and provider-independent audit logs.

## Artifact correlation

The normalized deck, layout snapshot and PPTX manifest share `sourceRevision`.
An agent runner should retain that value with:

- the proposed patch;
- compiler and renderer versions;
- diagnostics;
- rendered screenshots;
- approval state;
- the exported file hash.

This prevents a reviewer from approving a screenshot generated from a different
source tree than the patch being applied.
