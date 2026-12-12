# Edit a deck

## When to add an ID

You can write a slide without naming every element. PPTX UI generates IDs during compilation. Text, shapes and tables stay editable in PowerPoint either way.

Give an element a stable `id` when a connector, reveal step or automated edit needs to find it. Some components, such as `MetricGridSlide`, require an ID to name their parts. In reusable templates, name the slides, regions and content you expect to update.

```tsx
<Slide id="results">
  <Column style={{ gap: 16 }}>
    <Text role="title">Quarterly results</Text>
    <Text id="renewal-rate">82% renewed</Text>
  </Column>
</Slide>
```

An agent can now target `renewal-rate` even if you move it or insert another line above it.

Every patch targets an explicit node ID and names the revision it was based on. A stale revision is rejected, so an edit never overwrites a change you didn't read. Every applied edit returns its inverse, so you can always undo it.

## With MCP

The steps below use the [quarterly review deck](./authoring.md#a-minimal-react-deck). Start the server from the deck project with `pptx-ui mcp`. Every path is relative to that directory, and the server refuses paths outside it.

1. `open_deck` with `{ "path": "deck.tsx" }` returns a handle (`deck.tsx`), the current `revision` and an outline of the slides.
2. `inspect_deck` with `{ "deck": "deck.tsx", "slideId": "results" }` lists that slide's nodes in order with their IDs, roles, text and props. Read the text node’s write-back capability before choosing a target.
3. `edit_deck` applies typed operations against the revision you just read:

```json
{
  "deck": "deck.tsx",
  "baseRevision": "<revision from inspect_deck>",
  "reason": "Use the final quarterly renewal figure",
  "operations": [{ "type": "set-text", "targetId": "results--metric-west--value", "text": "85%" }]
}
```

The response gives the new revision and the diagnostics for every slide the edit touched.

4. `render_slide` with `{ "deck": "deck.tsx", "slideId": "results" }` returns a PNG of the slide. Look at it before you continue. Use `format: "layout"` for measured frames and fitted lines.
5. `save_deck` writes the change back into `deck.tsx`. Set `dryRun: true` first to see the diff. Only literal text and props are written. The tool refuses, and explains why, when the value is computed or the edit adds or removes nodes. In those cases, edit the source by hand.
6. `export_deck` with `{ "outputPath": "dist/deck.pptx" }` writes the PowerPoint. It won't replace an existing file unless you pass `overwrite: true`.

`undo_edit` reverts the most recent edits while the deck is open. `check_deck` reports layout and lint problems for the whole deck. It uses the same Skia text measurement and Yoga layout as `pptx-ui build`.

### Text edit capabilities

Each text node has a `textEdit.operation` of `set-text`. Its `textEdit.writeback.kind` describes how to persist an individual edit.

| Kind               | Where the edit goes                                                                                      |
| ------------------ | -------------------------------------------------------------------------------------------------------- |
| `literal`          | The mapped TSX literal.                                                                                  |
| `pattern-adapter`  | The source component invocation, through its registered adapter.                                         |
| `unavailable`      | The edit can be exported from memory. Read `reason` and `explanation` for the source write-back refusal. |
| `deckspec`         | The opened DeckSpec JSON file.                                                                           |
| `save-as-deckspec` | A new DeckSpec JSON file. Pass a `path` to `save_deck`.                                                  |

Inspection checks each TSX target independently against the opened deck and current source file. Use `save_deck` with `dryRun: true` to check all pending edits together.

### Operations

| `type`         | Fields                       | Effect                                                                           |
| -------------- | ---------------------------- | -------------------------------------------------------------------------------- |
| `set-text`     | `targetId`, `text`           | Replace a text node's text.                                                      |
| `set-props`    | `targetId`, `props`, `unset` | Merge props. Remove the names listed in `unset`. `style` is replaced as a whole. |
| `replace-node` | `targetId`, `node`           | Replace a node and its subtree.                                                  |
| `remove-node`  | `targetId`                   | Remove a node and its subtree.                                                   |
| `insert-child` | `parentId`, `node`, `index`  | Insert a node. Omit `index` to append.                                           |

Every inserted or replacement `node` needs `type`, `props.id` and `children`.

## Before you change a value

Search every slide's text for the number and its units. If another slide repeats the instruction, a one-slide edit leaves conflicting copies. Edit all of them in one `edit_deck` call.

Target IDs that come from the source. If a TSX text node has no explicit ID, add one to the source and open the deck again. Generated IDs such as `pricing/text-2` are scoped to the nearest explicit ancestor, so edits on other slides or in other regions do not renumber them. They still shift when a sibling in the same region is added or removed, so do not store them.

## Without MCP

Export the DeckSpec, apply a patch file, and keep the result:

```sh
npm exec -- pptx-ui source deck.tsx --out deckspec.json
npm exec -- pptx-ui patch deckspec.json patch.json > applied.json
```

`patch.json` takes the same `operations` as `edit_deck`, plus `"schemaVersion": 1`, a unique `"id"` and the `"baseRevision"` from `provenance.revision`. `applied.json` contains the revised `document` and its `inverse` patch. A stale revision stops the command. In code, `applyDeckPatch(spec, patch)` from `@pptx-ui/core` does the same thing.
