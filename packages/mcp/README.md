# @pptx-ui/mcp

An MCP server that lets an agent open a deck, read its IDs, make revision-checked edits, look at the result and save or export it.

Start the stdio server with `pptx-ui mcp` (from a checkout, `pnpm exec pptx-ui mcp`). Run it from the deck project so relative paths and assets resolve against that workspace.

## Tools

| Tool                   | Job                                                                                                                                                |
| ---------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------- |
| `search_library`       | Find parts by intent across components, templates, themes and guides.                                                                              |
| `plan_deck`            | Recommend a template and slide structure from the brief.                                                                                           |
| `component_reference`  | Read brief, compact or full props, constraints and examples.                                                                                       |
| `read_template`        | List templates or return one deck's source.                                                                                                        |
| `create_from_template` | Write a bundled deck to a new workspace TSX file. Existing paths are refused.                                                                      |
| `doctor`               | Inspect the project and installed instructions.                                                                                                    |
| `review_deck`          | Review design, audit compatibility, explain a node, suggest changes or propose patches with mode `fix`.                                            |
| `contact_sheet`        | Inspect up to twelve visible slides per page with their IDs, revision and preview approximations.                                                  |
| `read_guide`           | Read the guide that ships with this installation. Start with topic `index`.                                                                        |
| `open_deck`            | Open a `.tsx` deck, a DeckSpec `.json` file, a JSON tree or a DeckSpec object. Returns a handle, the slide outline and the current revision.       |
| `inspect_deck`         | List slides, or inspect one slide’s nodes and discover which text edits can be saved to source.                                                    |
| `check_deck`           | Compile exactly as `pptx-ui build` does and return diagnostics: overflow, overlap, contrast, undersized text and unsupported features.             |
| `edit_deck`            | Apply typed operations against `baseRevision`. A stale revision is rejected. Returns the new revision and diagnostics for the touched slides.      |
| `undo_edit`            | Revert the most recent edits made since the deck was opened.                                                                                       |
| `render_slide`         | Render one slide as a PNG to look at, as standalone HTML, or as measured layout frames.                                                            |
| `save_deck`            | Write the edits back to the source file. For TSX it changes only literal text and props and explains any edit it refuses. `dryRun` shows the diff. |
| `export_deck`          | Write a native `.pptx` inside the workspace, optionally with the HTML preview, diagnostics, layout and manifest.                                   |

For a new deck, call `plan_deck` with a short `query`. Inspect the suggested template with `read_template`. When the project needs a new deck, call `create_from_template` with the selected name and a new path, then `open_deck` on that path. Use `pptx-ui mcp` to load TSX. Project setup and changes to agent instructions are explicit CLI actions.

## A typical loop

1. `open_deck` with `path: "deck.tsx"`, and keep the returned handle and revision.
2. `inspect_deck` on the slide to edit, and pick explicit source IDs such as `results--finding`. Never target generated IDs like `results/text-2`.
3. `edit_deck` with that revision and the smallest operation that does the job.
4. `check_deck`, then `render_slide` to look at the slide.
5. `save_deck`, or `undo_edit` if the result is wrong. `export_deck` when the user wants the file.

Call `tools/list` for the input schemas. In a Node integration, `listMcpTools()` and `new McpToolHost().call(name, args)` expose the same tools. See [Edit a slide](../pptx-ui/docs/editing.md) for the patch operations.

## Agent benchmark

From the repository root, run `npm run benchmark:agent` with an authenticated Codex CLI. Two fresh sessions receive the same revenue-edit task and separate copies of the same TSX. Only the second inspector exposes per-node write-back information. The benchmark counts MCP calls and refusals, then checks the original source and the named native text shapes in the exported slide. Each invocation produces one paired observation.
