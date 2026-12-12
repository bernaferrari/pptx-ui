# Evaluating agent workflows

## Offline checks

Run `pnpm benchmark:authoring` to build the workspace and exercise ten briefs against the local MCP tools. Each brief checks the selected template, component references, deck review, contact sheet and exported PowerPoint slides. The report includes call counts, response bytes, refusals and elapsed time. Response bytes measure payload size. Token counts require a model session.

After a build, `node --test tests/benchmark-agent.test.mjs` checks the live benchmark's scoring rules using local guide results, a real review proposal and generated PowerPoint files. Both commands work without Codex or model credentials.

## Optional live Codex sessions

**These commands send synthetic tasks to a model and may incur charges.** Use an authenticated Codex CLI. Each task runs in a fresh temporary directory with a read-only shell sandbox. A local MCP server can save and export into that directory. The benchmark removes the directory after scoring.

- `pnpm benchmark:agent` runs the original two-session edit comparison. The baseline hides per-node writeback metadata in the inspection tool. The second session receives the normal tool description and metadata.
- `pnpm benchmark:agent --suite` runs four independent tasks against the normal tools. After building, you can also run `node scripts/benchmark-agent.mjs --suite` directly.

| Task      | Evidence required for a pass                                                                                                                                                      |
| --------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Discovery | Search the library, consult the Gantt reference and return every required prop.                                                                                                   |
| Planning  | Request an executive board budget plan and return the correct template and ordered components.                                                                                    |
| Review    | Open the sample deck, request a proposed fix and identify the missing title diagnostic, target slide and suggested title.                                                         |
| Editing   | Change only the manually authored revenue value, save the exact TSX change and export a single slide with the original title and both correct values as named native text shapes. |

The first three tasks request JSON answers. Each must leave the original deck unchanged, avoid edit, undo, save and export calls, and return the expected data. The editing score checks both files directly. A slide image or stale PowerPoint export fails even if the source is correct.

## Interpreting results

The script emits one JSON line per attempted session. The `correct` flag combines the tool and answer or artifact checks. A failed task gives a nonzero exit code. A CLI failure or four-minute session timeout stops further sessions and records a `failure` field.

- `elapsedMs` measures the complete Codex process, including startup and tools.
- `tokens` sums reported input and output counts across completed turns. Cached input is already included in input. Missing usage appears as `null`.
- `calls` counts deck MCP invocations. `refusedCalls` counts tool errors and refused saves. `retries` counts the next use of the same tool after each refusal, even when other calls intervene. It excludes repeated successes and model-internal retries.

Compare runs under the same CLI and model settings. The four tasks are small regression probes. They do not establish a general model ranking or verify rendering in PowerPoint, Keynote or Google Slides.
