# @pptx-ui/cli

Build editable PowerPoint files, preview changes locally and apply revision-checked edits to a deck. Use Node.js 22.15 or newer. In a deck project with `pptx-ui` and this CLI installed, run the following from the directory containing `deck.tsx`.

```sh
npm exec -- pptx-ui dev
```

Open the local URL the server prints. Save a change to the source to refresh the preview. To export the deck separately, run the following command.

```sh
npm exec -- pptx-ui lint
npm exec -- pptx-ui build
```

To start a new project, run `pptx-ui init --list` and then `pptx-ui init my-deck --template swiss`. Preview, lint and build use `deck.tsx` by default. To export a different source, run `pptx-ui build report.tsx --out reports`.

Open `dist/deck.pptx` in your presentation app. The same directory contains the HTML preview, layout, manifest and diagnostics.

| Command                 | Use it to                                           |
| ----------------------- | --------------------------------------------------- |
| `pptx-ui guide`         | Read the guide installed with this version          |
| `pptx-ui guide theming` | Use a shadcn palette and Tailwind utilities         |
| `pptx-ui guide editing` | Find a text ID, apply a patch and undo it           |
| `pptx-ui mcp`           | Start the MCP server over standard input and output |
| `pptx-ui --help`        | List commands, arguments and options                |

## Authoring with an agent

Run these commands in a project with the CLI installed. Prefix them with `npm exec --` or `pnpm exec` as appropriate. The library index ships with this version. Discovery and planning need no model or network connection.

```sh
pptx-ui search "revenue growth over time" --limit 4
pptx-ui component Kpi --detail compact
pptx-ui plan "quarterly board presentation"
pptx-ui template --list
pptx-ui init board-review --template executive --agents --skill
```

A plan suggests a sequence and the facts to gather. The starter contains sample data. Replace those examples with verified content. Use `component --list` for summaries, `--detail full` for the complete reference and `guide components Kpi` for runnable TSX without commentary. Use `template executive` for a standalone template's source.

### Set up a project

```sh
pptx-ui doctor
pptx-ui setup --agents --skill --dry-run
pptx-ui setup --agents --skill
pptx-ui doctor agents
```

`--agents` updates managed blocks in AGENTS.md and CLAUDE.md. `--skill` targets .agents/skills/pptx-ui/SKILL.md. Review the dry run first. Repeating setup refreshes the installed instructions. Use `--remove` with the same targets to remove managed content. Only `--user` requests a home directory installation. Use `init --agents` or `init --skill` for instruction setup in an existing project.

### Review a deck

From the project directory, use `deck.tsx` or pass a different source file to each command.

```sh
pptx-ui review
pptx-ui audit --json
pptx-ui suggest --slide cover
pptx-ui explain --node cover-title
pptx-ui preview --contact-sheet --out overview.png
pptx-ui fix --dry-run --json
pptx-ui build
```

Substitute the IDs in the review for the examples above. A sheet includes up to twelve visible slides. Use `--page 2` for the next group. Inspect approximations and check the exported file in the intended viewer. Review findings are heuristics. The audit does not verify desktop applications.

Fixes are proposals only. They can supply missing title metadata from an unambiguous heading or chart summaries from simple series. Inspect the proposed wording and revision. To use a proposal, export a DeckSpec with `pptx-ui source deck.tsx --out deck.json`, save one object from `data.patches` as `patch.json`, and run `pptx-ui patch deck.json patch.json`. Keep both the returned document and inverse. This does not rewrite TSX.

### Read structured results

Use `pptx-ui manifest --json` for the installed version, command forms, option types, response fields and MCP input schemas. One-shot commands accept `--json` and return `{apiVersion:1,type,data}`. Failures return `{apiVersion:1,code,error,suggestions}` and may include diagnostics. A completed lint or doctor check can return findings and status 1. Diff uses status 2 for differences. A running preview and the MCP transport use their own protocols. For a one-shot preview, use `--contact-sheet --json`.
