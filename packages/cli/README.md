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
