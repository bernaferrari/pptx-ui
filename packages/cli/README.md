# @pptx-ui/cli

Build editable PowerPoint files, preview changes locally and apply revision-checked edits to a deck. Use Node.js 24.15 or newer. In a deck project with `@pptx-ui/node` and this CLI installed, run the following from the directory containing `deck.tsx`.

```sh
npm exec -- pptx-ui preview deck.tsx
```

Open the local URL the server prints. Save a change to the source to refresh the preview. To export the deck separately, run the following command.

```sh
npm exec -- pptx-ui build deck.tsx --out dist --name deck --strict
```

Open `dist/deck.pptx` in your presentation app. The same directory contains the HTML preview, layout, manifest and diagnostics.

| Command                 | Use it to                                           |
| ----------------------- | --------------------------------------------------- |
| `pptx-ui guide`         | Read the guide installed with this version          |
| `pptx-ui guide theming` | Use a shadcn palette and Tailwind utilities         |
| `pptx-ui guide editing` | Find a text ID, apply a patch and undo it           |
| `pptx-ui mcp`           | Start the MCP server over standard input and output |
| `pptx-ui --help`        | List commands, arguments and options                |
