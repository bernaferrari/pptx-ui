# Getting started

Build an editable PowerPoint from a React component or a plain JavaScript function. Start with a working slide, change its content, then open the exported file to check the result.

## Export a slide

During the alpha, run these commands from a checkout of PPTX UI. Install the Node.js and pnpm versions listed in the repository README.

```sh
pnpm install --frozen-lockfile
pnpm build
cp packages/node/docs/illustration.tsx rhythm.tsx
pnpm exec pptx-ui build rhythm.tsx --out dist --name rhythm --strict
```

Open `dist/rhythm.pptx` and select a drumstick or a beat label. Both are editable. The same directory contains the HTML preview, diagnostics and a manifest of the exported objects.

## Change the slide

Start the local preview and open the URL it prints. Edit a beat label in `rhythm.tsx` and save. Run the build command again to export the change.

```sh
pnpm exec pptx-ui preview rhythm.tsx
```

## Choose your next task

- [Compose a deck](../packages/node/docs/authoring.md) with rows, text and slides.
- [Set up typography](../packages/node/docs/typography.md) and [bring a shadcn theme](../packages/node/docs/theming.md).
- [Serve a PowerPoint download](../packages/export/README.md) from a React, Vue, Solid or Angular app.
- [Edit one slide by ID](../packages/node/docs/editing.md) and keep the undo patch.
- [Give an agent the installed guide](../packages/node/docs/llms.txt).
