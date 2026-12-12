# Getting started

Build an editable PowerPoint from a React component or a plain JavaScript function. Start with a working slide, change its content, then open the exported file to check the result.

## Start with a template

During the alpha, scaffold under `examples/` in the checkout so the new project uses the local packages. Use Node 24.15+ (24.x) or 26+ and pnpm 12.25.1.

```sh
pnpm bootstrap:local
pnpm build
pnpm exec pptx-ui init --list
pnpm exec pptx-ui init examples/my-deck --template swiss
cd examples/my-deck
pnpm install
pnpm run dev
```

Open the URL in the terminal. Change a headline in `deck.tsx`, save and watch the slide refresh. In another terminal in the same deck directory, run `pnpm run check` and `pnpm run build`. Open `dist/deck.pptx` and try editing the headline in your presentation app.

Omit `--template` to start with the two-slide library report. To add a separate template alongside existing work, use `pnpm exec pptx-ui add swiss-template`. That writes `templates/swiss.tsx` and leaves `deck.tsx` alone.

## Add slides to an existing React app

Your app needs Node 22.15 or newer and React 18 or 19 (with `react-dom`). Packing the libraries from a checkout needs the repository toolchain: Node 24.15+ (24.x) or 26+, and pnpm 12.25.1.
During the alpha, build the npm packages from a checkout once. From the checkout,
set the path to your application and pack the libraries into its vendor directory.

```sh
APP=/absolute/path/to/your/react-app
pnpm install --frozen-lockfile
pnpm build
mkdir -p "$APP/vendor/pptx-ui"
for package_dir in packages/*; do
  pnpm --dir "$package_dir" pack --pack-destination "$APP/vendor/pptx-ui"
done
cd "$APP"
npm install ./vendor/pptx-ui/*.tgz
```

Keep the tarballs alongside the app's lockfile so CI and teammates can install
the same build. Save this as `report.tsx`:

```tsx
import { Deck, Slide, Text } from "pptx-ui";

export default (
  <Deck>
    <Slide>
      <Text role="title">
        Renewals grew in both regions.
      </Text>
    </Slide>
  </Deck>
);
```

```sh
npm exec -- pptx-ui build report.tsx --out dist
npm exec -- pptx-ui preview report.tsx
```

You can omit `id` on `Deck`, `Slide` and `Text`. Add one when another element
needs to refer to it or when you want to [edit it by ID](../packages/pptx-ui/docs/editing.md).

Open `dist/report.pptx` and edit the title. In an application server route,
pass the same element to `await toPptx(report)` from `pptx-ui` and return the
bytes. The same call works in a browser, where the bytes become a download.

## Export a slide

During the alpha, run these commands from a checkout of PPTX UI. Install the Node.js and pnpm versions listed in the repository README.

```sh
pnpm install --frozen-lockfile
pnpm build
cp packages/pptx-ui/docs/illustration.tsx rhythm.tsx
pnpm exec pptx-ui build rhythm.tsx --out dist --name rhythm
```

Open `dist/rhythm.pptx` and select a drumstick or a beat label. Both are editable. The same directory contains the HTML preview, diagnostics and a manifest of the exported objects.

## Change the slide

Start the local preview and open the URL it prints. Edit a beat label in `rhythm.tsx` and save. Run the build command again to export the change.

```sh
pnpm exec pptx-ui preview rhythm.tsx
```

## Choose your next task

- [Compose a deck](../packages/pptx-ui/docs/authoring.md) with rows, text and slides.
- [Set up typography](../packages/pptx-ui/docs/typography.md) and [bring a shadcn theme](../packages/pptx-ui/docs/theming.md).
- [Serve a PowerPoint download](../packages/pptx-ui/README.md) from a React, Vue, Solid or Angular app.
- [Edit one slide by ID](../packages/pptx-ui/docs/editing.md) and keep the undo patch.
- [Give an agent the installed guide](../packages/pptx-ui/docs/llms.txt).
