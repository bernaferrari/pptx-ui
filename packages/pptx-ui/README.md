# pptx-ui

Write slides in React and get a PowerPoint file people can edit. The same import works in Node, in a server route and in the browser.

```sh
npm install pptx-ui react react-dom
```

```tsx
import { Deck, Slide, Tailwind, Text, render } from "pptx-ui";

const deck = (
  <Tailwind>
    <Deck>
      <Slide className="justify-center">
        <Text role="title">Quarterly review</Text>
      </Slide>
    </Deck>
  </Tailwind>
);

const bytes = await render(deck); // editable .pptx bytes (same as toPptx(deck))
const html = await render(deck, { html: true }); // standalone HTML preview (same as toHtml(deck))
```

`render` / `toPptx` return the bytes of a `.pptx`. They reject when the deck has compile errors, such as text that doesn't fit its box.

## In a browser

Bundlers pick the browser build automatically. Turn the bytes into a download:

```ts
import { PPTX_MEDIA_TYPE, toPptx } from "pptx-ui";

const bytes = await toPptx(deck);
const url = URL.createObjectURL(new Blob([bytes], { type: PPTX_MEDIA_TYPE }));
```

The browser build measures text with the fonts installed on the machine, and images must be PNG or JPEG data URLs.

Layout runs on Yoga, which is WebAssembly. If your site sends a Content Security Policy, add `'wasm-unsafe-eval'` to `script-src`. It allows compiling WebAssembly and nothing else; `eval` stays blocked.

## In a server route

```ts
import { toPptxResponse } from "pptx-ui";

export async function GET() {
  return toPptxResponse(deck, { filename: "review.pptx" });
}
```

`toPptxResponse` returns a standard Web `Response` with `Content-Type: PPTX_MEDIA_TYPE` and `Content-Disposition: attachment`, ready for Next.js, Hono, Remix, Cloudflare Workers, Bun, or Deno.

In Node, image `src` paths resolve against the working directory, or against `cwd` if you pass it.

## Check a deck without exporting

`compilePresentation(deck)` returns the laid-out deck and its diagnostics: text that overflows, shapes that overlap, low contrast and text below its minimum size.

```ts
const { diagnostics } = await compilePresentation(deck);
```

`toHtml(deck)` (or `renderHtmlDocument(compiled.deck)`) turns the deck into a standalone HTML preview.

## Write files from Node

`pptx-ui/node` writes the `.pptx` with an HTML preview, diagnostics and a layout snapshot next to it:

```ts
import { renderPresentation } from "pptx-ui/node";

await renderPresentation(deck, { outputPath: "dist/review.pptx" });
```

Pass `false` for `previewPath`, `diagnosticsPath` or `layoutSnapshotPath` to skip a sidecar. The [CLI](../cli/README.md) uses this for `pptx-ui build`.

## What's in the package

| Import           | What it gives you                                                                                                                                                                                                                                            |
| ---------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `pptx-ui`        | Every primitive (`Deck`, `Slide`, `Text`, `Table`, `Chart`, `Connector`…), every component (`Card`, `Badge`, `Flowchart`, `MetricCard`…), `Tailwind`, theme helpers, `render`, `toPptx`, `toHtml`, `toPptxResponse`, `compilePresentation` and the patch API |
| `pptx-ui/node`   | `renderPresentation` and `readGuide`                                                                                                                                                                                                                         |
| `pptx-ui/jsx`    | The same primitives for React-free JSX                                                                                                                                                                                                                       |
| `pptx-ui/studio` | File import, TSX write-back and template export used by the Studio                                                                                                                                                                                           |

For deck authoring, target discovery and patch examples, read the [agent guide](docs/llms.txt) or run `pptx-ui guide`.
