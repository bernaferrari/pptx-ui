# @pptx-ui/export

Generate an editable PowerPoint in a Node.js 22+ route, worker or script. Give the renderer a deck built with ordinary functions or a saved `DeckSpec`. The package supplies the layout engine and font measurement. It has no React dependency.

## Write a file

From the built alpha checkout, save this as `report.mjs` at the repository root and run `node report.mjs`.

```js
import { writeFile } from "node:fs/promises";
import { Deck, Slide, Text, renderToPptx } from "@pptx-ui/export";

const deck = Deck({
  id: "library",
  children: Slide({
    id: "attendance",
    style: { padding: 48 },
    children: Text({ id: "visits", role: "title", children: "610 library visits this week" }),
  }),
});

const { bytes } = await renderToPptx(deck);
await writeFile("report.pptx", bytes);
```

## Download from a web app

Put the [weekly report handler](examples/weekly-report.mjs) on your Node server at `/reports/weekly`. It accepts a standard `Request` and returns a `Response`. The example includes two weeks of sample data, an editable table, a download filename and a 404 for unknown weeks. For example, in a Next.js App Router project, copy the handler into `app/reports/weekly/route.js` and use the Node runtime. Replace the sample lookup with your application's report query.

Use an ordinary link in the client. A static report needs only `<a href="/reports/weekly?week=2026-W47">Download PowerPoint</a>`. For a week picker, share this URL builder and bind the current selection in your template.

```js
const reportUrl = (week) => "/reports/weekly?" + new URLSearchParams({ week });
```

| Client                       | Link with the selected week                             |
| ---------------------------- | ------------------------------------------------------- |
| React state                  | `<a href={reportUrl(week)}>Download PowerPoint</a>`     |
| Vue ref in a template        | `<a :href="reportUrl(week)">Download PowerPoint</a>`    |
| Angular signal in a template | `<a [href]="reportUrl(week())">Download PowerPoint</a>` |
| Solid signal                 | `<a href={reportUrl(week())}>Download PowerPoint</a>`   |

Keep the exporter server-side. The browser only needs the download URL. The default font measurer uses a native Skia binary, so deploy on a supported Node platform with the fonts your deck uses.

## Handle the result

`renderToPptx(deck, options?)` returns `bytes`, `mediaType`, compiler `diagnostics` and `convertedAssets`. It rejects on compilation errors by default. Pass `cwd` to resolve relative image paths against your template's directory. The renderer writes no output files. To send a response from your own route, use the returned media type:

```js
const { bytes, mediaType } = await renderToPptx(deck);
return new Response(bytes, {
  headers: {
    "Content-Type": mediaType,
    "Content-Disposition": 'attachment; filename="report.pptx"',
  },
});
```

For React-authored slides, import the components and `toPptx` from `pptx-ui`. `toPptx` returns only the bytes, and it also runs in the browser.
