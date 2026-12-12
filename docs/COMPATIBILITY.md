# Compatibility model

Presentation compatibility is a build target. PPTX UI does not assume that a file that opens in one viewer will render identically everywhere.

## Profiles

| Profile              | Intent                                                  | Current asset policy                 |
| -------------------- | ------------------------------------------------------- | ------------------------------------ |
| `native`             | Maximum native fidelity for the primary PowerPoint path | Preserve supported image sources     |
| `powerpoint-safe`    | Conservative PowerPoint interoperability                | Normalize risky modern image formats |
| `google-slides-safe` | Reduce failures after Google Slides import              | Normalize SVG, WebP and AVIF to PNG  |
| `portable`           | Lowest-common-denominator interchange                   | Normalize SVG, WebP and AVIF to PNG  |

A slide can declare ordered click-to-appear steps using `reveals`. The native profile writes PowerPoint animation timing. Each safe profile and the portable default write one editable slide per state. HTML previews show all states in order. See the [quarterly review viewer results](VIEWER_VALIDATION.md#quarterly-review-reveal-check-2-december-2026).

The Google Slides import of the viewer fixture retained the editable text and table and converted the native chart to an image. See [dated viewer results](VIEWER_VALIDATION.md#fixture-results-2-december-2026). When a deck's profile targets Google Slides (`google-slides-safe` or `portable`), lint reports `chart/image-in-google-slides` for each chart, at info level because the conversion happens in Google's importer rather than in the exported file. If people will edit the numbers in Google Slides, show them in a native `Table` next to the chart.

The profile is stored in the layout deck and manifest.

## Native editability

The current PPTX renderer writes:

- text as PowerPoint text boxes;
- surfaces and marks as shapes;
- connectors as lines;
- media as images;
- notes as slide notes;
- semantic IDs as object names.

A container background may be emitted as a native surface shape. Child content remains separate and editable.

## Asset conversion

Safe conversion is explicit:

1. resolve the local or data-URL source;
2. inspect the media type;
3. convert risky formats through Sharp;
4. emit PNG bytes;
5. record the node ID, source and output media type in the manifest.

The manifest records the author-provided file reference, not the build
machine's resolved absolute path. Data-URL payloads are represented by their
authored media metadata plus a `[redacted]` marker so encoded asset bytes are
not copied into JSON sidecars. This keeps artifacts portable and avoids
leaking local filesystem structure or embedded image contents.

### Remote images

Builds never download on the deck's say-so. An `https:` image is fetched only
when the code running the build allows its host:

```ts
await toPptx(deck, { remoteImages: { allow: ["images.example.com", "*.cdn.example.com"] } });
```

```sh
pptx-ui build deck.tsx --out dist --allow-image-host images.example.com
```

Hosts that resolve to private or local addresses, redirects, non-image bytes
and bodies over 25 MB are refused. `http:` sources are a lint error. Pin a
remote image with `integrity="sha256-…"` so a changed file fails the build;
without a pin, lint notes that rebuilds may differ. Downloading the image into
the project, or importing it (`import logo from "./logo.png"`), avoids the
network entirely.

### Paint transparency

`backgroundOpacity`, `borderOpacity` and `colorOpacity` (Tailwind:
`bg-primary/50`, `border-border/40`, `text-foreground/60`, `fill-*/…`,
`stroke-*/…`) export as native per-paint alpha, so children stay opaque and
every viewer that reads solid fills renders them. See
[ADR 0026](decisions/0026-per-paint-alpha.md).

Fully transparent containers export as hidden native groups. Fractional group opacity uses a DrawingML group effect. Its appearance depends on the viewer and is flagged as approximate in the preview and manifest.

## Text risk

A successful local measurement does not guarantee identical viewer line breaks. Risks include:

- missing fonts;
- font substitution;
- different shaping engines;
- PowerPoint versus Google Slides text margins;
- line-spacing interpretation;
- platform-specific glyph metrics.

Mitigations already present:

- conservative safety factors;
- explicit maximum lines;
- minimum font sizes;
- overflow diagnostics;
- paint-order-aware contrast checks for native fills and transparent surfaces;
- broad-availability fonts in the showcase;
- a deck font registry, viewer availability lint and viewer font names in PPTX (below);
- line-break drift measured from any viewer's PDF export (see [viewer validation](VIEWER_VALIDATION.md#line-break-drift));
- per-target text margins: `textMetrics.targets` sets the safety factors for one compatibility profile (see [Theming](THEMING.md#text-metrics-are-theme-policy)).

Text over an image is checked against the image's own pixels: the compiler
decodes a thumbnail (with `sharp` in Node, `OffscreenCanvas` in a browser),
samples a grid under the text through the image's `fit`, and composites any
translucent surface in between. If the image cannot be read, lint reports
`a11y/contrast-unchecked` instead of passing it. See
[ADR 0027](decisions/0027-remote-images-and-image-contrast.md).

Planned mitigations:

- fallback metric simulation;
- calibration by font, role and viewer, from recorded drift reports.

### Fonts

Declare the fonts a deck uses on `<Deck fonts>`:

```tsx
<Deck
  compatibility="powerpoint-safe"
  fonts={[
    {
      family: "Acme Sans",
      files: [{ path: "fonts/AcmeSans-Regular.ttf" }, { path: "fonts/AcmeSans-Bold.ttf", weight: 700 }],
      fallback: "Liberation Sans",
      availableIn: ["powerpoint"],
    },
  ]}
>
```

- `files` are loaded into the Skia measurer before layout, so line breaks use the
  real font. Paths resolve against the working directory and never appear in
  layout snapshots or manifests.
- `fallback` is measured when the family is not installed. A declared fallback
  is reported as `font/fallback` (info) instead of `font/missing` (warning).
- `availableIn` overrides the built-in viewer table. Without it,
  `font/unavailable-in-viewer` warns when a family is not known to ship with
  every viewer the compatibility profile targets: PowerPoint for `native` and
  `powerpoint-safe`, Google Slides for `google-slides-safe`, and PowerPoint,
  Google Slides and Keynote for `portable`.

Layout measures metric-compatible open families (Liberation Sans, Liberation
Serif, Liberation Mono, Arimo, Tinos, Cousine, Carlito, Caladea), and PPTX files
name the viewer font they match: Arial, Times New Roman, Courier New, Calibri or
Cambria. Line breaks do not change, and PowerPoint opens the file without
substitution.

### Scripts and direction

- Chinese and Japanese break between characters, with basic kinsoku rules: no
  line starts with closing punctuation or small kana, and no line ends with an
  opening bracket. Latin words inside CJK text stay whole.
- Thai, Lao, Khmer and Myanmar break at word boundaries from `Intl.Segmenter`.
- Korean and other spaced scripts break at spaces.
- A paragraph whose first strong letter is Arabic, Hebrew or another
  right-to-left script is right-aligned unless `textAlign` says otherwise, and is
  written as an RTL paragraph (`rtl="1"`) in PPTX and `direction:rtl` in HTML.

Shaping comes from Skia during measurement and from each viewer during display.
Record drift for complex scripts per viewer before relying on exact breaks.

## Accessibility

- **Slide titles.** The first visible text with role `title` or `display`
  becomes the slide's title placeholder, which is what screen readers and
  PowerPoint's Accessibility Checker look for. A slide that only has
  `<Slide title>` gets an off-slide title placeholder. A slide with neither is
  reported as `a11y/missing-slide-title`.
- **Reading order.** Assistive technology reads objects in paint order.
  `a11y/reading-order` warns when an object sits entirely above one read before
  it in the same column. Move it earlier in source, or set
  `style.readingOrder: "source"` on a region whose source order is the intended
  order (`Flowchart` does this).
- **Alternative text.** Images need `alt` unless marked `decorative`, which
  writes Office's decorative flag. Charts use `alt` or a summary generated from
  their data (`a11y/chart-summary` notes when the summary is generated).
- **Manifest.** Each slide records `accessibility.titleSource`, `titleNodeId`
  and `readingOrder` by node id.

Title placeholder behavior in PowerPoint, Keynote and Google Slides is
unverified until the viewer matrix runs. The markup passes the ECMA-376 schema
check.

## Current validation status

The machine-readable [renderer conformance matrix](../packages/pptx-ui/docs/renderer-conformance.v1.json)
classifies every current primitive and public visual property. Both renderers
consume the same `LayoutDeck`, so resolved frames and compiler-selected text
lines are exact layout evidence. Browser-native equivalents cover ordinary
fills, borders, shapes, lines, and alignment. PowerPoint-native tables and
charts, viewer typography, shadows, corner geometry, and image fitting are
explicitly `native-approximate`; the HTML output labels native tables and charts
with `data-preview-fidelity="native-approximate"`. The same metadata covers
viewer text metrics, surface effects, image fitting, and native slide state.
Hidden slides remain visible but labeled and visually muted in the inspection
preview; notes are preserved in inert hidden markup. The PPTX manifest repeats
the fidelity and reason codes for each slide and node, so downstream tools do
not need to infer confidence from HTML styling.

For an automatically sized, single-line text box that exactly fits its contents,
PPTX export disables soft wrapping. This keeps a label on one line when a viewer
measures its last character slightly wider. Editing it in PowerPoint can extend
the line beyond the original frame. Give the text an explicit width when you
want longer replacement copy to wrap inside a bounded region.

The matrix is a coverage contract, not proprietary-viewer evidence. New visual
properties must be classified and tested in the same change.

`npm run visual:example` writes a dedicated renderer-conformance HTML, PPTX,
PDF, and first-slide PNG under `artifacts/render/` through LibreOffice in
addition to the showcase montage.

`exact-layout` is deliberately narrow: HTML and PPTX receive the same resolved
point frame or compiler-selected line data. `preview-equivalent` means the HTML
renderer expresses the same intent with browser-native markup.
`native-approximate` means the editable PPTX object delegates behavior to the
viewer and the HTML is schematic. None of these classifications assert
pixel-identical output from PowerPoint, Google Slides, or Keynote.

The alpha has been validated in this environment by:

- TypeScript compilation;
- semantic and layout tests;
- real Yoga execution, supported-subset differential fixtures, and complete
  non-geometric `LayoutNode` parity with the explicitly selected static engine;
- renderer conformance coverage and HTML/PPTX structural fixtures;
- PptxGenJS package creation;
- ZIP media inspection;
- LibreOffice headless conversion to PDF;
- image rendering and montage inspection.

Keynote and LibreOffice exported the fixture to PDF. Google Slides retained its title
and table and imported its chart as an image. PowerPoint verification requires an
Office-equipped runner. The [viewer report](VIEWER_VALIDATION.md) describes the fixtures
and the scope of each check.

## PPTX UI-owned source recovery

Studio-owned exports embed a canonical, hashed DeckSpec in a namespaced OOXML
custom XML part. This supports the exact promise **“PPTX UI-owned PPTX — lossless
source round trip”** for unchanged files produced by PPTX UI. It does not imply
semantic reconstruction of arbitrary PPTX objects.

The reader distinguishes three tiers:

- `owned`: registered source relationship, content type, envelope, hash, graph,
  and semantic revision all validate;
- `no-source`: a valid foreign or legacy PPTX has no PPTX UI source part;
- `invalid`: a claimed owned source is missing, malformed, too large, unsupported,
  or altered. The importer refuses it rather than reconstructing objects.

LibreOfficeDev 26.8.0.0.alpha0 produced a structurally valid PPTX in the automated
save probe but stripped the custom XML source item. Keynote 14.5 was detected
on the test host. Keynote, PowerPoint and Google Slides source preservation remains unverified. Keep the separate DeckSpec JSON export as the durable
escape hatch whenever a deck will pass through another viewer. Full spike details
are in [`research/007-owned-pptx-package-spike.md`](research/007-owned-pptx-package-spike.md).

## Foreign PowerPoint template bridge

The distinct **template bridge** accepts a bounded foreign `.pptx` and exposes
slide size, theme colors, declared/embedded font metadata, masters, layouts, and
placeholder geometry/type/name. Users explicitly map current DeckSpec text or
embedded images to supported placeholders before exporting a new copy.

It does not reconstruct arbitrary objects, SmartArt, animations, charts, OLE,
media, or unknown extensions as DeckSpec nodes. Those parts remain opaque and
must be byte-identical unless they are named package infrastructure changed by
adding the bound slide. Every export includes a part-hash preservation report;
the original upload remains unchanged and downloadable until the local session
expires.

`@office-kit/pptx` 0.30.0 is exact-pinned behind a Node >=22.18 runtime check.
The published packages declare Node 22.15+; CI installs the packed packages on Node 22 and builds a deck. Developing the repository needs Node 24.15+ on the 24.x line or Node 26+. LibreOfficeDev 26.8 produced a copy
that remained inspectable in the automated probe. Keynote 14.5 was detected
on the test host. The proprietary viewer checks remain unverified. Dependency,
license, performance, preservation, and viewer evidence is recorded in
[`research/008-foreign-template-dependency-spike.md`](research/008-foreign-template-dependency-spike.md).

## Automated export checks

`pnpm verify:ooxml` validates generated PresentationML and DrawingML against
the [ECMA-376 Transitional schemas](https://ecma-international.org/publications-and-standards/standards/ecma-376/).
Run `pnpm example` first and install `xmllint` locally. The script checks the
schema archive checksum before use. `pnpm visual:example` exports the showcase
through LibreOffice and checks the slide count and PNG content.

## Planned render matrix

A compatibility CI service should capture:

- source revision;
- compiler version;
- compatibility profile;
- viewer and platform version;
- imported/exported file hash;
- slide screenshots;
- object-count and missing-media checks;
- visual diff score;
- text-wrap and clipping detections.

The service should retain the original PPTX and any viewer-exported round-trip file to diagnose dropped features.

## Failure policy

A renderer feature must choose one behavior:

1. emit a native object;
2. emit a documented hybrid/raster fallback;
3. emit a diagnostic and continue when allowed;
4. fail under strict mode.

“Looks fine in the HTML preview” is never sufficient evidence for PPTX compatibility.
