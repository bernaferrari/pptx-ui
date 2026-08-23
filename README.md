# PPTX UI

Write presentations in React. Compile to native, editable PowerPoint.

PPTX UI is the React Email of decks: a small typed primitive set, source-owned components, an HTML preview driven by the same compiled layout as the artifact, and source-aware errors that name the element, id and portable `file:line` when the authoring runtime provides a location. Native tables, charts, shadows, image fitting, and viewer typography remain documented approximations.

> Working name, architecture alpha.3. Packages live in this workspace; the npm scope and domain have not been reserved.

## Start in five minutes

```bash
pnpm install
```

```tsx
/** @jsxImportSource @pptx-ui/jsx */
import { Deck, Slide, Text } from "@pptx-ui/jsx";

export const deck = (
  <Deck id="hello" title="Hello" layout="wide">
    <Slide id="title-slide">
      <Text id="headline" role="title">
        Hello from PPTX UI
      </Text>
    </Slide>
  </Deck>
);
```

Preview the compiler-resolved layout and semantic values in HTML:

```bash
pptx-ui preview examples/hello/deck.tsx
```

That serves `/` (HTML), `/deck.pptx`, `/manifest.json`, `/diagnostics.json` and `/layout.json`. `pptx-ui dev` is an alias.

The preview shares resolved point geometry with PPTX output; it is not a claim
of pixel identity with PowerPoint or another viewer. See the
[renderer conformance matrix](docs/renderer-conformance.v1.json) for the exact,
preview-equivalent, and native-approximate boundaries.

Export without a server:

```bash
pptx-ui build examples/hello/deck.tsx --out dist
```

Or from Node, after the deck module is in memory:

```ts
import { renderPresentation } from "@pptx-ui/node";
import { deck } from "./deck.js";

await renderPresentation(deck, {
  outputPath: "hello.pptx",
});
```

## Optional local Studio

Studio is a compiler client, not a second document. Drafts stay in IndexedDB; the iframe is the inert compiled HTML.

```bash
pnpm studio
```

See the [five-minute Studio quickstart](docs/STUDIO_QUICKSTART.md) and the
[capability matrix](docs/STUDIO_CAPABILITIES.md).

That writes `hello.pptx`, an HTML preview, a manifest and diagnostics. Tables and charts are first-class too:

```tsx
import { Chart, Table } from "@pptx-ui/jsx";

<Table
  id="q4"
  header
  columns={[{ header: "Quarter" }, { header: "Uptime", align: "right" }]}
  rows={[["Q4", { text: "99.99%", align: "right" }]]}
/>
<Chart
  id="jobs"
  kind="bar"
  categories={["Q1", "Q2", "Q3", "Q4"]}
  series={[{ name: "Jobs", values: [12, 18, 24, 31] }]}
/>
```

The eight-slide showcase in this repo compiles with **zero errors, zero warnings and zero overflows** on Yoga + Skia.

## Product contract

PPTX UI is building a visual editor on presentation infrastructure, not cloning
PowerPoint's fragile coordinate model. The product contract is:

1. Authors and agents work with semantic components, not coordinates.
2. Themes and slide patterns encode design quality once.
3. Layout and text overflow are verified before export.
4. Important content remains natively editable in PowerPoint.
5. Viewer-specific compromises are explicit and recorded.
6. Every agent edit can be represented as a typed, reviewable, reversible patch.

## Quick tour

```tsx
/** @jsxImportSource @pptx-ui/jsx */
import { Deck, Slide, Row, Text } from "@pptx-ui/jsx";
import { MetricCard, researchTheme } from "@pptx-ui/components";

export const deck = (
  <Deck
    id="quarterly-review"
    title="Quarterly review"
    theme={researchTheme}
    compatibility="portable"
    layout="wide"
  >
    <Slide id="growth" title="Growth" style={{ gap: 24 }}>
      <Text id="growth-title" role="title">
        The product grew without sacrificing reliability.
      </Text>

      <Row style={{ flexGrow: 1, gap: 16 }}>
        <MetricCard value="42%" label="year-over-year growth" />
        <MetricCard value="99.98%" label="successful requests" tone="accent" />
      </Row>
    </Slide>
  </Deck>
);
```

The typed `style` API remains canonical. Tailwind-like utilities are an optional authoring layer:

```tsx
/** @jsxImportSource @pptx-ui/jsx */
import { Deck, Row, Slide, Text } from "@pptx-ui/jsx";
import { Tailwind } from "@pptx-ui/tailwind";

export const deck = (
  <Tailwind
    config={{
      theme: { extend: { colors: { brand: "176B68" } } },
    }}
  >
    <Deck theme={researchTheme} layout="wide">
      <Slide className="p-10 gap-5 bg-background">
        <Text className="h-[48pt] text-4xl font-bold text-brand max-lines-1 pptx-overflow-shrink">
          Native, editable output
        </Text>
        <Row className="flex-1 min-h-0 gap-4">…</Row>
      </Slide>
    </Deck>
  </Tailwind>
);
```

Unsupported responsive, hover and browser-only classes fail loudly. Utilities compile into semantic presentation styles before layout; PowerPoint never receives HTML or CSS.

```ts
import { renderPresentation } from "@pptx-ui/node";

const result = await renderPresentation(deck, {
  outputPath: "quarterly-review.pptx",
  // Yoga is the deterministic default. Pass layout: "static" explicitly for
  // the dependency-free engine; PPTX UI never switches engines implicitly.
  text: "skia",
  strict: true,
});

// Sidecars are written by default:
// quarterly-review.html
// quarterly-review.manifest.json
// quarterly-review.diagnostics.json
// quarterly-review.layout.json
```

The lower-level `compile`, `LayoutEngine`, `TextMeasurer` and renderer APIs remain public for products that need custom pipelines.

## Repository map

| Package | Responsibility |
|---|---|
| `@pptx-ui/core` | Semantic IR, themes, normalization, diagnostics, compilation and agent patches |
| `@pptx-ui/jsx` | Zero-dependency JSX runtime and presentation primitives |
| `@pptx-ui/react` | React 18.3 adapter with a private synchronous evaluator for supported hooks and context |
| `@pptx-ui/tailwind` | Optional presentation-safe utility compiler, `<Tailwind>` wrapper and `cn` helper |
| `@pptx-ui/text` | Unicode-aware wrapping, shrinking, truncation and pluggable measurement |
| `@pptx-ui/layout` | Layout contract, Yoga production engine and explicitly selected static engine |
| `@pptx-ui/render-pptx` | Native editable PPTX renderer and safe asset normalization |
| `@pptx-ui/render-html` | Standalone visual inspection preview |
| `@pptx-ui/components` | Polished themes, primitives and slide patterns |
| `@pptx-ui/registry` | Source registry validation and safe installation |
| `@pptx-ui/node` | One-call compile/render API for Node.js |
| `@pptx-ui/testing` | Structural assertions, layout snapshots and semantic diffs for presentation CI |
| `@pptx-ui/cli` | Live preview, build, lint, inspect, snapshot, diff and registry commands |

## Why Yoga—but behind an interface

The architecture uses Yoga for the production flexbox path because it is portable, fast and supports custom measurement functions. It is **not** exposed as the public API and it is **not** asked to emulate the whole browser. The CLI and Node facade select Yoga by default; `layout: "static"` is an explicit alternative, never an environment-dependent fallback.

Key decisions:

- canonical geometry uses points, not browser pixels;
- Yoga runs with point-scale rounding disabled;
- text is measured by PPTX UI through Yoga measure callbacks;
- CSS Grid is not emulated inside Yoga—`<Grid>` is a semantic composition of deterministic rows and columns;
- an independent `LayoutEngine` interface keeps a deterministic static engine for explicit offline, test, and isolated-service use and leaves room for a future Rust/Wasm engine.

The repository installs and executes `yoga-layout` in its verification suite.
Differential fixtures cover the supported flex subset, and a semantic parity test
requires both engines to emit the same non-geometric `LayoutNode` fields. This
does not make the static engine a complete Flexbox implementation. See
[ADR 0002](docs/decisions/0002-yoga-behind-layout-interface.md).

## React authoring contract

`@pptx-ui/react` evaluates real React 18.3 element trees through a private,
synchronous in-memory renderer. Pure function components, fragments, memo,
forwardRef, context, `useContext`, render-time `useState`, and `useMemo` are
supported. Effects, Suspense, class components, and asynchronous components fail
explicitly. Plain element-like objects use the lightweight expander and cannot
run hooks or context. React 19 is not currently claimed; see
[ADR 0010](docs/decisions/0010-react-18-synchronous-evaluator.md).

## Global theming

Themes use semantic pairs such as:

```ts
colors: {
  background,
  foreground,
  card,
  cardForeground,
  primary,
  primaryForeground,
  primaryInk,
  muted,
  mutedForeground,
  accent,
  accentForeground,
  accentInk,
  success,
  successForeground,
  successInk,
}
```

Surface pairs preserve the supplied brand color: `primary` is the fill and
`primaryForeground` is the content rendered on that fill. Presentation-specific
`*Ink` tokens solve a different problem: they are contrast-corrected versions of
the same hue for text and fine strokes on neutral slide surfaces. This prevents a
bright brand color from being silently darkened everywhere merely because it is
not readable as small text on white.

Components consume semantic tokens rather than brand-specific color names. The cascade is:

```text
default theme → deck theme → slide override → ThemeProvider / Box override
```

A brand can start with a small contract:

```ts
const theme = createBrandTheme({
  name: "Acme",
  primary: "176B68",
  accent: "6657D9",
  mode: "auto",
  fontFamily: "Arial",
});
```

The factory derives light or dark neutral surfaces, readable semantic foregrounds,
status pairs and chart colors. Explicit `colors` overrides remain available for
brands that already have an audited token system. Typography roles, spacing,
radii, shadows, slide padding and text-safety policies are also global tokens.
See [`docs/THEMING.md`](docs/THEMING.md).

## Optional Tailwind authoring

`@pptx-ui/tailwind` provides a React Email-style `<Tailwind config={...}>` boundary for developers who prefer utility classes. It does not execute arbitrary CSS. A static allowlist compiles directly into PPTX UI properties in canonical point units, preserving semantic theme tokens.

```tsx
<Tailwind
  config={{
    theme: { extend: { colors: { brand: "176B68" } } },
    aliases: {
      "surface-card": "bg-card border border-border rounded-lg shadow-sm",
    },
  }}
>
  <Deck>…</Deck>
</Tailwind>
```

The precedence contract is deterministic: project presets → theme extensions → aliases/custom utilities → `className` from left to right → explicit `style`. The alpha supports flex layout, spacing, sizing, positioning, typography, semantic colors, borders, shadows, text-overflow policy, image fitting and native shape/line paint. Responsive and state variants are rejected because a slide has no runtime viewport or hover state.

See [`docs/TAILWIND.md`](docs/TAILWIND.md) and [ADR 0006](docs/decisions/0006-tailwind-is-a-safe-utility-adapter.md).

## Source-owned registry

The local registry follows the source-ownership idea: components are copied into the consumer repository, where humans and agents can inspect and change them.

```bash
pptx-ui registry validate registry/registry.json
pptx-ui add evidence-gap-contribution \
  --registry registry/registry.json \
  --root ./my-project
```

The installer resolves registry dependencies, refuses accidental overwrites, prevents path traversal and reports package dependencies without silently editing the package manager state.

## Agent operations

Stable explicit IDs are part of the API:

```ts
import {
  applyDeckPatch,
  computeDeckRevision,
  DECK_PATCH_SCHEMA_VERSION,
} from "@pptx-ui/core";

const revision = computeDeckRevision(deck);
const applied = applyDeckPatch(deck, {
  schemaVersion: DECK_PATCH_SCHEMA_VERSION,
  id: "agent-edit-0042",
  baseRevision: revision,
  actor: "presentation-agent",
  reason: "Clarify the primary takeaway",
  operations: [
    {
      type: "set-text",
      targetId: "growth-title",
      text: "Growth accelerated while reliability improved.",
    },
  ],
});

// applied.inverse is a ready-to-review undo patch.
```

The alpha patch protocol supports `set-text`, `set-props`, `replace-node`,
`remove-node` and `insert-child`, with optimistic revision checks, audit entries
and generated inverse operations. Inserted and replacement nodes use a JSON-safe
serialized form, so a patch and its inverse survive storage, transport and replay.
The manifest and layout snapshot carry the same source revision for auditable
compile/render loops. See [`docs/AGENTS.md`](docs/AGENTS.md).

## Compatibility profiles

- `native`: preserve supported source formats and maximize editability;
- `powerpoint-safe`: conservative PowerPoint-oriented output;
- `google-slides-safe`: avoid assets known to be fragile after import;
- `portable`: lowest-common-denominator profile for broad interchange.

The current safe profiles normalize SVG, WebP and AVIF images to PNG. Semantic text, boxes, shapes and lines remain native objects. Every conversion is recorded in the manifest.

The linter also evaluates text contrast against the native paint order. It can
reason about text over earlier sibling shapes and alpha-composited surfaces rather
than assuming the nearest parent is the background. Text over image pixels is
reported as unverifiable instead of producing a confident but incorrect result.

## Local development

The intended workspace manager is pnpm:

```bash
corepack enable
pnpm install
pnpm verify
```

This artifact was built in an offline environment that already provided a small set of global dependencies. For that environment only:

```bash
npm run bootstrap:local
npm run verify
```

Useful commands:

```bash
pnpm build
pnpm test
pnpm example
pnpm benchmark
pnpm pack:source

node packages/cli/dist/bin.js preview examples/hello/deck.tsx
node packages/cli/dist/bin.js lint examples/hello/deck.tsx
node packages/cli/dist/bin.js build examples/hello/deck.tsx --out artifacts/hello
node packages/cli/dist/bin.js preview examples/research-deck/dist/deck.js --cwd examples/research-deck
```

Single-file `.tsx` / `.ts` / `.jsx` decks load directly. Multi-file TypeScript
graphs still need `tsc`, Vite or tsup — the preview server is not a second
bundler. Direct TSX loading attaches project-relative source locations to
primitives and carries them through Tailwind transforms, normalization, layout,
diagnostics, manifests, and layout sidecars. Files outside the project root are
reduced to a basename so portable artifacts do not disclose absolute paths.

## Deliberate alpha limits

The alpha does not yet provide:

- arbitrary HTML/CSS conversion; Tailwind support is intentionally a constrained static subset;
- arbitrary PPTX import or lossless round-trip editing;
- React effects, Suspense, async components, class components, or an unverified React 19 evaluator;
- an integrated TSX bundler inside the preview server;
- connector routing or a diagram layout engine;
- a proprietary PowerPoint/Google Slides/Keynote render farm;
- a pixel-WYSIWYG editor; experimental Studio exposes only the ADR 0009 semantic verb set.

Those are staged work, not hidden claims. The first release should earn trust as a compiler and verification runtime before it grows an editor.

## Documentation

- [`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md)
- [`docs/THEMING.md`](docs/THEMING.md)
- [`docs/TAILWIND.md`](docs/TAILWIND.md)
- [`docs/SOURCE_WRITEBACK.md`](docs/SOURCE_WRITEBACK.md)
- [`docs/AGENTS.md`](docs/AGENTS.md)
- [`docs/COMPATIBILITY.md`](docs/COMPATIBILITY.md)
- [`docs/FIRST_TWO_WEEKS.md`](docs/FIRST_TWO_WEEKS.md)
- [`docs/ROADMAP.md`](docs/ROADMAP.md)
- [`docs/decisions/`](docs/decisions/) — accepted architecture decisions
- [`CHANGELOG.md`](CHANGELOG.md)

## License

MIT for the alpha, to keep the compiler, component patterns and agent protocol easy to adopt and embed.
