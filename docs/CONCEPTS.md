# PPTX UI in five minutes

Read this page once before the guides. It names the handful of ideas the rest of
the docs assume.

## One tree, two outputs

You write a deck as a tree of elements, in React or in the zero-dependency JSX
runtime. PPTX UI never treats HTML as the document. The tree is the document,
and both outputs are drawn from it:

```text
deck.tsx ─▶ semantic tree ─▶ normalized IR ─▶ layout ─▶ .pptx  (native, editable)
                                  │                   └▶ .html (preview)
                                  └▶ lint + diagnostics
```

1. **Evaluate.** React components run once, including async ones, and produce
   the semantic tree. `<Tailwind>` classes compile into typed styles at this
   step.
2. **Normalize.** Themes resolve into concrete values. Every node gets an ID.
   Authoring mistakes become errors that name the element and source line.
3. **Lay out.** A flexbox engine (Yoga by default) measures text with real font
   metrics and places every node, in points.
4. **Render.** The PPTX renderer writes native text boxes, shapes, tables and
   charts. The HTML renderer draws the same layout for preview.

## The pieces you touch

| Concept     | What it is                                                                                                                                                                                    |
| ----------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Primitives  | `Deck`, `Slide`, `Box`/`Row`/`Column`/`Grid`, `Text`, `Shape`, `Line`, `Image`, `Table`, `Chart`, `Connector`, `Notes`. Rich text uses `Strong`, `Em`, `Link`, `Span`, `List` and `ListItem`. |
| Components  | Plain functions built from primitives, such as `MetricCard`. Slide patterns such as `TitleSlide`, `BulletsSlide` and `ComparisonSlide` are whole slides with content budgets.                 |
| Theme       | Named tokens (`colors.primary`, `typography.title`) that you override with `defineTheme` or import from shadcn CSS. Components use tokens, not literal colors.                                |
| Points      | The only unit. A 16:9 slide is 960 × 540 pt.                                                                                                                                                  |
| IDs         | Give every slide, region and editable text an `id`. Agents and patches target these. Generated IDs, such as `intro/text-2`, are for diagnostics only.                                         |
| Diagnostics | Every problem is reported, never silently fixed: overflow, low contrast, text shrunk below `minFontSize`, unsupported features. Errors stop `pptx-ui build`.                                  |

## Editing without rewriting

Two JSON formats let tools and agents change a deck safely:

- **DeckSpec** is the deck as data (`pptx-ui source deck.tsx`). Its revision is
  a hash of the content.
- **DeckPatch** is a small list of operations, such as `set-text` on an explicit
  ID, pinned to a `baseRevision`. Applying a patch returns the new document and
  an inverse patch for undo. A stale revision is rejected, never merged.

The MCP server (`pptx-ui mcp`) exposes the same loop to agents: inspect, patch,
compile, lint and render.

## What it deliberately does not do

- It is not a pixel editor. Browser layout and freeform x/y are never the source
  of truth. Use absolute positioning only for overlays and diagrams.
- It does not rasterize text to make it fit. Meaningful content stays native and
  editable in PowerPoint.
- It does not accept arbitrary CSS, hover states or responsive variants. A slide
  is a fixed canvas.

## Where to go next

- [Getting started](GETTING_STARTED.md): install, write a slide, build and
  preview.
- [Authoring guide](../packages/pptx-ui/docs/authoring.md): every element, with
  examples.
- [Components](COMPONENTS.md): what ships, and the slide patterns.
- [Architecture](ARCHITECTURE.md): the packages and how they depend on each
  other.
