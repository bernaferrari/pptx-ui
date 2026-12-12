# Optional Tailwind authoring

PPTX UI supports an optional Tailwind-like authoring layer (`<Tailwind>` from `pptx-ui`).
It is intentionally a **presentation-safe utility compiler**, not a browser CSS runtime.

The goal is to preserve the useful ergonomics of Tailwind—compact utility strings,
conditional composition, project-owned tokens and predictable precedence—while compiling
directly into PPTX UI's semantic style model.

## Basic usage

```tsx
import { Deck, Row, Slide, Tailwind, Text } from "pptx-ui";

export const deck = (
  <Tailwind
    config={{
      theme: {
        extend: {
          colors: {
            brand: "#176B68",
          },
        },
      },
    }}
  >
    <Deck layout="wide">
      <Slide className="p-10 gap-5 bg-background">
        <Text className="h-[48pt] text-4xl font-bold text-brand max-lines-1 pptx-overflow-shrink">
          Native, editable output
        </Text>

        <Row className="flex-1 min-h-0 gap-4">{/* source-owned components and primitives */}</Row>
      </Slide>
    </Deck>
  </Tailwind>
);
```

The same wrapper works with the lightweight `@pptx-ui/react` adapter. The adapter
expands pure user components first, then applies the Tailwind transform to the fully
expanded semantic subtree. This allows classes inside source-owned components to work
without introducing a browser renderer or CSS cascade.

## Bring a shadcn theme

To expose a theme's colors and radii as utilities, wrap the deck with `themeUtilities(theme)`. To reuse an app's shadcn/ui palette, read it with `pptx-ui/shadcn` first. In React, import `Tailwind` and `themeUtilities` directly from `pptx-ui` (or `@pptx-ui/react`). See the [runnable example and supported variables](../packages/pptx-ui/docs/theming.md) or run `pptx-ui guide theming`.

## The contract

The Tailwind adapter follows five rules:

1. **Static classes only.** There is no runtime viewport, hover state or browser media query.
2. **Canonical geometry is points.** The default spacing rhythm is 4pt, so `p-4` is 16pt.
3. **Semantic tokens remain semantic.** `bg-card` resolves to `token("colors.card")`, not a copied hex value.
4. **Classes compile left to right.** Later utilities override earlier utilities.
5. **Explicit `style` props win.** They are the final, typed escape hatch.

`className` without a surrounding `<Tailwind>` fails during normalization. It is never
silently ignored.

## Why points instead of rem

A presentation is a fixed physical canvas. PPTX UI therefore uses points as its canonical
unit rather than browser `rem` or CSS pixels.

The default `pointBasedPreset` uses a 4pt spacing rhythm:

| Utility | Result |
| ------- | -----: |
| `p-1`   |    4pt |
| `p-2`   |    8pt |
| `p-3`   |   12pt |
| `p-4`   |   16pt |
| `gap-6` |   24pt |

Arbitrary values support explicit units:

```tsx
<Box className="w-[4.5in] h-[180pt] p-[12pt]" />
<Box className="w-[320px]" /> // 240pt at 96 CSS px per inch
<Box className="w-1/2 -left-1/2" />
```

Unit conversion happens before layout:

- `pt` remains points;
- `px` converts at 0.75pt per CSS pixel;
- `in`, `cm` and `mm` convert to physical points;
- percentages remain percentages for the layout engine.

## Theme configuration

The configuration surface is deliberately familiar:

```ts
const config = {
  includeDefaultPreset: true,
  presets: [companyPreset],
  theme: {
    extend: {
      colors: {
        brand: "#176B68",
        "brand-soft": "#DDF3EF",
      },
      spacing: {
        "18": 72,
      },
      fontSize: {
        hero: [48, { lineHeight: 1.02, letterSpacing: -0.8 }],
      },
    },
  },
};
```

The built-in point-based theme exposes semantic presentation colors:

```text
background · foreground
card · card-foreground
primary · primary-foreground · primary-ink
accent · accent-foreground · accent-ink
muted · muted-foreground
success · warning · destructive · info
border · ring
```

Font families map to global theme tokens:

```text
font-sans · font-display · font-serif · font-mono
```

This keeps Tailwind utilities and source-owned components on the same global theme
contract. A scoped `ThemeProvider` changes both consistently.

## Source-owned aliases and utilities

Aliases are analogous to small semantic utility recipes:

```ts
const config = {
  aliases: {
    "surface-card": "bg-card border border-border rounded-lg shadow-sm",
    "type-takeaway": "font-display text-3xl font-bold tracking-tight text-primary-ink",
  },
};
```

Custom utilities can provide typed PPTX UI styles directly:

```ts
const config = {
  utilities: {
    "safe-title": {
      fontSize: 34,
      minFontSize: 26,
      maxLines: 1,
      overflow: "shrink",
    },
  },
};
```

Aliases and utilities are source-controlled and deterministic. They do not create a
second runtime styling language.

## Conditional classes

`cn` is a tiny zero-dependency class combiner:

```tsx
import { cn } from "@pptx-ui/core/tailwind";

<Box className={cn("surface-card p-5", selected && "border-primary", compact ? "gap-2" : "gap-4")} />;
```

## Supported utility families

The table below shows examples. The [generated utility reference](TAILWIND_REFERENCE.md)
lists every utility the compiler accepts, which primitives take it and which style
properties it sets. It is rebuilt from the compiler with `pnpm docs:tailwind`, and a
test fails when it falls out of date.

| Family              | Examples                                                                                               |
| ------------------- | ------------------------------------------------------------------------------------------------------ |
| Flex layout         | `flex-row`, `flex-col`, `flex-1`, `grow`, `shrink-0`                                                   |
| Alignment           | `items-center`, `justify-between`, `self-end`                                                          |
| Positioning         | `relative`, `absolute`, `inset-0`, `top-[24pt]`, `-left-1/2`                                           |
| Spacing             | `p-4`, `px-6`, `mt-2`, `gap-4`, `gap-x-3`                                                              |
| Sizing              | `w-full`, `w-1/2`, `h-[180pt]`, `min-h-0`, `basis-1/3`                                                 |
| Surfaces            | `bg-card`, `border`, `border-border`, `rounded-xl`, `shadow-sm`                                        |
| Typography          | `text-4xl`, `font-bold`, `font-display`, `leading-tight`, `tracking-wide`, `text-balance`, `text-wrap` |
| Text policy         | `max-lines-2`, `line-clamp-3`, `pptx-overflow-shrink`                                                  |
| Presentation policy | `allow-overlap`, `allow-outside`, `z-20`, `rotate-3`                                                   |
| Images              | `object-contain`, `object-cover`, `object-fill`                                                        |
| Native paint        | `fill-primary`, `stroke-border`, `stroke-2`                                                            |
| Color alpha         | `bg-card/80`, `text-foreground/60`, `border-border/50`, `fill-primary/[0.35]`                          |

Arbitrary color and font values are supported where the semantic PPTX model has a
direct representation:

```tsx
<Text className="text-[#142638] font-[Arial] text-[27pt]" />
<Shape className="fill-[token(colors.primary)] stroke-[#FFFFFF]" />
```

A `/alpha` modifier on a color sets that paint's own transparency
(`backgroundOpacity`, `colorOpacity`, `borderOpacity`), which PowerPoint stores on
the fill, line or text itself. `opacity-*` still fades the whole node and its
children. Slide backgrounds and `Line` strokes take no alpha modifier.

## Deliberately unsupported

The following are rejected by default:

- responsive prefixes such as `md:`;
- state variants such as `hover:` and `focus:`;
- `dark:` and browser color-scheme variants;
- pseudo-elements and selectors;
- CSS Grid semantics;
- filters, backdrop filters and blend modes;
- arbitrary CSS declarations;
- `!important`;
- browser-only layout assumptions.

A presentation has no runtime viewport or hover state, and PowerPoint is not a CSS box
renderer. Failing loudly is safer than producing output that looks correct in HTML but
breaks after export.

For exploratory migrations, `unsupported: "ignore"` returns diagnostics instead of
throwing:

```ts
const diagnostics = [];

<Tailwind
  config={{
    unsupported: "ignore",
    onDiagnostic: (diagnostic) => diagnostics.push(diagnostic),
  }}
>
  {deck}
</Tailwind>
```

This mode should not be used for strict production builds.

## Why the alpha does not run arbitrary Tailwind-generated CSS

Tailwind CSS ultimately emits browser CSS. Parsing that output back into a presentation
model would reintroduce selectors, cascade, CSS variables, `calc()`, browser units and
properties with no native PowerPoint equivalent.

The alpha therefore compiles supported utility names directly into semantic PPTX UI
properties. This gives:

- deterministic output;
- small dependency surface;
- precise target validation;
- semantic theme-token preservation;
- useful error locations;
- no CSS parser in the build path.

To reuse an app's Tailwind v4 design tokens, `importTailwindTheme(css)` from
`pptx-ui/shadcn` reads its `@theme` variables into a `TailwindPreset`
([guide](../packages/pptx-ui/docs/theming.md#import-a-tailwind-v4-theme)). The importer
emits preset scales, not CSS, so every imported utility still passes through the same
presentation-safe property allowlist; arbitrary CSS does not become the source of truth.
See [ADR 0028](decisions/0028-target-text-margins-and-tailwind-theme-import.md).

## Precedence

```text
preset utilities
  → project presets
    → theme configuration
      → aliases and custom utilities
        → className, left to right
          → explicit style prop
```

Scoped PPTX UI theme resolution happens later during layout, so semantic token references
remain live through the authoring transform.

## Agent inspection

Agents should not guess which browser classes are supported. The package exports a machine-readable capability summary and a non-throwing probe:

```ts
import { inspectClassName, tailwindCapabilities } from "@pptx-ui/core/tailwind";

console.log(tailwindCapabilities.canonicalUnit); // "pt"

const probe = inspectClassName("p-4 hover:bg-primary unknown-filter", {}, { nodeType: "box", path: "candidate-card" });

// probe.style contains the valid p-4 result.
// probe.diagnostics describes the invalid classes without throwing.
```

Committed builds should still use the default strict mode. `inspectClassName` is intended for planning, migrations, registry validation and agent candidate generation.

## Testing guarantees in alpha.2

The Tailwind adapter has focused coverage for:

- point-based scales;
- class order and style precedence;
- arbitrary unit conversion;
- aliases and custom utilities;
- unsupported variants;
- unresolved `className` detection;
- zero-dependency JSX transformation;
- transformation after React component expansion;
- native primitive prop patching;
- conditional class composition.

See `tests/tailwind.test.mjs` and the final slide in the showcase deck.
