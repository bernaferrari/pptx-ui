# Global theming

PPTX UI theming combines three ideas:

1. semantic color pairs rather than raw brand swatches;
2. a global design contract for typography, spacing and policy;
3. source-owned components and recipes that consume that contract.

The goal is to make a deck globally coherent without making every component opaque or impossible to customize.

## Theme shape

```ts
interface Theme {
  name: string;
  colors: SemanticColors;
  fonts: Record<string, string>;
  typography: Record<TextRole, TypographyToken>;
  spacing: Record<string, number>;
  radii: Record<string, number>;
  shadows: Record<string, Shadow>;
  slide: {
    size: SlideSizeName | SlideSize;
    padding: number;
    background: ColorValue;
  };
  textMetrics: {
    horizontalSafety: number;
    verticalSafety: number;
    defaultOverflow: TextOverflow;
    defaultMinFontSize: number;
  };
  components: Record<string, unknown>;
}
```

## Semantic color model

Reusable components should use purpose, not hue:

```ts
colors: {
  background,
  foreground,
  card,
  cardForeground,
  primary,
  primaryForeground,
  primaryInk,
  secondary,
  secondaryForeground,
  muted,
  mutedForeground,
  accent,
  accentForeground,
  accentInk,
  destructive,
  destructiveForeground,
  destructiveInk,
  border,
  ring,
  success,
  successForeground,
  successInk,
  warning,
  warningForeground,
  warningInk,
  info,
  infoForeground,
  infoInk,
  chart1,
  chart2,
  chart3,
  chart4,
  chart5,
}
```

This lets a card remain readable when the entire brand changes. Components should not assume that `primary` is blue or that `accent` is purple.

### Surface pairs versus presentation inks

Presentation themes have two distinct color jobs that ordinary UI token sets can
blur together:

1. **Surface pair** — `primary` is a fill; `primaryForeground` is content placed
   on that fill.
2. **Readable ink** — `primaryInk` expresses the primary hue as text, a label,
   a number or a fine stroke on neutral slide surfaces.

The same distinction exists for accent and status colors. A vivid brand teal may
be excellent as a large surface but fail as 10pt text on white. PPTX UI preserves
the original teal as `primary`, chooses a contrasting `primaryForeground`, and
derives `primaryInk` only as dark or light as necessary for neutral surfaces.

Component guidance:

- use `primary` + `primaryForeground` for filled badges, marks and panels;
- use `primaryInk` for emphasis text on `background`, `card` or `muted`;
- use `card` + `cardForeground`, `muted` + `mutedForeground` and the equivalent
  status pairs as inseparable combinations;
- do not assume `primaryForeground` is readable on the slide background;
- do not use a raw chart color for body copy without a contrast check.

## Token references

```tsx
import { token } from "@pptx-ui/core";

<Box
  style={{
    backgroundColor: token("colors.card"),
    borderColor: token("colors.border"),
    borderRadius: token("radii.lg"),
    shadow: token("shadows.md"),
  }}
/>;
```

Tokens resolve during layout and do not leak into renderer code.

## Cascade

The cascade is explicit and shallow:

```text
defaultTheme
  └─ Deck theme
       └─ Slide theme override
            └─ ThemeProvider or Box theme override
```

```tsx
<Deck theme={brandTheme}>
  <Slide
    theme={{
      colors: {
        background: "#081423",
        foreground: "#F5F8FB",
        muted: "#102237",
        mutedForeground: "#B8C8D8",
      },
    }}
  >
    <ThemeProvider
      value={{
        colors: {
          foreground: "#F5F8FB",
          mutedForeground: "#AFC1D2",
        },
      }}
    >
      <Text role="title">Scoped dark section</Text>
    </ThemeProvider>
  </Slide>
</Deck>
```

Overrides deep-merge into the current theme. Arrays are replaced, not concatenated.

Scoped dark or colored regions should override complete semantic pairs, not just
one member. Overriding `muted` without `mutedForeground`, for example, can make
previously safe text unreadable.

## Brand theme factory

`createBrandTheme` turns a small brand input into a complete semantic theme:

```ts
const acme = createBrandTheme({
  name: "Acme",
  primary: "#176B68",
  accent: "#6657D9",
  background: "#F7F8FA",
  foreground: "#142231",
  mode: "auto",
  fontFamily: "Arial",
  displayFontFamily: "Arial",
  monoFontFamily: "Courier New",
  slidePadding: 42,
  colors: {
    // Optional audited overrides are applied last.
    chart5: "#D94B5B",
  },
});
```

The alpha:

- auto-detects light or dark mode from the background unless `mode` is explicit;
- derives card, muted and border surfaces for that mode;
- raises primary text to strong contrast and keeps muted copy at a readable but
  intentionally lower visual prominence;
- chooses a light or dark foreground for filled semantic surfaces;
- derives presentation-specific `*Ink` tokens against all neutral surfaces;
- derives status pairs and a five-color chart palette;
- applies explicit semantic color overrides last.

`themeContrastSummary(theme)` exposes the core pair ratios for tests and design
reviews. Explicit overrides are intentionally not mutated after assignment: the
brand owns them, and the compiler's paint-aware contrast linter reports unsafe
uses at the actual text location.

The linter uses point-based large-text thresholds: 18pt regular or 14pt bold may
use a 3:1 target; smaller text uses 4.5:1. It follows native paint order, samples
the text frame and alpha-composites known surfaces. Text over image pixels is
treated as unverifiable rather than guessed.

The current mixer works in sRGB and is intentionally small. A future color
package should support OKLCH-based palette generation and gamut mapping while
preserving the same semantic contract and final sRGB export values.

## Typography roles

Text components select a role:

- `display`;
- `title`;
- `heading`;
- `body`;
- `caption`;
- `label`;
- `mono`.

Each role owns default size, line height, weight, color, maximum lines, minimum size and overflow behavior.

```tsx
<Text role="title">One global title treatment</Text>
<Text role="body">Consistent body copy and overflow policy.</Text>
```

A component can override a role locally, but repeated local overrides are a signal that the theme or component recipe should change.

## Text metrics are theme policy

Viewer differences are unavoidable. The theme reserves safety space globally:

```ts
textMetrics: {
  horizontalSafety: 1.035,
  verticalSafety: 1.055,
  defaultOverflow: "error",
  defaultMinFontSize: 12,
}
```

These values are not decorative tokens. They are compatibility policy and should be calibrated from real render-matrix data.

Viewers differ, so the margin can differ by target. `targets` replaces the
safety factors when a deck's `compatibility` profile matches:

```ts
textMetrics: {
  horizontalSafety: 1.035,
  targets: {
    "google-slides-safe": { horizontalSafety: 1.06 },
  },
}
```

A deck with `compatibility="google-slides-safe"` then measures text 6% wider;
every other profile keeps 1.035. Targets apply in deck and slide themes. A
slide theme that sets `horizontalSafety` itself wins over the deck's target.
The layout snapshot records the factors that were used, not the target table.
Factors must be finite and positive; raise one from a
[drift report](VIEWER_VALIDATION.md#line-break-drift) rather than lowering the
global margin.

## Recipes

`defineRecipe` provides typed component variants without introducing a runtime styling language:

```ts
const surface = defineRecipe({
  base: {
    borderWidth: 1,
    borderRadius: token("radii.lg"),
  },
  variants: {
    tone: {
      default: {
        backgroundColor: token("colors.card"),
        borderColor: token("colors.border"),
      },
      muted: {
        backgroundColor: token("colors.muted"),
        borderColor: token("colors.border"),
      },
    },
  },
  defaultVariants: { tone: "default" },
});
```

Recipes return plain style objects. Consumers own the source and can change them.

## Tailwind utilities share the same theme

`<Tailwind>` (`@pptx-ui/core/tailwind`, re-exported from `pptx-ui` and `@pptx-ui/react`) is a syntax adapter over this semantic theme, not a separate color system. The built-in point-based preset maps familiar utilities to token references:

```text
bg-background        → token("colors.background")
text-foreground      → token("colors.foreground")
bg-primary           → token("colors.primary")
text-primary-ink     → token("colors.primaryInk")
border-border        → token("colors.border")
font-display         → token("fonts.display")
rounded-lg           → token("radii.lg")
shadow-sm            → token("shadows.sm")
```

Because token references remain unresolved until layout, scoped `ThemeProvider` overrides apply equally to component recipes and utility-authored primitives.

Project extensions belong in the Tailwind wrapper configuration:

```tsx
<Tailwind
  config={{
    theme: {
      extend: {
        colors: { brand: "#176B68" },
        fontSize: { hero: [48, { lineHeight: 1.02 }] },
      },
    },
  }}
>
  <Deck theme={theme}>…</Deck>
</Tailwind>
```

The theme remains the authoritative global design contract. Tailwind configuration adds authoring aliases and project-specific scales; it should not duplicate the entire deck theme. See [`TAILWIND.md`](TAILWIND.md).

## Component tokens

`theme.components` is reserved for opt-in component contracts:

```ts
components: {
  metricCard: {
    valueSize: 34,
    padding: 18,
  },
}
```

The alpha components primarily use semantic base tokens. A public release should add typed helpers for component token schemas instead of exposing untyped lookups.

## Content budgets

A visual system cannot stay polished if a component accepts unlimited content. Slide patterns declare budgets:

```ts
const budget = {
  title: { maxCharacters: 70, maxWords: 11 },
  items: { min: 2, max: 4 },
};
```

Budgets fail early and should eventually support alternate-layout selection rather than only throwing.

## Fonts

Presentation fonts are part of compatibility, not only branding.

For portable output:

- prefer fonts available in the target viewers;
- define explicit fallbacks in future font metadata;
- package font availability checks into linting;
- do not assume an embedded PowerPoint font will survive a Google Slides import;
- calibrate safety factors using the actual fallback font.

The alpha showcase uses Arial and Courier New for broad availability.

## Registry model

A theme can be distributed as source:

```bash
pptx-ui add research-theme --root .
```

The copied theme becomes normal project code. This is the intended customization path; the project should avoid a giant opaque theme package with hundreds of undocumented switches.
