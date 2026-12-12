# Use your app's shadcn palette

`pptx-ui/shadcn` reads the stylesheet your shadcn/ui app already has and turns it into a deck theme. Your slides then use the same colors and radii as your product. Point the import at the CSS file with your `:root` (and optional `.dark`) variables. The PPTX UI CLI reads a relative `.css?raw` import as text and reloads the preview when it changes.

```tsx
import { Box, Deck, Slide, Text, token } from "pptx-ui";
import { importShadcnTheme } from "pptx-ui/shadcn";
import css from "./globals.css?raw";

const { theme } = importShadcnTheme(css);

export const deck = (
  <Deck id="studio" theme={theme}>
    <Slide id="opening" style={{ backgroundColor: token("colors.background"), padding: 40 }}>
      <Box
        id="message"
        style={{ backgroundColor: token("colors.primary"), borderRadius: token("radii.lg"), padding: 24 }}
      >
        <Text id="headline" role="title" style={{ color: token("colors.primaryForeground") }}>
          Open studio on Friday
        </Text>
      </Box>
    </Slide>
  </Deck>
);
```

Every component reads these tokens, so cards, badges, tables and charts pick up the palette without further changes. Custom colors come along too: `--color-event` becomes `token("colors.event")`, and a native `Shape` also accepts it by name, as in `fill="event"`.

## Dark palettes

Call `importShadcnTheme(css, { mode: "dark", compositeOn: "background" })`. Dark palettes often use translucent borders, and PowerPoint needs opaque colors, so the importer blends them onto the backdrop you name. `diagnostics` lists every variable it blended. Choose `"card"` or a hex color when that matches the surface behind them.

## What it reads

shadcn color variables, Tailwind v4 `--color-*` aliases and `--radius` / `--radius-*` lengths, in OKLCH, hex, RGB, HSL or legacy HSL channels, with static `var()` references. Lengths become points from a 16 px root; set `rootFontSize` if your app uses another. A missing color or a value that can't be resolved raises an error naming the variable. Fonts, other CSS rules and imported stylesheets are ignored. If your tokens are split across files, pass the CSS strings joined in declaration order.

## With Tailwind classes

If you author slides with `<Tailwind>`, wrap the deck with `themeUtilities(theme)`. It sets the theme and turns every theme color and radius into utilities, including custom ones like `bg-event` and `fill-event`:

```tsx
import { Tailwind, themeUtilities } from "pptx-ui";

<Tailwind config={themeUtilities(theme)}>
  <Deck id="studio">…</Deck>
</Tailwind>;
```

`themeUtilities` works with any theme, not only one read from shadcn.

## Import a Tailwind v4 theme

If your app keeps its design tokens in a Tailwind v4 `@theme` block, `importTailwindTheme` turns them into utilities for `<Tailwind>`:

```tsx
import { Deck, Tailwind } from "pptx-ui";
import { importTailwindTheme } from "pptx-ui/shadcn";
import css from "./app.css?raw";

const { preset, diagnostics } = importTailwindTheme(css);

<Tailwind config={{ presets: [preset] }}>
  <Deck id="launch">…</Deck>
</Tailwind>;
```

It reads `@theme` blocks (including `@theme inline`) and resolves `var()` references against `:root`:

| Variables                                                          | Utilities                                          |
| ------------------------------------------------------------------ | -------------------------------------------------- |
| `--color-*`                                                        | `bg-*`, `text-*`, `border-*`, `fill-*`, `stroke-*` |
| `--font-*`                                                         | `font-*`, using the first named font in the stack  |
| `--text-*`, with `--line-height` and `--letter-spacing` companions | `text-*` sizes                                     |
| `--font-weight-*`, `--leading-*`, `--tracking-*`                   | `font-*`, `leading-*`, `tracking-*`                |
| `--radius`, `--radius-*`, `--shadow`, `--shadow-*`                 | `rounded-*`, `shadow-*`                            |
| `--spacing`, `--spacing-*`, `--container-*`                        | padding, gap and inset steps; `w-*` sizes          |

Lengths become points at 0.75 pt per CSS pixel and a 16 px root, so a 1280 px page maps onto a 960 pt slide. Set `pointsPerPixel` or `rootFontSize` to change that. `em` tracking is converted at 16 px text (`trackingFontSize`).

`diagnostics` lists every variable the importer skipped or approximated: breakpoints, animation, blur and other browser-only namespaces; translucent colors (use an opaque color with a `/alpha` modifier); font weights PPTX can't represent; extra shadow layers and spread. The preset's semantic utilities such as `bg-card` stay available, and `@import "tailwindcss"` is not followed, so only the variables in your file are imported. Every imported utility still goes through the presentation-safe allowlist, so a browser-only variant like `md:p-4` still fails.
