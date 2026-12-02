# Use your app's shadcn palette

`@pptx-ui/shadcn` reads the stylesheet your shadcn/ui app already has and turns it into a deck theme. Your slides then use the same colors and radii as your product. Add it to the deck project and point the import at the CSS file with your `:root` (and optional `.dark`) variables. The PPTX UI CLI reads a relative `.css?raw` import as text and reloads the preview when it changes.

```tsx
import { Box, Deck, Slide, Text, token } from "@pptx-ui/node";
import { importShadcnTheme } from "@pptx-ui/shadcn";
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

If you author slides with `@pptx-ui/tailwind`, wrap the deck with `themeUtilities(theme)`. It sets the theme and turns every theme color and radius into utilities, including custom ones like `bg-event` and `fill-event`:

```tsx
import { Tailwind, themeUtilities } from "@pptx-ui/tailwind/react";

<Tailwind config={themeUtilities(theme)}>
  <Deck id="studio">…</Deck>
</Tailwind>;
```

`themeUtilities` works with any theme, not only one read from shadcn.
