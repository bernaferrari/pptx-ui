# Use your app's shadcn palette

Add `@pptx-ui/tailwind` to the deck project alongside the authoring packages. Point the import below at the CSS file that contains your app’s `:root` and optional `.dark` declarations. The PPTX UI CLI reads a relative `.css?raw` import as text and watches it in preview.

```tsx
import { Box, Deck, Slide, Text } from "@pptx-ui/node";
import { Tailwind } from "@pptx-ui/tailwind/react";
import { importShadcnTheme } from "@pptx-ui/tailwind/shadcn";
import css from "./globals.css?raw";

const brand = importShadcnTheme(css);
export const deck = (
  <Tailwind config={brand.config}>
    <Deck id="studio">
      <Slide id="opening" className="bg-background p-10">
        <Box id="message" className="bg-primary rounded-lg p-6">
          <Text id="headline" role="title" className="text-primary-foreground">
            Open studio on Friday
          </Text>
        </Box>
      </Slide>
    </Deck>
  </Tailwind>
);
```

Wrapping the deck with `brand.config` applies the palette to slide backgrounds, type and native shapes. Explicit deck theme overrides win. Imported names are also available as Tailwind utilities, including custom aliases such as `--color-brand` → `bg-brand`. On a native `Shape`, `className="fill-brand"` sets the fill and `stroke-brand` sets the outline. The same shape accepts `fill="brand"` as a native prop. Hex strings take precedence, so use `fill={token("colors.abc")}` for a theme key named `abc`. Import `token` from `@pptx-ui/node`. Table colors accept the same tokens, for example `headerFill={token("colors.primary")}`, `headerColor={token("colors.primaryForeground")}` and `borderColor={token("colors.border")}`. In semantic JSX, use `Tailwind` from `@pptx-ui/tailwind`. Plain JavaScript can pass the CSS string directly and use the returned theme with core.

For a dark deck, call `importShadcnTheme(css, { mode: "dark", compositeOn: "background" })`. Many dark palettes use translucent borders. The explicit backdrop lets the importer turn these into opaque native colors. Read `brand.diagnostics` for the variables it composited. Choose `"card"` or a hex backdrop when that matches the surface in your deck.

The importer reads shadcn color variables, Tailwind v4 `--color-*` aliases and `--radius` / `--radius-*` lengths. It accepts OKLCH, hex, RGB, HSL, legacy HSL channels and static variable references. Lengths resolve to points using a 16 px root by default. Use `rootFontSize` if your app uses a different base. Missing colors or unresolved values in the selected palette raise an error naming the token. When a project splits its tokens across files, supply the CSS strings together in declaration order.

Use static presentation utilities such as `gap-4`, `p-6`, `bg-card`, `text-card-foreground` and `border-border`. A deck has a fixed canvas and a single palette per scope. The importer reads palette declarations only. Fonts, general CSS rules, imported stylesheets, Tailwind plugins and interactive browser variants have separate behavior. The class compiler reports unsupported utilities. Check the exported presentation in its destination viewer.
