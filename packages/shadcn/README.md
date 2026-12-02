# @pptx-ui/shadcn

Use your app's shadcn/ui palette in your slides. `importShadcnTheme` reads the stylesheet your app already has and returns a deck theme.

```tsx
import { Deck } from "@pptx-ui/node";
import { importShadcnTheme } from "@pptx-ui/shadcn";
import css from "./globals.css?raw";

const { theme } = importShadcnTheme(css);

export const deck = <Deck theme={theme}>…</Deck>;
```

It reads `:root` and `.dark` color variables, Tailwind v4 `--color-*` aliases and `--radius` lengths, in OKLCH, hex, RGB or HSL. For a dark deck, pass `{ mode: "dark", compositeOn: "background" }`. A value it can't resolve raises an error naming the variable.

Tailwind isn't required. See [Use your app's shadcn palette](../node/docs/theming.md) for the full guide.
