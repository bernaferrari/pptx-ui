# Typography

Start with the job the text does. A role chooses its family, size, weight, line height and fit policy together. Use a deck theme for a recurring choice. Use `Text.style` for an exception in one passage.

| Role      | Use it for                       | Default size | Fit                              |
| --------- | -------------------------------- | -----------: | -------------------------------- |
| `display` | Opening statement or lead number |        42 pt | Up to two lines, down to 34 pt   |
| `title`   | Main thought on a slide          |        30 pt | Up to two lines, down to 25 pt   |
| `heading` | A section within a slide         |        20 pt | Up to three lines, down to 17 pt |
| `body`    | Reading text                     |        16 pt | Report overflow                  |
| `caption` | Source or attribution            |        11 pt | Report overflow                  |
| `label`   | A short category or eyebrow      |        10 pt | One line, down to 9 pt           |
| `mono`    | Code or a literal identifier     |        13 pt | Report overflow                  |

## Theme a slide

Save this as `proof.tsx` and run `pptx-ui build proof.tsx --out dist --name proof --strict`. All four text boxes remain editable.

```tsx
import { Deck, Slide, Text, defineTheme, token } from "@pptx-ui/node";

const press = defineTheme({
  name: "Proof sheet",
  colors: { background: "F8F4EB", foreground: "292823", primaryInk: "923D27" },
  fonts: { display: "Georgia", serif: "Georgia" },
  typography: {
    title: { fontSize: 52, minFontSize: 48, fontWeight: 400 },
    body: { fontSize: 19, minFontSize: 17, textWrap: "balance" },
    label: { fontSize: 13, textTransform: "uppercase", color: token("colors.primaryInk") },
    quote: { fontFamily: token("fonts.serif"), fontSize: 32, italic: true },
  },
});

export const deck = (
  <Deck id="press" theme={press}>
    <Slide id="first-proof" style={{ padding: 58, gap: 20 }}>
      <Text id="section" role="label">
        Letterpress workshop
      </Text>
      <Text id="title" role="title">
        Reading the first proof
      </Text>
      <Text id="instruction" role="body" style={{ width: 560 }}>
        Pull one sheet before inking the run. Study the print at reading distance.
      </Text>
      <Text id="note" role="quote" style={{ width: 660 }}>
        “Is the space between the words as even as the ink on the page?”
      </Text>
    </Slide>
  </Deck>
);
```

A new role such as `quote` inherits the current scope’s `body` settings. Here it uses the body’s line height, minimum size and overflow policy. A slide or `ThemeProvider` can override a role for its descendants. An explicit `Text.style` wins last. A misspelled or out-of-scope role fails compilation and the error lists the available names.

In plain JavaScript, import `defineTheme`, `token`, and the constructors from `@pptx-ui/export`. Pass the same theme to `Deck({ id: "press", theme: press, children: ... })` and the same role to `Text({ id: "note", role: "quote", children: "…" })`.

## Size, fit and fonts

- `fontSize`, `minFontSize` and `letterSpacing` use points. `lineHeight` is a multiplier. A 20 pt role with a line height of 1.25 has 25 pt leading.
- For a short paragraph or headline that ends with one stranded word, set `textWrap: "balance"` on the role or text style (`text-balance` in Tailwind). It redistributes words within the existing line count and preserves explicit newlines. The default `"wrap"` fills each line in order.
- With `overflow: "shrink"`, set a legible `minFontSize`. A strict build fails if the text still overflows at that size. For a fixed type size, use `overflow: "error"` and give the text enough room. When reducing a role's size below its inherited minimum, set both values together.
- Skia checks fonts on the build machine and measures installed families by name. Explicit measurement aliases take precedence. Inspect `font/missing` and `font/substituted` diagnostics for fallback choices. PowerPoint stores the requested family name. Install the face on the viewing machine for the closest result.
- Native PowerPoint text uses regular and bold runs. Weights of 600 and above export as bold. Choose 400 and 700 when you need the weight distinction to carry across viewers.
