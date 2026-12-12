# ADR 0029: Rich text runs and native lists

- Status: accepted
- Date: 2026-12-10

## Context

`<Text>` held one string in one style. A slide could not bold a figure inside a
sentence, link to a source, or hold a bulleted list. Authors either built many
`Text` nodes side by side or gave up on emphasis, and the export lost what a
presenter expects to edit in PowerPoint: one text box with real bullets.

## Decision

Three primitives join the semantic set: `span`, `list` and `item`.

- `<Span>` is an inline run inside `<Text>` or `<ListItem>`. Its style is limited
  to what does not change the line box: `color`, `colorOpacity`, `fontWeight`,
  `italic`, `underline`, `strike` and `fontFamily`. Size, line height and spacing
  stay on the paragraph, so measurement remains exact. `href` makes the run a
  native hyperlink (`https:`, `http:` or `mailto:` only). `Strong`, `Em` and
  `Link` are thin wrappers.
- `<List ordered? start?>` is one native text box. Each `<ListItem level>`
  (0–4) is one paragraph with a native PowerPoint bullet or auto-number. A
  newline inside an item is a soft line break, not a new item.
- Normalized IR keeps `text` as the plain-text equivalent and adds
  `paragraphs` (runs, list numbering). Plain `<Text>` keeps no `paragraphs` and
  takes the existing code path unchanged.
- `TextMeasureRequest.paragraphs` carries runs with only the properties that
  change glyph widths, plus each paragraph's left margin. `BaseTextMeasurer`
  wraps over offsets into the concatenated paragraph, so a word that spans runs
  never breaks at a run boundary, and returns `lineRuns` parallel to `lines`.
  Overflow policies (`error`, `shrink`, `truncate`, `clip`) apply as for plain
  text; `paragraphGap` is part of the measured height.
- Hanging indents are fixed in points at the authored size: 1.25× the font
  size, widened to fit the widest number. They match PptxGenJS's bullet margin
  formula (`marL = indent × (level + 1)`, `indent = −indent`).
- The PPTX renderer emits explicit run objects with full formatting, because
  PptxGenJS lets truthy shape-level options overwrite falsy run values. A
  package post-process keeps one `<a:pPr>` per paragraph; PptxGenJS writes one
  per run, which is not schema-valid.
- A DeckSpec stores mixed inline content as `span` child nodes (plain strings
  become unstyled spans), so every run is addressable and `set-text` accepts
  `Text`, `Span` and `ListItem` targets.
- Tailwind accepts run utilities on `<Span>` (color, weight, italic,
  `underline`, `line-through`, font family) and reports any other utility there
  as `invalid-target`.

## Consequences

- Decks get emphasis, links and lists that stay editable in PowerPoint.
- Third-party `TextMeasurer` implementations that ignore `paragraphs` still
  receive `text`; their measurements are approximate for mixed weights. The
  built-in measurers all support runs.
- Viewer behavior for bullets and hyperlinks remains unverified in PowerPoint
  and Google Slides until the viewer matrix records it.
