---
"pptx-ui": minor
"@pptx-ui/core": minor
"@pptx-ui/cli": minor
"@pptx-ui/react": patch
"@pptx-ui/mcp": patch
---

Per-paint alpha: `backgroundOpacity`, `borderOpacity` and `colorOpacity` (Tailwind `bg-card/80`, `text-foreground/60`, `border-*/…`, `fill-*/…`, `stroke-*/…`) export as native DrawingML alpha and feed contrast lint (ADR 0026).

Text over an image is contrast-checked against the image's pixels in Node, browsers, the CLI and MCP; an unreadable image reports `a11y/contrast-unchecked` (ADR 0027). Remote `https:` images download only from hosts the build allows (`remoteImages`, `--allow-image-host`), refuse private addresses and redirects, and can be pinned with `<Image integrity="sha256-…">`.

Deck source can import images (`import logo from "./logo.png"`, types from `pptx-ui/assets`); stylesheet imports fail with guidance.

Fixes: `toPptx(<Deck/>)` and friends now type-check for React decks; a `Grid` without a set height no longer collapses to zero height in Yoga; a non-numeric `fontWeight` such as `"bold"` fails instead of exporting as regular weight; deck evaluation errors show their real cause.
