---
"pptx-ui": minor
"@pptx-ui/core": minor
"@pptx-ui/cli": patch
"@pptx-ui/mcp": patch
---

`textMetrics.targets` sets text safety factors for one compatibility profile, so a deck aimed at Google Slides can reserve more room than one aimed at Keynote without changing the global margin (ADR 0028).

`importTailwindTheme(css)` from `pptx-ui/shadcn` reads a Tailwind v4 `@theme` block (colors, fonts, type scale, weights, leading, tracking, radii, shadows, spacing and container sizes) into a preset for `<Tailwind>`. Browser-only namespaces and values PPTX cannot represent are reported in `diagnostics` instead of being dropped.

The CLI and MCP server accept any TypeScript `^7.1.1-rc`, so the stable 7.1 release is picked up without a new PPTX UI release.
