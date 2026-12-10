---
"pptx-ui": minor
"@pptx-ui/core": minor
---

Removed nine unused `pptx-ui` subpath exports (`./components/blocks`, `./components/target-composition`, `./tailwind`, `./testing`, `./layout/static`, `./text/heuristic`, `./text/canvas`, `./render-pptx/browser`, `./render-html/browser`). Import `pptx-ui/components`, `@pptx-ui/core/tailwind` or `@pptx-ui/core/testing` instead. Every remaining subpath now has a stability tier in `api/stability.json` (ADR 0025).

Line-break drift no longer counts table, chart or connector label text as overflow of the text above it, compares letter-spaced text that a PDF splits per glyph, skips hidden slides and pairs slides that have reveal steps with their fully revealed page. Layout snapshots record `hidden` and `revealSteps`.
