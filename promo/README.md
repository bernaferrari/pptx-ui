# PPTX UI promo

Run `pnpm bootstrap:local` from the repository root, then `node promo/film.mjs` to render the 20-second film. Use `node promo/film.mjs proof` to preview selected frames in `promo/proof.jpg`. The render uses FFmpeg with libx264, the workspace skia-canvas dependency, and Helvetica Neue and Menlo on macOS.

The animated JSX excerpt and simulated cell edit use the README example. The slide previews and icon come from `docs/images`. Edit timing, copy and framing in `film.mjs`. The synth score and sound effects are generated in `score.mjs`.
