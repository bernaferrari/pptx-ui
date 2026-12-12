import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import test from "node:test";
import { compileClassName } from "@pptx-ui/core/tailwind";
import { importTailwindTheme } from "pptx-ui/shadcn";

const css = `
  @import "tailwindcss";
  :root { --brand: oklch(0.5 0.15 245); }
  @theme {
    --color-brand-500: var(--brand);
    --color-ink: #0b1b2a;
    --color-glass: rgb(255 255 255 / 40%);
    --font-heading: -apple-system, "Söhne", Arial, sans-serif;
    --font-weight-heavy: 800;
    --font-weight-hairline: 150;
    --text-display: 3rem;
    --text-display--line-height: calc(3.5 / 3);
    --text-display--letter-spacing: -0.02em;
    --leading-cozy: 1.4;
    --tracking-loose: 0.05em;
    --radius: 0.25rem;
    --radius-card: 12px;
    --shadow-soft: 0 4px 12px 0 rgb(0 0 0 / 0.25);
    --container-narrow: 30rem;
    --spacing: 0.25rem;
    --breakpoint-md: 48rem;
    --animate-spin: spin 1s linear infinite;
  }
`;

test("a Tailwind v4 @theme becomes a preset of point-based presentation utilities", () => {
  const { preset, diagnostics } = importTailwindTheme(css, { name: "acme" });
  assert.equal(preset.name, "acme");
  const theme = preset.theme;
  assert.equal(theme.colors["brand-500"], "0068B2");
  assert.equal(theme.colors.ink, "0B1B2A");
  assert.equal(theme.colors.glass, undefined);
  assert.equal(theme.fontFamily.heading, "Söhne");
  assert.equal(theme.fontWeight.heavy, 800);
  assert.equal(theme.fontWeight.hairline, undefined);
  // 3rem = 48px = 36pt; the line height and em tracking follow the size.
  assert.deepEqual(theme.fontSize.display, [36, { lineHeight: 1.167, letterSpacing: -0.72 }]);
  assert.equal(theme.lineHeight.cozy, 1.4);
  assert.equal(theme.letterSpacing.loose, 0.6);
  assert.equal(theme.borderRadius.DEFAULT, 3);
  assert.equal(theme.borderRadius.card, 9);
  assert.deepEqual(theme.boxShadow.soft, { color: "000000", opacity: 0.251, blur: 9, angle: 90, distance: 3 });
  assert.equal(theme.sizing.narrow, 360);
  assert.equal(theme.spacing["4"], 12);

  const variables = diagnostics.filter((d) => d.severity === "warning").map((d) => d.variable);
  assert.deepEqual(variables.sort(), ["--animate-spin", "--breakpoint-md", "--color-glass", "--font-weight-hairline"]);
});

test("imported utilities compile through the presentation-safe allowlist", () => {
  const { preset } = importTailwindTheme(css);
  const config = { presets: [preset] };
  const text = compileClassName("font-heading text-display font-heavy text-brand-500 tracking-loose", config, {
    nodeType: "text",
  });
  assert.deepEqual(text.diagnostics, []);
  assert.equal(text.style.fontFamily, "Söhne");
  assert.equal(text.style.fontSize, 36);
  assert.equal(text.style.fontWeight, 800);
  assert.equal(text.style.color, "0068B2");
  assert.equal(text.style.letterSpacing, 0.6);

  const box = compileClassName("p-4 rounded-card shadow-soft w-narrow bg-ink", config, { nodeType: "box" });
  assert.deepEqual(box.diagnostics, []);
  assert.deepEqual(box.style.padding, [12, 12, 12, 12]);
  assert.equal(box.style.borderRadius, 9);
  assert.equal(box.style.width, 360);
  // The preset's semantic utilities remain available next to imported ones.
  assert.deepEqual(compileClassName("bg-card", config, { nodeType: "box" }).diagnostics, []);
  // Browser-only variants still fail, whatever the imported theme declares.
  assert.throws(() => compileClassName("md:p-4", config, { nodeType: "box" }), /presentation utility/u);
});

test("Tailwind's own default theme imports without errors", () => {
  const require = createRequire(join(process.cwd(), "website", "package.json"));
  const themeCss = readFileSync(join(dirname(require.resolve("tailwindcss/package.json")), "theme.css"), "utf8");
  const { preset, diagnostics } = importTailwindTheme(themeCss);
  assert.ok(Object.keys(preset.theme.colors).length > 200);
  assert.equal(preset.theme.fontFamily.sans, "Segoe UI");
  assert.equal(preset.theme.fontSize.base[0], 12);
  assert.equal(preset.theme.fontWeight.thin, undefined);
  assert.equal(preset.theme.fontWeight.bold, 700);
  // Every imported utility compiles; nothing fails later at use time.
  const config = { presets: [preset] };
  for (const key of Object.keys(preset.theme.fontWeight))
    assert.deepEqual(compileClassName(`font-${key}`, config, { nodeType: "text" }).diagnostics, []);
  for (const key of Object.keys(preset.theme.boxShadow))
    assert.deepEqual(
      compileClassName(key === "DEFAULT" ? "shadow" : `shadow-${key}`, config, { nodeType: "box" }).diagnostics,
      [],
    );
  assert.ok(diagnostics.every((d) => d.message.length > 0));
});

test("invalid options and stylesheets without @theme fail clearly", () => {
  assert.throws(() => importTailwindTheme(":root { --x: 1px; }"), /No @theme variables found/u);
  assert.throws(() => importTailwindTheme(css, { pointsPerPixel: 0 }), /pointsPerPixel must be a finite positive/u);
});
