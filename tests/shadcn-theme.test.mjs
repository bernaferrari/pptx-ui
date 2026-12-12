import assert from "node:assert/strict";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import JSZip from "jszip";
import { DeckSourceLoader } from "../packages/cli/dist/source-loader.js";
import { Deck, Slide, Shape } from "@pptx-ui/core/jsx";
import { defineTheme, resolveColorToken, token } from "@pptx-ui/core";
import { compileClassName, themeUtilities } from "@pptx-ui/core/tailwind";
import { importShadcnTheme } from "pptx-ui/shadcn";
import { readGuide, renderPresentation } from "pptx-ui/node";

const css = `
  @import "tailwindcss";
  @theme inline {
    --color-background: var(--background);
    --color-primary: var(--brand);
    --color-event: var(--brand);
    --radius-lg: var(--radius);
    --radius-sm: calc(var(--radius) - 2px);
    --radius-xl: calc(var(--radius) * 1.4);
  }
  @layer base {
    :root { --brand: oklch(0.5 0.15 245); --primary-foreground: 0 0% 100%; --background: #fff; --radius: 0.625rem; }
    .dark { --background: #101010; --border: rgb(255 255 255 / 20%); }
  }
  .button { --brand: magenta; }
  @media print { :root { --brand: yellow; } }
`;

test("shadcn themes resolve aliases, named colors, scoped overrides, legacy HSL and point-based radii", () => {
  const light = importShadcnTheme(css);
  assert.equal(light.theme.colors.primary, "0068B2");
  assert.equal(light.theme.colors.event, light.theme.colors.primary);
  assert.equal(light.theme.colors.primaryForeground, "FFFFFF");
  assert.deepEqual({ ...light.theme.radii }, { lg: 7.5, sm: 6, xl: 10.5 });
  assert.deepEqual(light.diagnostics, []);
  assert.deepEqual(
    Object.keys(light),
    ["theme", "diagnostics"],
    "the importer returns a theme, with no Tailwind config",
  );
  const style = compileClassName("bg-event rounded-xl", themeUtilities(light.theme), { nodeType: "box" }).style;
  assert.equal(style.backgroundColor.path, "colors.event");
  assert.equal(style.borderRadius.path, "radii.xl");
  assert.equal(importShadcnTheme(css, { mode: "dark" }).theme.colors.border, "404040");
  const dark = importShadcnTheme(css, { mode: "dark", compositeOn: "background" });
  assert.equal(dark.theme.colors.border, "404040");
  assert.deepEqual(
    dark.diagnostics.map((item) => item.variable),
    ["--border"],
  );
  assert.equal(importShadcnTheme(css, { rootFontSize: 20 }).theme.radii.lg, 9.375);
});

test("unresolved palette values, cycles and missing schemes identify the failing input", () => {
  assert.throws(() => importShadcnTheme(":root { --primary: var(--lost); }"), /--primary.*--lost/u);
  assert.throws(() => importShadcnTheme(":root { --primary: papaya-blue; }"), /--primary.*papaya-blue/u);
  assert.throws(
    () => importShadcnTheme(":root { --primary: var(--other); --other: var(--primary); }"),
    /--primary.*cycle/u,
  );
  assert.throws(() => importShadcnTheme(":root { --primary: red; --radius: 25%; }"), /--radius.*25%/u);
  assert.throws(() => importShadcnTheme(":root { --primary: red; }", { mode: "dark" }), /no dark palette/u);
});

test("native shape paints accept imported color names and diagnose unknown names", async (t) => {
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-shadcn-shape-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const { theme } = importShadcnTheme(css);
  const config = themeUtilities(theme);
  const shape = (fill) =>
    Deck({
      theme,
      children: Slide({ children: Shape({ id: "lamp", kind: "ellipse", fill, style: { width: 20, height: 20 } }) }),
    });
  const options = { outputPath: join(dir, "shape.pptx"), strict: true };
  await assert.rejects(renderPresentation(shape("evnt"), options), /"evnt".*deck theme/u);
  const named = await renderPresentation(shape("event"), options);
  assert.equal(named.compile.deck.slides[0].nodes[0].shape.fill, "0068B2");
  const ambiguous = defineTheme({ name: "Hex-like brand", colors: { abc: "176B68" } });
  assert.equal(resolveColorToken(ambiguous, "abc", "FFFFFF"), "AABBCC");
  assert.equal(resolveColorToken(ambiguous, token("colors.abc"), "FFFFFF"), "176B68");
  const paint = compileClassName("fill-event", config, { nodeType: "shape" }).props.fill;
  const result = await renderPresentation(shape(paint), options);
  assert.equal(result.compile.deck.slides[0].nodes[0].shape.fill, "0068B2");
});

test("the installed React example tracks stylesheet edits and exports actual native theme colors", async (t) => {
  const dir = await mkdtemp(join(tmpdir(), "pptx-ui-shadcn-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const entry = join(dir, "deck.tsx");
  const stylesheet = join(dir, "globals.css");
  const guide = await readGuide("theming");
  await writeFile(entry, guide.match(/```tsx\n([\s\S]+?)\n```/u)[1]);
  await writeFile(stylesheet, css);
  const loader = new DeckSourceLoader(join(dir, "compiled"));
  const seen = new Set();
  for (const [expected, palette] of [
    ["0068B2", css],
    ["176B68", css.replace("oklch(0.5 0.15 245)", "#176b68")],
  ]) {
    await writeFile(stylesheet, palette);
    const source = await loader.load(entry, (path) => seen.add(path));
    const outputPath = join(dir, "deck.pptx");
    const previewPath = join(dir, "deck.html");
    const output = await renderPresentation(source, { outputPath, previewPath, strict: true, writeManifest: true });
    assert.deepEqual(output.compile.diagnostics, []);
    const zip = await JSZip.loadAsync(await readFile(outputPath));
    const slide = await zip.file("ppt/slides/slide1.xml").async("string");
    assert.ok(slide.includes(`<a:srgbClr val="${expected}"`));
    assert.match(slide, /<a:t>Open studio on Friday<\/a:t>/u);
    assert.ok((await readFile(previewPath, "utf8")).includes(`#${expected}`));
    const [page] = JSON.parse(await readFile(output.manifestPath, "utf8")).slides;
    const title = page.nodes.find((node) => node.id === page.accessibility.titleNodeId);
    assert.equal(title?.type, "text");
    assert.ok(slide.includes(`name="${title.id}"`));
  }
  assert.ok(seen.has(stylesheet));
});
