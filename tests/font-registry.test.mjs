import test from "node:test";
import assert from "node:assert/strict";
import { resolve } from "node:path";
import { glob } from "node:fs/promises";
import JSZip from "jszip";
import {
  compile,
  exportFontFamily,
  fontAvailableIn,
  profileViewers,
  resolveFontRegistrations,
  withFontRegistry,
} from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { toPptx } from "pptx-ui";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer, SkiaTextMeasurer } from "pptx-ui/text";

const engine = new StaticLayoutEngine();

function oneText(fontFamily, deckProps = {}) {
  return Deck({
    id: "font-deck",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0 } },
    ...deckProps,
    children: Slide({
      id: "font-slide",
      title: "Fonts",
      style: { padding: 0 },
      children: Text({
        id: "font-title",
        style: { width: 280, height: 40, fontFamily, fontSize: 16, overflow: "clip" },
        children: "Quarterly revenue",
      }),
    }),
  });
}

const codes = (result) => result.diagnostics.map((item) => item.code);

test("metric-compatible open families export as the viewer family", () => {
  assert.equal(exportFontFamily("Liberation Sans"), "Arial");
  assert.equal(exportFontFamily("Liberation Serif"), "Times New Roman");
  assert.equal(exportFontFamily("Carlito"), "Calibri");
  assert.equal(exportFontFamily("Inter"), "Inter");
});

test("PPTX output names Arial, not Liberation Sans, for the default theme", async () => {
  const bytes = await toPptx(oneText(undefined), { layout: "static", text: "heuristic" });
  const zip = await JSZip.loadAsync(bytes);
  const slide = await zip.file("ppt/slides/slide1.xml").async("string");
  assert.match(slide, /typeface="Arial"/u);
  assert.doesNotMatch(slide, /Liberation/u);
});

test("viewer availability follows the compatibility profile", () => {
  assert.deepEqual(profileViewers("native"), ["powerpoint"]);
  assert.deepEqual(profileViewers("portable"), ["powerpoint", "google-slides", "keynote"]);
  assert.equal(fontAvailableIn("Liberation Sans", "powerpoint"), true);
  assert.equal(fontAvailableIn("Calibri", "keynote"), false);
  assert.equal(fontAvailableIn("Inter", "google-slides"), true);
  assert.equal(fontAvailableIn("Inter", "powerpoint"), false);
  const registry = resolveFontRegistrations([{ family: "Acme Sans", availableIn: ["powerpoint"] }]);
  assert.equal(fontAvailableIn("Acme Sans", "powerpoint", registry), true);
  assert.equal(fontAvailableIn("Acme Sans", "keynote", registry), false);
});

test("a font a target viewer lacks is reported once per family", () => {
  const portable = compile(oneText("Calibri", { compatibility: "portable" }), {
    layoutEngine: engine,
    textMeasurer: new HeuristicTextMeasurer(),
  });
  const unavailable = portable.diagnostics.filter((item) => item.code === "font/unavailable-in-viewer");
  assert.equal(unavailable.length, 1);
  assert.match(unavailable[0].message, /Calibri.*keynote/u);
  assert.equal(unavailable[0].nodeId, "font-title");

  const native = compile(oneText("Calibri", { compatibility: "native" }), {
    layoutEngine: engine,
    textMeasurer: new HeuristicTextMeasurer(),
  });
  assert.ok(!codes(native).includes("font/unavailable-in-viewer"));
});

test("declaring availableIn silences the viewer warning", () => {
  const result = compile(
    oneText("Acme Sans", {
      compatibility: "native",
      fonts: [{ family: "Acme Sans", fallback: "Liberation Sans", availableIn: ["powerpoint"] }],
    }),
    { layoutEngine: engine, textMeasurer: new HeuristicTextMeasurer() },
  );
  assert.ok(!codes(result).includes("font/unavailable-in-viewer"));
});

test("a declared fallback measures with that family and reports information, not a warning", () => {
  const plain = compile(oneText("Acme Sans"), { layoutEngine: engine, textMeasurer: new HeuristicTextMeasurer() });
  assert.ok(codes(plain).includes("font/missing"));

  const declared = compile(oneText("Acme Sans", { fonts: [{ family: "Acme Sans", fallback: "Liberation Serif" }] }), {
    layoutEngine: engine,
    textMeasurer: new HeuristicTextMeasurer(),
  });
  assert.ok(!codes(declared).includes("font/missing"));
  const info = declared.diagnostics.find((item) => item.code === "font/fallback");
  assert.equal(info?.severity, "info");
  const text = declared.deck.slides[0].nodes[0].text;
  assert.equal(text.fontFamilyRequested, "Acme Sans");
  assert.equal(text.fontFamilyUsed, "Liberation Serif");
  assert.equal(text.fontMissing, false);
});

test("registry validation rejects duplicates and unknown viewers", () => {
  assert.throws(() => resolveFontRegistrations([{ family: "A" }, { family: "A" }]), /twice/u);
  assert.throws(() => resolveFontRegistrations([{ family: "A", availableIn: ["figma"] }]), /unknown viewer/u);
  assert.throws(() => resolveFontRegistrations([{ family: "" }]), /non-empty family/u);
  assert.deepEqual(resolveFontRegistrations([{ family: "A", files: [{ path: "/secret/a.ttf" }] }]), [
    { family: "A", hasFiles: true },
  ]);
});

test("font files reach the measurer and stay out of layout IR", () => {
  const registered = [];
  const inner = new HeuristicTextMeasurer();
  const spy = {
    name: "spy",
    measure: (request) => inner.measure(request),
    registerFonts: (fonts) => registered.push(...fonts),
  };
  const result = compile(
    oneText("Acme Sans", {
      fonts: [{ family: "Acme Sans", files: [{ path: "fonts/acme.ttf" }], fallback: "Liberation Sans" }],
    }),
    { layoutEngine: engine, textMeasurer: spy },
  );
  assert.equal(registered.length, 1);
  assert.equal(registered[0].files[0].path, "fonts/acme.ttf");
  assert.doesNotMatch(JSON.stringify(result.deck), /acme\.ttf/u);
  assert.equal(withFontRegistry(inner, undefined), inner);
});

test("Skia measures a registered font file under its declared family", async (t) => {
  let file;
  for await (const match of glob("node_modules/.pnpm/playwright-core@*/node_modules/playwright-core/lib/**/*.ttf")) {
    file = resolve(match);
    break;
  }
  if (!file) return t.skip("No TrueType fixture available in this install.");
  const measurer = new SkiaTextMeasurer();
  const request = {
    text: "abc",
    style: {
      fontFamily: "Registered Test Face",
      fontSize: 16,
      minFontSize: 16,
      fontWeight: 400,
      italic: false,
      lineHeight: 1.2,
      letterSpacing: 0,
      overflow: "error",
      horizontalSafety: 1,
      verticalSafety: 1,
    },
  };
  assert.equal(measurer.measure(request).fontMissing, true);
  measurer.registerFonts([{ family: "Registered Test Face", files: [{ path: file }] }]);
  const after = measurer.measure(request);
  assert.equal(after.fontMissing, false);
  assert.equal(after.fontFamilyUsed, "Registered Test Face");
});
