import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { token } from "@pptx-ui/core";
import { compileClassName } from "@pptx-ui/core/tailwind";
import { Box, Deck, Shape, Slide, Text, compilePresentation, renderToPptx } from "pptx-ui/export";
import { renderHtmlDocument } from "pptx-ui/render-html";

const options = { layout: "static", text: "heuristic" };

async function slideXml(deck) {
  const { bytes } = await renderToPptx(deck, options);
  const zip = await JSZip.loadAsync(bytes);
  return zip.file("ppt/slides/slide1.xml").async("string");
}

/** The `<p:sp>` element whose `name` attribute is `name`. */
function shapeXml(xml, name) {
  const shapes = xml.split("<p:sp>").slice(1);
  const match = shapes.find((shape) => shape.includes(`name="${name}"`));
  assert.ok(match, `shape ${name} exists`);
  return match;
}

test("Tailwind color alpha modifiers set per-paint alpha, not node opacity", () => {
  const box = compileClassName("bg-primary/50 border-border/[0.25]", {}, { nodeType: "box", path: "box" });
  assert.deepEqual(box.style.backgroundColor, token("colors.primary"));
  assert.equal(box.style.backgroundOpacity, 0.5);
  assert.deepEqual(box.style.borderColor, token("colors.border"));
  assert.equal(box.style.borderOpacity, 0.25);
  assert.equal(box.style.opacity, undefined);
  assert.deepEqual(box.diagnostics, []);

  const text = compileClassName("text-foreground/60", {}, { nodeType: "text", path: "text" });
  assert.deepEqual(text.style.color, token("colors.foreground"));
  assert.equal(text.style.colorOpacity, 0.6);

  const later = compileClassName("bg-primary/50 bg-card", {}, { nodeType: "box", path: "box" });
  assert.equal(later.style.backgroundOpacity, undefined, "a later opaque color clears the earlier alpha");

  assert.throws(
    () => compileClassName("bg-primary/50", {}, { nodeType: "slide", path: "slide" }),
    /A slide background takes no alpha modifier/u,
  );
});

test("a translucent fill keeps its children opaque in PPTX", async () => {
  const deck = Deck({
    children: Slide({
      children: Box({
        id: "panel",
        style: { width: 300, height: 120, backgroundColor: "112233", backgroundOpacity: 0.4, padding: 12 },
        children: Text({ id: "label", style: { color: "FFFFFF" }, children: "Opaque text" }),
      }),
    }),
  });
  const xml = await slideXml(deck);
  assert.match(shapeXml(xml, "panel__surface"), /<a:srgbClr val="112233"><a:alpha val="40000"\/>/u);
  assert.doesNotMatch(shapeXml(xml, "label"), /<a:alpha /u);
});

test("text, shape fill and shape stroke alphas export natively and multiply with node opacity", async () => {
  const deck = Deck({
    children: Slide({
      children: [
        Text({ id: "muted", style: { color: "000000", colorOpacity: 0.5, opacity: 0.8 }, children: "Muted" }),
        Shape({
          id: "dot",
          kind: "ellipse",
          fill: "FF0000",
          stroke: "0000FF",
          strokeWidth: 2,
          style: { width: 40, height: 40, backgroundOpacity: 0.3, borderOpacity: 0.7 },
        }),
      ],
    }),
  });
  const xml = await slideXml(deck);
  assert.match(shapeXml(xml, "muted"), /<a:srgbClr val="000000"><a:alpha val="40000"\/>/u);
  const dot = shapeXml(xml, "dot");
  assert.match(dot, /<a:srgbClr val="FF0000"><a:alpha val="30000"\/>/u);
  assert.match(dot, /<a:srgbClr val="0000FF"><a:alpha val="70000"\/>/u);
});

test("the HTML preview paints the same per-paint alpha", async () => {
  const compiled = await compilePresentation(
    Deck({
      children: Slide({
        children: [
          Box({ id: "panel", style: { width: 200, height: 80, backgroundColor: "112233", backgroundOpacity: 0.4 } }),
          Text({ id: "muted", style: { color: "000000", colorOpacity: 0.5 }, children: "Muted" }),
        ],
      }),
    }),
    options,
  );
  const html = await renderHtmlDocument(compiled.deck);
  assert.match(html, /background:#11223366/u);
  assert.match(html, /color:#00000080/u);
});

test("contrast lint accounts for text color alpha", async () => {
  const deck = (colorOpacity) =>
    Deck({
      children: Slide({
        background: "FFFFFF",
        children: Text({ id: "body", style: { color: "000000", colorOpacity, fontSize: 14 }, children: "Readable?" }),
      }),
    });
  const opaque = await compilePresentation(deck(1), options);
  assert.equal(opaque.diagnostics.filter((d) => d.code === "a11y/low-contrast").length, 0);
  const faint = await compilePresentation(deck(0.2), options);
  assert.equal(faint.diagnostics.filter((d) => d.code === "a11y/low-contrast").length, 1);
});

test("out-of-range paint alpha fails at compile time", async () => {
  await assert.rejects(
    compilePresentation(
      Deck({ children: Slide({ children: Box({ style: { backgroundColor: "000000", backgroundOpacity: 50 } }) }) }),
      options,
    ),
    /style\.backgroundOpacity must be a number from 0 to 1/u,
  );
});

test("fill and stroke alpha modifiers target a Shape's own paints", () => {
  const shape = compileClassName("fill-primary/40 stroke-border/[0.5]", {}, { nodeType: "shape", path: "shape" });
  assert.deepEqual(shape.props.fill, token("colors.primary"));
  assert.equal(shape.style.backgroundOpacity, 0.4);
  assert.deepEqual(shape.props.stroke, token("colors.border"));
  assert.equal(shape.style.borderOpacity, 0.5);
  assert.throws(
    () => compileClassName("stroke-border/50", {}, { nodeType: "line", path: "line" }),
    /stroke alpha is only supported on <Shape>/u,
  );
});
