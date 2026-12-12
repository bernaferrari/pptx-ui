import test from "node:test";
import assert from "node:assert/strict";
import sharp from "sharp";
import { lintImageContrast } from "@pptx-ui/core";
import { Box, Deck, Image, Slide, Text, compilePresentation } from "pptx-ui/export";

const options = { layout: "static", text: "heuristic" };

async function solidPng(color) {
  const bytes = await sharp({ create: { width: 40, height: 20, channels: 3, background: color } })
    .png()
    .toBuffer();
  return `data:image/png;base64,${bytes.toString("base64")}`;
}

/** Left half black, right half white. */
async function splitPng() {
  const black = await sharp({ create: { width: 20, height: 20, channels: 3, background: "#000000" } })
    .png()
    .toBuffer();
  const bytes = await sharp({ create: { width: 40, height: 20, channels: 3, background: "#ffffff" } })
    .composite([{ input: black, left: 0, top: 0 }])
    .png()
    .toBuffer();
  return `data:image/png;base64,${bytes.toString("base64")}`;
}

function heroDeck(src, textColor, extra = {}) {
  return Deck({
    children: Slide({
      children: Box({
        id: "hero",
        style: { width: 600, height: 300, allowOverlap: true },
        children: [
          Image({
            id: "photo",
            src,
            alt: "Photo",
            fit: "fill",
            style: { position: "absolute", top: 0, left: 0, width: 600, height: 300 },
          }),
          Text({
            id: "caption",
            style: { position: "absolute", top: 120, left: 40, width: 520, color: textColor, fontSize: 28, ...extra },
            children: "A headline over a photograph",
          }),
        ],
      }),
    }),
  });
}

const contrast = (result) =>
  result.diagnostics.filter((d) => d.code.startsWith("a11y/contrast") || d.code === "a11y/low-contrast");

test("text over a light photograph is flagged from its pixels", async () => {
  const result = await compilePresentation(heroDeck(await solidPng("#f4f4f4"), "FFFFFF"), options);
  const [finding] = contrast(result);
  assert.equal(finding?.code, "a11y/low-contrast");
  assert.equal(finding?.nodeId, "caption");
  assert.match(finding?.message ?? "", /over the image/u);
});

test("text over a dark photograph passes", async () => {
  const result = await compilePresentation(heroDeck(await solidPng("#101820"), "FFFFFF"), options);
  assert.deepEqual(contrast(result), []);
});

test("the worst part of the image under the text decides", async () => {
  const result = await compilePresentation(heroDeck(await splitPng(), "FFFFFF"), options);
  assert.equal(contrast(result)[0]?.code, "a11y/low-contrast");
});

test("a translucent scrim between photo and text is composited", async () => {
  const deck = (scrim) =>
    Deck({
      children: Slide({
        children: Box({
          style: { width: 600, height: 300, allowOverlap: true },
          children: [
            Image({
              id: "photo",
              src: "",
              alt: "Photo",
              fit: "fill",
              style: { position: "absolute", top: 0, left: 0, width: 600, height: 300 },
            }),
            Box({
              id: "scrim",
              style: {
                position: "absolute",
                top: 100,
                left: 20,
                width: 560,
                height: 100,
                backgroundColor: "000000",
                backgroundOpacity: scrim,
              },
            }),
            Text({
              id: "caption",
              style: { position: "absolute", top: 120, left: 40, width: 520, color: "FFFFFF", fontSize: 28 },
              children: "Over a scrim",
            }),
          ],
        }),
      }),
    });
  const light = await solidPng("#f4f4f4");
  const strong = await compilePresentation(replaceSrc(deck(0.75), light), options);
  assert.deepEqual(contrast(strong), []);
  const faint = await compilePresentation(replaceSrc(deck(0.05), light), options);
  assert.equal(contrast(faint)[0]?.code, "a11y/low-contrast");
});

function replaceSrc(deck, src) {
  const visit = (element) => {
    if (element === null || typeof element !== "object") return element;
    if (Array.isArray(element)) return element.map(visit);
    const props = element.type === "image" ? { ...element.props, src } : element.props;
    return { ...element, props, children: visit(element.children) };
  };
  return visit(deck);
}

test("an unreadable image reports the contrast as unchecked instead of passing", async () => {
  const result = await compilePresentation(heroDeck("missing-photo.png", "FFFFFF"), options);
  assert.deepEqual(
    contrast(result).map((d) => [d.code, d.severity]),
    [["a11y/contrast-unchecked", "info"]],
  );
});

test("lintImageContrast honors contain letterboxing", async () => {
  const { deck } = await compilePresentation(heroDeck("unused.png", "FFFFFF"), { ...options, lint: false });
  // A tall white image contained in a wide frame paints only a center strip;
  // the caption's left part sits over the (white) slide background either way,
  // so use a dark slide to show the letterbox is not treated as image.
  const dark = { ...deck, slides: deck.slides.map((slide) => ({ ...slide, background: "000000" })) };
  const photo = dark.slides[0].nodes[0].children[0];
  photo.image = { ...photo.image, fit: "contain" };
  const white = new Uint8Array(4 * 4 * 40).fill(255);
  const findings = lintImageContrast(dark, new Map([["photo", { width: 4, height: 40, data: white }]]));
  assert.equal(findings[0]?.code, "a11y/low-contrast", "the white center strip still fails");
});
