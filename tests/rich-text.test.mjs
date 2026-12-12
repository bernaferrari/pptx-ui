import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { createElement } from "react";
import {
  DECK_PATCH_SCHEMA_VERSION,
  applyDeckPatch,
  compile,
  fromDeckSpec,
  normalizeDeck,
  toDeckSpec,
} from "@pptx-ui/core";
import { createElement as h, Deck, Em, Link, List, ListItem, Slide, Span, Strong, Text } from "@pptx-ui/core/jsx";
import { Tailwind } from "@pptx-ui/core/tailwind";
import { StaticLayoutEngine, YogaLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";
import { renderHtmlDocument } from "pptx-ui/render-html";
import { renderPptxBytes } from "pptx-ui/render-pptx";
import {
  Deck as ReactDeck,
  Slide as ReactSlide,
  Strong as ReactStrong,
  Text as ReactText,
  renderReactDeck,
} from "pptx-ui";

const measurer = new HeuristicTextMeasurer();
const yoga = await YogaLayoutEngine.create();
const build = (deck, layoutEngine = new StaticLayoutEngine()) =>
  compile(deck, { layoutEngine, textMeasurer: measurer });
const oneSlide = (...children) => h(Deck, { id: "d" }, h(Slide, { id: "s" }, ...children));

function findText(result, id) {
  const visit = (nodes) => {
    for (const node of nodes) {
      if (node.id === id) return node;
      const nested = visit(node.children ?? []);
      if (nested) return nested;
    }
    return undefined;
  };
  for (const slide of result.deck.slides) {
    const found = visit(slide.nodes);
    if (found) return found;
  }
  throw new Error(`missing ${id}`);
}

const measureStyle = {
  fontFamily: "Arial",
  fontSize: 16,
  minFontSize: 16,
  fontWeight: 400,
  italic: false,
  lineHeight: 1.2,
  letterSpacing: 0,
  overflow: "error",
  horizontalSafety: 1,
  verticalSafety: 1,
};

const richDeck = h(
  Deck,
  { id: "rich" },
  h(
    Slide,
    { id: "s" },
    h(
      Text,
      { id: "headline", role: "title" },
      "Revenue grew ",
      h(Strong, null, "23%"),
      " in ",
      h(Span, { style: { color: "#2A9D90", underline: true } }, "EMEA"),
    ),
    h(
      Text,
      { id: "body" },
      "Read the ",
      h(Link, { href: "https://example.com/report" }, "report"),
      ". ",
      h(Em, null, "Churn"),
      " is down.",
    ),
    h(
      List,
      { id: "plan", style: { width: 360 } },
      h(ListItem, { id: "plan-1" }, "Expand ", h(Strong, null, "Pacific")),
      h(ListItem, { level: 1 }, "Two new account managers by March, ramped before the spring pipeline review"),
      h(ListItem, null, "Retire legacy SKUs"),
    ),
    h(
      List,
      { id: "steps", ordered: true, start: 3 },
      h(ListItem, null, "Close books"),
      h(ListItem, null, "Plan FY27\n(draft due Jan 15)"),
    ),
  ),
);

test("Text with spans normalizes to runs, keeps plain text, and merges nested styles", () => {
  const deck = normalizeDeck(oneSlide(h(Text, { id: "t" }, "a ", h(Strong, null, "b ", h(Em, null, "c")), "\nd")));
  const node = deck.slides[0].nodes[0];
  assert.equal(node.text, "a b c\nd");
  assert.deepEqual(node.paragraphs, [
    {
      runs: [
        { text: "a " },
        { text: "b ", style: { fontWeight: 700 } },
        { text: "c", style: { fontWeight: 700, italic: true } },
      ],
    },
    { runs: [{ text: "d" }] },
  ]);
});

test("plain Text stays on the plain path", () => {
  const deck = normalizeDeck(oneSlide(h(Text, { id: "t" }, "only ", "words")));
  assert.equal(deck.slides[0].nodes[0].paragraphs, undefined);
  assert.equal(deck.slides[0].nodes[0].text, "only words");
});

test("lists number per level, restart nested numbering, and honor start", () => {
  const deck = normalizeDeck(
    oneSlide(
      h(
        List,
        { id: "l", ordered: true, start: 5 },
        h(ListItem, null, "a"),
        h(ListItem, { level: 1 }, "a.1"),
        h(ListItem, { level: 1 }, "a.2"),
        h(ListItem, null, "b"),
        h(ListItem, { level: 1 }, "b.1"),
      ),
    ),
  );
  const numbers = deck.slides[0].nodes[0].paragraphs.map((paragraph) => [paragraph.list.level, paragraph.list.number]);
  assert.deepEqual(numbers, [
    [0, 5],
    [1, 1],
    [1, 2],
    [0, 6],
    [1, 1],
  ]);
});

test("rich text lays out with per-line runs, markers and hanging indents in both engines", () => {
  for (const engine of [new StaticLayoutEngine(), yoga]) {
    const result = build(richDeck, engine);
    assert.deepEqual(
      result.diagnostics.filter((d) => d.severity === "error"),
      [],
      engine.name,
    );
    const plan = findText(result, "plan").text;
    assert.equal(plan.paragraphs.length, 3);
    assert.equal(plan.paragraphs[0].list.marker, "•");
    assert.equal(plan.paragraphs[1].list.marker, "–");
    assert.equal(plan.paragraphs[1].marginLeft, plan.paragraphs[1].indent * 2);
    assert.equal(plan.lineRuns.length, plan.lines.length);
    const wrapped = plan.lineRuns.filter((line) => line.paragraph === 1);
    assert.ok(wrapped.length >= 2, "the long nested item wraps");
    assert.equal(wrapped[0].first, true);
    assert.equal(wrapped[1].first, false);
    assert.ok(plan.paragraphGap > 0);

    const steps = findText(result, "steps").text;
    assert.deepEqual(
      steps.paragraphs.map((paragraph) => paragraph.list.marker),
      ["3.", "4."],
    );
    // The forced break stays inside the second item.
    assert.equal(steps.lineRuns.filter((line) => line.paragraph === 1).length, 2);

    const headline = findText(result, "headline").text;
    const emea = headline.paragraphs[0].runs.find((run) => run.text === "EMEA");
    assert.equal(emea.color, "2A9D90");
    assert.equal(emea.underline, true);
  }
});

test("bold runs are measured wider than regular ones", () => {
  const widthOf = (run) =>
    measurer.measure({ text: run.text, paragraphs: [{ runs: [run] }], style: measureStyle }).width;
  const text = "Revenue grew strongly";
  assert.ok(widthOf({ text, fontWeight: 700 }) > widthOf({ text }));
});

test("a word split across runs never breaks at the run boundary", () => {
  const measured = measurer.measure({
    text: "aaaa 23% bbbb",
    paragraphs: [{ runs: [{ text: "aaaa " }, { text: "23", fontWeight: 700 }, { text: "% bbbb" }] }],
    width: 40,
    style: measureStyle,
  });
  assert.ok(measured.lines.includes("23%"), `lines were ${JSON.stringify(measured.lines)}`);
  const line = measured.lineRuns.find((entry) => entry.segments.map((s) => s.text).join("") === "23%");
  assert.deepEqual(line.segments, [
    { run: 1, text: "23" },
    { run: 2, text: "%" },
  ]);
});

test("rich text that does not fit is an overflow error, and truncate ellipsizes the last line", () => {
  const long = "word ".repeat(80);
  const overflowing = build(oneSlide(h(List, { id: "l", style: { width: 200, height: 60 } }, h(ListItem, null, long))));
  assert.ok(overflowing.diagnostics.some((d) => d.code === "text/overflow" && d.nodeId === "l"));

  const truncated = build(
    oneSlide(
      h(Text, { id: "t", style: { width: 200, height: 40, overflow: "truncate" } }, long, h(Strong, null, "tail")),
    ),
  );
  const text = findText(truncated, "t").text;
  assert.equal(text.truncated, true);
  assert.ok(text.lines.at(-1).endsWith("…"));
  assert.equal(text.lockLines, true);
  assert.deepEqual(
    truncated.diagnostics.filter((d) => d.severity === "error"),
    [],
  );
});

test("PPTX output has native bullets, numbering, links and one pPr per paragraph", async () => {
  const result = build(richDeck);
  const { bytes } = await renderPptxBytes(result.deck);
  const zip = await JSZip.loadAsync(bytes);
  const slide = await zip.file("ppt/slides/slide1.xml").async("string");
  for (const paragraph of slide.match(/<a:p>[\s\S]*?<\/a:p>/gu)) {
    assert.ok((paragraph.match(/<a:pPr\b/gu) ?? []).length <= 1, paragraph);
  }
  assert.match(slide, /<a:buChar char="&#x2022;"\/>/u);
  assert.match(slide, /<a:buChar char="&#x2013;"\/>/u);
  assert.match(slide, /<a:buAutoNum type="arabicPeriod" startAt="3"\/>/u);
  assert.match(slide, /<a:hlinkClick r:id="rId\d+"/u);
  assert.match(slide, /<a:br\/>/u);
  assert.match(slide, /b="1"/u);
  const rels = await zip.file("ppt/slides/_rels/slide1.xml.rels").async("string");
  assert.match(rels, /Target="https:\/\/example\.com\/report" TargetMode="External"/u);
});

test("HTML preview draws markers, runs and links", async () => {
  const result = build(richDeck);
  const html = await renderHtmlDocument(result.deck, { diagnostics: result.diagnostics });
  assert.match(html, /class="rich-marker"[^>]*>•</u);
  assert.match(html, /class="rich-marker"[^>]*>3\.</u);
  assert.match(html, /<a href="https:\/\/example\.com\/report"/u);
  assert.match(html, /font-weight:700[^"]*">Pacific</u);
});

test("DeckSpec round-trips rich text with addressable spans, and set-text edits one item", () => {
  const spec = toDeckSpec(richDeck);
  assert.ok(spec.structure.nodes.headline.childIds.length >= 3);
  assert.equal(spec.data.headline, undefined);
  const restored = build(fromDeckSpec(spec));
  assert.equal(findText(restored, "headline").text.text, "Revenue grew 23% in EMEA");

  const patched = applyDeckPatch(spec, {
    schemaVersion: DECK_PATCH_SCHEMA_VERSION,
    id: "edit-plan",
    actor: "test",
    reason: "rename",
    baseRevision: spec.provenance.revision,
    operations: [{ type: "set-text", targetId: "plan-1", text: "Expand Atlantic" }],
  });
  const plan = findText(build(patched.root), "plan").text;
  assert.equal(plan.paragraphs[0].runs.map((run) => run.text).join(""), "Expand Atlantic");
});

test("Tailwind styles spans and rejects layout utilities on them", () => {
  const result = build(
    h(
      Tailwind,
      null,
      oneSlide(
        h(Text, { id: "t" }, "plain ", h(Span, { className: "font-bold italic underline text-primary" }, "loud")),
      ),
    ),
  );
  const run = findText(result, "t").text.paragraphs[0].runs[1];
  assert.equal(run.fontWeight, 700);
  assert.equal(run.italic, true);
  assert.equal(run.underline, true);

  assert.throws(
    () => build(h(Tailwind, null, oneSlide(h(Text, { id: "t" }, h(Span, { className: "p-4" }, "x"))))),
    /cannot style an inline run/u,
  );
});

test("authoring errors point at the fix", () => {
  assert.throws(() => normalizeDeck(oneSlide(h(Span, null, "loose"))), /inside <Text> or <ListItem>/u);
  assert.throws(() => normalizeDeck(oneSlide(h(List, { id: "l" }, h(Text, null, "x")))), /accepts only <ListItem>/u);
  assert.throws(
    () => normalizeDeck(oneSlide(h(Text, null, h(Link, { href: "javascript:alert(1)" }, "x")))),
    /https:, http: or mailto:/u,
  );
  assert.throws(
    () => normalizeDeck(oneSlide(h(Text, null, h(Span, { style: { fontSize: 40 } }, "x")))),
    /cannot set "fontSize"/u,
  );
  assert.throws(
    () => normalizeDeck(oneSlide(h(List, { id: "l" }, h(ListItem, { level: 7 }, "x")))),
    /level must be an integer from 0 to 4/u,
  );
});

test("React authoring supports Strong and suggests it for <b>", () => {
  const element = renderReactDeck(
    createElement(
      ReactDeck,
      { id: "r" },
      createElement(
        ReactSlide,
        { id: "s" },
        createElement(ReactText, { id: "t" }, "a ", createElement(ReactStrong, null, "b")),
      ),
    ),
  );
  assert.equal(findText(build(element), "t").text.paragraphs[0].runs[1].fontWeight, 700);
  assert.throws(
    () =>
      renderReactDeck(
        createElement(
          ReactDeck,
          { id: "r" },
          createElement(ReactSlide, { id: "s" }, createElement(ReactText, null, createElement("b", null, "x"))),
        ),
      ),
    /Use <Strong> from pptx-ui/u,
  );
});
