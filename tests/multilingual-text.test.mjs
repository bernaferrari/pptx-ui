import test from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { compile, textDirection } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { toHtml, toPptx } from "pptx-ui";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer, wrapText } from "pptx-ui/text";

const style = {
  fontFamily: "Liberation Sans",
  fontSize: 10,
  fontWeight: 400,
  italic: false,
  letterSpacing: 0,
  horizontalSafety: 1,
};
// One unit per grapheme keeps the expectations readable.
const wrap = (text, width) => wrapText(text, width, style, (line) => [...line].length);

test("Japanese breaks between characters but keeps Latin words whole", () => {
  const lines = wrap("今日はEnglishの授業があります", 9);
  assert.ok(lines.length > 1);
  assert.ok(
    lines.some((line) => line.includes("English")),
    JSON.stringify(lines),
  );
  assert.equal(lines.join(""), "今日はEnglishの授業があります");
});

test("kinsoku: closing punctuation never starts a line, opening brackets never end one", () => {
  const text = "これは「テスト」です。次の文、ここに続きます。";
  for (let width = 3; width <= 12; width += 1) {
    const lines = wrap(text, width);
    assert.equal(lines.join(""), text);
    for (const line of lines.slice(1))
      assert.doesNotMatch(line, /^[、。」]/u, `width ${width}: ${JSON.stringify(lines)}`);
    for (const line of lines.slice(0, -1))
      assert.doesNotMatch(line, /「$/u, `width ${width}: ${JSON.stringify(lines)}`);
  }
});

test("Chinese wraps at character boundaries; Korean keeps its spaces as break points", () => {
  assert.deepEqual(wrap("销售额同比增长百分之二十", 6), ["销售额同比增", "长百分之二十"]);
  assert.deepEqual(wrap("매출이 크게 늘었습니다", 7), ["매출이 크게", "늘었습니다"]);
});

test("paragraph direction follows the first strong letter", () => {
  assert.equal(textDirection("نمو المبيعات 20%"), "rtl");
  assert.equal(textDirection("שלום עולם"), "rtl");
  assert.equal(textDirection("2026: Revenue"), "ltr");
  assert.equal(textDirection("123 — 456"), "ltr");
});

const arabicDeck = () =>
  Deck({
    id: "rtl",
    language: "ar-SA",
    children: Slide({
      id: "s",
      title: "المبيعات",
      children: [
        Text({ id: "ar-title", role: "title", children: "نمت المبيعات في كل منطقة" }),
        Text({ id: "ar-left", style: { textAlign: "left" }, children: "نص محاذى لليسار" }),
        Text({ id: "en", children: "English stays left to right" }),
      ],
    }),
  });

test("right-to-left text defaults to right alignment and is marked in layout", () => {
  const { deck } = compile(arabicDeck(), {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
  });
  const [title, left, english] = deck.slides[0].nodes;
  assert.equal(title.text.direction, "rtl");
  assert.equal(title.text.textAlign, "right");
  assert.equal(left.text.textAlign, "left", "an explicit alignment wins");
  assert.equal(english.text.direction, undefined);
  assert.equal(english.text.textAlign, "left");
});

test("PPTX writes rtl paragraphs and HTML previews them right to left", async () => {
  const zip = await JSZip.loadAsync(await toPptx(arabicDeck(), { layout: "static", text: "heuristic" }));
  const xml = await zip.file("ppt/slides/slide1.xml").async("string");
  const shape = (id) => new RegExp(`name="${id}"[\\s\\S]*?</p:sp>`, "u").exec(xml)?.[0] ?? "";
  assert.match(shape("ar-title"), /<a:pPr [^>]*rtl="1"/u);
  assert.doesNotMatch(shape("en"), /rtl="1"/u);
  const html = await toHtml(arabicDeck(), { layout: "static", text: "heuristic" });
  assert.match(html, /data-node-id="ar-title"[^>]*style="[^"]*direction:rtl/u);
});

test("Thai breaks at word boundaries, not inside words", () => {
  const text = "ยอดขายเพิ่มขึ้นในทุกภูมิภาค";
  const lines = wrap(text, 10);
  assert.equal(lines.join(""), text);
  const boundaries = new Set(
    Array.from(new Intl.Segmenter("th", { granularity: "word" }).segment(text), ({ index }) => index),
  );
  let offset = 0;
  for (const line of lines.slice(0, -1)) {
    offset += line.length;
    assert.ok(boundaries.has(offset), `break at ${offset} splits a word: ${JSON.stringify(lines)}`);
  }
  assert.ok(lines.length > 1);
});
