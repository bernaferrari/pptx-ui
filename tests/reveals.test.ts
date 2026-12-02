import assert from "node:assert/strict";
import test from "node:test";
import JSZip from "jszip";
import { revealFrames } from "@pptx-ui/core";
import { Box, Deck, Slide, Text, compilePresentation, renderToPptx } from "@pptx-ui/export";
const options = { layout: "static", text: "heuristic" } as const;
function fixture(compatibility: "native" | "portable", reveals: string[][]) {
  return Deck({
    id: "deck",
    compatibility,
    children: Slide({
      id: "question",
      reveals,
      children: [
        Text({ id: "prompt", children: "Question" }),
        Box({ id: "answer", children: Text({ id: "line", children: "Answer" }) }),
        Text({ id: "caption", children: "Evidence" }),
      ],
    }),
  });
}
test("native timing targets each editable shape and groups a shared click", async () => {
  const { bytes } = await renderToPptx(fixture("native", [["answer", "caption"]]), options);
  const zip = await JSZip.loadAsync(bytes);
  assert.equal(zip.file(/^ppt\/slides\/slide\d+\.xml$/u).length, 1);
  const xml = await zip.file("ppt/slides/slide1.xml")!.async("string");
  for (const name of ["line", "caption"]) {
    const id = new RegExp(`<p:cNvPr id="(\\d+)" name="${name}"`, "u").exec(xml)?.[1];
    assert.ok(id);
    assert.ok(xml.includes(`spid="${id}"`));
  }
  assert.equal(xml.match(/nodeType="clickEffect"/gu)?.length, 1);
  assert.equal(xml.match(/nodeType="withEffect"/gu)?.length, 1);
});
test("portable builds preserve geometry and object order across all steps", async () => {
  const input = fixture("portable", [["answer"], ["caption"]]);
  const { deck } = await compilePresentation(input, options);
  const frames = revealFrames(deck);
  assert.deepEqual(
    frames.slides.map((slide) => slide.nodes.map((node) => node.id)),
    [["prompt"], ["prompt", "answer"], ["prompt", "answer", "caption"]],
  );
  assert.deepEqual(frames.slides[0]?.nodes[0]?.frame, frames.slides[2]?.nodes[0]?.frame);
  assert.equal(revealFrames(frames), frames);
  const { bytes } = await renderToPptx(input, options);
  const zip = await JSZip.loadAsync(bytes);
  assert.equal(zip.file(/^ppt\/slides\/slide\d+\.xml$/u).length, 3);
  assert.match(await zip.file("[Content_Types].xml")!.async("string"), /presentationml.slide\+xml/u);
  assert.doesNotMatch(await zip.file("ppt/slides/slide2.xml")!.async("string"), /name="caption"|<p:timing>/u);
});
test("invalid reveal targets fail during compilation", async () => {
  for (const steps of [[["missing"]], [["answer"], ["line"]], [["line", "line"]], [[]]]) {
    await assert.rejects(compilePresentation(fixture("portable", steps), options), /Invalid reveals/u);
  }
});
