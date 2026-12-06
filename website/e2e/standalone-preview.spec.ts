import { expect, test } from "@playwright/test";
import { pathToFileURL } from "node:url";
import { compile } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { renderHtml } from "pptx-ui/render-html";
import { HeuristicTextMeasurer } from "pptx-ui/text";

test("standalone preview uses the available width with a short slide title", async ({ page }, testInfo) => {
  const source = Deck({
    id: "deck",
    layout: { width: 960, height: 540 },
    children: Slide({
      id: "p",
      children: Text({ id: "heading", style: { textAlign: "center", width: 800 }, children: "Centered" }),
    }),
  });
  const { deck } = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
  });
  const outputPath = testInfo.outputPath("preview.html");
  await renderHtml(deck, { outputPath });
  await page.goto(pathToFileURL(outputPath).href);
  for (const width of [1280, 400]) {
    await page.setViewportSize({ width, height: 800 });
    const frame = await page.locator(".slide-frame").boundingBox();
    const slide = await page.locator(".slide").boundingBox();
    if (!frame || !slide) throw new Error("The preview slide must be visible.");
    expect(frame.width).toBeGreaterThan(width * 0.75);
    expect(Math.abs(frame.width - slide.width)).toBeLessThan(3);
    expect(Math.abs(frame.height - slide.height)).toBeLessThan(3);
    const centerOffset = await page.locator('[data-node-id="heading"]').evaluate((element) => {
      const range = document.createRange();
      const span = element.querySelector("span");
      if (!span) throw new Error("Missing heading text.");
      range.selectNodeContents(span);
      const text = range.getBoundingClientRect();
      const box = element.getBoundingClientRect();
      return text.left + text.width / 2 - (box.left + box.width / 2);
    });
    expect(Math.abs(centerOffset)).toBeLessThan(1);
  }
});
