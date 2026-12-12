import { expect, test } from "@playwright/test";
import JSZip from "jszip";

test("showcase navigation and editable downloads", async ({ page, request }) => {
  await page.goto("/#gallery");
  const viewer = page.getByRole("article", { name: "The editable slide" });
  const preview = viewer.frameLocator("iframe");
  await expect(preview.locator('[data-node-id="hero--title"]')).toContainText("editable");
  await viewer.getByRole("button", { name: /Tables and charts/u }).click();
  await expect(preview.locator("table")).toBeVisible();
  await page.keyboard.press("ArrowRight");
  await expect(preview.locator('[data-node-id="tailwind--command"]')).toContainText("pptx-ui build");
  await page.setViewportSize({ width: 375, height: 812 });
  await viewer.getByRole("button", { name: "Next slide" }).click();
  await expect(viewer.locator("[aria-live]")).toContainText("1 / 8");
  await expect(viewer).toBeInViewport();
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(375);
  const archive = async (name: string) => {
    const url = await viewer.getByRole("link", { name }).getAttribute("href");
    if (!url) throw new Error("Missing " + name);
    return JSZip.loadAsync(await (await request.get(url)).body());
  };
  const deck = await archive("PowerPoint");
  expect(deck.file(/^ppt\/slides\/slide\d+\.xml$/u)).toHaveLength(8);
  expect(deck.file(/^ppt\/charts\/chart\d+\.xml$/u)).toHaveLength(1);
  expect(await deck.file("ppt/slides/slide7.xml")!.async("string")).toContain("<a:tbl>");
  const source = await archive("Source");
  for (const file of ["package.json", "deck.tsx", "showcase.tsx", "theme.ts", "assets/compatibility-mark.svg"]) {
    expect(source.file(file)).not.toBeNull();
  }
});
