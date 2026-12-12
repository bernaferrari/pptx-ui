import { expect, test } from "@playwright/test";
import JSZip from "jszip";

test("templates filter, open, navigate, and provide editable files", async ({ page, request }) => {
  await page.goto("/#gallery");
  const library = page.locator(".template-library");
  const cards = library.locator(".template-cover");
  await expect(cards).toHaveCount(10);
  await library.getByRole("button", { name: "Design", exact: true }).click();
  await expect(cards).toHaveCount(3);
  const cover = library.getByRole("button", { name: "Preview Takt 60" });
  await cover.click();
  const dialog = page.getByRole("dialog");
  await expect(dialog.getByText("Slide 1 of 6")).toBeVisible();
  await page.keyboard.press("ArrowLeft");
  await expect(dialog.getByText("Slide 6 of 6")).toBeVisible();
  await expect(dialog.frameLocator("iframe").locator(".slide")).toContainText("One bell");
  await dialog.getByRole("button", { name: "Next slide" }).click();
  await expect(dialog.getByText("Slide 1 of 6")).toBeVisible();
  await expect(dialog.getByText("npx pptx-ui add swiss-template")).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(dialog).toHaveCount(0);
  await expect(cover).toBeFocused();
  await library.getByRole("button", { name: "All", exact: true }).click();
  const url = await library.getByRole("link", { name: "Download all templates" }).getAttribute("href");
  const bundle = await JSZip.loadAsync(await (await request.get(url!)).body());
  expect(bundle.file(/^powerpoint\/.+\.pptx$/u)).toHaveLength(10);
  expect(bundle.file(/^templates\/.+\.tsx$/u)).toHaveLength(10);
  await page.setViewportSize({ width: 375, height: 812 });
  for (const card of await cards.all()) {
    await card.click();
    await expect(dialog.getByText(/^Slide 1 of [56]$/u)).toBeVisible();
    await expect(dialog.frameLocator("iframe").locator(".slide")).toBeVisible();
    expect(await dialog.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true);
    for (const name of ["PowerPoint", "Source ZIP"]) {
      const link = await dialog.getByRole("link", { name }).getAttribute("href");
      expect((await request.head(link!)).ok()).toBe(true);
    }
    await dialog.getByRole("button", { name: "Close preview" }).click();
  }
});
