import { expect, test } from "@playwright/test";

test("featured decks navigate independently from their slide previews", async ({ page }) => {
  await page.goto("/#top");
  const reel = page.getByRole("region", { name: "Featured presentations" });
  const next = reel.getByRole("button", { name: "Next presentation" });
  await next.click();
  await expect(reel.locator("[aria-live]")).toContainText("Rerun");
  await page.keyboard.press("ArrowLeft");
  const cover = reel.getByRole("button", { name: "Open The spare pear presentation" });
  await cover.click();
  const dialog = page.getByRole("dialog");
  await expect(dialog.getByText("Slide 1 of 6")).toBeVisible();
  await page.keyboard.press("ArrowRight");
  await expect(dialog.getByText("Slide 2 of 6")).toBeVisible();
  await expect(dialog.getByRole("link", { name: "PowerPoint" })).toHaveAttribute(
    "href",
    "/gallery/editorial-deck/editorial-deck.pptx",
  );
  await page.keyboard.press("Escape");
  await expect(cover).toBeFocused();
  await expect(reel.locator("[aria-live]")).toContainText("The spare pear");
});

test("mobile visitors can reach the gallery from the hero and the menu", async ({ page }) => {
  await page.setViewportSize({ width: 375, height: 812 });
  await page.goto("/#top");
  await expect(page.locator('.deck-tile[data-position="0"]')).toBeInViewport();
  await page.getByRole("button", { name: "Toggle navigation" }).click();
  await page.getByRole("link", { name: "Templates", exact: true }).click();
  await expect(page.locator("#templates-title")).toBeInViewport();
  await page.getByRole("link", { name: "PPTX UI home" }).first().click();
  await page.getByRole("link", { name: "Browse templates" }).click();
  await expect(page.locator("#templates-title")).toBeInViewport();
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBe(375);
});
