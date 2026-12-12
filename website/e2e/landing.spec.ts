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

test("example arrows wrap within their deck and keep slide shortcuts in sync", async ({ page }) => {
  await page.goto("/#gallery");
  const slides = page.getByRole("group", { name: "Slides for Quarterly business review" });
  const selected = slides.locator('[aria-pressed="true"]');
  await slides.getByRole("button", { name: "Previous slide" }).click();
  await expect(selected).toHaveText("6");
  await slides.getByRole("button", { name: "Next slide" }).click();
  await expect(selected).toHaveText("1");
  await slides.getByRole("button", { name: "Show slide 3" }).click();
  await page.keyboard.press("ArrowRight");
  await expect(selected).toHaveText("4");
  await expect(
    page.getByRole("group", { name: "Slides for Title and divider" }).locator('[aria-pressed="true"]'),
  ).toHaveText("1");
  await page.setViewportSize({ width: 320, height: 730 });
  expect(await slides.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true);
});

test("source opens without moving the card or losing the current slide", async ({ page }) => {
  await page.setViewportSize({ width: 375, height: 812 });
  await page.goto("/#gallery");
  const card = page.locator(".gallery-card").first();
  await card.getByRole("button", { name: "Next slide" }).click();
  const source = card.getByRole("button", { name: "View source" });
  await source.scrollIntoViewIfNeeded();
  const before = await source.boundingBox();
  expect((await card.getByRole("link", { name: "Download .pptx" }).boundingBox())?.y).toBe(before?.y);
  await source.click();
  const dialog = page.getByRole("dialog");
  await expect(dialog.locator("pre")).toContainText("buildReview");
  await expect(dialog.getByRole("button", { name: "Copy" })).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(source).toBeFocused();
  expect(await source.boundingBox()).toEqual(before);
  await expect(card.locator('[aria-pressed="true"]')).toHaveText("2");
});

test("one theme button follows the system and remembers an override across pages", async ({ page }) => {
  await page.emulateMedia({ colorScheme: "dark" });
  await page.goto("/#top");
  const toggle = page.getByRole("button", { name: /Switch to (light|dark) mode/ });
  await expect(toggle).toHaveCount(1);
  await expect(toggle).toHaveAccessibleName("Switch to light mode");
  await page.emulateMedia({ colorScheme: "light" });
  await expect(toggle).toHaveAccessibleName("Switch to dark mode");
  await page.setViewportSize({ width: 375, height: 812 });
  await expect(toggle).toBeInViewport();
  await toggle.click();
  await page.reload();
  await expect(toggle).toHaveAccessibleName("Switch to light mode");
  await page.setViewportSize({ width: 1280, height: 820 });
  await page.goto("/docs/components/grid/");
  await expect(page.locator("html")).toHaveClass(/dark/);
  const preview = page.frameLocator(".docs-slide-stage iframe");
  await expect(preview.getByText("Swifts at dusk")).toBeVisible();
  await expect(preview.getByText(/^(84|62|48|36)$/)).toHaveCount(4);
  await expect(page.locator("pre code").first()).not.toContainText("id=");
  await toggle.click();
  await expect(page.locator("html")).toHaveClass(/light/);
  await page.goto("/#top");
  await expect(toggle).toHaveAccessibleName("Switch to dark mode");
  await page.emulateMedia({ colorScheme: "dark" });
  await expect(toggle).toHaveAccessibleName("Switch to light mode");
});
