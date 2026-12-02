import { test, expect } from "@playwright/test";

test("find a component from the landing page, inspect a prop, and reopen it on mobile", async ({ page }) => {
  await page.goto("/#top");
  await page.getByRole("navigation", { name: "Main navigation" }).getByRole("link", { name: "Docs" }).click();
  await expect(page.getByRole("heading", { level: 1 })).toHaveText("Getting started");
  await page
    .getByRole("button", { name: /search/i })
    .filter({ visible: true })
    .first()
    .click();
  await page.getByRole("combobox", { name: "Search" }).fill("columnGap");
  await page.getByRole("option", { name: /Grid/ }).first().click();
  await expect(page).toHaveURL(/\/docs\/components\/grid\//);
  await expect(page.getByRole("heading", { level: 1 })).toHaveText("Grid");
  const prop = page.getByRole("button", { name: /^columnGap/ });
  await prop.click();
  await expect(prop).toHaveAttribute("aria-expanded", "true");
  await page.setViewportSize({ width: 390, height: 844 });
  await page.reload();
  await expect(page.getByRole("heading", { level: 1 })).toHaveText("Grid");
  await expect(page.getByRole("button", { name: /^columnGap/ })).toBeVisible();
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(390);
});
