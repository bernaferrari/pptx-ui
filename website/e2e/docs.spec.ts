import { test, expect, type Page } from "@playwright/test";

async function mockClipboard(page: Page) {
  await page.evaluate(() => {
    let copied = "";
    Object.defineProperty(navigator, "clipboard", {
      value: {
        async writeText(text: string) {
          copied = text;
        },
        async readText() {
          return copied;
        },
      },
    });
  });
}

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

test("image example includes a complete deck and its downloadable asset", async ({ page }) => {
  await page.goto("/docs/components/image/");
  await expect(page.locator("pre code").filter({ hasText: "export default" }).first()).toContainText("./swifts.jpg");
  const link = page.getByRole("link", { name: "swifts.jpg" });
  await expect(link).toHaveAttribute("download", "swifts.jpg");
  const photo = await page.request.get((await link.getAttribute("href")) as string);
  expect(photo.headers()["content-type"]).toContain("image/jpeg");
});

test("guide and component syntax colors follow the theme without altering copied TSX", async ({ page }) => {
  await page.emulateMedia({ colorScheme: "light" });
  await page.goto("/docs/");
  const code = page.locator("pre code").first();
  const colors = () =>
    code.locator("span").evaluateAll((tokens) => [...new Set(tokens.map((token) => getComputedStyle(token).color))]);
  await expect.poll(async () => (await colors()).length).toBeGreaterThan(1);
  await page.goto("/docs/components/grid/");
  await expect(code).toContainText("Swifts at dusk");
  expect(await code.innerText()).toBe(await code.textContent());
  const light = await colors();
  expect(light.length).toBeGreaterThan(3);
  await page.getByRole("button", { name: "Switch to dark mode" }).click();
  await expect.poll(colors).not.toEqual(light);
  expect((await colors()).length).toBeGreaterThan(3);
  await mockClipboard(page);
  const source = await code.textContent();
  expect(source).toContain("\n\nexport default (\n");
  await page
    .getByRole("button", { name: /copy text/i })
    .first()
    .click();
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe(source);
});

test("mobile setup commands and component code stay inside their panels", async ({ page }) => {
  await page.emulateMedia({ colorScheme: "dark" });
  await page.setViewportSize({ width: 360, height: 740 });
  await page.goto("/docs/");
  await expect(page.locator("pre").first()).toContainText("npm create pptx-ui my-deck");
  await expect(page.locator(".docs-guide")).not.toContainText(/checkout|bootstrap:local|vendor\/pptx-ui/);
  for (const path of ["/docs/", "/docs/components/grid/"]) {
    if (path !== "/docs/") await page.goto(path);
    await expect(page.locator("pre code").first()).toBeVisible();
    await page.evaluate(() => document.fonts.ready);
    for (const width of [320, 360, 390]) {
      await page.setViewportSize({ width, height: 740 });
      expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(width);
      expect(
        await page
          .locator("pre, pre > code")
          .evaluateAll((nodes) =>
            nodes
              .filter((node) => node.scrollWidth > node.clientWidth + 1)
              .map((node) => node.textContent?.slice(0, 40)),
          ),
      ).toEqual([]);
    }
  }
});

test("guide copy buttons target only their own block on mobile", async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 740 });
  await page.goto("/docs/");
  await mockClipboard(page);
  const panels = page.locator(".docs-guide figure");
  await expect(panels.first()).toBeVisible();
  expect(await panels.count()).toBe(await page.locator(".docs-guide pre").count());
  for (const panel of [panels.first(), panels.nth(1), panels.last()]) {
    const button = panel.getByRole("button", { name: "Copy Text" });
    await button.scrollIntoViewIfNeeded();
    const frame = (await panel.boundingBox())!;
    const rect = (await button.boundingBox())!;
    expect(rect.x + rect.width).toBeGreaterThan(frame.x + frame.width - 20);
    expect(rect.y - frame.y).toBeLessThan(20);
    const source = await panel.locator("code").textContent();
    await button.click();
    await expect(panel.getByRole("button", { name: "Copied Text" })).toBeVisible();
    await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe(source);
  }
});

test("agent examples retain indentation, syntax colors and copyable JSON on mobile", async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 740 });
  await page.goto("/docs/guides/agent-guide/");
  await mockClipboard(page);
  const code = page.locator(".docs-guide pre code").first();
  await expect(code).toContainText("Welcome!");
  await page.evaluate(() => document.fonts.ready);
  const lines = await code.evaluate(
    (element) => element.clientHeight / parseFloat(getComputedStyle(element).lineHeight),
  );
  expect(Math.round(lines)).toBe((await code.textContent())!.trimEnd().split("\n").length);
  const source = await code.textContent();
  expect(source).toContain('\n  "tree": {\n    "type": "deck"');
  await page
    .getByRole("button", { name: /copy text/i })
    .first()
    .click();
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe(source);
  expect(JSON.parse(source!).tree.props.id).toBe("workshop");
  for (const name of ["Illustrated lesson", "Renderer capabilities"]) {
    await page.locator(".docs-guide").getByRole("link", { name }).click();
    await expect(page).toHaveURL(/\/docs\/reference\//);
    await expect(code.locator("span").first()).toBeAttached();
    expect(
      await code.evaluate(
        (element) => new Set([...element.querySelectorAll("span")].map((span) => getComputedStyle(span).color)).size,
      ),
    ).toBeGreaterThan(2);
    expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(360);
    await page.goBack();
  }
});
