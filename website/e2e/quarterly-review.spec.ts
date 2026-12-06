import { expect, test } from "@playwright/test";
import { readFile } from "node:fs/promises";
import JSZip from "jszip";

test("a customer can edit, preview and download both reveal profiles", async ({ page }) => {
  await page.goto("/#quarterly-review");
  await expect(page.getByText("Frame 1 of 6")).toBeVisible();
  await page.getByRole("button", { name: "Dense data" }).click();
  await expect(page.getByText("Frame 1 of 8")).toBeVisible();
  await page.getByRole("button", { name: "Long name" }).click();
  await expect(page.getByText("Frame 1 of 6")).toBeVisible();
  await page.getByLabel("Customer", { exact: true }).fill("Cedar Studio");
  const data = page.getByLabel("Regional revenue CSV ($k)", { exact: true });
  await data.fill("broken");
  await expect(page.getByRole("alert")).toContainText("header");
  await page.getByLabel("Import CSV file").setInputFiles({
    name: "regions.csv",
    mimeType: "text/csv",
    buffer: Buffer.from('region,prior,current\n"North, Coast",120,145'),
  });
  await page.getByLabel("Logo (PNG or JPEG)").setInputFiles({
    name: "logo.png",
    mimeType: "image/png",
    buffer: Buffer.from(
      "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+a7GcAAAAASUVORK5CYII=",
      "base64",
    ),
  });
  await expect(page.frameLocator(".review-output iframe").locator("img")).toHaveCount(1);
  await page.getByRole("button", { name: "View TSX" }).click();
  await expect(page.locator(".review-output pre")).toContainText("Cedar Studio");
  for (const [button, count] of [
    ["Download portable PPTX", 6],
    ["Download PowerPoint animation", 4],
  ] as const) {
    const downloading = page.waitForEvent("download", { timeout: 20000 });
    await page.getByRole("button", { name: button }).click();
    const file = await downloading;
    const zip = await JSZip.loadAsync(await readFile((await file.path())!));
    expect(zip.file(/^ppt\/media\/.*\.png$/u).length).toBeGreaterThan(0);
    expect(zip.file(/^ppt\/slides\/slide\d+\.xml$/u)).toHaveLength(count);
    expect(await zip.file("ppt/slides/slide1.xml")!.async("string")).toContain("Cedar Studio");
    expect((await zip.file("ppt/slides/slide4.xml")!.async("string")).includes("<p:timing>")).toBe(count === 4);
  }
});
