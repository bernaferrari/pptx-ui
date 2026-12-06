import { expect, test, type Page } from "@playwright/test";
import AxeBuilder from "@axe-core/playwright";
import { studioStarterDeckSpec } from "pptx-ui/components/studio-starter";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";

const compilerOrigin = "http://127.0.0.1:5187";
const unavailableOrigin = "http://127.0.0.1:5188";
// Import inspection and preview generation both wait for a real render worker.
const compileWait = { timeout: 45_000 };

async function expectNoSeriousAccessibilityViolations(page: Page): Promise<void> {
  const result = await new AxeBuilder({ page })
    // The compiler artifact has its own Proof/DeckSpec alternative. This gate
    // audits the Studio UI and checks the iframe's name separately. Gallery
    // snapshots are the same non-interactive compiler artifact rendered as a
    // labeled image, so their internal presentation colors are out of scope.
    .exclude(".studio-preview-frame")
    .exclude(".gallery-snapshot")
    .analyze();
  expect(
    result.violations.filter((violation) => violation.impact === "serious" || violation.impact === "critical"),
  ).toEqual([]);
}

async function openStudio(page: Page): Promise<void> {
  await page.goto("/");
  await expect(page.locator(".studio-save")).toContainText("Verified", compileWait);
  const preview = page.locator(".studio-preview-frame");
  await expect(preview).toBeVisible();
  await expect(preview).toHaveAttribute("srcdoc", /A responsive source with native PowerPoint output\./u);
}

async function uploadJson(page: Page, name: string, body: string | Buffer): Promise<void> {
  await page.locator('input[accept*=".json"]').setInputFiles({
    name,
    mimeType: "application/json",
    buffer: typeof body === "string" ? Buffer.from(body) : body,
  });
}

async function corporateTemplate(): Promise<Buffer> {
  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  pptx.author = "PPTX UI E2E";
  pptx.defineSlideMaster({
    title: "Corporate bridge",
    background: { color: "F4F8F7" },
    objects: [
      {
        placeholder: {
          options: { name: "Corporate Title", type: "title", x: 0.7, y: 0.5, w: 11.8, h: 0.8 },
          text: "Title",
        },
      },
      {
        placeholder: {
          options: { name: "Metric Value", type: "body", x: 0.8, y: 1.8, w: 5.6, h: 2.6 },
          text: "Metric",
        },
      },
      {
        placeholder: { options: { name: "Corporate Image", type: "pic", x: 7, y: 1.8, w: 5.2, h: 3.8 }, text: "Image" },
      },
    ],
  });
  const slide = pptx.addSlide({ masterName: "Corporate bridge" });
  slide.addText("Existing template content", { placeholder: "Corporate Title" });
  const generated = await pptx.write({ outputType: "uint8array", compression: true });
  if (!(generated instanceof Uint8Array)) throw new Error("Fixture generation did not return bytes.");
  const zip = await JSZip.loadAsync(generated);
  const layouts = Object.keys(zip.files).filter((name) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/u.test(name));
  for (const name of layouts) {
    const part = zip.file(name);
    if (!part) continue;
    const xml = await part.async("string");
    zip.file(name, xml.replace(/(<p:ph\s+idx="102")/u, '$1 type="pic"'));
  }
  zip.file(
    "customXml/e2e-opaque.xml",
    '<e2e:opaque xmlns:e2e="https://example.test/e2e">preserve exactly</e2e:opaque>',
  );
  zip.file(
    "[Content_Types].xml",
    (await zip.file("[Content_Types].xml")!.async("string")).replace(
      "</Types>",
      '<Override PartName="/customXml/e2e-opaque.xml" ContentType="application/vnd.example.e2e+xml"/></Types>',
    ),
  );
  zip.file(
    "_rels/.rels",
    (await zip.file("_rels/.rels")!.async("string")).replace(
      "</Relationships>",
      '<Relationship Id="rIdE2EOpaque" Type="https://example.test/relationships/opaque" Target="customXml/e2e-opaque.xml"/></Relationships>',
    ),
  );
  return Buffer.from(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
}

test("the homepage pairs the hero source with its compiled, downloadable slide", async ({ page, request }) => {
  await page.goto("/#top");
  const example = page.locator(".hero-example");
  await expect(example.locator("pre")).toContainText('<Table id="counts"');
  await expect(
    example.frameLocator('iframe[title="Slide preview"]').locator('[data-node-id="counts"][data-node-type="table"]'),
  ).toHaveCount(1);
  await expect(example.frameLocator('iframe[title="Slide preview"]').locator('[data-node-id="finding"]')).toContainText(
    "Every mix grew better under cover.",
  );
  const link = page.getByRole("link", { name: "Download this slide (.pptx)" });
  await expect(link).toHaveAttribute("download", "hero-deck.pptx");
  const url = await link.getAttribute("href");
  if (!url) throw new Error("Missing hero download URL.");
  const response = await request.get(url);
  expect(response.ok()).toBe(true);
  const zip = await JSZip.loadAsync(await response.body());
  const slide = await zip.file("ppt/slides/slide1.xml")?.async("string");
  expect(slide).toContain("<a:tbl>");
  expect(slide).toContain("Meadow mix");
});

test("the gallery downloads a deck with native charts", async ({ page, request }) => {
  await page.goto("/#gallery");
  const card = page.locator(".gallery-card").filter({ hasText: "Table and charts" });
  await expect(card).toBeVisible();
  const url = await card.getByRole("link", { name: ".pptx" }).getAttribute("href");
  if (!url) throw new Error("Missing gallery download URL.");
  const zip = await JSZip.loadAsync(await (await request.get(url)).body());
  expect(zip.file(/^ppt\/charts\/chart[0-9]+\.xml$/u)).toHaveLength(2);
});

test("compiler unavailable and security headers are honest", async ({ page }) => {
  const response = await page.goto(`${unavailableOrigin}/#editor`);
  expect(response).not.toBeNull();
  const headers = response!.headers();
  expect(headers["content-security-policy"]).toContain("default-src 'self'");
  expect(headers["referrer-policy"]).toBe("no-referrer");
  expect(headers["x-content-type-options"]).toBe("nosniff");
  expect(headers["cache-control"]).toContain("no-store");
  await expect(page.getByText("Start the local compiler", { exact: true })).toBeVisible();
  await expect(page.getByText("pnpm website:dev")).toBeVisible();
});

test("real compile renders and all six authenticated artifacts have valid signatures", async ({ page }) => {
  const consoleProblems: string[] = [];
  let phase = "load";
  page.on("console", (message) => {
    if (!["error", "warning"].includes(message.type())) return;
    const traceSandboxProbe =
      /^Blocked script execution in 'about:(?:blank|srcdoc)' because the document's frame is sandboxed and the 'allow-scripts' permission is not set\.$/u.test(
        message.text(),
      ) && /^about:(?:blank|srcdoc)$/u.test(message.location().url);
    // Playwright's retained trace probes every frame with an injected script.
    // The preview sandbox correctly rejects that probe; executable artifact
    // markup is checked independently below.
    if (!traceSandboxProbe) consoleProblems.push(`${phase}: ${message.text()}`);
  });
  page.on("pageerror", (error) => consoleProblems.push(error.message));
  const response = await page.goto("/");
  expect(response).not.toBeNull();
  const headers = response!.headers();
  expect(headers["content-security-policy"]).toContain("frame-src 'self'");
  expect(headers["referrer-policy"]).toBe("no-referrer");
  expect(headers["x-content-type-options"]).toBe("nosniff");
  expect(headers["cache-control"]).toContain("no-store");
  expect(await response!.text()).not.toContain("__PPTX_UI_STUDIO__=");
  const runtime = await page.request.get(`${compilerOrigin}/@pptx-ui-studio-runtime.js`);
  expect(runtime.status()).toBe(200);
  expect(runtime.headers()["content-type"]).toContain("text/javascript");
  expect(runtime.headers()["cache-control"]).toContain("no-store");

  await expect(page.locator(".studio-save")).toContainText("Verified", compileWait);
  await expect(page.locator(".studio-preview-frame")).toHaveAttribute(
    "srcdoc",
    /A responsive source with native PowerPoint output\./u,
  );
  await expect(page.locator(".studio-preview-frame")).not.toHaveAttribute("srcdoc", /<script\b/iu);
  await expect(page.locator(".studio-preview-frame")).toHaveAttribute("sandbox", "allow-same-origin");
  expect(await page.locator(".studio-preview-frame").getAttribute("sandbox")).not.toMatch(
    /allow-(?:scripts|forms|popups)/u,
  );
  const activeMarkup = await page.locator(".studio-preview-frame").evaluate((frame: HTMLIFrameElement) => {
    const parsed = new DOMParser().parseFromString(frame.srcdoc, "text/html");
    return Array.from(parsed.querySelectorAll("*"))
      .flatMap((element) =>
        Array.from(element.attributes)
          .filter((attribute) => {
            const name = attribute.name.toLowerCase();
            const value = attribute.value.trim().toLowerCase();
            return (
              name.startsWith("on") ||
              (["action", "formaction", "href", "src", "xlink:href"].includes(name) &&
                /^(?:javascript:|data:text\/html)/u.test(value))
            );
          })
          .map((attribute) => `${element.tagName}:${attribute.name}`),
      )
      .concat(
        Array.from(parsed.querySelectorAll("script,iframe,object,embed,meta[http-equiv='refresh']")).map(
          (element) => element.tagName,
        ),
      );
  });
  expect(activeMarkup).toEqual([]);

  await page.getByRole("button", { name: "Export", exact: true }).click();
  await expect(page.locator(".artifact-row")).toHaveCount(6);
  const expected = [
    ["Native editable PowerPoint", "pptx"],
    ["DeckSpec JSON — lossless", "deckspec"],
    ["HTML preview", "html"],
    ["Run manifest", "manifest"],
    ["Diagnostics JSON", "diagnostics"],
    ["Layout JSON", "layout"],
  ] as const;
  let exportedDeckSpec: Buffer | undefined;
  for (const [label, kind] of expected) {
    phase = `download-${kind}`;
    const downloadPromise = page.waitForEvent("download");
    await page.getByRole("button", { name: new RegExp(label, "u") }).click();
    const download = await downloadPromise;
    const path = await download.path();
    expect(path).not.toBeNull();
    const bytes = await import("node:fs/promises").then(({ readFile }) => readFile(path!));
    expect(bytes.byteLength).toBeGreaterThan(0);
    if (kind === "pptx") expect([...bytes.subarray(0, 2)]).toEqual([0x50, 0x4b]);
    else if (kind === "html")
      expect(bytes.toString("utf8").trimStart().toLowerCase()).toMatch(/^<!doctype html|^<html/u);
    else expect(() => JSON.parse(bytes.toString("utf8"))).not.toThrow();
    if (kind === "deckspec") exportedDeckSpec = bytes;
  }
  expect(exportedDeckSpec).toBeDefined();

  await page.keyboard.press("Escape");
  await expect(page.getByRole("button", { name: "Export", exact: true })).toBeFocused();
  phase = "import-preview";
  await uploadJson(page, "roundtrip.pptx-ui.json", exportedDeckSpec!);
  const dialog = page.getByRole("dialog", { name: "Open presentation source?" });
  await expect(dialog).toBeVisible(compileWait);
  await expect(dialog).toContainText("Source files reopen exactly");
  await expect(dialog).toContainText("PowerPoints made here do too");
  await expect(dialog).toContainText("Other PowerPoint files can be used as templates");
  await page.getByRole("button", { name: "Keep current draft" }).click();
  await expect(dialog).toBeHidden();
  expect(consoleProblems).toEqual([]);
});

test("compiler canvas keeps idle overlay empty and reveals Keynote-like gap chrome and inline text edit", async ({
  page,
}) => {
  const pageErrors: string[] = [];
  page.on("pageerror", (error) => pageErrors.push(error.message));
  await openStudio(page);

  const preview = page.locator(".studio-preview-frame");
  await expect(preview).toBeVisible();
  const box = await preview.boundingBox();
  expect(box).not.toBeNull();
  expect(box!.width).toBeGreaterThan(400);
  expect(box!.height).toBeGreaterThan(200);
  await expect(preview).toHaveAttribute("srcdoc", /data-node-type="text"/u);
  await expect(preview).toHaveAttribute("sandbox", "allow-same-origin");
  expect(await preview.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);

  const canvas = page.frameLocator(".studio-preview-frame");
  const gap = canvas.locator(".pptx-ui-gap-handle");
  await expect(gap).toHaveAttribute("role", "separator");
  await expect(gap).not.toHaveAttribute("data-gap-chrome");
  await expect(canvas.locator(".pptx-ui-gap-band")).toBeHidden();
  await expect(canvas.locator(".pptx-ui-gap-label")).toBeHidden();
  await gap.hover();
  await expect(gap).toHaveAttribute("data-gap-chrome", "true");
  await expect(canvas.locator(".pptx-ui-gap-band")).toBeVisible();
  await expect(canvas.locator(".pptx-ui-gap-label")).toBeVisible();
  const screenshotPath = process.env.STUDIO_CANVAS_SCREENSHOT;
  if (screenshotPath) {
    await gap.hover();
    await preview.screenshot({ path: screenshotPath });
  }

  const titleNode = canvas.locator('[data-node-id="studio-metrics--header--title"]');
  await titleNode.dblclick();
  await expect(titleNode).toHaveAttribute("data-pptx-ui-studio-editing", "true");
  expect(pageErrors).toEqual([]);
});

test("compiler canvas selection follows stable IDs and generated TSX remains available without write-back", async ({
  page,
}) => {
  await openStudio(page);
  const preview = page.locator(".studio-preview-frame");
  await expect(preview).toHaveAttribute("sandbox", "allow-same-origin");
  expect(await preview.getAttribute("sandbox")).not.toMatch(/allow-(?:scripts|forms|popups)/u);
  const canvas = page.frameLocator(".studio-preview-frame");

  const titleNode = canvas.locator('[data-node-id="studio-metrics--header--title"]');
  await expect(titleNode).toBeVisible();
  await titleNode.scrollIntoViewIfNeeded();
  const titleBounds = await titleNode.boundingBox();
  expect(titleBounds).not.toBeNull();
  await page.mouse.click(titleBounds!.x + titleBounds!.width / 2, titleBounds!.y + titleBounds!.height / 2);
  await expect
    .poll(() =>
      canvas
        .locator("[data-pptx-ui-studio-selected='true']")
        .evaluateAll((elements) => elements.map((element) => element.getAttribute("data-node-id"))),
    )
    .toEqual(["studio-metrics--header--title"]);
  await expect
    .poll(() =>
      page
        .getByLabel("Title")
        .evaluate((element) => element.closest("form")?.classList.contains("is-selected") ?? false),
    )
    .toBe(true);
  await expect(titleNode).toHaveAttribute("data-pptx-ui-studio-selected", "true");
  await expect(page.getByText("No source file is linked.", { exact: true })).toBeVisible();

  const metricNode = canvas.locator('[data-node-id="studio-metrics--metric-revenue--value"]');
  await metricNode.scrollIntoViewIfNeeded();
  const metricBounds = await metricNode.boundingBox();
  expect(metricBounds).not.toBeNull();
  await page.mouse.click(metricBounds!.x + metricBounds!.width / 2, metricBounds!.y + metricBounds!.height / 2);
  await expect
    .poll(() =>
      page
        .getByLabel("Value")
        .first()
        .evaluate((element) => element.closest("form")?.classList.contains("is-selected") ?? false),
    )
    .toBe(true);
  await expect(canvas.locator("style[data-pptx-ui-studio-selection]")).toHaveCount(1);

  await page.getByRole("tab", { name: "Code", exact: true }).click();
  await page.getByRole("button", { name: "React", exact: true }).click();
  await expect(page.getByLabel("Generated React source")).toContainText('from "@pptx-ui/core/jsx"');
  await expect(page.getByRole("button", { name: "Data", exact: true })).toBeEnabled();
});

test("editor, edited proof, and import decision surfaces have no serious accessibility violations", async ({
  page,
}) => {
  test.slow(); // Three axe audits and three real compiler runs share this test budget.
  await openStudio(page);
  await expect(page.locator(".studio-preview-frame")).toHaveAttribute("title", /native PowerPoint output/u);
  await expectNoSeriousAccessibilityViolations(page);

  const title = page.getByLabel("Title");
  await title.fill("Accessible verified revision");
  await title.blur();
  await expect(page.locator(".studio-save")).toContainText("Verified", compileWait);
  await page.getByRole("button", { name: "View compiler proof" }).click();
  await expect(page.getByRole("region", { name: "Compiler proof" })).toBeVisible();
  await expectNoSeriousAccessibilityViolations(page);

  await uploadJson(page, "accessible.pptx-ui.json", JSON.stringify(studioStarterDeckSpec));
  const dialog = page.getByRole("dialog", { name: "Open presentation source?" });
  await expect(dialog).toBeVisible(compileWait);
  await expectNoSeriousAccessibilityViolations(page);
  await page.keyboard.press("Escape");
  await expect(dialog).toBeHidden();
});

test("template bridge explicitly maps fields, preserves the original, and exports a verified copy", async ({
  page,
}) => {
  test.slow(); // One accessibility audit plus inspection, export, and two downloads.
  await openStudio(page);
  const templateInput = page.locator('input[accept^=".pptx,"]').nth(1);
  await templateInput.setInputFiles({
    name: "broken.pptx",
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    buffer: Buffer.from("not a package"),
  });
  await expect(page.locator(".studio-import-status.status-error")).toContainText(
    /failed defensive ZIP validation|could not be inspected|malformed/iu,
  );

  const original = await corporateTemplate();
  await templateInput.setInputFiles({
    name: "corporate.pptx",
    mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    buffer: original,
  });
  const dialog = page.getByRole("dialog", { name: "Use a PowerPoint template" });
  await expect(dialog).toBeVisible({ timeout: 30_000 });
  await expect(dialog).toContainText("Made here");
  await expect(dialog).toContainText("Template");
  await expect(dialog).toContainText("Other content");
  await expect(dialog).toContainText("responsive presentation stays editable");
  await expect(page.getByRole("button", { name: "Close template dialog" })).toBeFocused();
  await expectNoSeriousAccessibilityViolations(page);

  const originalDownload = page.waitForEvent("download");
  await page.getByRole("button", { name: "Download untouched original" }).click();
  const originalPath = await (await originalDownload).path();
  const originalDownloaded = await import("node:fs/promises").then(({ readFile }) => readFile(originalPath!));
  expect(originalDownloaded.equals(original)).toBe(true);
  await expect(dialog).toBeVisible();

  const layoutSelect = dialog.locator("#template-layout");
  const corporateLayout = layoutSelect.locator("option").filter({ hasText: "Corporate bridge" });
  await expect(corporateLayout).toHaveCount(1);
  await layoutSelect.selectOption((await corporateLayout.getAttribute("value"))!);
  const compatibleBindings = dialog.locator(".template-bindings select:not(:disabled)");
  await expect(compatibleBindings).toHaveCount(2);
  await compatibleBindings.nth(0).selectOption("studio-metrics--header--title");
  await compatibleBindings.nth(1).selectOption("studio-metrics--metric-revenue--value");
  const mappingPreview = page.getByRole("img", { name: /layout mapping preview/u });
  await expect(mappingPreview).toContainText("Title");
  await expect(mappingPreview).toContainText("Value");
  await expect(dialog).toContainText("Ready to export a preserved copy");
  await page.getByRole("button", { name: "Export preserved copy" }).click();
  await expect(dialog).toContainText("Template bridge export — preserved copy", { timeout: 30_000 });
  await expect(dialog).toContainText("0 removed");

  const copyDownload = page.waitForEvent("download");
  await page.getByRole("button", { name: "Download new copy" }).click();
  const copyPath = await (await copyDownload).path();
  const output = await import("node:fs/promises").then(({ readFile }) => readFile(copyPath!));
  expect([...output.subarray(0, 2)]).toEqual([0x50, 0x4b]);
  const originalZip = await JSZip.loadAsync(original);
  const outputZip = await JSZip.loadAsync(output);
  expect(await outputZip.file("customXml/e2e-opaque.xml")!.async("string")).toBe(
    await originalZip.file("customXml/e2e-opaque.xml")!.async("string"),
  );
  const slideXml = (
    await Promise.all(
      Object.keys(outputZip.files)
        .filter((name) => /^ppt\/slides\/slide\d+\.xml$/u.test(name))
        .map((name) => outputZip.file(name)!.async("string")),
    )
  ).join("\n");
  expect(slideXml).toContain("A responsive source with native PowerPoint output.");
  expect(slideXml).toContain("$4.2M");

  const controls = await dialog.locator("button:not(:disabled), select:not(:disabled)").evaluateAll((elements) =>
    elements.map((element) => ({
      width: element.getBoundingClientRect().width,
      height: element.getBoundingClientRect().height,
    })),
  );
  expect(controls.filter((item) => item.width < 44 || item.height < 44)).toEqual([]);
  await page.keyboard.press("Escape");
  await expect(dialog).toBeHidden();
  await expect(page.getByRole("button", { name: "More ways to open" })).toBeFocused();
});

test("DeckSpec validation never mutates the current draft and confirmation opens a clean draft", async ({ page }) => {
  await openStudio(page);
  const exportDownload = page.waitForEvent("download");
  await page.getByRole("button", { name: "Export", exact: true }).click();
  await page.getByRole("button", { name: /DeckSpec JSON — lossless/u }).click();
  const deckSpecPath = await (await exportDownload).path();
  const validBytes = await import("node:fs/promises").then(({ readFile }) => readFile(deckSpecPath!));
  const valid = JSON.parse(validBytes.toString("utf8")) as Record<string, unknown>;
  await page.keyboard.press("Escape");
  const title = page.getByLabel("Title");
  const originalTitle = await title.inputValue();

  const failures: readonly [string, string | Buffer, RegExp][] = [
    ["broken.json", "{", /JSON is invalid/u],
    ["future.json", JSON.stringify({ ...valid, schemaVersion: 999 }), /valid DeckSpec graph/u],
    [
      "bad-graph.json",
      JSON.stringify({ ...valid, structure: { ...(valid.structure as object), rootId: "missing" } }),
      /valid DeckSpec graph/u,
    ],
    [
      "revision.json",
      JSON.stringify({ ...valid, provenance: { ...(valid.provenance as object), revision: "fnv1a64:dead" } }),
      /revision mismatch/u,
    ],
    ["too-large.json", Buffer.alloc(5 * 1024 * 1024 + 1, 0x20), /5 MiB/u],
  ];
  for (const [name, body, message] of failures) {
    await uploadJson(page, name, body);
    await expect(page.locator(".studio-import-status.status-error")).toContainText(message);
    await expect(title).toHaveValue(originalTitle);
  }

  await page.getByRole("button", { name: "More ways to open" }).focus();
  const chooserPromise = page.waitForEvent("filechooser");
  await page.getByRole("button", { name: "More ways to open" }).click();
  await page.getByRole("menuitem", { name: /Open source file/u }).click();
  const chooser = await chooserPromise;
  await chooser.setFiles({ name: "roundtrip.pptx-ui.json", mimeType: "application/json", buffer: validBytes });
  const dialog = page.getByRole("dialog", { name: "Open presentation source?" });
  await expect(dialog).toBeVisible(compileWait);
  expect(await dialog.evaluate((element: HTMLDialogElement) => element.matches(":modal"))).toBe(true);
  await page.keyboard.press("Escape");
  await expect(dialog).toBeHidden();
  await expect(page.getByRole("button", { name: "More ways to open" })).toBeFocused();

  await uploadJson(page, "roundtrip.pptx-ui.json", validBytes);
  await page.getByRole("button", { name: "Open as new draft" }).click();
  await expect(page.locator(".studio-import-status.status-success")).toContainText("Presentation source opened");
  await expect(page.getByRole("button", { name: "Undo last semantic change" })).toBeDisabled();
  await expect(title).toHaveValue(originalTitle);
});

test("autosave recovers after reload and two tabs never silently overwrite", async ({ page, context }) => {
  test.slow(); // Both tabs compile independently before the conflict and accessibility checks.
  await openStudio(page);
  const title = page.getByLabel("Title");
  await title.fill("Recovered browser draft");
  await title.blur();
  await expect(page.getByRole("button", { name: "Saved" })).toBeVisible();
  await page.reload();
  await expect(page.locator(".studio-save")).toContainText("Verified", compileWait);
  await expect(page.getByLabel("Title")).toHaveValue("A responsive source with native PowerPoint output.");
  await page.getByRole("button", { name: "Drafts" }).click();
  await page.getByRole("button", { name: /Board update/u }).click();
  await expect(page.getByLabel("Title")).toHaveValue("Recovered browser draft");
  await expect(page.getByRole("button", { name: "Undo last semantic change" })).toBeDisabled();

  const second = await context.newPage();
  await openStudio(second);
  await second.getByRole("button", { name: "Drafts" }).click();
  await second.getByRole("button", { name: /Board update/u }).click();
  await expect(second.getByLabel("Title")).toHaveValue("Recovered browser draft");
  await page.getByLabel("Title").fill("Newer work from tab one");
  await page.getByLabel("Title").blur();
  await expect(page.getByRole("button", { name: "Saved" })).toBeVisible();
  await expect(second.getByText("This draft changed in another tab.")).toBeVisible();
  await expectNoSeriousAccessibilityViolations(second);
  await expect(second.getByLabel("Title")).toHaveValue("Recovered browser draft");
  await second.getByRole("button", { name: "Open mine as a copy" }).click();
  await second.getByRole("button", { name: "Saved", exact: true }).click();
  await expect(second.locator(".draft-row")).toHaveCount(2);
});

test("keyboard, touch targets, stale gating, and 390px layout remain usable", async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await openStudio(page);
  const exportButton = page.getByRole("button", { name: "Export", exact: true });
  await exportButton.click();
  await expect(page.getByRole("button", { name: "Close export menu" })).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(exportButton).toBeFocused();

  await page.route("**/api/studio/runs", async (route) => {
    await new Promise((resolve) => setTimeout(resolve, 5_000));
    await route.continue();
  });
  await page.getByLabel("Title").fill("Queued mobile revision");
  await page.getByLabel("Title").blur();
  await expect.poll(() => page.locator(".studio-save").textContent()).not.toContain("Verified");
  await exportButton.click();
  await expect(page.getByText(/Artifacts are stale/u)).toBeVisible();
  for (const row of await page.locator(".artifact-row").all()) await expect(row).toBeDisabled();
  await page.keyboard.press("Escape");
  await expect(page.locator(".studio-save")).toContainText("Verified", compileWait);
  await page.unroute("**/api/studio/runs");

  const geometry = await page.evaluate(() => {
    const controls = Array.from(document.querySelectorAll<HTMLElement>(".studio button:not(:disabled)"))
      .filter((element) => element.getClientRects().length > 0)
      .map((element) => ({
        label: element.textContent?.trim() || element.getAttribute("aria-label"),
        width: element.getBoundingClientRect().width,
        height: element.getBoundingClientRect().height,
      }));
    return {
      viewport: document.documentElement.clientWidth,
      documentWidth: document.documentElement.scrollWidth,
      undersized: controls.filter((control) => control.width < 44 || control.height < 44),
    };
  });
  expect(geometry.documentWidth).toBeLessThanOrEqual(geometry.viewport);
  expect(geometry.undersized).toEqual([]);

  await page.getByRole("combobox", { name: "Slide size" }).click();
  await page.getByRole("option", { name: /Portrait 9:16/u }).click();
  await expect(page.locator(".studio-save")).toContainText("Verified", compileWait);
  await page.getByRole("button", { name: "Undo last semantic change" }).click();
  await expect(page.getByLabel("Title")).not.toHaveValue("Queued mobile revision");
});
