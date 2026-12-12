import { pathToFileURL } from "node:url";
import test from "node:test";
import assert from "node:assert/strict";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { execFileSync, spawnSync } from "node:child_process";
import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { toDeckSpec } from "@pptx-ui/core";
import {
  isTemplateBindingSpec,
  isTemplateSpec,
  isStudioTemplateExportResponse,
  isStudioTemplateInspectResponse,
  isStudioTemplateArtifactUrl,
  validateTemplateBindings,
} from "pptx-ui/studio-protocol";
import { Deck, Image, Slide, Text } from "@pptx-ui/core/jsx";
import {
  createTemplateBinding,
  exportTemplateCopy,
  inspectForeignPptxTemplate,
  templateBridgeRuntimeSupport,
} from "pptx-ui/studio";
import { startStudioServer } from "@pptx-ui/cli";

const tinyPng =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";

const tempDirs = [];
test.after(() => Promise.all(tempDirs.map((directory) => rm(directory, { recursive: true, force: true }))));

async function templateFixture(options = {}) {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-template-"));
  tempDirs.push(directory);
  const outputPath = join(directory, "corporate-template.pptx");
  const pptx = new PptxGenJS();
  if (options.size === "portrait") {
    pptx.defineLayout({ name: "CUSTOM_PORTRAIT", width: 7.5, height: 10 });
    pptx.layout = "CUSTOM_PORTRAIT";
  } else {
    pptx.layout = options.size === "standard" ? "LAYOUT_4x3" : "LAYOUT_WIDE";
  }
  pptx.author = "PPTX UI fixture";
  pptx.subject = "Legally redistributable generated template fixture";
  pptx.defineSlideMaster({
    title: "Corporate Title Content",
    background: { color: "F5F7FA" },
    objects: [
      {
        placeholder: {
          options: {
            name: "Corporate Title",
            type: "title",
            x: 0.7,
            y: 0.55,
            w: 11.9,
            h: 0.75,
            fontFace: "Aptos Display",
            fontSize: 28,
            color: "17324D",
          },
          text: "Title",
        },
      },
      {
        placeholder: {
          options: {
            name: "Corporate Body",
            type: "body",
            x: 0.8,
            y: 1.6,
            w: 7.2,
            h: 4.8,
            fontFace: "Aptos",
            fontSize: 18,
            color: "223344",
          },
          text: "Body",
        },
      },
      {
        placeholder: {
          options: { name: "Corporate Image", type: "pic", x: 8.4, y: 1.6, w: 4.1, h: 3.2 },
          text: "Image",
        },
      },
    ],
  });
  const slide = pptx.addSlide({ masterName: "Corporate Title Content" });
  slide.addText("Template sample", { placeholder: "Corporate Title" });
  slide.addText("Existing foreign content", { placeholder: "Corporate Body" });
  await pptx.writeFile({ fileName: outputPath, compression: true });

  const zip = await JSZip.loadAsync(await readFile(outputPath));
  const layoutNames = Object.keys(zip.files).filter(
    (name) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/u.test(name) && zip.file(name),
  );
  let layoutName;
  for (const name of layoutNames) {
    if ((await zip.file(name).async("string")).includes('idx="102"')) layoutName = name;
  }
  assert.ok(layoutName);
  const layout = await zip.file(layoutName).async("string");
  zip.file(layoutName, layout.replace(/(<p:ph\s+idx="102")/u, '$1 type="pic"'));
  zip.file(
    "customXml/acme-unknown.xml",
    '<acme:opaque xmlns:acme="https://example.test/acme">preserve exactly</acme:opaque>',
  );
  zip.file(
    "[Content_Types].xml",
    (await zip.file("[Content_Types].xml").async("string")).replace(
      "</Types>",
      '<Override PartName="/customXml/acme-unknown.xml" ContentType="application/vnd.example.acme+xml"/></Types>',
    ),
  );
  zip.file(
    "_rels/.rels",
    (await zip.file("_rels/.rels").async("string")).replace(
      "</Relationships>",
      '<Relationship Id="rIdAcmeOpaque" Type="https://example.test/relationships/opaque" Target="customXml/acme-unknown.xml"/></Relationships>',
    ),
  );
  const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  await writeFile(outputPath, bytes);
  return { bytes, directory, outputPath };
}

function document() {
  return toDeckSpec(
    Deck({
      id: "template-deck",
      layout: { width: 960, height: 540 },
      children: Slide({
        id: "template-slide",
        children: [
          Text({ id: "template-title", role: "title", children: "Bound from canonical DeckSpec" }),
          Image({ id: "template-image", src: tinyPng, alt: "One pixel fixture" }),
        ],
      }),
    }),
  );
}

test("TemplateSpec is JSON-safe, versioned, and independent of OOXML objects", async () => {
  assert.equal(isStudioTemplateArtifactUrl("/api/studio/templates/template-1/original", "original"), true);
  assert.equal(isStudioTemplateArtifactUrl("/api/studio/templates/template-1/artifact", "artifact"), true);
  assert.equal(isStudioTemplateArtifactUrl("https://example.test/api/studio/templates/template-1/original"), false);
  assert.equal(isStudioTemplateArtifactUrl("/api/studio/templates/template-1/../original"), false);
  const { bytes } = await templateFixture();
  const result = await inspectForeignPptxTemplate(bytes);
  assert.equal(result.status, "ok");
  assert.equal(isTemplateSpec(result.spec), true);
  assert.equal(isTemplateSpec(JSON.parse(JSON.stringify(result.spec))), true);
  assert.equal(result.spec.slideSize.width, 960);
  assert.equal(result.spec.slideSize.height, 540);
  assert.equal(result.spec.theme.name, "Office");
  assert.ok(result.spec.fonts.some((font) => font.roles.includes("major")));
  assert.ok(result.spec.layouts.some((layout) => layout.name === "Corporate Title Content"));
  assert.ok(
    result.spec.placeholders.every((placeholder) => placeholder.bounds.width > 0 && placeholder.bounds.height > 0),
  );
  assert.equal(JSON.stringify(result.spec).includes("<p:"), false);
  assert.match(result.previewSvg, /^<svg/u);
  assert.equal(result.previewSvg.includes("<script"), false);

  const invalid = structuredClone(result.spec);
  invalid.placeholders[0].bounds.width = -1;
  assert.equal(isTemplateSpec(invalid), false);
  assert.equal(isTemplateSpec({ ...result.spec, rawXml: "<p:sld/>" }), false);
});

test("template inspection preserves 16:9, 4:3, and custom portrait slide sizes", async () => {
  const cases = [
    [undefined, [960, 540]],
    ["standard", [720, 540]],
    ["portrait", [540, 720]],
  ];
  for (const [size, expected] of cases) {
    const fixture = await templateFixture({ size });
    const result = await inspectForeignPptxTemplate(fixture.bytes);
    assert.equal(result.status, "ok");
    assert.deepEqual([result.spec.slideSize.width, result.spec.slideSize.height], expected);
  }
});

test("explicit text/image bindings export a new copy and preserve unknown parts byte-for-byte", async () => {
  const { bytes, directory } = await templateFixture();
  const inspected = await inspectForeignPptxTemplate(bytes);
  assert.equal(inspected.status, "ok");
  const layout = inspected.spec.layouts.find((item) => item.name === "Corporate Title Content");
  assert.ok(layout);
  const title = inspected.spec.placeholders.find((item) => item.layoutId === layout.id && item.type === "title");
  const image = inspected.spec.placeholders.find((item) => item.layoutId === layout.id && item.type === "pic");
  assert.ok(title);
  assert.ok(image);
  const source = document();
  const binding = createTemplateBinding(inspected.spec, source, layout.id, [
    { nodeId: "template-title", placeholderId: title.id, operation: "set-text" },
    { nodeId: "template-image", placeholderId: image.id, operation: "set-image" },
  ]);
  assert.equal(isTemplateBindingSpec(binding), true);
  assert.deepEqual(validateTemplateBindings(inspected.spec, binding, source), { ok: true, diagnostics: [] });
  const exported = await exportTemplateCopy(bytes, inspected.spec, binding, source);
  assert.equal(exported.status, "ok", JSON.stringify(exported));
  assert.notEqual(exported.report.sourceHash, exported.report.outputHash);
  assert.equal(exported.report.removed.length, 0);
  assert.ok(exported.report.added.some((entry) => /ppt\/slides\/slide\d+\.xml/u.test(entry.name)));
  const unknown = exported.report.untouched.find((entry) => entry.name === "customXml/acme-unknown.xml");
  assert.ok(unknown);
  assert.equal(unknown.beforeSha256, unknown.afterSha256);
  const outputPath = join(directory, "bound-copy.pptx");
  await writeFile(outputPath, exported.bytes);
  execFileSync("unzip", ["-t", outputPath], { stdio: "pipe" });
  const outputZip = await JSZip.loadAsync(exported.bytes);
  const slideText = (
    await Promise.all(
      Object.keys(outputZip.files)
        .filter((name) => /^ppt\/slides\/slide\d+\.xml$/u.test(name))
        .map((name) => outputZip.file(name).async("string")),
    )
  ).join("\n");
  assert.match(slideText, /Bound from canonical DeckSpec/u);
  assert.ok(Object.keys(outputZip.files).some((name) => /^ppt\/media\/image\d+\.png$/u.test(name)));
  assert.deepEqual(
    await outputZip.file("customXml/acme-unknown.xml").async("uint8array"),
    await (await JSZip.loadAsync(bytes)).file("customXml/acme-unknown.xml").async("uint8array"),
  );
  const reinspected = await inspectForeignPptxTemplate(exported.bytes);
  assert.equal(reinspected.status, "ok");
  const reboundLayout = reinspected.spec.layouts.find((item) => item.name === layout.name);
  assert.equal(reboundLayout.id, layout.id);
  assert.deepEqual(
    reinspected.spec.placeholders
      .filter((item) => item.layoutId === reboundLayout.id)
      .map((item) => [item.id, item.type]),
    inspected.spec.placeholders.filter((item) => item.layoutId === layout.id).map((item) => [item.id, item.type]),
  );
});

test("binding validation names stale, incompatible, missing, ambiguous, and over-budget cases", async () => {
  const { bytes } = await templateFixture();
  const inspected = await inspectForeignPptxTemplate(bytes);
  assert.equal(inspected.status, "ok");
  const layout = inspected.spec.layouts.find((item) => item.name === "Corporate Title Content");
  const title = inspected.spec.placeholders.find((item) => item.layoutId === layout.id && item.type === "title");
  assert.ok(layout && title);
  const source = document();
  const base = createTemplateBinding(inspected.spec, source, layout.id, [
    { nodeId: "template-title", placeholderId: title.id, operation: "set-text" },
  ]);
  const cases = [
    [{ ...base, templateHash: `sha256:${"0".repeat(64)}` }, "STALE_TEMPLATE"],
    [{ ...base, sourceRevision: "fnv1a64:stale" }, "STALE_DOCUMENT"],
    [{ ...base, layoutId: "missing-layout" }, "MISSING_LAYOUT"],
    [{ ...base, bindings: [{ ...base.bindings[0], operation: "set-image" }] }, "INVALID_BINDING_KIND"],
    [{ ...base, bindings: [{ ...base.bindings[0], placeholderId: "missing-placeholder" }] }, "MISSING_PLACEHOLDER"],
  ];
  for (const [binding, code] of cases)
    assert.ok(validateTemplateBindings(inspected.spec, binding, source).diagnostics.some((item) => item.code === code));

  const overBudgetDocument = structuredClone(source);
  overBudgetDocument.data["template-title"] = "x".repeat((title.maxCharacters ?? 1) + 1);
  overBudgetDocument.provenance.revision = base.sourceRevision;
  assert.ok(
    validateTemplateBindings(inspected.spec, base, overBudgetDocument).diagnostics.some(
      (item) => item.code === "CONTENT_OVER_BUDGET",
    ),
  );

  const duplicate = { ...base, bindings: [base.bindings[0], { ...base.bindings[0] }] };
  assert.equal(isTemplateBindingSpec(duplicate), false, "one-to-one bindings reject ambiguous duplicates");
  assert.ok(
    validateTemplateBindings(inspected.spec, duplicate, source).diagnostics.some(
      (item) => item.code === "AMBIGUOUS_PLACEHOLDER",
    ),
  );

  const requiredSpec = structuredClone(inspected.spec);
  const requiredPlaceholder = requiredSpec.placeholders.find(
    (item) => item.layoutId === layout.id && item.id !== title.id,
  );
  assert.ok(requiredPlaceholder);
  requiredPlaceholder.required = true;
  assert.ok(
    validateTemplateBindings(requiredSpec, base, source).diagnostics.some(
      (item) => item.code === "MISSING_PLACEHOLDER",
    ),
  );
});

test("template inspection rejects encrypted, macro, malformed, traversal, and oversized inputs", async () => {
  const { bytes } = await templateFixture();
  assert.deepEqual(templateBridgeRuntimeSupport("20.19.0"), {
    supported: false,
    required: ">=22.18.0",
    actual: "20.19.0",
  });
  const encrypted = Uint8Array.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 0, 0]);
  assert.equal((await inspectForeignPptxTemplate(encrypted)).code, "UNSUPPORTED_ENCRYPTED_FILE");
  assert.equal((await inspectForeignPptxTemplate(Uint8Array.from([1, 2, 3]))).code, "MALFORMED_TEMPLATE");
  assert.equal((await inspectForeignPptxTemplate(bytes, { maxSourceBytes: 8 })).code, "TEMPLATE_LIMIT_EXCEEDED");

  const macroZip = await JSZip.loadAsync(bytes);
  macroZip.file(
    "[Content_Types].xml",
    (await macroZip.file("[Content_Types].xml").async("string")).replace(
      "presentationml.presentation.main+xml",
      "presentationml.presentation.macroEnabled.main+xml",
    ),
  );
  assert.equal(
    (await inspectForeignPptxTemplate(await macroZip.generateAsync({ type: "uint8array" }))).code,
    "UNSUPPORTED_MACRO_FILE",
  );

  const traversalZip = new JSZip();
  traversalZip.file("../escape.xml", "no");
  assert.equal(
    (await inspectForeignPptxTemplate(await traversalZip.generateAsync({ type: "uint8array" }))).code,
    "MALFORMED_TEMPLATE",
  );

  const highRatio = new JSZip();
  highRatio.file("[Content_Types].xml", "a".repeat(2 * 1024 * 1024));
  assert.equal(
    (
      await inspectForeignPptxTemplate(await highRatio.generateAsync({ type: "uint8array", compression: "DEFLATE" }), {
        maxDecompressionRatio: 10,
      })
    ).code,
    "TEMPLATE_LIMIT_EXCEEDED",
  );
});

test("LibreOffice-produced copy remains inspectable as a template package", async (t) => {
  const candidates = ["soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice", "/usr/bin/libreoffice"];
  const executable = candidates.find(
    (candidate) => spawnSync(candidate, ["--version"], { encoding: "utf8" }).status === 0,
  );
  if (!executable) {
    t.skip("LibreOffice is unavailable; proprietary viewer paths remain manual matrix entries.");
    return;
  }
  const fixture = await templateFixture();
  const converted = join(fixture.directory, "libreoffice");
  await mkdir(converted);
  const conversion = spawnSync(
    executable,
    [
      `-env:UserInstallation=${pathToFileURL(join(fixture.directory, "viewer-profile")).href}`,
      "--headless",
      "--convert-to",
      "pptx",
      "--outdir",
      converted,
      fixture.outputPath,
    ],
    { encoding: "utf8", timeout: 90_000 },
  );
  assert.equal(conversion.status, 0, conversion.error?.message ?? conversion.stderr);
  const saved = await readFile(join(converted, "corporate-template.pptx"));
  const inspected = await inspectForeignPptxTemplate(saved);
  assert.equal(inspected.status, "ok");
  assert.deepEqual(inspected.spec.slideSize, { width: 960, height: 540 });
});

test("authenticated Studio template flow retains the original, exports a copy, and serves fixed artifacts", async () => {
  const { bytes } = await templateFixture();
  const origin = "http://template-bridge.test";
  const handle = await startStudioServer({ allowedOrigins: [origin], limits: { maxTemplateSessions: 2 } });
  const headers = { origin, authorization: `Bearer ${handle.token}` };
  try {
    const inspectedResponse = await fetch(`${handle.url}/api/studio/templates/inspect`, {
      method: "POST",
      headers: {
        ...headers,
        "content-type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      },
      body: bytes,
    });
    assert.equal(inspectedResponse.status, 201);
    assert.equal(inspectedResponse.headers.get("referrer-policy"), "no-referrer");
    assert.match(
      inspectedResponse.headers.get("content-security-policy") ?? "",
      /default-src 'none'.*script-src 'none'.*frame-ancestors 'none'/u,
    );
    const inspected = await inspectedResponse.json();
    assert.equal(isStudioTemplateInspectResponse(inspected), true);
    assert.equal(inspected.message, "PowerPoint template bridge — themes, layouts, and placeholders");

    const original = await fetch(`${handle.url}${inspected.originalUrl}`, { headers });
    assert.equal(original.status, 200);
    assert.deepEqual(new Uint8Array(await original.arrayBuffer()), bytes);
    assert.match(original.headers.get("content-disposition") ?? "", /original-template\.pptx/u);

    const layout = inspected.spec.layouts.find((item) => item.name === "Corporate Title Content");
    const title = inspected.spec.placeholders.find((item) => item.layoutId === layout.id && item.type === "title");
    assert.ok(layout && title);
    const source = document();
    const binding = createTemplateBinding(inspected.spec, source, layout.id, [
      { nodeId: "template-title", placeholderId: title.id, operation: "set-text" },
    ]);
    const exportResponse = await fetch(`${handle.url}/api/studio/templates/${inspected.templateId}/export`, {
      method: "POST",
      headers: { ...headers, "content-type": "application/json" },
      body: JSON.stringify({ document: source, binding }),
    });
    assert.equal(exportResponse.status, 201);
    const exported = await exportResponse.json();
    assert.equal(isStudioTemplateExportResponse(exported), true);
    assert.equal(exported.message, "Template bridge export — preserved copy");
    assert.equal(exported.report.removed.length, 0);

    const artifact = await fetch(`${handle.url}${exported.artifactUrl}`, { headers });
    assert.equal(artifact.status, 200);
    assert.match(artifact.headers.get("content-disposition") ?? "", /template-bound-copy\.pptx/u);
    assert.equal(artifact.headers.get("referrer-policy"), "no-referrer");
    assert.ok((await artifact.arrayBuffer()).byteLength > 0);

    const deleted = await fetch(`${handle.url}${inspected.originalUrl}`, { method: "DELETE", headers });
    assert.equal(deleted.status, 204);
    assert.equal((await fetch(`${handle.url}${inspected.originalUrl}`, { headers })).status, 404);
  } finally {
    await handle.close();
  }
});
