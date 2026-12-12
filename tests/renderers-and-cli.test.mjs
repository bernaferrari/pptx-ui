import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import sharp from "sharp";
import { compile } from "@pptx-ui/core";
import { Box, Deck, Image, Slide, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";
import { renderHtml } from "pptx-ui/render-html";
import { prepareImage, renderPptx } from "pptx-ui/render-pptx";
import { buildDeck, lintDeckModule, startDevServer, validateRegistry } from "@pptx-ui/cli";
import { renderPresentation } from "pptx-ui/node";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));

test("CLI exposes stable help/version output and validates enum flags", async () => {
  const expected = JSON.parse(await readFile(resolve(root, "packages/cli/package.json"), "utf8")).version;
  const bin = resolve(root, "packages/cli/dist/bin.js");
  const help = execFileSync(process.execPath, [bin, "--help"], { encoding: "utf8" });
  assert.ok(help.startsWith("PPTX UI " + expected));
  assert.match(help, /pptx-ui snapshot/u);
  assert.match(help, /--version/u);

  const version = execFileSync(process.execPath, [bin, "--version"], { encoding: "utf8" }).trim();
  assert.equal(version, expected);

  const invalid = spawnSync(
    process.execPath,
    [bin, "lint", resolve(root, "examples/research-deck/dist/deck.js"), "--layout", "browser"],
    { encoding: "utf8" },
  );
  assert.notEqual(invalid.status, 0);
  assert.match(invalid.stderr, /--layout must be one of: static, yoga/u);
});

const tempDirs = [];
test.after(() => Promise.all(tempDirs.map((directory) => rm(directory, { recursive: true, force: true }))));

async function tempDir(prefix) {
  const directory = await mkdtemp(resolve(tmpdir(), prefix));
  tempDirs.push(directory);
  return directory;
}

test("CLI build rejects output names that escape the requested directory", async () => {
  const directory = await tempDir("pptx-ui-cli-name-");
  await assert.rejects(
    () =>
      buildDeck({
        modulePath: resolve(root, "examples/research-deck/dist/deck.js"),
        outputDirectory: directory,
        name: "../outside",
        layout: "static",
        text: "heuristic",
      }),
    /single filename without path separators/u,
  );
});

test("live preview server serves reloadable HTML and fixed artifact endpoints", async () => {
  const handle = await startDevServer({
    modulePath: resolve(root, "examples/research-deck/dist/deck.js"),
    cwd: resolve(root, "examples/research-deck"),
    host: "127.0.0.1",
    port: 0,
    layout: "static",
    text: "heuristic",
    strict: true,
  });
  try {
    const healthResponse = await fetch(`${handle.url}/health`);
    assert.equal(healthResponse.status, 200);
    const health = await healthResponse.json();
    assert.equal(health.status, "ok");
    assert.match(health.sourceRevision, /^fnv1a64:/u);

    const htmlResponse = await fetch(`${handle.url}/`);
    const html = await htmlResponse.text();
    assert.equal(htmlResponse.status, 200);
    assert.match(html, /data-pptx-ui-preview/u);
    assert.match(html, /new EventSource\("\/events"\)/u);

    const pptxResponse = await fetch(`${handle.url}/deck.pptx`);
    assert.equal(pptxResponse.status, 200);
    assert.match(pptxResponse.headers.get("content-type") ?? "", /presentationml/u);
    assert.ok((await pptxResponse.arrayBuffer()).byteLength > 10_000);

    const missing = await fetch(`${handle.url}/package.json`);
    assert.equal(missing.status, 404);
  } finally {
    await handle.close();
  }
});

test("PPTX renderer keeps semantic objects native and normalizes risky SVG media", async () => {
  const directory = await tempDir("pptx-ui-render-");
  const svgPath = resolve(directory, "mark.svg");
  await writeFile(
    svgPath,
    '<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64"><rect width="64" height="64" rx="12" fill="#176B68"/></svg>',
    "utf8",
  );
  const source = Deck({
    id: "render-deck",
    title: "Renderer smoke test",
    compatibility: "portable",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 16 } },
    children: Slide({
      id: "render-slide",
      children: [
        Text({ id: "native-title", role: "title", style: { width: 220, height: 48 }, children: "Native text" }),
        Image({
          id: "safe-mark",
          src: "mark.svg",
          alt: "Compatibility mark",
          exportAs: "safe-raster",
          fit: "contain",
          style: { width: 64, height: 64 },
        }),
      ],
    }),
  });
  const compiled = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  const pptxPath = resolve(directory, "smoke.pptx");
  const rendered = await renderPptx(compiled.deck, { outputPath: pptxPath, cwd: directory, writeManifest: true });
  assert.equal(rendered.manifestPath, resolve(directory, "smoke.manifest.json"));
  assert.equal(rendered.convertedAssets.length, 1);
  assert.equal(rendered.convertedAssets[0].mediaType, "image/png");
  assert.equal(rendered.convertedAssets[0].source, "mark.svg");

  const entries = execFileSync("unzip", ["-Z1", pptxPath], { encoding: "utf8" });
  assert.match(entries, /ppt\/media\/image[-\d]+\.png/iu);
  assert.doesNotMatch(entries, /ppt\/media\/.*\.svg/iu);
  const slideXml = execFileSync("unzip", ["-p", pptxPath, "ppt/slides/slide1.xml"], { encoding: "utf8" });
  assert.match(slideXml, /name="native-title"/u);
  assert.match(slideXml, /name="safe-mark"/u);

  const manifest = JSON.parse(await readFile(resolve(directory, "smoke.manifest.json"), "utf8"));
  assert.equal(manifest.convertedAssets.length, 1);
  assert.equal(manifest.sourceRevision, compiled.deck.sourceRevision);
  assert.equal(
    manifest.slides[0].nodes.some((node) => node.id === "native-title"),
    true,
  );

  const htmlPath = resolve(directory, "smoke.html");
  await renderHtml(compiled.deck, { outputPath: htmlPath, diagnostics: compiled.diagnostics, cwd: directory });
  const html = await readFile(htmlPath, "utf8");
  assert.match(html, /data-node-id="native-title"/u);
  assert.match(html, /data:image\/svg\+xml;base64/iu);
  assert.doesNotMatch(html, /style="undefined/iu);
});

test("HTML renderer treats layout frames as absolute in the slide and local in nested containers", async () => {
  const directory = await tempDir("pptx-ui-html-nesting-");
  const source = Deck({
    id: "nested-html-deck",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "nested-html-slide",
      style: { padding: 0 },
      children: Box({
        id: "outer",
        style: { position: "absolute", left: 40, top: 30, width: 160, height: 100, padding: 0 },
        children: Box({
          id: "inner",
          style: { position: "absolute", left: 12, top: 8, width: 60, height: 30, padding: 0 },
        }),
      }),
    }),
  });
  const compiled = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  await renderHtml(compiled.deck, { outputPath: resolve(directory, "nested.html") });
  const html = await readFile(resolve(directory, "nested.html"), "utf8");
  assert.match(html, /data-node-id="outer"[^>]*left:40px;top:30px/u);
  assert.match(html, /data-node-id="inner"[^>]*left:12px;top:8px/u);
  assert.doesNotMatch(html, /data-node-id="inner"[^>]*left:52px;top:38px/u);
});

test("image preparation applies compatibility policy equally to file and data-URL sources", async () => {
  const directory = await tempDir("pptx-ui-data-image-policy-");
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" width="4" height="4"><rect width="4" height="4" fill="#176B68"/></svg>';
  const svgDataUrl = `data:image/svg+xml;base64,${Buffer.from(svg).toString("base64")}`;
  await writeFile(resolve(directory, "mark.svg"), svg, "utf8");

  const nativeData = await prepareImage(svgDataUrl, "native", "pptx-native", directory);
  assert.equal(nativeData.converted, false);
  assert.equal(nativeData.data, svgDataUrl);
  assert.equal(nativeData.source, svgDataUrl);
  assert.equal(nativeData.manifestSource, "data:image/svg+xml;base64,[redacted]");
  assert.equal(nativeData.mediaType, "image/svg+xml");

  const portableData = await prepareImage(svgDataUrl, "native", "portable", directory);
  const percentEncodedData = await prepareImage(
    `data:image/svg+xml,${encodeURIComponent(svg)}`,
    "native",
    "portable",
    directory,
  );
  const portableFile = await prepareImage("mark.svg", "native", "portable", directory);
  const safeRasterData = await prepareImage(svgDataUrl, "safe-raster", "pptx-native", directory);
  for (const prepared of [portableData, percentEncodedData, portableFile, safeRasterData]) {
    assert.equal(prepared.converted, true);
    assert.equal(prepared.mediaType, "image/png");
    assert.match(prepared.data ?? "", /^data:image\/png;base64,/u);
    const pngBytes = Buffer.from((prepared.data ?? "").split(",", 2)[1] ?? "", "base64");
    assert.equal(pngBytes.subarray(0, 8).toString("hex"), "89504e470d0a1a0a");
  }

  const modernFixtures = [
    [
      "image/webp",
      await sharp({ create: { width: 2, height: 2, channels: 4, background: "#176B68" } })
        .webp()
        .toBuffer(),
    ],
    [
      "image/avif",
      await sharp({ create: { width: 2, height: 2, channels: 4, background: "#176B68" } })
        .avif()
        .toBuffer(),
    ],
  ];
  for (const [mediaType, bytes] of modernFixtures) {
    const prepared = await prepareImage(
      `data:${mediaType};base64,${bytes.toString("base64")}`,
      "native",
      "pptx-native",
      directory,
    );
    assert.equal(prepared.converted, true);
    assert.equal(prepared.mediaType, "image/png");
    assert.match(prepared.data ?? "", /^data:image\/png;base64,/u);
  }
});

test("PPTX renderer converts risky data URLs to PNG and redacts their manifest payload", async () => {
  const directory = await tempDir("pptx-ui-data-image-render-");
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64"><circle cx="32" cy="32" r="30" fill="#176B68"/></svg>';
  const payload = Buffer.from(svg).toString("base64");
  const sourceUrl = `data:image/svg+xml;base64,${payload}`;
  const source = Deck({
    id: "data-image-deck",
    compatibility: "portable",
    layout: { width: 320, height: 180 },
    children: Slide({
      id: "data-image-slide",
      children: Image({
        id: "data-image-mark",
        src: sourceUrl,
        alt: "Data URL compatibility mark",
        exportAs: "native",
        fit: "contain",
        style: { width: 64, height: 64 },
      }),
    }),
  });
  const compiled = compile(source, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
  });
  const pptxPath = resolve(directory, "data-image.pptx");
  const rendered = await renderPptx(compiled.deck, { outputPath: pptxPath, cwd: directory, writeManifest: true });

  assert.deepEqual(rendered.convertedAssets, [
    {
      nodeId: "data-image-mark",
      source: "data:image/svg+xml;base64,[redacted]",
      mediaType: "image/png",
    },
  ]);
  const manifestText = await readFile(resolve(directory, "data-image.manifest.json"), "utf8");
  const manifest = JSON.parse(manifestText);
  assert.deepEqual(manifest.convertedAssets, rendered.convertedAssets);
  assert.equal(manifestText.includes(payload), false);
  assert.equal(manifestText.includes(svg), false);

  const entries = execFileSync("unzip", ["-Z1", pptxPath], { encoding: "utf8" });
  const mediaEntry = entries.split("\n").find((entry) => /^ppt\/media\/image[-\d]+\.png$/u.test(entry));
  assert.ok(mediaEntry);
  assert.doesNotMatch(entries, /ppt\/media\/.*\.(?:svg|webp|avif)$/iu);
  const embeddedBytes = execFileSync("unzip", ["-p", pptxPath, mediaEntry]);
  assert.equal(embeddedBytes.subarray(0, 8).toString("hex"), "89504e470d0a1a0a");
});

test("image preparation refuses vulnerable ICNS, HEIF, and JPEG XL containers before PptxGenJS", async () => {
  const directory = await tempDir("pptx-ui-image-boundary-");
  const fixtures = [
    ["disguised.png", Buffer.from("69636e7300000000", "hex")],
    ["disguised.jpg", Buffer.from("0000000c4a584c200d0a870a", "hex")],
    ["disguised.gif", Buffer.from("000000186674797068656963", "hex")],
  ];
  for (const [name, bytes] of fixtures) {
    await writeFile(resolve(directory, name), bytes);
    await assert.rejects(
      prepareImage(name, "native", "pptx-native", directory),
      /refused before the PPTX dependency boundary|do not match the file extension/u,
    );
  }
  const disguisedDataUrls = [
    "data:image/png;base64,aWNucwAAAAA=",
    "data:image/jpeg;base64,AAAADEpYTCANCocK",
    "data:image/gif;base64,AAAAGGZ0eXBoZWlj",
  ];
  for (const source of disguisedDataUrls) {
    await assert.rejects(
      prepareImage(source, "native", "pptx-native", directory),
      /refused before the PPTX dependency boundary|do not match the file extension/u,
    );
  }
  await assert.rejects(
    prepareImage("data:image/icns;base64,aWNucwAAAAA=", "native", "pptx-native", directory),
    /Unsupported image data media type/u,
  );
});

test("CLI services load the compiled showcase and validate the registry", async () => {
  const modulePath = resolve(root, "examples/research-deck/dist/deck.js");
  const result = await lintDeckModule(modulePath, { layout: "static", text: "heuristic" });
  assert.equal(result.stats.slideCount, 8);
  assert.equal(result.diagnostics.filter((diagnostic) => diagnostic.severity === "error").length, 0);

  const registry = await validateRegistry(resolve(root, "packages/cli/dist/registry/registry.json"));
  assert.equal(registry.name, "pptx-ui-alpha");
  const source = JSON.parse(await readFile(resolve(root, "registry/registry.json"), "utf8"));
  assert.equal(registry.items, source.items.length);
});

test("Node convenience API writes PPTX and sidecars in one call", async () => {
  const directory = await tempDir("pptx-ui-node-");
  const source = Deck({
    id: "node-api-deck",
    layout: { width: 320, height: 180 },
    children: Slide({
      id: "node-api-slide",
      children: Text({
        id: "node-api-title",
        role: "title",
        style: { width: 250, height: 50 },
        children: "One-call render",
      }),
    }),
  });
  const outputPath = resolve(directory, "one-call.pptx");
  const result = await renderPresentation(source, {
    outputPath,
    layout: "static",
    text: "heuristic",
    strict: true,
  });
  assert.equal(result.outputPath, outputPath);
  assert.equal(result.manifestPath, resolve(directory, "one-call.manifest.json"));
  assert.match(await readFile(resolve(directory, "one-call.html"), "utf8"), /One-call render/u);
  assert.equal(
    JSON.parse(await readFile(resolve(directory, "one-call.manifest.json"), "utf8")).sourceRevision,
    result.compile.deck.sourceRevision,
  );
  assert.equal(
    JSON.parse(await readFile(resolve(directory, "one-call.diagnostics.json"), "utf8")).diagnostics.filter(
      (diagnostic) => diagnostic.severity === "error",
    ).length,
    0,
  );
  assert.equal(
    JSON.parse(await readFile(resolve(directory, "one-call.layout.json"), "utf8")).sourceRevision,
    result.compile.deck.sourceRevision,
  );
});

test("CLI build sidecars include compatibility conversions and deterministic layout metadata", async () => {
  const directory = await tempDir("pptx-ui-cli-build-");
  const result = await buildDeck({
    modulePath: resolve(root, "examples/research-deck/dist/deck.js"),
    outputDirectory: directory,
    name: "showcase",
    layout: "static",
    text: "heuristic",
    strict: true,
    cwd: resolve(root, "examples/research-deck"),
  });
  const diagnostics = JSON.parse(await readFile(result.diagnosticsPath, "utf8"));
  const snapshot = JSON.parse(await readFile(result.layoutSnapshotPath, "utf8"));
  assert.equal(diagnostics.convertedAssets.length, 1);
  assert.equal(diagnostics.convertedAssets[0].source, "assets/compatibility-mark.svg");
  assert.deepEqual(Object.keys(snapshot.size).sort(), ["height", "width"]);
  assert.equal(snapshot.sourceRevision, result.compile.deck.sourceRevision);
});
