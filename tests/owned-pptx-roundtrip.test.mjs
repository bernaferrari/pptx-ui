import { pathToFileURL } from "node:url";
import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync, spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import JSZip from "jszip";
import { toDeckSpec } from "@pptx-ui/core";
import { Chart, Deck, Slide, Table, Text } from "@pptx-ui/core/jsx";
import { renderPresentation } from "pptx-ui/node";
import { readOwnedPptx } from "pptx-ui/studio";
import { startStudioServer } from "@pptx-ui/cli";
import {
  OWNED_SOURCE_CONTENT_TYPE,
  OWNED_SOURCE_NAMESPACE,
  OWNED_SOURCE_PART_NAME,
  OWNED_SOURCE_RELATIONSHIP_TYPE,
  embedDeckSpecInPptx,
  inspectPptxZip,
  serializeOwnedSourceEnvelope,
} from "pptx-ui/render-pptx";

function sourceDocument() {
  return toDeckSpec(
    Deck({
      id: "owned-roundtrip-deck",
      title: "Owned round trip",
      layout: { width: 960, height: 540 },
      theme: { slide: { padding: 24 } },
      children: Slide({
        id: "owned-roundtrip-slide",
        children: [
          Text({ id: "owned-roundtrip-title", role: "title", children: "Semantic source survives" }),
          Table({
            id: "owned-roundtrip-table",
            columns: [{ header: "Tier" }, { header: "Result" }],
            rows: [["Owned", "Lossless"]],
            style: { width: 360, height: 100 },
          }),
          Chart({
            id: "owned-roundtrip-chart",
            kind: "bar",
            categories: ["Source"],
            series: [{ name: "Preserved", values: [1] }],
            style: { width: 360, height: 160 },
          }),
        ],
      }),
    }),
    { source: "https://example.test/decks/owned-roundtrip" },
  );
}

const tempDirs = [];
test.after(() => Promise.all(tempDirs.map((directory) => rm(directory, { recursive: true, force: true }))));

async function fixture(options = {}) {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-owned-"));
  tempDirs.push(directory);
  const outputPath = join(directory, options.owned === false ? "foreign.pptx" : "owned.pptx");
  const document = sourceDocument();
  const result = await renderPresentation(document, {
    outputPath,
    layout: "static",
    text: "heuristic",
    lint: false,
    writeManifest: true,
    ...(options.owned === false
      ? {}
      : {
          embeddedSource: {
            document,
            target: "wide",
            targetComposerVersion: 1,
            patterns: [{ id: "metric-grid", version: 1 }],
            externalSource: "https://example.test/decks/owned-roundtrip",
          },
        }),
  });
  return { bytes: await readFile(outputPath), directory, document, outputPath, result };
}

async function rewrite(bytes, mutate) {
  const zip = await JSZip.loadAsync(bytes);
  await mutate(zip);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

async function xml(zip, name) {
  const file = zip.file(name);
  assert.ok(file, `missing ${name}`);
  return file.async("string");
}

test("owned PPTX embeds a deterministic canonical envelope and recovers exact DeckSpec", async () => {
  const { bytes, document, outputPath, result } = await fixture();
  execFileSync("unzip", ["-t", outputPath], { stdio: "pipe" });
  const listing = execFileSync("unzip", ["-Z1", outputPath], { encoding: "utf8" });
  assert.match(listing, new RegExp(OWNED_SOURCE_PART_NAME.replaceAll(".", "\\."), "u"));
  assert.match(listing, /ppt\/charts\/chart\d+\.xml/u);

  const packageZip = await JSZip.loadAsync(bytes);
  const packageRelationships = await xml(packageZip, "_rels/.rels");
  const contentTypes = await xml(packageZip, "[Content_Types].xml");
  const envelopeXml = await xml(packageZip, OWNED_SOURCE_PART_NAME);
  assert.match(packageRelationships, new RegExp(OWNED_SOURCE_RELATIONSHIP_TYPE, "u"));
  assert.match(contentTypes, new RegExp(OWNED_SOURCE_CONTENT_TYPE.replace("+", "\\+"), "u"));
  assert.match(envelopeXml, new RegExp(OWNED_SOURCE_NAMESPACE, "u"));

  const recovered = await readOwnedPptx(bytes);
  assert.equal(recovered.status, "owned");
  assert.deepEqual(recovered.document, document);
  assert.equal(recovered.metadata.revision, document.provenance.revision);
  assert.equal(recovered.metadata.target, "wide");
  assert.deepEqual(recovered.metadata.patterns, [{ id: "metric-grid", version: 1 }]);
  assert.deepEqual(
    Object.keys(recovered.document.structure.nodes).sort(),
    Object.keys(document.structure.nodes).sort(),
  );

  const first = serializeOwnedSourceEnvelope(document, { target: "wide", targetComposerVersion: 1 });
  const second = serializeOwnedSourceEnvelope(JSON.parse(JSON.stringify(document)), {
    target: "wide",
    targetComposerVersion: 1,
  });
  assert.deepEqual(first.xml, second.xml);
  assert.equal(first.envelope.payloadSha256, second.envelope.payloadSha256);
  assert.equal(result.pptx.embeddedSource.payloadSha256, first.envelope.payloadSha256);

  const manifest = JSON.parse(await readFile(result.manifestPath, "utf8"));
  assert.equal(manifest.embeddedSource, true);
  assert.equal(manifest.embeddedSourceSchemaVersion, 1);
  assert.equal(manifest.embeddedSourceRevision, document.provenance.revision);
  assert.equal(manifest.embeddedSourcePayloadSha256, first.envelope.payloadSha256);
  assert.equal(JSON.stringify(manifest).includes("Semantic source survives"), false);

  const foreign = await fixture({ owned: false });
  const foreignZip = await JSZip.loadAsync(foreign.bytes);
  const directlyEmbedded = await embedDeckSpecInPptx(foreign.bytes, document, {
    target: "wide",
    targetComposerVersion: 1,
  });
  const directlyEmbeddedZip = await JSZip.loadAsync(directlyEmbedded.bytes);
  for (const [name, file] of Object.entries(foreignZip.files)) {
    if (file.dir || name === "_rels/.rels" || name === "[Content_Types].xml") continue;
    const ownedFile = directlyEmbeddedZip.file(name);
    assert.ok(ownedFile, `owned package dropped existing part ${name}`);
    assert.deepEqual(
      await ownedFile.async("uint8array"),
      await file.async("uint8array"),
      `owned embedding changed ${name}`,
    );
  }
});

test("plain PptxGenJS-compatible output reports no-source, not corruption", async () => {
  const { bytes } = await fixture({ owned: false });
  assert.deepEqual(await readOwnedPptx(bytes), { status: "no-source" });
});

test("Studio export and bounded byte import preserve source in a fresh request", async () => {
  const origin = "http://owned-roundtrip.test";
  const handle = await startStudioServer({ allowedOrigins: [origin] });
  const document = sourceDocument();
  const authorization = { origin, authorization: `Bearer ${handle.token}` };
  try {
    const created = await fetch(`${handle.url}/api/studio/runs`, {
      method: "POST",
      headers: { ...authorization, "content-type": "application/json" },
      body: JSON.stringify({
        schemaVersion: 1,
        document,
        target: "wide",
        sourceRevision: document.provenance.revision,
        strict: true,
      }),
    });
    assert.equal(created.status, 201);
    const run = await created.json();
    const pptxArtifact = run.artifacts.find((artifact) => artifact.kind === "pptx");
    assert.ok(pptxArtifact);
    const pptx = await fetch(`${handle.url}${pptxArtifact.url}`, { headers: authorization });
    assert.equal(pptx.status, 200);
    const imported = await fetch(`${handle.url}/api/studio/imports/owned-pptx`, {
      method: "POST",
      headers: {
        ...authorization,
        "content-type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      },
      body: await pptx.blob(),
    });
    assert.equal(imported.status, 200);
    const result = await imported.json();
    assert.equal(result.ok, true);
    assert.equal(result.message, "PPTX UI-owned PPTX — lossless source round trip");
    assert.deepEqual(result.document, document);
    assert.equal(result.revision, document.provenance.revision);
    assert.equal(result.slideCount, 1);
  } finally {
    await handle.close();
  }
});

test("owned reader distinguishes missing relationship, missing part, wrong content type, and duplicates", async () => {
  const { bytes } = await fixture();
  const cases = [
    [
      "SOURCE_RELATIONSHIP_INVALID",
      async (zip) => {
        zip.file(
          "_rels/.rels",
          (await xml(zip, "_rels/.rels")).replace(/<Relationship[^>]+pptx-ui-deck-source\.xml"\/>/u, ""),
        );
      },
    ],
    [
      "SOURCE_RELATIONSHIP_INVALID",
      async (zip) => {
        zip.file(
          "_rels/.rels",
          (await xml(zip, "_rels/.rels")).replace(
            'Target="customXml/pptx-ui-deck-source.xml"',
            'Target="customXml/pptx-ui-deck-source.xml" TargetMode="External"',
          ),
        );
      },
    ],
    [
      "SOURCE_PART_MISSING",
      async (zip) => {
        zip.remove(OWNED_SOURCE_PART_NAME);
      },
    ],
    [
      "SOURCE_CONTENT_TYPE_INVALID",
      async (zip) => {
        zip.file(
          "[Content_Types].xml",
          (await xml(zip, "[Content_Types].xml")).replace(OWNED_SOURCE_CONTENT_TYPE, "application/xml"),
        );
      },
    ],
    [
      "SOURCE_DUPLICATE",
      async (zip) => {
        zip.file("customXml/duplicate-pptx-ui-source.xml", await xml(zip, OWNED_SOURCE_PART_NAME));
      },
    ],
  ];
  for (const [expected, mutate] of cases) {
    const result = await readOwnedPptx(await rewrite(bytes, mutate));
    assert.equal(result.status, "invalid");
    assert.equal(result.code, expected);
  }
});

test("owned reader refuses altered payload/hash and unsupported envelope schema", async () => {
  const { bytes } = await fixture();
  const cases = [
    [
      "PAYLOAD_HASH_MISMATCH",
      async (zip) => {
        const source = await xml(zip, OWNED_SOURCE_PART_NAME);
        zip.file(
          OWNED_SOURCE_PART_NAME,
          source.replace(
            /(<pptxui:payload encoding="base64">)([A-Za-z])/u,
            (_match, prefix, first) => `${prefix}${first === "A" ? "B" : "A"}`,
          ),
        );
      },
    ],
    [
      "PAYLOAD_HASH_MISMATCH",
      async (zip) => {
        zip.file(
          OWNED_SOURCE_PART_NAME,
          (await xml(zip, OWNED_SOURCE_PART_NAME)).replace(
            /payloadSha256="[a-f0-9]{64}"/u,
            `payloadSha256="${"0".repeat(64)}"`,
          ),
        );
      },
    ],
    [
      "ENVELOPE_VERSION_UNSUPPORTED",
      async (zip) => {
        zip.file(
          OWNED_SOURCE_PART_NAME,
          (await xml(zip, OWNED_SOURCE_PART_NAME)).replace('schemaVersion="1"', 'schemaVersion="2"'),
        );
      },
    ],
  ];
  for (const [expected, mutate] of cases) {
    const result = await readOwnedPptx(await rewrite(bytes, mutate));
    assert.equal(result.status, "invalid");
    assert.equal(result.code, expected);
  }
});

test("owned reader verifies semantic revision after a self-consistent payload rehash", async () => {
  const { bytes } = await fixture();
  const altered = await rewrite(bytes, async (zip) => {
    const source = await xml(zip, OWNED_SOURCE_PART_NAME);
    const match = /<pptxui:payload encoding="base64">([^<]+)<\/pptxui:payload>/u.exec(source);
    assert.ok(match);
    const document = JSON.parse(Buffer.from(match[1], "base64").toString("utf8"));
    document.data["owned-roundtrip-title"] = "Altered with a matching SHA-256";
    const canonical = Buffer.from(JSON.stringify(document));
    const hash = createHash("sha256").update(canonical).digest("hex");
    zip.file(
      OWNED_SOURCE_PART_NAME,
      source
        .replace(/payloadSha256="[a-f0-9]{64}"/u, `payloadSha256="${hash}"`)
        .replace(match[1], canonical.toString("base64")),
    );
  });
  const result = await readOwnedPptx(altered);
  assert.equal(result.status, "invalid");
  assert.equal(result.code, "DECKSPEC_REVISION_MISMATCH");
});

function centralOffsets(bytes) {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const offsets = [];
  for (let offset = 0; offset + 46 <= bytes.byteLength; offset += 1) {
    if (view.getUint32(offset, true) === 0x02014b50) offsets.push(offset);
  }
  return offsets;
}

test("ZIP safety scan rejects traversal, duplicate names, encryption, bombs, and bounded payloads", async () => {
  const traversal = await new JSZip().file("../evil.txt", "x").generateAsync({ type: "uint8array" });
  assert.throws(() => inspectPptxZip(traversal), /unsafe part name/u);

  const duplicate = await new JSZip().file("a.txt", "a").file("b.txt", "b").generateAsync({ type: "uint8array" });
  const duplicateOffsets = centralOffsets(duplicate);
  assert.equal(duplicateOffsets.length, 2);
  duplicate[duplicateOffsets[1] + 46] = "a".charCodeAt(0);
  assert.throws(() => inspectPptxZip(duplicate), /duplicate part/u);

  const encrypted = await new JSZip().file("a.txt", "a").generateAsync({ type: "uint8array" });
  const encryptedOffset = centralOffsets(encrypted)[0];
  assert.notEqual(encryptedOffset, undefined);
  new DataView(encrypted.buffer, encrypted.byteOffset, encrypted.byteLength).setUint16(encryptedOffset + 8, 1, true);
  assert.throws(() => inspectPptxZip(encrypted), /Encrypted PPTX/u);

  const bomb = await new JSZip().file("a.txt", "a").generateAsync({ type: "uint8array" });
  const bombOffset = centralOffsets(bomb)[0];
  assert.notEqual(bombOffset, undefined);
  new DataView(bomb.buffer, bomb.byteOffset, bomb.byteLength).setUint32(bombOffset + 24, 0x7fffffff, true);
  assert.throws(() => inspectPptxZip(bomb), /size limit/u);

  const { bytes } = await fixture();
  assert.throws(() => inspectPptxZip(bytes, { maxEntries: 1 }), /too many entries/u);
  const limited = await readOwnedPptx(bytes, { maxPayloadBytes: 8 });
  assert.equal(limited.status, "invalid");
  assert.equal(limited.code, "PAYLOAD_TOO_LARGE");
});

test("LibreOffice save preservation is probed without expanding the arbitrary-PPTX promise", async (t) => {
  const candidates = ["soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice", "/usr/bin/libreoffice"];
  const executable = candidates.find(
    (candidate) => spawnSync(candidate, ["--version"], { encoding: "utf8" }).status === 0,
  );
  if (!executable) {
    t.skip("LibreOffice is unavailable; proprietary viewers remain manual matrix entries.");
    return;
  }
  const { outputPath, directory } = await fixture();
  const converted = join(directory, "libreoffice");
  const result = spawnSync(
    executable,
    [
      `-env:UserInstallation=${pathToFileURL(join(converted, "profile")).href}`,
      "--headless",
      "--convert-to",
      "pptx",
      "--outdir",
      converted,
      outputPath,
    ],
    {
      encoding: "utf8",
      timeout: 90_000,
    },
  );
  if (result.status !== 0) {
    t.skip(`LibreOffice conversion unavailable in this environment: ${result.stderr}`);
    return;
  }
  const saved = await readFile(join(converted, "owned.pptx"));
  const recovered = await readOwnedPptx(saved);
  assert.ok(
    recovered.status === "owned" || recovered.status === "no-source",
    "LibreOffice output must remain a safe PPTX tier",
  );
});
