import { execFile } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdir, mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, dirname, join } from "node:path";
import { promisify } from "node:util";
import JSZip from "jszip";
import { compile } from "@pptx-ui/core";
import { StaticLayoutEngine } from "@pptx-ui/layout";
import { renderPptxBytes } from "@pptx-ui/render-pptx";
import { HeuristicTextMeasurer } from "@pptx-ui/text";
import { rendererConformanceFixture } from "../tests/fixtures/renderer-conformance.mjs";

const schemaUrl = "https://ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip";
const schemaHash = "bd25da1109f73762356596918bf5ff8b74a1331642dba5f1c1d1dfc6bed34ecd";
const run = promisify(execFile);

async function downloadSchemaArchive(): Promise<Uint8Array> {
  let lastError: unknown;
  for (let attempt = 1; attempt <= 3; attempt += 1) {
    try {
      const response = await fetch(schemaUrl, { signal: AbortSignal.timeout(30_000) });
      if (!response.ok) throw new Error(`ECMA download returned HTTP ${response.status}.`);
      return new Uint8Array(await response.arrayBuffer());
    } catch (error) {
      lastError = error;
      if (attempt < 3) await new Promise((resolve) => setTimeout(resolve, attempt * 1_500));
    }
  }
  throw lastError;
}

async function loadSchemaArchive(): Promise<Uint8Array> {
  const cachePath = process.env.PPTX_UI_ECMA376_ZIP;
  if (cachePath) {
    const cached = await readFile(cachePath).catch((error: NodeJS.ErrnoException) => {
      if (error.code === "ENOENT") return undefined;
      throw error;
    });
    if (cached && createHash("sha256").update(cached).digest("hex") === schemaHash) {
      return cached;
    }
  }
  const downloaded = await downloadSchemaArchive();
  if (createHash("sha256").update(downloaded).digest("hex") !== schemaHash) {
    throw new Error("ECMA-376 schema archive checksum did not match.");
  }
  if (cachePath) {
    await mkdir(dirname(cachePath), { recursive: true });
    await writeFile(cachePath, downloaded);
  }
  return downloaded;
}

const work = await mkdtemp(join(tmpdir(), "pptx-ui-ooxml-"));
try {
  const schemaArchive = await loadSchemaArchive();
  if (createHash("sha256").update(schemaArchive).digest("hex") !== schemaHash)
    throw new Error("ECMA-376 schema archive checksum did not match.");
  const ecma = await JSZip.loadAsync(schemaArchive);
  const nested = ecma.file("OfficeOpenXML-XMLSchema-Transitional.zip");
  if (!nested) throw new Error("ECMA-376 Transitional schemas are missing.");
  const schemas = await JSZip.loadAsync(await nested.async("uint8array"));
  for (const schema of schemas.file(/^[\w-]+\.xsd$/u)) {
    await writeFile(join(work, schema.name), await schema.async("uint8array"));
  }

  const fixture = compile(rendererConformanceFixture(), {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    strict: true,
    lint: false,
  });
  const sources = [
    ["showcase", await readFile("artifacts/pptx-ui-alpha-showcase.pptx")],
    ["renderer conformance", (await renderPptxBytes(fixture.deck)).bytes],
  ] as const;
  const failures: Error[] = [];
  for (const [label, bytes] of sources) {
    const pptx = await JSZip.loadAsync(bytes);
    let checked = 0;
    for (const part of pptx.file(/\.(?:xml|rels)$/u)) {
      const name = part.name;
      const schema =
        /^ppt\/(?:presentation\.xml|(?:slides|slideMasters|slideLayouts|notesSlides|notesMasters)\/[^/]+\.xml)$/u.test(
          name,
        )
          ? "pml.xsd"
          : /^ppt\/charts\/chart\d+\.xml$/u.test(name)
            ? "dml-chart.xsd"
            : /^ppt\/theme\/theme\d+\.xml$/u.test(name)
              ? "dml-main.xsd"
              : undefined;
      const path = join(work, basename(name));
      await writeFile(path, await part.async("uint8array"));
      try {
        await run("xmllint", ["--nonet", "--noout", ...(schema ? ["--schema", join(work, schema)] : []), path]);
      } catch (error) {
        failures.push(new Error(`${label} / ${name} failed XML validation: ${String(error)}`));
        continue;
      }
      checked += schema === undefined ? 0 : 1;
    }
    console.log(`${label}: ${checked} PresentationML and DrawingML parts validated against ECMA-376.`);
  }
  if (failures.length > 0) throw new AggregateError(failures, "OOXML validation failed.");
} finally {
  await rm(work, { recursive: true, force: true });
}
