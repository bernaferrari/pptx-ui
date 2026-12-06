import test from "node:test";
import assert from "node:assert/strict";
import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { resolve } from "node:path";
import { API, JsxEmit, ModuleKind, ScriptTarget } from "typescript/sync";
import { computeDeckRevision, generatePrimitiveTsx, toDeckSpec } from "@pptx-ui/core";
import { Box, Deck, Image, Slide, Text } from "@pptx-ui/core/jsx";

function fixture() {
  return toDeckSpec(
    Deck({
      id: "generated-deck",
      title: 'Escaped "deck"',
      layout: { width: 320, height: 180 },
      masters: [
        {
          id: "brand",
          name: "Brand",
          width: 320,
          height: 180,
          children: [Text({ id: "brand-note", children: "Brand note" })],
          placeholders: [{ id: "hero", kind: "media", x: 20, y: 20, width: 100, height: 80 }],
        },
      ],
      children: Slide({
        id: "generated-slide",
        master: "brand",
        placeholderContent: { hero: Image({ id: "placed", src: "assets/placed.svg", alt: "Placed art" }) },
        hidden: false,
        style: { padding: [8, 12], backgroundColor: "FFFFFF" },
        children: [
          Text({ id: "generated-title", role: "title", children: "Safe </Text> {copy} next" }),
          Box({ id: "generated-box", style: { opacity: 0.5 } }),
          Image({ id: "generated-image", src: "assets/a&b.svg", alt: "A & B", fit: "contain" }),
        ],
      }),
    }),
  );
}

test("primitive TSX generation is deterministic and semantically round-trips", async (t) => {
  const document = fixture();
  const first = generatePrimitiveTsx(document);
  const second = generatePrimitiveTsx(JSON.parse(JSON.stringify(document)));
  assert.equal(first.ok, true);
  assert.equal(first.code, second.code);
  assert.match(first.code, /import \{ Box, Deck, Image, Slide, Text \} from "@pptx-ui\/core\/jsx"/u);
  assert.match(first.code, /\{"Safe <\/Text> \{copy\}\\u2028next"\}/u);

  using compiler = new API();
  const emitted = compiler.transpileModule(first.code, {
    compilerOptions: {
      target: ScriptTarget.ES2022,
      module: ModuleKind.ESNext,
      jsx: JsxEmit.ReactJSX,
      jsxImportSource: "@pptx-ui/core",
    },
    fileName: "generated.tsx",
  }).outputText;
  await mkdir(resolve("artifacts"), { recursive: true });
  const directory = await mkdtemp(resolve("artifacts", "tsx-codegen-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const file = resolve(directory, "generated.mjs");
  await writeFile(file, emitted, "utf8");
  const generated = await import(`${new URL(`file://${file}`).href}?v=${Date.now()}`);
  const roundTrip = toDeckSpec(generated.deck);
  assert.equal(computeDeckRevision(generated.deck), document.provenance.revision);
  assert.equal(roundTrip.provenance.revision, document.provenance.revision);
  assert.deepEqual(roundTrip.data, document.data);
  assert.deepEqual(roundTrip.assets, document.assets);
});

test("primitive TSX generation diagnoses non-JSON values", () => {
  const document = fixture();
  const malformed = {
    ...document,
    structure: {
      ...document.structure,
      nodes: {
        ...document.structure.nodes,
        "generated-title": {
          ...document.structure.nodes["generated-title"],
          props: { ...document.structure.nodes["generated-title"].props, unsafe: undefined },
        },
      },
    },
  };
  const generated = generatePrimitiveTsx(malformed);
  assert.equal(generated.ok, false);
  assert.equal(generated.diagnostics[0].code, "tsx-codegen/unrepresentable-value");
});
