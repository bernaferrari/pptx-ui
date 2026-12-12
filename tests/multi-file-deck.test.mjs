import test from "node:test";
import assert from "node:assert/strict";
import { cp, mkdir, mkdtemp, readFile, rm, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { PPTX_UI_ELEMENT } from "@pptx-ui/core";
import { buildDeck, loadDeckModule, startDevServer } from "@pptx-ui/cli";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const fixtureDirectory = resolve(root, "tests/fixtures/multi-file-deck");
const entry = resolve(fixtureDirectory, "deck.tsx");

const themeSource = 'export const accentColor = "2563EB";\nexport const themeLabel = "theme";\n';

test("loadDeckModule bundles a multi-file deck graph with nested relative imports", async () => {
  const element = await loadDeckModule(entry);
  assert.equal(element.$$typeof, PPTX_UI_ELEMENT);
  assert.equal(element.type, "deck");
  const statsSlide = element.children[1];
  assert.equal(statsSlide.type, "slide");
  const card = statsSlide.children[0];
  assert.equal(card.type, "box");
  const valueText = card.children[0];
  assert.deepEqual(valueText.children, ["82% theme"]);
});

test("buildDeck renders multi-file deck text into HTML output", async () => {
  // Private copy: sibling suites may transiently mutate the checked-in
  // fixture, and this assertion needs the exact baseline text.
  const fixtureCopy = await mkdtemp(resolve(tmpdir(), "pptx-ui-multi-build-fixture-"));
  const outputDirectory = await mkdtemp(resolve(tmpdir(), "pptx-ui-multi-build-"));
  try {
    await cp(fixtureDirectory, fixtureCopy, { recursive: true });
    await writeFile(resolve(fixtureCopy, "theme.ts"), themeSource, "utf8");
    const result = await buildDeck({
      modulePath: resolve(fixtureCopy, "deck.tsx"),
      outputDirectory,
      name: "multi-deck",
      layout: "static",
      text: "heuristic",
    });
    const html = await readFile(result.htmlPath, "utf8");
    assert.match(html, /82% theme/u);
    assert.match(html, /Multi-file decks/u);
    assert.match(html, /data-node-id="stat-reach--value"/u);
  } finally {
    await rm(outputDirectory, { recursive: true, force: true });
    await rm(fixtureCopy, { recursive: true, force: true });
  }
});

test("missing relative dependency names importer and specifier", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-missing-"));
  const path = resolve(directory, "deck.tsx");
  await writeFile(
    path,
    `/** @jsxImportSource @pptx-ui/core */\nimport { Deck } from "@pptx-ui/core/jsx";\nimport { gone } from "./missing.ts";\nexport const deck = Deck({ id: "gone" + String(gone) });\n`,
    "utf8",
  );
  await assert.rejects(() => loadDeckModule(path), /Cannot resolve "\.\/missing\.ts" imported by deck\.tsx/u);
});

test("cyclic imports follow native module initialization order", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-cycle-"));
  try {
    const entry = resolve(directory, "a.ts");
    await writeFile(
      entry,
      `
      import { Deck } from "@pptx-ui/core/jsx";
      import { readId } from "./b.js";
      export function id(): string { return "cyclic-deck"; }
      export const deck = Deck({ id: readId() });
    `,
    );
    await writeFile(
      resolve(directory, "b.ts"),
      `
      import { id } from "./a";
      export function readId(): string { return id(); }
    `,
    );
    assert.equal((await loadDeckModule(entry)).props.id, "cyclic-deck");
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test("preview server rebuilds when an imported theme file changes", async () => {
  // Copy the fixture into a private temp directory so mutating theme.ts
  // never races with other tests or suites reading the shared fixture.
  const fixtureCopy = await mkdtemp(resolve(tmpdir(), "pptx-ui-multi-preview-"));
  let handle;
  try {
    await cp(fixtureDirectory, fixtureCopy, { recursive: true });
    // Sibling suites may transiently mutate the checked-in fixture while
    // this copy is taken; normalize the theme so the baseline is exact.
    const themePath = resolve(fixtureCopy, "theme.ts");
    await writeFile(themePath, themeSource, "utf8");
    handle = await startDevServer({
      modulePath: resolve(fixtureCopy, "deck.tsx"),
      host: "127.0.0.1",
      port: 0,
      layout: "static",
      text: "heuristic",
    });
    const before = await fetch(`${handle.url}/`);
    assert.equal(before.status, 200);
    assert.match(await before.text(), /82% theme/u);

    await writeFile(themePath, themeSource.replace('"theme"', '"rebuilt"'), "utf8");
    await handle.rebuild();
    const after = await fetch(`${handle.url}/`);
    assert.equal(after.status, 200);
    assert.match(await after.text(), /82% rebuilt/u);
  } finally {
    if (handle) await handle.close();
    await rm(fixtureCopy, { recursive: true, force: true });
  }
});

test("deck content, sibling source extensions, and imports outside the entry remain distinct", async (t) => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-deck-modules-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  for (const subdirectory of ["slides", "first", "second"]) {
    await mkdir(resolve(directory, subdirectory));
  }
  for (const [path, value] of [
    ["slides/data.ts", "Planned"],
    ["slides/data.js", "Actual"],
    ["first/labels.ts", "Q1"],
    ["second/labels.ts", "Q2"],
  ]) {
    await writeFile(resolve(directory, path), `export const label = ${JSON.stringify(value)};`);
  }
  await writeFile(
    resolve(directory, "slides/deck.tsx"),
    `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { label as planned } from "./data.ts";
import { label as actual } from "./data.js";
import { label as q1 } from "../first/labels.ts";
import { label as q2 } from "../second/labels.ts";
// Read from "./not-a-module.ts"
const caption = 'Import data from "./budget.csv"';
export const deck = <Deck id="deck"><Slide id="slide"><Text id="text">{[planned, actual, q1, q2, caption].join(" | ")}</Text></Slide></Deck>;
`,
  );
  const deck = await loadDeckModule(resolve(directory, "slides/deck.tsx"));
  assert.deepEqual(deck.children[0].children[0].children, [
    'Planned | Actual | Q1 | Q2 | Import data from "./budget.csv"',
  ]);
});

test("bare imports use the deck project's ESM export conditions", async (t) => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-project-deps-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const pkg = resolve(directory, "node_modules/deck-content");
  await mkdir(pkg, { recursive: true });
  await writeFile(
    resolve(pkg, "package.json"),
    JSON.stringify({
      name: "deck-content",
      type: "module",
      exports: { import: "./esm.js", require: "./other.cjs" },
    }),
  );
  await writeFile(resolve(pkg, "esm.js"), 'export default "from this deck";');
  await writeFile(resolve(pkg, "other.cjs"), 'module.exports = "wrong condition";');
  const entry = resolve(directory, "deck.tsx");
  await writeFile(
    entry,
    `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import label from "deck-content";
export default <Deck id="deck"><Slide id="slide"><Text id="text">{label}</Text></Slide></Deck>;`,
  );
  const deck = await loadDeckModule(entry);
  assert.deepEqual(deck.children[0].children[0].children, ["from this deck"]);
});

async function writeFiles(directory, files) {
  for (const [name, text] of Object.entries(files)) {
    const path = resolve(directory, name);
    await mkdir(resolve(path, ".."), { recursive: true });
    await writeFile(path, text, "utf8");
  }
}

const card = (id) => `/** @jsxImportSource @pptx-ui/core */
import { Text } from "@pptx-ui/core/jsx";
export const Label = ({ text }: { text: string }) => <Text id="${id}">{text}</Text>;
`;

test("directory imports, tsconfig path aliases and raw-TypeScript workspace packages bundle like local source", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-resolution-"));
  try {
    await writeFiles(directory, {
      "app/tsconfig.json": JSON.stringify({ extends: "./tsconfig.base.json" }),
      "app/tsconfig.base.json": JSON.stringify({ compilerOptions: { baseUrl: ".", paths: { "@/*": ["src/*"] } } }),
      "app/src/components/index.tsx": card("from-directory"),
      "app/src/ui/badge.tsx": card("from-alias"),
      "packages/slides/package.json": JSON.stringify({
        name: "@acme/slides",
        type: "module",
        exports: "./src/index.tsx",
      }),
      "packages/slides/src/index.tsx": card("from-workspace"),
      "app/deck.tsx": `/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide } from "@pptx-ui/core/jsx";
import { Label as Directory } from "./src/components";
import { Label as Alias } from "@/ui/badge";
import { Label as Workspace } from "@acme/slides";
export default (
  <Deck id="resolution">
    <Slide id="s" title="Resolution">
      <Directory text="one" />
      <Alias text="two" />
      <Workspace text="three" />
    </Slide>
  </Deck>
);
`,
    });
    await mkdir(resolve(directory, "app/node_modules/@acme"), { recursive: true });
    await symlink(resolve(directory, "packages/slides"), resolve(directory, "app/node_modules/@acme/slides"), "dir");
    const element = await loadDeckModule(resolve(directory, "app/deck.tsx"));
    const slide = element.children[0];
    assert.deepEqual(
      slide.children.map((child) => [child.props.id, child.children[0]]),
      [
        ["from-directory", "one"],
        ["from-alias", "two"],
        ["from-workspace", "three"],
      ],
    );
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test("an unmatched path alias still reports the specifier", async () => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-alias-miss-"));
  try {
    await writeFiles(directory, {
      "tsconfig.json": JSON.stringify({ compilerOptions: { paths: { "@/*": ["src/*"] } } }),
      "deck.tsx": `/** @jsxImportSource @pptx-ui/core */
import { Deck } from "@pptx-ui/core/jsx";
import { missing } from "@/nothing-here";
export default <Deck id={String(missing)} />;
`,
    });
    await assert.rejects(loadDeckModule(resolve(directory, "deck.tsx")), /@\/nothing-here/u);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test("image imports become data URLs that every renderer accepts", async (t) => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-image-import-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const { default: sharp } = await import("sharp");
  await mkdir(resolve(directory, "assets"));
  await writeFile(
    resolve(directory, "assets/logo.png"),
    await sharp({ create: { width: 4, height: 2, channels: 3, background: "#176859" } })
      .png()
      .toBuffer(),
  );
  await writeFile(resolve(directory, "assets/fake.png"), "not a png", "utf8");
  await writeFile(
    resolve(directory, "deck.tsx"),
    `/** @jsxImportSource @pptx-ui/core */
import { Deck, Image, Slide } from "@pptx-ui/core/jsx";
import logo from "./assets/logo.png";
export const deck = <Deck><Slide><Image id="logo" src={logo} alt="Logo" style={{ width: 80, height: 40 }} /></Slide></Deck>;
`,
    "utf8",
  );
  const element = await loadDeckModule(resolve(directory, "deck.tsx"));
  const image = element.children[0].children[0];
  assert.match(image.props.src, /^data:image\/png;base64,iVBOR/u);
  const outputDirectory = resolve(directory, "out");
  const result = await buildDeck({
    modulePath: resolve(directory, "deck.tsx"),
    outputDirectory,
    layout: "static",
    text: "heuristic",
  });
  assert.deepEqual(
    result.compile.diagnostics.filter((d) => d.severity === "error"),
    [],
  );

  await writeFile(
    resolve(directory, "bad.tsx"),
    `import fake from "./assets/fake.png";\nexport const deck = fake;\n`,
    "utf8",
  );
  await assert.rejects(loadDeckModule(resolve(directory, "bad.tsx")), /fake\.png is not a valid image\/png file/u);
});

test("a stylesheet import explains how slides are styled instead", async (t) => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-css-import-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  await writeFile(resolve(directory, "deck.module.css"), ".title { color: red }", "utf8");
  await writeFile(
    resolve(directory, "deck.tsx"),
    `import styles from "./deck.module.css";\nexport const deck = styles;\n`,
    "utf8",
  );
  await assert.rejects(
    loadDeckModule(resolve(directory, "deck.tsx")),
    /imports the stylesheet "\.\/deck\.module\.css"\. Slides are not styled with CSS: use style props or className inside <Tailwind>/u,
  );
});
