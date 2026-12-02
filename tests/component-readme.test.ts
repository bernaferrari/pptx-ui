import assert from "node:assert/strict";
import { readFile, rm, writeFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { loadDeckModule } from "@pptx-ui/cli";
import { compilePresentation } from "@pptx-ui/node";

const readme = fileURLToPath(new URL("../packages/components/README.md", import.meta.url));

// Every semantic-JSX deck in the components README must compile without
// errors or warnings, so a renamed or removed component cannot leave a
// broken example.
test("components README deck examples compile", async () => {
  const markdown = await readFile(readme, "utf8");
  const blocks = [...markdown.matchAll(/```tsx\n([\s\S]*?)```/gu)]
    .map((match) => match[1] ?? "")
    .filter(
      (source) => source.startsWith("/** @jsxImportSource @pptx-ui/jsx */") && source.includes("export const deck"),
    );
  assert.ok(blocks.length >= 3, "the README keeps its card, flowchart and pattern examples");
  for (const [index, source] of blocks.entries()) {
    const file = fileURLToPath(new URL(`./.component-readme-${index}.tsx`, import.meta.url));
    await writeFile(file, source);
    try {
      const { diagnostics } = await compilePresentation(await loadDeckModule(file));
      const errors = diagnostics.filter((diagnostic) => diagnostic.severity !== "info");
      assert.deepEqual(
        errors.map((error) => `${error.code} ${error.nodeId}: ${error.message}`),
        [],
        `README example ${index + 1}`,
      );
    } finally {
      await rm(file, { force: true });
    }
  }
});

// The root README's example is examples/readme.tsx verbatim, so the code a
// visitor reads is the code that built the image beside it.
test("root README example is examples/readme.tsx", async () => {
  const markdown = await readFile(fileURLToPath(new URL("../README.md", import.meta.url)), "utf8");
  const example = /```tsx\n([\s\S]*?)```/u.exec(markdown)?.[1];
  const source = await readFile(fileURLToPath(new URL("../examples/readme.tsx", import.meta.url)), "utf8");
  assert.equal(example, source);
  const { diagnostics } = await compilePresentation(
    await loadDeckModule(fileURLToPath(new URL("../examples/readme.tsx", import.meta.url))),
  );
  assert.deepEqual(
    diagnostics.filter((diagnostic) => diagnostic.severity !== "info"),
    [],
  );
});
