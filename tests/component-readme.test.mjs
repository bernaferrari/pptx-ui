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
    .map((match) => match[1])
    .filter((source) => source.startsWith("/** @jsxImportSource @pptx-ui/jsx */") && source.includes("export const deck"));
  assert.ok(blocks.length >= 3, "the README keeps its card, flowchart and pattern examples");
  for (const [index, source] of blocks.entries()) {
    const file = fileURLToPath(new URL(`./.component-readme-${index}.tsx`, import.meta.url));
    await writeFile(file, source);
    try {
      const { diagnostics } = await compilePresentation(await loadDeckModule(file));
      const errors = diagnostics.filter((diagnostic) => diagnostic.severity !== "info");
      assert.deepEqual(errors.map((error) => `${error.code} ${error.nodeId}: ${error.message}`), [], `README example ${index + 1}`);
    } finally {
      await rm(file, { force: true });
    }
  }
});
