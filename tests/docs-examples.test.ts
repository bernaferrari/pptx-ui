import assert from "node:assert/strict";
import { cp, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { loadDeckModule } from "@pptx-ui/cli";
import { compilePresentation } from "pptx-ui";
import { componentExamples } from "../website/scripts/component-examples.ts";
import { exampleDeckSource, renderComponentPreviews } from "../website/scripts/component-previews.ts";

// The component reference shows each example's code next to the slide it
// exports. Type-checking alone let two examples through that threw at compile
// time, so every example must also compile without warnings.
test("every component docs example compiles without warnings", async () => {
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-docs-examples-"));
  try {
    await cp(new URL("../website/public/examples/", import.meta.url), directory, { recursive: true });
    const problems: string[] = [];
    for (const [name, [, fragment]] of Object.entries(componentExamples)) {
      const file = join(directory, `${name}.tsx`);
      await writeFile(file, exampleDeckSource(fragment, name), "utf8");
      try {
        const { diagnostics } = await compilePresentation(await loadDeckModule(file), { cwd: directory });
        for (const d of diagnostics) {
          if (d.severity === "info") continue;
          problems.push(`${name}: ${d.code} ${d.message}`);
        }
      } catch (error) {
        problems.push(
          `${name}: ${error instanceof Error ? error.message.split("\n").slice(0, 2).join(" ") : String(error)}`,
        );
      }
    }
    assert.deepEqual(problems, []);
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
});

test("every component docs page gets a rendered slide preview", async () => {
  const previews = await renderComponentPreviews();
  assert.equal(previews.size, Object.keys(componentExamples).length);
  for (const [name, html] of previews) {
    assert.match(html, /^<div class="slide"/u, name);
    assert.match(html, /data-node-type="(?:text|image|shape|chart|table)"/u, name);
    if (name === "Image" || name === "ImageTextSlide") assert.match(html, /data:image\/jpeg;base64,/u, name);
  }
});
