// Render every component example to slide HTML, so each docs page shows the
// slide its code produces. The example runs through the same loader and
// compiler as `pptx-ui build`; a fragment that fails to compile fails the docs.
import { cp, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { componentExamples, exampleDeckSource } from "./component-examples.ts";

export { exampleDeckSource };

/** The first `<div class="slide">` element of a compiled HTML document. */
export function firstSlideHtml(html: string): string {
  const start = html.indexOf('<div class="slide"');
  if (start === -1) return "";
  const tags = /<\/?div\b[^>]*>/gu;
  tags.lastIndex = start;
  let depth = 0;
  for (let match = tags.exec(html); match !== null; match = tags.exec(html)) {
    if (match[0].startsWith("</")) {
      depth -= 1;
      if (depth === 0) return html.slice(start, match.index + match[0].length);
    } else if (!match[0].endsWith("/>")) depth += 1;
  }
  return "";
}

export async function renderComponentPreviews(): Promise<Map<string, string>> {
  const { loadDeckModule } = await import("../../packages/cli/dist/index.js");
  const { compilePresentation, renderHtmlDocument } = await import("../../packages/pptx-ui/dist/index.js");
  const directory = await mkdtemp(join(tmpdir(), "pptx-ui-docs-previews-"));
  const previews = new Map<string, string>();
  try {
    // Local files the examples name, such as ./swifts.jpg.
    await cp(new URL("../public/examples/", import.meta.url), directory, { recursive: true });
    for (const [name, [, fragment]] of Object.entries(componentExamples)) {
      const file = join(directory, `${name}.tsx`);
      await writeFile(file, exampleDeckSource(fragment, name), "utf8");
      const compiled = await compilePresentation(await loadDeckModule(file), { lint: false });
      const html = await renderHtmlDocument(compiled.deck, { embedImages: true, cwd: directory });
      const slide = firstSlideHtml(html);
      if (!slide) throw new Error(`The ${name} example rendered no slide.`);
      previews.set(name, slide);
    }
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
  return previews;
}
