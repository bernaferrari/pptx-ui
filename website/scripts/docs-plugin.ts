import type { Plugin } from "vite";
import { docsCatalog } from "./docs-catalog.ts";
import { renderComponentPreviews } from "./component-previews.ts";

const manifest = "virtual:pptx-docs";
const prefix = "virtual:pptx-doc-page/";
const escape = (s: string) => s.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");

export function docsPlugin(): Plugin {
  let pages: ReturnType<typeof docsCatalog> | undefined;
  const catalog = () => (pages ??= docsCatalog());
  let previews: Promise<Map<string, string>> | undefined;
  const preview = async (title: string) => (await (previews ??= renderComponentPreviews())).get(title);
  return {
    name: "pptx-ui-docs",
    resolveId(id) {
      if (id === manifest || id.startsWith(prefix)) return "\0" + id;
    },
    async load(id) {
      if (id === "\0" + manifest) {
        const entries = catalog().map(({ title, url, group, description, props, toc }, i) => {
          const keywords = [description, ...Object.keys(props ?? {}), ...toc.map((item) => item.title)]
            .filter(Boolean)
            .join(" ");
          return `{...${JSON.stringify({ title, url, group, keywords })},load:()=>import("${prefix}${i}")}`;
        });
        return `export default [${entries.join(",")}]`;
      }
      if (id.startsWith("\0" + prefix)) {
        const page = catalog()[Number(id.slice(1 + prefix.length))]!;
        const slide = page.group === "Components" ? await preview(page.title) : undefined;
        return `export default ${JSON.stringify(slide === undefined ? page : { ...page, preview: slide })}`;
      }
    },
    handleHotUpdate({ file }) {
      if (/component-examples\.ts$|[\\/]packages[\\/]/u.test(file)) previews = undefined;
    },
    configureServer(server) {
      server.middlewares.use((req, _res, next) => {
        if (/^\/docs(?:\/[^.?]*)?(?:\?.*)?$/.test(req.url ?? "")) req.url = "/docs/index.html";
        next();
      });
    },
    generateBundle: {
      order: "post",
      handler(_, bundle) {
        const shell = bundle["docs/index.html"];
        if (!shell || shell.type !== "asset") return;
        const template = String(shell.source);
        for (const page of catalog()) {
          const title = escape(page.title);
          const propRows = Object.entries(page.props ?? {})
            .map(
              ([name, prop]) =>
                `<tr><th scope="row">${escape(name)}${prop.required ? "" : "?"}</th><td><code>${escape(prop.type)}</code></td><td>${escape(prop.description)}</td></tr>`,
            )
            .join("");
          const content =
            page.blocks?.map((block) => (block.code ? `<pre><code>${block.html}</code></pre>` : block.html)).join("") ??
            `<p>${escape(page.description ?? "")}</p><h2 id="example">Example</h2><pre><code>${page.exampleHtml ?? escape(page.example ?? "")}</code></pre><h2 id="props">Props</h2><table><thead><tr><th>Prop</th><th>Type</th><th>Description</th></tr></thead><tbody>${propRows}</tbody></table>`;
          const source = template
            .replace("<title>PPTX UI documentation</title>", `<title>${title} · PPTX UI</title>`)
            .replace(
              '<div id="docs-root"></div>',
              () => `<div id="docs-root"><main><h1>${title}</h1>${content}</main></div>`,
            );
          if (page.url === "/docs/") shell.source = source;
          else this.emitFile({ type: "asset", fileName: page.url.slice(1) + "index.html", source });
        }
      },
    },
  };
}
