import { readdirSync, readFileSync } from "node:fs";
import { basename, dirname, extname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { createDocsHighlight } from "./docs-highlight.ts";
import MarkdownIt from "markdown-it";
import { createFileSystemLayer } from "typescript/fs";
import {
  API,
  formatDiagnosticsWithColorAndContext,
  JsxEmit,
  ModuleKind,
  SignatureKind,
  SymbolFlags,
  TypeFlags,
  TypeFormatFlags,
} from "typescript/sync";
import { componentExamples, exampleDeckSource } from "./component-examples.ts";

interface Entry {
  title: string;
  group: string;
  url: string;
}
export interface CatalogPage extends Entry {
  description?: string;
  blocks?: { html: string; code?: boolean }[];
  example?: string;
  exampleHtml?: string;
  props?: Record<string, { type: string; required: boolean; description: string; typeDescription: string }>;
  toc: { title: string; url: string; depth: number }[];
}
const root = fileURLToPath(new URL("../../", import.meta.url));
const slug = (value: string) =>
  value
    .replace(/([a-z])([A-Z])/g, "$1-$2")
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, "-")
    .replace(/^-|-$/g, "");
const guides: Record<string, readonly [string, string?]> = {
  "Getting started": ["docs/GETTING_STARTED.md", "/docs/"],
  Authoring: ["packages/pptx-ui/docs/authoring.md"],
  Typography: ["packages/pptx-ui/docs/typography.md"],
  "Themes and shadcn": ["packages/pptx-ui/docs/theming.md"],
  "Tailwind utilities": ["docs/TAILWIND.md"],
  "Edit one slide": ["packages/pptx-ui/docs/editing.md"],
  "Agent guide": ["packages/pptx-ui/docs/llms.txt"],
  Studio: ["docs/studio/STUDIO_QUICKSTART.md"],
  Compatibility: ["docs/COMPATIBILITY.md"],
};

export function componentPages(): CatalogPage[] {
  const file = join(root, "packages/pptx-ui/dist/index.d.ts");
  const exampleFile = join(root, "website", "docs-examples.tsx");
  const examples =
    `import { ${Object.keys(componentExamples).join(", ")} } from "pptx-ui";\n` +
    Object.values(componentExamples)
      .map(([, fragment]) => `void (${fragment});`)
      .join("\n");
  using compiler = new API();
  using snapshot = compiler.createSnapshot({
    fileSystem: createFileSystemLayer([[exampleFile, examples]]),
    createPrograms: [
      {
        rootFiles: [file, exampleFile],
        compilerOptions: { module: ModuleKind.NodeNext, strict: true, skipLibCheck: true, jsx: JsxEmit.ReactJSX },
      },
    ],
  });
  const program = snapshot.operation.createdPrograms[0];
  const source = program.getSourceFile(file);
  if (!source) throw new Error("Build the workspace with pnpm build before starting the docs.");
  const diagnostics = [
    ...program.getProgramDiagnostics(),
    ...program.getGlobalDiagnostics(),
    ...program.getSyntacticDiagnostics(exampleFile),
    ...program.getSemanticDiagnostics(exampleFile),
  ];
  if (diagnostics.length) throw new Error(formatDiagnosticsWithColorAndContext(diagnostics, program));
  const checker = snapshot.getProject(program.id)?.checker;
  if (!checker) throw new Error("Missing documentation type checker.");
  const pages: CatalogPage[] = [];
  const moduleSymbol = checker.getSymbolOfSourceFile(file);
  if (!moduleSymbol) throw new Error("Missing authoring module symbol.");
  for (const symbol of checker.getExportsOfModule(moduleSymbol)) {
    const name = symbol.name;
    if (!/^[A-Z][a-z]/.test(name)) continue;
    const signature = checker.getSignaturesOfType(
      checker.getTypeOfSymbolAtLocation(symbol, source),
      SignatureKind.Call,
    )[0];
    if (!signature) continue;
    const example = componentExamples[name];
    if (!example) throw new Error(`Document the new component ${name} in component-examples.ts.`);
    const parameter = signature.getParameters()[0];
    if (!parameter) throw new Error(`Missing props parameter for ${name}.`);
    const props = Object.fromEntries(
      checker.getPropertiesOfType(checker.getTypeOfSymbolAtLocation(parameter, source)).map((prop) => {
        const type = checker.getTypeOfSymbolAtLocation(prop, source);
        const members = type.isUnionType() ? type.getTypes() : [];
        const display = checker
          .typeToString(type, source, TypeFormatFlags.NoTruncation)
          .replace(/import\("[^"]+"\)\./g, "")
          .replace(/ \| undefined$/, "");
        return [
          prop.name,
          {
            type: display,
            typeDescription: members.some((part) => part.isStringLiteralType())
              ? members
                  .filter((part) => !(part.flags & TypeFlags.Undefined))
                  .map((part) => checker.typeToString(part))
                  .join(" | ")
              : display,
            required: !(prop.flags & SymbolFlags.Optional),
            description: prop.getDocumentationComment(checker),
          },
        ];
      }),
    );
    if (!Object.keys(props).length) throw new Error(`Cannot resolve props for ${name}.`);
    pages.push({
      title: name,
      group: "Components",
      url: `/docs/components/${slug(name)}/`,
      description: example[0],
      example: exampleDeckSource(example[1], name),
      props,
      toc: [
        { title: "Example", url: "#example", depth: 2 },
        { title: "Props", url: "#props", depth: 2 },
      ],
    });
  }
  if (pages.length !== Object.keys(componentExamples).length)
    throw new Error("Component examples disagree with the public exports.");
  return pages.sort((a, b) => a.title.localeCompare(b.title));
}

export function docsCatalog(): CatalogPage[] {
  const entries = new Map<string, Entry>();
  const highlight = createDocsHighlight();
  const markdown = new MarkdownIt({ highlight });
  function register(file: string, title: string, group: string, url: string) {
    const key = resolve(root, file);
    const entry = { title, group, url };
    entries.set(key, entry);
    return entry;
  }
  for (const [title, [file, url]] of Object.entries(guides))
    register(file, title, "Guides", url ?? `/docs/guides/${slug(title)}/`);
  for (const name of readdirSync(join(root, "packages"), { withFileTypes: true })
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .sort()) {
    const pkg = JSON.parse(readFileSync(join(root, "packages", name, "package.json"), "utf8"));
    if (!pkg.private) register(`packages/${name}/README.md`, pkg.name, "Packages", `/docs/packages/${name}/`);
  }
  const pages: CatalogPage[] = [];
  for (const [file, entry] of entries) {
    const content = readFileSync(file, "utf8");
    if (!/\.(md|txt)$/.test(file)) {
      pages.push({ ...entry, toc: [], blocks: [{ code: true, html: highlight(content, extname(file).slice(1)) }] });
      continue;
    }
    const tokens = markdown.parse(content, {});
    if (tokens[0]?.tag === "h1") tokens.splice(0, 3);
    const toc = [];
    const ids = new Set();
    for (const [index, token] of tokens.entries()) {
      if (token.type === "heading_open") {
        const title = tokens[index + 1]?.content ?? "";
        const base = slug(title);
        let id = base;
        for (let n = 1; ids.has(id); n++) id = `${base}-${n}`;
        ids.add(id);
        token.attrSet("id", id);
        if (["h2", "h3"].includes(token.tag)) toc.push({ title, url: `#${id}`, depth: Number(token.tag[1]) });
      }
      for (const child of token.children ?? []) {
        const href = child.attrGet("href");
        if (typeof href !== "string" || !href || /^[a-z]+:|^[/#]/i.test(href)) continue;
        const [path, hash] = href.split("#");
        const target = resolve(dirname(file), decodeURIComponent(path ?? ""));
        const doc =
          entries.get(target) ??
          register(
            target,
            basename(target, extname(target)).replaceAll("_", " "),
            "Further reading",
            `/docs/reference/${slug(target.slice(root.length))}/`,
          );
        child.attrSet("href", doc.url + (hash ? "#" + hash : ""));
      }
    }
    // Keep complete prose sections together and render each standalone snippet
    // through the same copyable code panel as the component examples.
    const blocks: NonNullable<CatalogPage["blocks"]> = [];
    let start = 0;
    function prose(end: number) {
      if (end > start) blocks.push({ html: markdown.renderer.render(tokens.slice(start, end), markdown.options, {}) });
    }
    for (const [index, token] of tokens.entries()) {
      if (token.level !== 0 || (token.type !== "fence" && token.type !== "code_block")) continue;
      prose(index);
      blocks.push({ code: true, html: highlight(token.content, token.info.trim().split(/\s+/u)[0] ?? "") });
      start = index + 1;
    }
    prose(tokens.length);
    pages.push({ ...entry, toc, blocks });
  }
  const components = componentPages().map((page) => ({ ...page, exampleHtml: highlight(page.example!, "tsx") }));
  const indexes = [components, pages.filter((page) => page.group === "Packages")].map((items) => {
    const group = items[0]?.group;
    if (!group) throw new Error("Empty documentation index.");
    const links = items.map((item) => {
      const label = `<a href="${item.url}">${markdown.utils.escapeHtml(item.title)}</a>`;
      return `<li>${label}${item.description ? " — " + markdown.utils.escapeHtml(item.description) : ""}</li>`;
    });
    return {
      title: group,
      group,
      url: `/docs/${group.toLowerCase()}/`,
      toc: [],
      blocks: [{ html: `<ul>${links.join("")}</ul>` }],
    };
  });
  const home = pages.find((page) => page.url === "/docs/");
  if (!home) throw new Error("Missing documentation home page.");
  home.blocks!.push({
    html: '<p>Browse the <a href="/docs/components/">component reference</a> for TSX examples and typed props, or find a library in the <a href="/docs/packages/">package reference</a>.</p>',
  });
  return [...pages, ...components, ...indexes];
}
