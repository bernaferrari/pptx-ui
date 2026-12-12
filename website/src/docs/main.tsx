import { useState } from "react";
import { createRoot } from "react-dom/client";
import {
  createBrowserRouter,
  RouterProvider,
  useLoaderData,
  ScrollRestoration,
  type LoaderFunctionArgs,
} from "react-router";
import type { Root } from "fumadocs-core/page-tree";
import { RootProvider } from "fumadocs-ui/provider/react-router";
import { DocsLayout } from "fumadocs-ui/layouts/docs";
import { DocsBody, DocsDescription, DocsPage, DocsTitle } from "fumadocs-ui/layouts/docs/page";
import { CodeBlock, Pre } from "fumadocs-ui/components/codeblock";
import { TypeTable } from "fumadocs-ui/components/type-table";
import {
  SearchDialog,
  SearchDialogClose,
  SearchDialogContent,
  SearchDialogHeader,
  SearchDialogInput,
  SearchDialogList,
  SearchDialogOverlay,
  type SharedProps,
} from "fumadocs-ui/components/dialog/search";
import "fumadocs-ui/style.css";
import "./docs.css";
import { useTheme } from "fumadocs-ui/provider/base";
import { themeKey, ThemeSwitch } from "../landing/ThemeSwitch";
import entries from "virtual:pptx-docs";

const tree: Root = {
  name: "PPTX UI",
  children: ["Guides", "Components", "Packages", "Further reading"].map((group) => {
    const pages = entries
      .filter((entry) => entry.group === group)
      .map(({ title, url }) => ({
        type: "page" as const,
        name: title,
        url: url.replace(/\/$/, ""),
      }));
    const index = pages.find((page) => page.name === group);
    return {
      type: "folder",
      name: group,
      ...(index && { index }),
      defaultOpen: group === "Guides",
      children: pages.filter((page) => page !== index),
    };
  }),
};

function DocsSearch(props: SharedProps) {
  const [search, setSearch] = useState("");
  const query = search.trim().toLowerCase();
  const matches = entries
    .filter(({ title, keywords }) => (title + " " + keywords).toLowerCase().includes(query))
    .sort((a, b) => Number(b.title.toLowerCase().includes(query)) - Number(a.title.toLowerCase().includes(query)));
  const items = matches
    .slice(0, 24)
    .map(({ title, group, url }) => ({ id: url, type: "page" as const, content: title, breadcrumbs: [group], url }));
  return (
    <SearchDialog {...props} search={search} onSearchChange={setSearch}>
      <SearchDialogOverlay />
      <SearchDialogContent>
        <SearchDialogHeader>
          <SearchDialogInput placeholder="Search components, props and guides…" />
          <SearchDialogClose />
        </SearchDialogHeader>
        <SearchDialogList items={items} />
      </SearchDialogContent>
    </SearchDialog>
  );
}

async function loadDoc({ request }: LoaderFunctionArgs) {
  const path = new URL(request.url).pathname.replace(/\/?$/, "/");
  const entry = entries.find((item) => item.url === path);
  return entry ? (await entry.load()).default : null;
}

/** Compiled slides are 960 × 540 pt. The sandboxed frame runs no script and loads nothing remote. */
const previewHead = `<!doctype html><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data:; base-uri 'none'; form-action 'none'">
<style>*{box-sizing:border-box}body{margin:0;overflow:hidden}.slide{position:absolute;inset:0;overflow:hidden}
.node-text>span:first-child{width:100%}.rich-line{display:block;position:relative;white-space:pre}.rich-marker{position:absolute;top:0;text-align:left}.rich-line a{color:inherit}
.node-table table{width:100%;height:100%;border-collapse:collapse}
.node-table th,.node-table td{padding:7px 12px;vertical-align:middle;overflow:hidden;text-overflow:ellipsis}
.debug-label{display:none}.node-chart{background:transparent}</style>`;

function SlidePreview({ html, title }: { html: string; title: string }) {
  return (
    <figure className="docs-slide-preview">
      <div className="docs-slide-stage">
        <iframe
          title={`${title} example, as exported`}
          sandbox=""
          width={960}
          height={540}
          srcDoc={previewHead + html}
        />
      </div>
      <figcaption>The slide this code exports, rendered by the compiler when the docs were built.</figcaption>
    </figure>
  );
}

function DocsThemeSwitch() {
  const { resolvedTheme, systemTheme, setTheme } = useTheme();
  return <ThemeSwitch appearance={resolvedTheme} system={systemTheme} choose={setTheme} />;
}

function Documentation() {
  const page = useLoaderData<typeof loadDoc>();
  return (
    <RootProvider theme={{ storageKey: themeKey, hotKey: false }} search={{ SearchDialog: DocsSearch }}>
      <DocsLayout
        tree={tree}
        nav={{ title: "PPTX UI", url: "/docs/" }}
        slots={{ themeSwitch: DocsThemeSwitch }}
        links={[
          { text: "Slide gallery", url: "/#gallery", external: true },
          { text: "GitHub", url: "https://github.com/bernaferrari/pptx-ui", external: true },
        ]}
      >
        <DocsPage key={page?.title} toc={page?.toc ?? []}>
          <title>{page ? page.title + " · PPTX UI" : "Page not found · PPTX UI"}</title>
          <DocsTitle>{page?.title ?? "Page not found"}</DocsTitle>
          {page?.description && <DocsDescription>{page.description}</DocsDescription>}
          <DocsBody>
            {page?.blocks && (
              <div className="docs-guide">
                {page.blocks.map((block, index) =>
                  block.code ? (
                    <CodeBlock key={index}>
                      <Pre>
                        <code dangerouslySetInnerHTML={{ __html: block.html }} />
                      </Pre>
                    </CodeBlock>
                  ) : (
                    <div key={index} dangerouslySetInnerHTML={{ __html: block.html }} />
                  ),
                )}
              </div>
            )}
            {page?.example && (
              <>
                <h2 id="example">Example</h2>
                {page.preview && <SlidePreview html={page.preview} title={page.title} />}
                {page.example.includes('"./swifts.jpg"') && (
                  <p>
                    Save{" "}
                    <a href="/examples/swifts.jpg" download="swifts.jpg">
                      swifts.jpg
                    </a>{" "}
                    beside <code>deck.tsx</code> or use your own photo.
                  </p>
                )}
                <CodeBlock title="deck.tsx">
                  <Pre className="px-4">
                    <code dangerouslySetInnerHTML={{ __html: page.exampleHtml! }} />
                  </Pre>
                </CodeBlock>
              </>
            )}
            {page?.props && (
              <>
                <h2 id="props">Props</h2>
                <TypeTable id="prop" type={page.props} />
              </>
            )}
            {!page && <a href="/docs/">Back to getting started</a>}
          </DocsBody>
        </DocsPage>
      </DocsLayout>
      <ScrollRestoration />
    </RootProvider>
  );
}

const router = createBrowserRouter([
  { path: "*", loader: loadDoc, HydrateFallback: () => null, Component: Documentation },
]);
createRoot(document.getElementById("docs-root")!).render(<RouterProvider router={router} />);
