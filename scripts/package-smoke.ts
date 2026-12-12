import { execFile } from "node:child_process";
import { mkdtemp, mkdir, readFile, readdir, rm, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { basename, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { promisify } from "node:util";

const run = promisify(execFile);
const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const temporary = await mkdtemp(resolve(tmpdir(), "pptx-ui-package-smoke-"));
const packedDirectory = resolve(temporary, "packed");
const consumerDirectory = resolve(temporary, "consumer");
const supportedReactVersions = ["19.3.1"];

function invariant(condition: unknown, message: string): asserts condition {
  if (!condition) throw new Error(message);
}

const isWorkspacePackage = (name: string) =>
  name === "pptx-ui" || name === "create-pptx-ui" || name.startsWith("@pptx-ui/");

try {
  await mkdir(packedDirectory, { recursive: true });
  const packageDirectories = (await readdir(resolve(root, "packages"), { withFileTypes: true }))
    .filter((entry) => entry.isDirectory())
    .map((entry) => resolve(root, "packages", entry.name))
    .sort();
  const tarballs = [];
  const dependencies: Record<string, string> = {};

  for (const directory of packageDirectories) {
    const packageJson = JSON.parse(await readFile(resolve(directory, "package.json"), "utf8"));
    if (packageJson.private === true) continue;
    invariant(
      typeof packageJson.name === "string" && isWorkspacePackage(packageJson.name),
      `Unexpected package name in ${directory}.`,
    );
    invariant(
      Array.isArray(packageJson.files) && packageJson.files.includes("dist"),
      `${packageJson.name} does not publish dist.`,
    );
    const packed = await run("pnpm", ["--dir", directory, "pack", "--pack-destination", packedDirectory], {
      cwd: root,
      maxBuffer: 4 * 1024 * 1024,
    });
    const tarballName = packed.stdout.trim().split(/\r?\n/u).at(-1);
    invariant(tarballName, `${packageJson.name} did not report a packed tarball.`);
    const tarball = resolve(packedDirectory, basename(tarballName));
    await stat(tarball);

    const listing = (await run("tar", ["-tzf", tarball], { maxBuffer: 8 * 1024 * 1024 })).stdout;
    invariant(listing.includes("package/package.json"), `${packageJson.name} tarball has no package.json.`);
    invariant(listing.includes("package/dist/index.js"), `${packageJson.name} tarball has no dist/index.js.`);
    invariant(listing.includes("package/dist/index.d.ts"), `${packageJson.name} tarball has no dist/index.d.ts.`);
    invariant(listing.includes("package/LICENSE"), `${packageJson.name} tarball has no license.`);
    invariant(listing.includes("package/README.md"), `${packageJson.name} tarball has no README.`);
    if (packageJson.name === "pptx-ui") {
      for (const file of [
        "llms.txt",
        "authoring.md",
        "editing.md",
        "theming.md",
        "typography.md",
        "briefing.tsx",
        "illustration.tsx",
        "renderer-conformance.v1.json",
      ]) {
        invariant(listing.includes(`package/docs/${file}`), `Missing installed agent guide ${file}.`);
      }
      invariant(listing.includes("package/dist/authoring.json"), "Missing installed offline component index.");
      invariant(listing.includes("package/css-raw.d.ts"), "Packed CSS import declarations are missing.");
    }
    if (packageJson.name === "create-pptx-ui")
      invariant(listing.includes("package/templates/AGENTS.md"), "Missing scaffold agent instructions.");
    invariant(
      !listing.includes("node_modules") && !listing.includes(".tsbuildinfo"),
      `${packageJson.name} tarball contains build-only files.`,
    );

    const packedManifestText = (await run("tar", ["-xOzf", tarball, "package/package.json"])).stdout;
    const packedManifest: { dependencies?: Record<string, string>; peerDependencies?: Record<string, string> } =
      JSON.parse(packedManifestText);
    const manifestText = JSON.stringify(packedManifest);
    invariant(
      !manifestText.includes("workspace:") && !manifestText.includes(root),
      `${packageJson.name} packed manifest contains a workspace or local path.`,
    );

    tarballs.push({
      name: packageJson.name,
      file: tarball,
      bytes: (await stat(tarball)).size,
      manifest: packedManifest,
    });
    dependencies[packageJson.name] = `file:${tarball}`;
  }

  // Install every package in a consumer that declares only its transitive
  // runtime dependencies. The old all-packages consumer made undeclared
  // edges invisible because npm could satisfy them from the consumer root.
  const packedByName = new Map(tarballs.map((item) => [item.name, item]));
  const closureFor = (name: string) => {
    const seen = new Set<string>();
    const visit = (current: string) => {
      if (seen.has(current)) return;
      seen.add(current);
      const manifest = packedByName.get(current)?.manifest;
      for (const dependency of Object.keys(manifest?.dependencies ?? {})) {
        if (isWorkspacePackage(dependency)) visit(dependency);
      }
    };
    visit(name);
    return seen;
  };
  const isolatedRoot = resolve(temporary, "isolated");
  await mkdir(isolatedRoot, { recursive: true });
  for (const packageJson of tarballs) {
    const isolatedDirectory = resolve(
      isolatedRoot,
      packageJson.name.replace(/^@pptx-ui\//u, "").replace(/[^a-z0-9._-]+/giu, "-"),
    );
    await mkdir(isolatedDirectory, { recursive: true });
    const closure = closureFor(packageJson.name);
    const isolatedDependencies: Record<string, string> = {};
    for (const dependency of closure) {
      const packed = packedByName.get(dependency);
      invariant(packed, `${packageJson.name} declares missing packed dependency ${dependency}.`);
      isolatedDependencies[dependency] = `file:${packed.file}`;
    }
    for (const dependency of closure) {
      const manifest = packedByName.get(dependency)?.manifest;
      for (const [name, range] of Object.entries(manifest?.dependencies ?? {})) {
        if (!isWorkspacePackage(name)) isolatedDependencies[name] = range;
      }
      for (const [name, range] of Object.entries(manifest?.peerDependencies ?? {})) {
        if (!isWorkspacePackage(name)) isolatedDependencies[name] = range;
      }
    }
    await writeFile(
      resolve(isolatedDirectory, "package.json"),
      `${JSON.stringify(
        {
          name: `pptx-ui-isolated-${packageJson.name.replace(/^@pptx-ui\//u, "")}`,
          private: true,
          type: "module",
          dependencies: isolatedDependencies,
        },
        null,
        2,
      )}\n`,
      "utf8",
    );
    await run("npm", ["install", "--ignore-scripts", "--no-audit", "--no-fund"], {
      cwd: isolatedDirectory,
      maxBuffer: 16 * 1024 * 1024,
    });
    await run(process.execPath, ["--input-type=module", "-e", `await import(${JSON.stringify(packageJson.name)});`], {
      cwd: isolatedDirectory,
      maxBuffer: 8 * 1024 * 1024,
    });
    if (packageJson.name === "pptx-ui") {
      await run(
        process.execPath,
        [
          "--input-type=module",
          "-e",
          `
        import assert from "node:assert/strict";
        import { createRequire } from "node:module";
        await import("pptx-ui");
        const fromNode = createRequire(import.meta.resolve("pptx-ui"));
        const fromRenderer = createRequire(import.meta.resolve("pptx-ui/render-pptx"));
        assert.throws(() => fromNode.resolve("typescript/sync"), { code: "MODULE_NOT_FOUND" });
        assert.equal(fromRenderer.cache[fromRenderer.resolve("sharp")], undefined, "Eager image processor");
        const { Deck, Slide, Text, renderToPptx } = await import("pptx-ui/export");
        const deck = Deck({ id: "report", children: Slide({ id: "overview",
          children: Text({ id: "headline", role: "title", children: "Weekly report" }) }) });
        const { bytes, mediaType } = await renderToPptx(deck, { text: "heuristic" });
        assert.equal(Buffer.from(bytes.subarray(0, 2)).toString(), "PK");
        assert.equal(new Response(bytes, { headers: { "Content-Type": mediaType } }).headers.get("Content-Type"), mediaType);
        await import("./node_modules/pptx-ui/examples/weekly-report.mjs");
      `,
        ],
        { cwd: isolatedDirectory },
      );
    }
    if (packageJson.name === "@pptx-ui/core") {
      await run(
        process.execPath,
        [
          "--input-type=module",
          "-e",
          `
        import assert from "node:assert/strict";
        import { createDeckSpec } from "@pptx-ui/core";
        await import("@pptx-ui/core/jsx");
        await import("@pptx-ui/core/tailwind");
        await import("@pptx-ui/core/testing");
        for (const framework of ["react", "react-dom", "react-reconciler", "vue", "@angular/core", "solid-js"]) {
          assert.throws(() => import.meta.resolve(framework), { code: "ERR_MODULE_NOT_FOUND" });
        }
        const spec = createDeckSpec({ type: "deck", props: { id: "clean" }, children: [
          { type: "slide", props: { id: "one" }, children: [
            { type: "text", props: { id: "title" }, children: ["Editable"] }
          ] }
        ] });
        assert.equal(spec.data.title, "Editable");
      `,
        ],
        { cwd: isolatedDirectory },
      );
    }
  }

  await mkdir(consumerDirectory, { recursive: true });
  await writeFile(
    resolve(consumerDirectory, "package.json"),
    `${JSON.stringify(
      {
        name: "pptx-ui-clean-consumer-smoke",
        private: true,
        type: "module",
        dependencies: {
          ...dependencies,
          react: supportedReactVersions[0],
          "react-dom": supportedReactVersions[0],
          "@types/react": "^19.3.3",
          "@types/react-dom": "^19.3.0",
        },
      },
      null,
      2,
    )}\n`,
    "utf8",
  );
  await writeFile(
    resolve(consumerDirectory, "smoke.mjs"),
    `
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import {
  Deck as ReactDeck,
  MetricCard as ReactMetricCard,
  PPTX_MEDIA_TYPE,
  Slide as ReactSlide,
  Tailwind,
  Text as ReactText,
  render,
  renderReactDeck,
  toHtml,
  toPptxResponse,
} from "pptx-ui";
import { renderPresentation } from "pptx-ui/node";
import { createLayoutEngine } from "@pptx-ui/cli";
import { createContext, createElement, forwardRef, memo, useContext, useMemo, useState } from "react";

const LabelContext = createContext("missing");
const PackedTitle = memo(forwardRef(function PackedTitle(_props, _ref) {
  const label = useContext(LabelContext);
  const [status] = useState(() => "stable");
  return createElement(ReactText, { id: "packed-react-title", role: "title" }, useMemo(() => label + " · " + status, [label, status]));
}));

const reactDocument = renderReactDeck(createElement(
  ReactDeck,
  { id: "packed-react-deck", title: "Packed React", layout: "wide" },
  createElement(
    ReactSlide,
    { id: "packed-react-slide", title: "Packed React" },
    createElement(LabelContext.Provider, { value: "React consumer works" }, [
      createElement(PackedTitle, { key: "title" }),
      createElement(ReactMetricCard, { key: "metric", id: "packed-metric", value: "42", label: "Packed component", detail: "React subpath works" }),
    ]),
  ),
));
if (reactDocument.data["packed-react-title"] !== "React consumer works · stable") throw new Error("Packed React hooks/context evaluation changed.");
if (reactDocument.data["packed-metric--value"] !== "42") throw new Error("Packed pptx-ui React component facade did not render.");

const tailwindDeck = createElement(
  Tailwind,
  null,
  createElement(
    ReactDeck,
    { id: "packed-tw-deck", layout: "wide" },
    createElement(
      ReactSlide,
      { id: "packed-tw-slide" },
      createElement(ReactText, { id: "packed-tw-title", role: "title", className: "text-primary-ink" }, "React Email ergonomics"),
    ),
  ),
);
const renderedBytes = await render(tailwindDeck, { text: "heuristic" });
if (Buffer.from(renderedBytes.subarray(0, 2)).toString() !== "PK") throw new Error("render() did not return PPTX bytes.");
const renderedHtml = await toHtml(tailwindDeck, { text: "heuristic" });
if (!renderedHtml.includes("React Email ergonomics")) throw new Error("toHtml() did not render slide text.");
const httpResponse = await toPptxResponse(tailwindDeck, { text: "heuristic", filename: "review.pptx" });
if (httpResponse.headers.get("content-type") !== PPTX_MEDIA_TYPE) throw new Error("toPptxResponse() returned wrong Content-Type.");

const deck = Deck({
  id: "clean-consumer",
  title: "Clean consumer",
  layout: "wide",
  children: Slide({
    id: "hello",
    title: "Hello",
    children: Text({ id: "headline", role: "title", children: "Packed packages work." }),
  }),
});
const result = await renderPresentation(deck, {
  outputPath: "consumer.pptx",
  text: "heuristic",
  strict: true,
});
if (result.compile.diagnostics.some((item) => item.severity === "error")) throw new Error("Consumer compile has blocking diagnostics.");
if (result.compile.stats.layoutEngine !== "yoga-flex") throw new Error("Clean consumer default did not use Yoga.");

const reactResult = await renderPresentation(reactDocument, {
  outputPath: "react-consumer.pptx",
  text: "heuristic",
  strict: true,
});
if (reactResult.compile.diagnostics.some((item) => item.severity === "error")) throw new Error("Packed React consumer has blocking diagnostics.");

const explicitYoga = await renderPresentation(deck, {
  outputPath: "consumer-yoga.pptx",
  layout: "yoga",
  text: "heuristic",
  strict: true,
});
if (explicitYoga.compile.stats.layoutEngine !== "yoga-flex") throw new Error("Explicit Yoga selection changed engines.");

const explicitStatic = await renderPresentation(deck, {
  outputPath: "consumer-static.pptx",
  layout: "static",
  text: "heuristic",
  strict: true,
});
if (explicitStatic.compile.stats.layoutEngine !== "static-flex-alpha") throw new Error("Explicit static selection changed engines.");

if ((await createLayoutEngine()).name !== "yoga-flex") throw new Error("CLI default did not use Yoga.");
if ((await createLayoutEngine("yoga")).name !== "yoga-flex") throw new Error("CLI explicit Yoga selection changed engines.");
if ((await createLayoutEngine("static")).name !== "static-flex-alpha") throw new Error("CLI explicit static selection changed engines.");
`,
    "utf8",
  );
  const installed = await run("npm", ["install", "--ignore-scripts", "--no-audit", "--no-fund"], {
    cwd: consumerDirectory,
    maxBuffer: 16 * 1024 * 1024,
  });
  invariant(
    !/deprecated.*react-test-renderer|invalid hook call|more than one copy of react/iu.test(
      `${installed.stdout}\n${installed.stderr}`,
    ),
    "Packed React install emitted an evaluator compatibility warning.",
  );
  const reactTree = JSON.parse(
    (await run("npm", ["ls", "react", "--all", "--json"], { cwd: consumerDirectory, maxBuffer: 8 * 1024 * 1024 }))
      .stdout,
  );
  const installedReactVersions = new Set();
  interface DependencyTree {
    version?: string;
    dependencies?: Record<string, DependencyTree>;
  }
  function collectReactVersions(node: DependencyTree) {
    if (!node || typeof node !== "object") return;
    const react = node.dependencies?.react;
    if (react?.version) installedReactVersions.add(react.version);
    for (const dependency of Object.values(node.dependencies ?? {})) collectReactVersions(dependency);
  }
  collectReactVersions(reactTree);
  invariant(
    installedReactVersions.size === 1 && installedReactVersions.has(supportedReactVersions[0]),
    `Packed consumer resolved unexpected React versions: ${[...installedReactVersions].join(", ")}.`,
  );
  const starterDir = resolve(consumerDirectory, "starter");
  await run("npm", ["exec", "--offline", "--", "pptx-ui", "init", "starter", "--template", "swiss"], {
    cwd: consumerDirectory,
  });
  await run("npm", ["run", "check"], { cwd: starterDir });
  await run("npm", ["run", "build"], { cwd: starterDir });
  invariant((await stat(resolve(starterDir, "dist/deck.pptx"))).size > 0, "The packed Swiss starter did not export.");
  for (const args of [
    ["plan", "quarterly board review"],
    ["component", "Kpi", "--detail", "full"],
    ["review"],
    ["preview", "--contact-sheet"],
  ]) {
    const response = await run("npm", ["exec", "--offline", "--", "pptx-ui", ...args, "--json"], { cwd: starterDir });
    const payload = JSON.parse(response.stdout);
    invariant(
      payload.apiVersion === 1 && payload.type === args[0] && payload.data,
      "Invalid packed CLI result for " + args[0],
    );
  }
  const guide = await run("npm", ["exec", "--offline", "--", "pptx-ui", "guide"], { cwd: consumerDirectory });
  invariant(guide.stdout.includes("pptx-ui guide authoring"), "The installed CLI bin did not print its guide.");
  const sample = await run("npm", ["exec", "--offline", "--", "pptx-ui", "guide", "components", "Kpi"], {
    cwd: consumerDirectory,
  });
  invariant(sample.stdout.includes("<Kpi"), "The installed CLI is missing the Kpi example.");
  await writeFile(resolve(consumerDirectory, "metric.tsx"), sample.stdout);
  await run("npm", ["exec", "--offline", "--", "pptx-ui", "build", "metric.tsx", "--out", "metric-out"], {
    cwd: consumerDirectory,
  });
  invariant(
    (await readFile(resolve(consumerDirectory, "metric-out/metric.pptx"))).length > 0,
    "The installed Kpi example did not export.",
  );
  const theming = await run("npm", ["exec", "--offline", "--", "pptx-ui", "guide", "theming"], {
    cwd: consumerDirectory,
  });
  const themeExample = theming.stdout.match(/```tsx\n([\s\S]+?)\n```/u)?.[1];
  invariant(themeExample, "The installed shadcn guide is missing its React example.");
  await writeFile(resolve(consumerDirectory, "theme.tsx"), themeExample);
  await writeFile(
    resolve(consumerDirectory, "globals.css"),
    ":root { --background: #fff; --primary: #176b68; --primary-foreground: #fff; --radius: .5rem; }",
  );
  await run(
    "npm",
    [
      "exec",
      "--offline",
      "--",
      "tsc",
      "--noEmit",
      "--skipLibCheck",
      "--jsx",
      "react-jsx",
      "--module",
      "NodeNext",
      "--target",
      "ES2022",
      "theme.tsx",
    ],
    { cwd: consumerDirectory },
  );
  await run(
    "npm",
    ["exec", "--offline", "--", "pptx-ui", "build", "theme.tsx", "--out", "themed", "--text", "heuristic"],
    { cwd: consumerDirectory },
  );
  invariant(
    (await stat(resolve(consumerDirectory, "themed/theme.pptx"))).size > 0,
    "The installed shadcn guide did not export a deck.",
  );
  await run(process.execPath, ["smoke.mjs"], { cwd: consumerDirectory, maxBuffer: 8 * 1024 * 1024 });
  for (const name of [
    "consumer.pptx",
    "consumer.html",
    "consumer.manifest.json",
    "consumer.diagnostics.json",
    "consumer.layout.json",
  ]) {
    invariant((await stat(resolve(consumerDirectory, name))).size > 0, `Clean consumer did not create ${name}.`);
  }
  for (const name of [
    "react-consumer.pptx",
    "react-consumer.html",
    "react-consumer.manifest.json",
    "react-consumer.diagnostics.json",
    "react-consumer.layout.json",
  ]) {
    invariant((await stat(resolve(consumerDirectory, name))).size > 0, `Packed React consumer did not create ${name}.`);
  }

  await mkdir(resolve(root, "artifacts"), { recursive: true });
  const evidence = {
    schemaVersion: 1,
    ok: true,
    packageCount: tarballs.length,
    packages: tarballs.map((item) => ({ name: item.name, bytes: item.bytes })),
    consumerArtifacts: ["pptx", "html", "manifest", "diagnostics", "layout", "react-pptx", "react-html"],
    layoutEngines: ["yoga-flex", "static-flex-alpha"],
    react: {
      versions: supportedReactVersions,
      features: ["function-components", "context", "useState-initial", "useMemo", "memo", "forwardRef", "keys"],
    },
    runtime: { node: process.version, platform: process.platform, arch: process.arch },
  };
  const output = resolve(root, "artifacts/package-smoke.json");
  await writeFile(output, `${JSON.stringify(evidence, null, 2)}\n`, "utf8");
  console.log(`Package smoke passed for ${tarballs.length} public packages and a clean local consumer.`);
  console.log(`Evidence: ${output}`);
} finally {
  await rm(temporary, { recursive: true, force: true });
}
