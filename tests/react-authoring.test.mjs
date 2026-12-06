import test from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import {
  Fragment,
  Suspense,
  Component,
  createContext,
  createElement,
  forwardRef,
  lazy,
  memo,
  use,
  useContext,
  useEffect,
  useId,
  useLayoutEffect,
  useMemo,
  useReducer,
  useState,
} from "react";
import { jsxDEV as reactJsxDEV } from "@pptx-ui/react/jsx-dev-runtime";
import { applyDeckPatch, compile, createDeckSpec, normalizeDeck, toDeckSpec } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import * as semanticComponents from "pptx-ui/components";
import * as reactComponents from "pptx-ui";
import {
  Deck as ReactDeck,
  Shape as ReactShape,
  Slide as ReactSlide,
  Text as ReactText,
  ThemeProvider,
  renderReactDeck,
  renderReactTree,
  useTheme,
} from "@pptx-ui/react";
import { Deck as NodeDeck, MetricCard as NodeMetricCard, Slide as NodeSlide, Text as NodeText } from "pptx-ui";
import { renderPresentation } from "pptx-ui/node";
import { Tailwind } from "@pptx-ui/react";
import { StaticLayoutEngine } from "pptx-ui/layout";
import { HeuristicTextMeasurer } from "pptx-ui/text";
import { loadDeckModule } from "@pptx-ui/cli";

function HookTitle() {
  const theme = useTheme();
  const [label] = useState("Reliability improved");
  const text = useMemo(() => `${label} · ${theme?.name ?? "anonymous"}`, [label, theme]);
  return createElement(
    ReactText,
    {
      id: "hook-title",
      role: "title",
      style: { width: 300, height: 72, overflow: "shrink", minFontSize: 12, maxLines: 2 },
    },
    text,
  );
}

function HookDeck() {
  return createElement(
    NodeDeck,
    { id: "hook-deck", layout: { width: 320, height: 180 }, theme: { slide: { padding: 0 } } },
    createElement(
      NodeSlide,
      { id: "hook-slide", style: { padding: 0 } },
      createElement(ThemeProvider, { value: { name: "hook-theme" } }, createElement(HookTitle)),
    ),
  );
}

test("React, semantic JSX and plain JSON share a revision and accept each other's edits", () => {
  const title = "240 visitors this week";
  const props = { id: "visitors", role: "title" };
  const json = createDeckSpec({
    type: "deck",
    props: { id: "week" },
    children: [{ type: "slide", props: { id: "results" }, children: [{ type: "text", props, children: [title] }] }],
  });
  const jsx = toDeckSpec(
    Deck({ id: "week", children: Slide({ id: "results", children: Text({ ...props, children: title }) }) }),
  );
  const react = renderReactDeck(
    createElement(
      ReactDeck,
      { id: "week" },
      createElement(ReactSlide, { id: "results" }, createElement(ReactText, props, title)),
    ),
  );
  const patch = {
    schemaVersion: 1,
    id: "revise-total",
    baseRevision: json.provenance.revision,
    operations: [{ type: "set-text", targetId: "visitors", text: "250 visitors this week" }],
  };
  const edited = applyDeckPatch(json, patch);
  for (const document of [jsx, react]) {
    assert.deepEqual(document.structure, json.structure);
    assert.deepEqual(document.data, json.data);
    assert.deepEqual(document.assets, json.assets);
    assert.equal(document.provenance.revision, json.provenance.revision);
    const result = applyDeckPatch(document, patch);
    assert.equal(result.revision, edited.revision);
    assert.equal(result.document.data.visitors, "250 visitors this week");
    assert.equal(applyDeckPatch(result.document, edited.inverse).revision, json.provenance.revision);
  }
});

test("React context and hooks evaluate into the same document model as JSX", () => {
  const reactElement = createElement(HookDeck);
  const raw = renderReactTree(reactElement);
  assert.equal(raw.type, "deck");

  const reactDocument = renderReactDeck(reactElement);
  assert.equal(reactDocument.data["hook-title"], "Reliability improved · hook-theme");
  assert.equal(reactDocument.provenance.source, "react");

  const jsxSource = Deck({
    id: "hook-deck",
    layout: { width: 320, height: 180 },
    theme: { slide: { padding: 0 } },
    children: Slide({
      id: "hook-slide",
      style: { padding: 0 },
      children: Text({
        id: "hook-title",
        role: "title",
        style: { width: 280, height: 48 },
        children: "Reliability improved · hook-theme",
      }),
    }),
  });
  const jsxDocument = toDeckSpec(jsxSource, { source: "jsx" });
  assert.equal(jsxDocument.data["hook-title"], reactDocument.data["hook-title"]);
  assert.equal(jsxDocument.structure.rootId, reactDocument.structure.rootId);

  const compiled = compile(reactDocument, {
    layoutEngine: new StaticLayoutEngine(),
    textMeasurer: new HeuristicTextMeasurer(),
    lint: false,
  });
  const title =
    compiled.deck.slides[0].nodes.find((node) => node.id === "hook-title") ?? compiled.deck.slides[0].nodes[0];
  assert.equal(title.text.text, "Reliability improved · hook-theme");
  assert.equal(title.frame.width > 0, true);
});

test("first-party components compose inside the real React authoring runtime", () => {
  const source = createElement(
    ReactDeck,
    { id: "component-deck", layout: "wide" },
    createElement(
      ReactSlide,
      { id: "component-slide" },
      createElement(reactComponents.MetricCard, {
        id: "component-metric",
        value: "42%",
        label: "conversion",
        detail: "Rendered through React.",
      }),
    ),
  );

  const document = renderReactDeck(source);
  assert.equal(document.data["component-metric--value"], "42%");
  assert.equal(document.data["component-metric--label"], "conversion");
  assert.equal(document.data["component-metric--detail"], "Rendered through React.");
});

test("component wrapper props typecheck from both public React entries", () => {
  execFileSync(
    process.execPath,
    [
      fileURLToPath(new URL("bin/tsc", import.meta.resolve("typescript/package.json"))),
      "--ignoreConfig",
      "--strict",
      "--exactOptionalPropertyTypes",
      "--skipLibCheck",
      "--noEmit",
      "--target",
      "es2022",
      "--module",
      "nodenext",
      fileURLToPath(new URL("./fixtures/react-component-props.ts", import.meta.url)),
    ],
    { stdio: "inherit" },
  );
});

test("semantic JSX and React expose the same editable component parts", () => {
  const rows = [
    ["Pill", { id: "status", children: "Draft" }],
    ["StepCard", { id: "ship", number: 2, title: "Ship", description: "Publish it", output: "Deck" }],
    ["FeatureRow", { id: "sales", mark: "A", title: "Sales", detail: "Growing" }],
    ["CodeBlock", { id: "sample", children: "npm run build" }],
    ["TextBlock", { id: "summary", children: "Done" }],
  ];
  const jsx = toDeckSpec(
    Deck({
      id: "deck",
      children: Slide({ id: "slide", children: rows.map(([name, props]) => semanticComponents[name](props)) }),
    }),
  );
  const react = renderReactDeck(
    createElement(
      ReactDeck,
      { id: "deck" },
      createElement(
        ReactSlide,
        { id: "slide" },
        ...rows.map(([name, props]) => createElement(reactComponents[name], props)),
      ),
    ),
  );
  const expected = {
    "status--label": "Draft",
    "ship--number": "2",
    "ship--title": "Ship",
    "ship--description": "Publish it",
    "ship--output": "Deck",
    "ship--output-label": "Output",
    "sales--mark": "A",
    "sales--title": "Sales",
    "sales--detail": "Growing",
    "sample--code": "npm run build",
    summary: "Done",
  };
  for (const document of [jsx, react]) {
    for (const [id, value] of Object.entries(expected)) {
      assert.equal(document.structure.nodes[id]?.type, "text", id);
      assert.equal(document.data[id], value, id);
    }
  }
});

test("the Node facade renders a real React tree in one call", async (t) => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-react-node-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const source = createElement(
    NodeDeck,
    { id: "node-react-deck", layout: { width: 320, height: 180 } },
    createElement(
      NodeSlide,
      { id: "node-react-slide", style: { padding: 12 } },
      createElement(NodeText, { id: "node-react-title", role: "title" }, "One call"),
      createElement(NodeMetricCard, { id: "node-react-metric", value: "1", label: "package" }),
    ),
  );
  const result = await renderPresentation(source, {
    outputPath: resolve(directory, "react.pptx"),
    layout: "static",
    text: "heuristic",
    previewPath: false,
    diagnosticsPath: false,
    layoutSnapshotPath: false,
    writeManifest: false,
  });
  assert.equal(result.compile.deck.id, "node-react-deck");
});

test("the CLI treats ordinary TSX as real React while retaining the explicit semantic JSX pragma", async (t) => {
  const directory = await mkdtemp(resolve(tmpdir(), "pptx-ui-react-cli-"));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const modulePath = resolve(directory, "deck.tsx");
  await writeFile(
    modulePath,
    `
import { Deck, MetricCard, Slide, Text } from "pptx-ui";

export const deck = (
  <Deck id="cli-react-deck" layout="wide">
    <Slide id="cli-react-slide">
      <Text id="cli-react-title" role="title">React by default</Text>
      <MetricCard id="cli-react-metric" value="1" label="runtime" />
    </Slide>
  </Deck>
);
`,
    "utf8",
  );
  const raw = await loadDeckModule(modulePath);
  const document = toDeckSpec(raw);
  assert.equal(document.data["cli-react-title"], "React by default");
  assert.equal(document.data["cli-react-metric--label"], "runtime");
});

test("React DeckSpec conversion rejects semantic children inside Text", () => {
  const source = createElement(
    ReactDeck,
    { id: "react-invalid-deck" },
    createElement(
      ReactSlide,
      { id: "react-invalid-slide" },
      createElement(
        ReactText,
        { id: "react-invalid-text", source: { file: "decks/react-invalid.tsx", line: 9 } },
        createElement(ReactShape, { id: "react-lost-shape", shape: "rect" }),
      ),
    ),
  );

  assert.throws(
    () => renderReactDeck(source),
    (error) =>
      error?.name === "AuthoringError" &&
      /decks\/react-invalid\.tsx:9/u.test(error.message) &&
      /<Text id="react-invalid-text">/u.test(error.message),
  );
});

test("the React evaluator supports fragments, context, memo, forwardRef, keys, and deterministic repeats", () => {
  const LabelContext = createContext("missing");
  const ForwardTitle = forwardRef(function ForwardTitle({ id }, _ref) {
    const label = useContext(LabelContext);
    const [initial] = useState(() => "stable");
    return createElement(ReactText, { id, role: "title" }, `${label} · ${initial}`);
  });
  const MemoTitle = memo(ForwardTitle);

  function FeatureDeck() {
    return createElement(
      ReactDeck,
      { id: "feature-deck" },
      createElement(
        ReactSlide,
        { id: "feature-slide" },
        createElement(
          LabelContext.Provider,
          { value: "supported" },
          createElement(
            Fragment,
            null,
            ["first", "second"].map((suffix) => createElement(MemoTitle, { id: `feature-${suffix}`, key: suffix })),
          ),
        ),
      ),
    );
  }

  const first = renderReactTree(createElement(FeatureDeck));
  const second = renderReactTree(createElement(FeatureDeck));
  assert.deepEqual(first, second);
  const slide = first.children[0];
  assert.deepEqual(
    slide.children.map((child) => child.key),
    ["first", "second"],
  );
  const document = renderReactDeck(createElement(FeatureDeck));
  assert.equal(document.data["feature-first"], "supported · stable");
  assert.equal(document.data["feature-second"], "supported · stable");
});

test("the real React path preserves Tailwind transforms", () => {
  function StyledCard() {
    return createElement(ReactShape, { id: "react-tailwind-card", shape: "rect", className: "bg-card rounded-lg" });
  }
  const root = renderReactTree(
    createElement(
      Tailwind,
      null,
      createElement(
        ReactDeck,
        { id: "real-tailwind-deck" },
        createElement(ReactSlide, { id: "real-tailwind-slide" }, createElement(StyledCard)),
      ),
    ),
  );
  assert.equal("className" in root.children[0].children[0].props, false);
  const normalized = normalizeDeck(root);
  assert.deepEqual(normalized.slides[0].nodes[0].style.borderRadius, { kind: "token", path: "radii.lg" });
});

test("component errors propagate and the evaluator remains usable", () => {
  function BrokenDeck() {
    throw new Error("fixture render failed");
  }
  const originalError = console.error;
  const messages = [];
  console.error = (...args) => messages.push(args.map(String).join(" "));
  try {
    assert.throws(
      () => renderReactTree(createElement(BrokenDeck)),
      /Unable to evaluate React presentation\. fixture render failed/u,
    );
  } finally {
    console.error = originalError;
  }
  assert.ok(messages.every((message) => !/deprecated|invalid hook|duplicate react/iu.test(message)));
  assert.equal(renderReactTree(createElement(HookDeck)).type, "deck");
});

test("client effects never execute during static presentation evaluation", () => {
  let effectRuns = 0;
  function EffectDeck() {
    useEffect(() => {
      effectRuns += 1;
    }, []);
    useLayoutEffect(() => {
      effectRuns += 1;
    }, []);
    return createElement(
      ReactDeck,
      { id: "effect-deck" },
      createElement(ReactSlide, { id: "effect-slide" }, createElement(ReactText, { id: "effect-title" }, "Static")),
    );
  }

  const document = renderReactDeck(createElement(EffectDeck));
  assert.equal(document.data["effect-title"], "Static");
  assert.equal(effectRuns, 0);
  assert.equal(renderReactTree(createElement(HookDeck)).type, "deck");
});

test("supports React 19 Context, Context.Consumer, use(Context), useReducer, and useId without private internals", () => {
  const ToneContext = createContext("neutral");
  function ConsumerBody() {
    const tone = use(ToneContext);
    const [count] = useReducer((value) => value + 1, 7);
    const generatedId = useId();
    return createElement(ToneContext.Consumer, null, (fromConsumer) =>
      createElement(
        ReactText,
        { id: "modern-hooks-text" },
        `${tone}:${fromConsumer}:${count}:${generatedId.length > 0}`,
      ),
    );
  }

  const document = renderReactDeck(
    createElement(
      ReactDeck,
      { id: "modern-hooks-deck" },
      createElement(
        ReactSlide,
        { id: "modern-hooks-slide" },
        createElement(ToneContext, { value: "editorial" }, createElement(ConsumerBody)),
        createElement(ReactText, { id: "bigint-text" }, 42n),
      ),
    ),
  );
  assert.equal(document.data["modern-hooks-text"], "editorial:editorial:7:true");
  assert.equal(document.data["bigint-text"], "42");
});

test("React.lazy and conditional render-phase state updates fail explicitly", () => {
  const LazyDeck = lazy(async () => ({ default: () => createElement(ReactDeck, { id: "lazy-deck" }) }));
  assert.throws(
    () => renderReactTree(createElement(LazyDeck)),
    /Suspense and asynchronous rendering are not supported/iu,
  );

  function ConditionalUpdateDeck() {
    const [value, setValue] = useState(0);
    if (value === 0) setValue(1);
    return createElement(ReactDeck, { id: "conditional-update-deck" });
  }
  assert.throws(
    () => renderReactTree(createElement(ConditionalUpdateDeck)),
    /state updates during presentation evaluation are not supported/iu,
  );
});

test("async components fail explicitly instead of hanging", () => {
  async function AsyncDeck() {
    return createElement(ReactDeck, { id: "async-deck" });
  }
  const originalError = console.error;
  console.error = () => undefined;
  try {
    assert.throws(() => renderReactTree(createElement(AsyncDeck)), /Unable to evaluate React presentation/u);
  } finally {
    console.error = originalError;
  }
});

test("Suspense is rejected explicitly and cleanup preserves later evaluations", () => {
  const originalError = console.error;
  console.error = () => undefined;
  try {
    assert.throws(
      () =>
        renderReactTree(
          createElement(
            Suspense,
            { fallback: createElement(ReactDeck, { id: "fallback-deck" }) },
            createElement(ReactDeck, { id: "suspense-deck" }),
          ),
        ),
      /Suspense and asynchronous rendering are not supported/iu,
    );
  } finally {
    console.error = originalError;
  }
  assert.equal(renderReactTree(createElement(HookDeck)).type, "deck");
});

test("render-phase state updates fail explicitly and cleanup preserves later evaluations", () => {
  function UpdatingDeck() {
    const [, setValue] = useState(0);
    setValue(1);
    return createElement(ReactDeck, { id: "updating-deck" });
  }
  const originalError = console.error;
  console.error = () => undefined;
  try {
    assert.throws(
      () => renderReactTree(createElement(UpdatingDeck)),
      /state updates during presentation evaluation are not supported/iu,
    );
  } finally {
    console.error = originalError;
  }
  assert.equal(renderReactTree(createElement(HookDeck)).type, "deck");
});

test("class components fail before commit lifecycle methods execute", () => {
  let mountCount = 0;
  class ClassDeck extends Component {
    componentDidMount() {
      mountCount += 1;
    }

    render() {
      return createElement(ReactDeck, { id: "class-deck" });
    }
  }
  const originalError = console.error;
  console.error = () => undefined;
  try {
    assert.throws(() => renderReactTree(createElement(ClassDeck)), /React class components are not supported/iu);
  } finally {
    console.error = originalError;
  }
  assert.equal(mountCount, 0);
  assert.equal(renderReactTree(createElement(HookDeck)).type, "deck");
});

test("real jsxDEV source and invocation paths are sanitized before entering the semantic tree", () => {
  function PortableCard() {
    return reactJsxDEV(
      ReactText,
      { id: "portable-source-title", children: "Portable" },
      undefined,
      false,
      { fileName: "/private/tmp/source-owned/card.tsx", lineNumber: 4, columnNumber: 3 },
      undefined,
    );
  }
  const invocationFile = `${process.cwd()}/src/decks/portable.tsx`;
  const tree = reactJsxDEV(
    ReactDeck,
    {
      id: "portable-source-deck",
      children: reactJsxDEV(
        ReactSlide,
        {
          id: "portable-source-slide",
          children: reactJsxDEV(
            PortableCard,
            {},
            undefined,
            false,
            { fileName: invocationFile, lineNumber: 12, columnNumber: 7 },
            undefined,
          ),
        },
        undefined,
        false,
        { fileName: invocationFile, lineNumber: 8, columnNumber: 5 },
        undefined,
      ),
    },
    undefined,
    false,
    { fileName: invocationFile, lineNumber: 3, columnNumber: 1 },
    undefined,
  );
  const root = renderReactTree(tree);
  const title = root.children[0].children[0];
  assert.equal(title.source.file, "card.tsx");
  assert.equal(title.invocation.source.file, "src/decks/portable.tsx");
  assert.equal(JSON.stringify(root).includes(process.cwd()), false);
  assert.equal(JSON.stringify(root).includes("/private/tmp"), false);
});

test("Text preserves a newline and explains how to replace an HTML break", () => {
  const deck = (separator) =>
    createElement(
      ReactDeck,
      { id: "visits" },
      createElement(
        ReactSlide,
        { id: "hours" },
        createElement(ReactText, { id: "time" }, "Monday", separator, "10 am"),
      ),
    );
  assert.equal(renderReactDeck(deck("\n")).data.time, "Monday\n10 am");
  assert.throws(() => renderReactDeck(deck(createElement("br"))), /<br>.*newline string/u);
});

test("@pptx-ui/react stands solely on public React APIs with zero private internals or reconciler", async () => {
  const { readdir, readFile } = await import("node:fs/promises");
  const distDir = fileURLToPath(new URL("../packages/react/dist", import.meta.url));
  const files = (await readdir(distDir)).filter((name) => name.endsWith(".js"));
  assert.ok(files.length > 0);
  for (const file of files) {
    const code = await readFile(resolve(distDir, file), "utf8");
    assert.doesNotMatch(code, /__CLIENT_INTERNALS|__SECRET_INTERNALS|__SERVER_INTERNALS|react-reconciler/u, file);
  }
});
