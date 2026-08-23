import test from "node:test";
import assert from "node:assert/strict";
import {
  Fragment,
  Suspense,
  Component,
  createContext,
  createElement,
  forwardRef,
  memo,
  useContext,
  useEffect,
  useLayoutEffect,
  useMemo,
  useState,
} from "react";
import { jsxDEV as reactJsxDEV } from "react/jsx-dev-runtime";
import { compile, normalizeDeck, toDeckSpec } from "@pptx-ui/core";
import { Deck, Slide, Text } from "@pptx-ui/jsx";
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
import { Tailwind } from "@pptx-ui/tailwind";
import { StaticLayoutEngine } from "@pptx-ui/layout";
import { HeuristicTextMeasurer } from "@pptx-ui/text";

function HookTitle() {
  const theme = useTheme();
  const [label] = useState("Reliability improved");
  const text = useMemo(
    () => `${label} · ${theme?.name ?? "anonymous"}`,
    [label, theme],
  );
  return createElement(ReactText, {
    id: "hook-title",
    role: "title",
    style: { width: 300, height: 72, overflow: "shrink", minFontSize: 12, maxLines: 2 },
  }, text);
}

function HookDeck() {
  return createElement(
    ReactDeck,
    { id: "hook-deck", layout: { width: 320, height: 180 }, theme: { slide: { padding: 0 } } },
    createElement(
      ReactSlide,
      { id: "hook-slide", style: { padding: 0 } },
      createElement(
        ThemeProvider,
        { value: { name: "hook-theme" } },
        createElement(HookTitle),
      ),
    ),
  );
}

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
  const title = compiled.deck.slides[0].nodes.find((node) => node.id === "hook-title")
    ?? compiled.deck.slides[0].nodes[0];
  assert.equal(title.text.text, "Reliability improved · hook-theme");
  assert.equal(title.frame.width > 0, true);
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
    (error) => error?.name === "AuthoringError"
      && /decks\/react-invalid\.tsx:9/u.test(error.message)
      && /<Text id="react-invalid-text">/u.test(error.message),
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
            ["first", "second"].map((suffix) => createElement(
              MemoTitle,
              { id: `feature-${suffix}`, key: suffix },
            )),
          ),
        ),
      ),
    );
  }

  const first = renderReactTree(createElement(FeatureDeck));
  const second = renderReactTree(createElement(FeatureDeck));
  assert.deepEqual(first, second);
  const slide = first.children[0];
  assert.deepEqual(slide.children.map((child) => child.key), ["first", "second"]);
  const document = renderReactDeck(createElement(FeatureDeck));
  assert.equal(document.data["feature-first"], "supported · stable");
  assert.equal(document.data["feature-second"], "supported · stable");
});

test("the real React path preserves Tailwind transforms", () => {
  function StyledCard() {
    return createElement(
      ReactShape,
      { id: "react-tailwind-card", shape: "rect", className: "bg-card rounded-lg" },
    );
  }
  const root = renderReactTree(createElement(
    Tailwind,
    null,
    createElement(
      ReactDeck,
      { id: "real-tailwind-deck" },
      createElement(ReactSlide, { id: "real-tailwind-slide" }, createElement(StyledCard)),
    ),
  ));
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

test("effects are rejected before they execute and the root is disposed", () => {
  let effectRuns = 0;
  function EffectDeck() {
    useEffect(() => {
      effectRuns += 1;
    }, []);
    useLayoutEffect(() => {
      effectRuns += 1;
    }, []);
    return createElement(ReactDeck, { id: "effect-deck" });
  }

  const originalError = console.error;
  console.error = () => undefined;
  try {
    assert.throws(
      () => renderReactTree(createElement(EffectDeck)),
      /React effects are not supported/iu,
    );
  } finally {
    console.error = originalError;
  }
  assert.equal(effectRuns, 0);
  assert.equal(renderReactTree(createElement(HookDeck)).type, "deck");
});

test("async components fail explicitly instead of hanging", () => {
  async function AsyncDeck() {
    return createElement(ReactDeck, { id: "async-deck" });
  }
  const originalError = console.error;
  console.error = () => undefined;
  try {
    assert.throws(
      () => renderReactTree(createElement(AsyncDeck)),
      /Unable to evaluate React presentation/u,
    );
  } finally {
    console.error = originalError;
  }
});

test("Suspense is rejected explicitly and cleanup preserves later evaluations", () => {
  const originalError = console.error;
  console.error = () => undefined;
  try {
    assert.throws(
      () => renderReactTree(createElement(
        Suspense,
        { fallback: createElement(ReactDeck, { id: "fallback-deck" }) },
        createElement(ReactDeck, { id: "suspense-deck" }),
      )),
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
    assert.throws(
      () => renderReactTree(createElement(ClassDeck)),
      /React class components are not supported/iu,
    );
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
