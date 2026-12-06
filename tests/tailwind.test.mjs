import test from "node:test";
import assert from "node:assert/strict";
import { normalizeDeck, token } from "@pptx-ui/core";
import { Box, Deck, Image, Slide, Text } from "@pptx-ui/core/jsx";
import {
  Box as ReactBox,
  Deck as ReactDeck,
  Slide as ReactSlide,
  Text as ReactText,
  renderReactTree,
} from "@pptx-ui/react";
import {
  Tailwind,
  TailwindCompilationError,
  cn,
  compileClassName,
  inspectClassName,
  tailwindCapabilities,
  transformTailwindTree,
} from "@pptx-ui/core/tailwind";

function rawElement(value) {
  assert.ok(value && typeof value === "object" && !Array.isArray(value));
  return value;
}

test("Tailwind utilities use a deterministic 4pt presentation rhythm", () => {
  const result = compileClassName(
    "flex-row p-4 px-2 gap-3 bg-card border border-border rounded-lg shadow-sm",
    {},
    { nodeType: "box", path: "test-card" },
  );

  assert.deepEqual(result.style.padding, [16, 8, 16, 8]);
  assert.equal(result.style.gap, 12);
  assert.equal(result.style.flexDirection, "row");
  assert.deepEqual(result.style.backgroundColor, token("colors.card"));
  assert.deepEqual(result.style.borderColor, token("colors.border"));
  assert.equal(result.style.borderWidth, 1);
  assert.deepEqual(result.style.borderRadius, token("radii.lg"));
  assert.deepEqual(result.style.shadow, token("shadows.sm"));
  assert.deepEqual(result.diagnostics, []);
});

test("later utilities win and explicit JSX style wins over className", () => {
  const transformed = rawElement(
    transformTailwindTree(
      Box({
        id: "precedence",
        className: "p-2 p-4 bg-muted bg-card",
        style: { padding: 99 },
      }),
    ),
  );

  assert.equal(transformed.props.style.padding, 99);
  assert.deepEqual(transformed.props.style.backgroundColor, token("colors.card"));
  assert.equal("className" in transformed.props, false);
});

test("arbitrary dimensions convert browser units to canonical points", () => {
  const result = compileClassName("w-[1in] h-[2.54cm] max-w-[320px] -left-1/2 text-[28pt]", {}, { nodeType: "text" });

  assert.equal(result.style.width, 72);
  assert.ok(Math.abs(result.style.height - 72) < 0.0001);
  assert.equal(result.style.maxWidth, 240);
  assert.equal(result.style.left, "-50%");
  assert.equal(result.style.fontSize, 28);
});

test("theme extensions, aliases and source-owned custom utilities compose", () => {
  const result = compileClassName(
    "callout brand-copy",
    {
      theme: { extend: { colors: { brand: "123456" } } },
      aliases: { callout: "bg-brand rounded-xl p-5" },
      utilities: { "brand-copy": { color: "123456", fontWeight: 700 } },
    },
    { nodeType: "text" },
  );

  assert.equal(result.style.backgroundColor, "123456");
  assert.equal(result.style.color, "123456");
  assert.equal(result.style.fontWeight, 700);
  assert.deepEqual(result.style.padding, [20, 20, 20, 20]);
  assert.deepEqual(result.style.borderRadius, token("radii.xl"));
});

test("unsupported browser variants fail loudly by default", () => {
  assert.throws(
    () => compileClassName("md:flex-row hover:bg-primary", {}, { nodeType: "box", path: "variant-test" }),
    (error) => {
      assert.ok(error instanceof TailwindCompilationError);
      assert.equal(error.diagnostics.length, 2);
      assert.ok(error.diagnostics.every((item) => item.code === "unsupported-variant"));
      assert.match(error.message, /compile-time layout choice/iu);
      return true;
    },
  );
});

test("unsupported utilities can be collected without failing in exploratory mode", () => {
  const diagnostics = [];
  const result = compileClassName(
    "flex magical-browser-filter",
    {
      unsupported: "ignore",
      onDiagnostic: (item) => diagnostics.push(item),
    },
    { nodeType: "box" },
  );

  assert.equal(result.diagnostics.length, 1);
  assert.equal(diagnostics.length, 1);
  assert.equal(result.diagnostics[0].code, "unknown-utility");
});

test("className without the Tailwind wrapper is rejected instead of silently ignored", () => {
  const source = Deck({
    id: "unresolved-class-deck",
    children: Slide({
      id: "unresolved-class-slide",
      children: Text({ id: "unresolved-class-text", className: "text-xl", children: "Unsafe" }),
    }),
  });

  assert.throws(() => normalizeDeck(source), /Wrap the deck in <Tailwind> from @pptx-ui\/tailwind/iu);
});

test("the zero-dependency JSX runtime resolves a whole Tailwind subtree", () => {
  const source = Tailwind({
    config: { theme: { extend: { colors: { brand: "176B68" } } } },
    children: Deck({
      id: "tailwind-deck",
      children: Slide({
        id: "tailwind-slide",
        className: "p-6 bg-brand",
        children: Box({
          id: "tailwind-card",
          className: "flex-col gap-3 bg-card border border-border rounded-xl p-5",
          children: Text({
            id: "tailwind-title",
            className: "font-display text-4xl font-bold text-brand max-lines-2 pptx-overflow-shrink",
            children: "Presentation-safe utility styling",
          }),
        }),
      }),
    }),
  });

  const normalized = normalizeDeck(rawElement(source));
  const card = normalized.slides[0].nodes[0];
  const title = card.children[0];
  assert.equal(normalized.slides[0].style.padding[0], 24);
  assert.equal(normalized.slides[0].background, "176B68");
  assert.equal(card.style.gap, 12);
  assert.deepEqual(card.style.backgroundColor, token("colors.card"));
  assert.equal(title.style.color, "176B68");
  assert.equal(title.style.fontSize, 34);
  assert.equal(title.style.maxLines, 2);
  assert.equal(title.style.overflow, "shrink");
});

test("the React adapter expands user components before applying Tailwind", () => {
  function Card({ children }) {
    return {
      type: ReactBox,
      props: {
        id: "react-tailwind-card",
        className: "surface-card p-5 gap-2",
        children,
      },
    };
  }

  const reactTree = {
    type: Tailwind,
    props: {
      children: {
        type: ReactDeck,
        props: {
          id: "react-tailwind-deck",
          children: {
            type: ReactSlide,
            props: {
              id: "react-tailwind-slide",
              children: {
                type: Card,
                props: {
                  children: {
                    type: ReactText,
                    props: {
                      id: "react-tailwind-title",
                      className: "type-title text-primary-ink",
                      children: "Classes inside a source-owned component",
                    },
                  },
                },
              },
            },
          },
        },
      },
    },
  };

  const normalized = normalizeDeck(renderReactTree(reactTree));
  const card = normalized.slides[0].nodes[0];
  const title = card.children[0];
  assert.equal(card.style.padding[0], 20);
  assert.equal(card.style.gap, 8);
  assert.deepEqual(card.style.borderColor, token("colors.border"));
  assert.equal(title.style.fontSize, 34);
  assert.equal(title.style.fontWeight, 700);
  assert.deepEqual(title.style.color, token("colors.primaryInk"));
});

test("non-style utilities patch native primitive props", () => {
  const source = rawElement(
    transformTailwindTree(
      Image({
        id: "cover-image",
        src: "cover.png",
        alt: "Cover",
        className: "object-cover w-full h-full",
      }),
    ),
  );

  assert.equal(source.props.fit, "cover");
  assert.equal(source.props.style.width, "100%");
  assert.equal(source.props.style.height, "100%");
});

test("cn provides a tiny zero-dependency class combiner", () => {
  assert.equal(
    cn("p-4", false, null, undefined, ["bg-card", ["rounded-lg"]], { shadow: true, hidden: false }),
    "p-4 bg-card rounded-lg shadow",
  );
});

test("agents can inspect capabilities and invalid class lists without throwing", () => {
  assert.equal(tailwindCapabilities.canonicalUnit, "pt");
  assert.equal(tailwindCapabilities.staticOnly, true);
  assert.ok(tailwindCapabilities.supportedUtilityFamilies.includes("padding, margin and gaps"));

  const result = inspectClassName("p-4 hover:bg-primary unknown-filter", {}, { nodeType: "box", path: "agent-probe" });
  assert.deepEqual(result.style.padding, [16, 16, 16, 16]);
  assert.equal(result.diagnostics.length, 2);
  assert.deepEqual(
    result.diagnostics.map((item) => item.code),
    ["unsupported-variant", "unknown-utility"],
  );
});

test("text wrapping utilities select the same semantic policy as Text.style", () => {
  const text = { nodeType: "text", path: "headline" };
  for (const [classes, expected] of [
    ["text-balance", "balance"],
    ["text-balance text-wrap", "wrap"],
  ]) {
    const result = compileClassName(classes, {}, text);
    assert.deepEqual(result.diagnostics, []);
    assert.equal(result.style.textWrap, expected);
  }
});
