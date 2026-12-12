import test from "node:test";
import assert from "node:assert/strict";
import { Suspense, createContext, createElement as h, lazy, useContext } from "react";
import { toDeckSpec } from "@pptx-ui/core";
import { Deck, Slide, Text, renderReactTree, renderReactTreeAsync } from "@pptx-ui/react";
import { compilePresentation } from "pptx-ui";

const tick = (ms = 5) => new Promise((resolve) => setTimeout(resolve, ms));
const texts = (root) => toDeckSpec(root).data;

test("async components resolve before the deck is built", async () => {
  async function Revenue({ id }) {
    await tick();
    return h(Text, { id }, "Revenue $4.2M");
  }
  const root = await renderReactTreeAsync(
    h(Deck, { id: "async-deck" }, h(Slide, { id: "s" }, h(Revenue, { id: "revenue" }))),
  );
  assert.equal(texts(root).revenue, "Revenue $4.2M");
});

test("sibling async components load in parallel and nested ones settle level by level", async () => {
  const events = [];
  const calls = new Map();
  function load(name, ms) {
    calls.set(name, (calls.get(name) ?? 0) + 1);
    events.push(`start:${name}`);
    return tick(ms).then(() => events.push(`end:${name}`));
  }
  async function Leaf({ id }) {
    await load(id, 5);
    return h(Text, { id }, `leaf ${id}`);
  }
  async function Section({ id }) {
    await load(id, 10);
    return h(Slide, { id }, h(Leaf, { id: `${id}-a` }), h(Leaf, { id: `${id}-b` }));
  }
  const root = await renderReactTreeAsync(
    h(Deck, { id: "nested" }, h(Section, { id: "one" }), h(Section, { id: "two" })),
  );

  assert.deepEqual(events.slice(0, 2), ["start:one", "start:two"], "Siblings must start before either finishes.");
  assert.deepEqual(
    Object.keys(texts(root)).filter((id) => id.includes("-")),
    ["one-a", "one-b", "two-a", "two-b"],
  );
  for (const [name, count] of calls) assert.equal(count, 1, `${name} must load once`);
});

test("React.lazy and Suspense work, and the fallback never reaches the deck", async () => {
  const LazyBody = lazy(async () => {
    await tick();
    return { default: ({ id }) => h(Text, { id }, "Loaded lazily") };
  });
  const root = await renderReactTreeAsync(
    h(
      Deck,
      { id: "lazy-deck" },
      h(
        Slide,
        { id: "s" },
        h(Suspense, { fallback: h(Text, { id: "fallback" }, "Loading") }, h(LazyBody, { id: "body" })),
      ),
    ),
  );
  const data = texts(root);
  assert.equal(data.body, "Loaded lazily");
  assert.equal(Object.hasOwn(data, "fallback"), false);
});

test("context and hooks still work under an async component", async () => {
  const Tone = createContext("plain");
  function Label({ id }) {
    return h(Text, { id }, `tone:${useContext(Tone)}`);
  }
  async function Loaded({ id }) {
    await tick();
    return h(Label, { id });
  }
  const root = await renderReactTreeAsync(
    h(Tone.Provider, { value: "bold" }, h(Deck, { id: "ctx" }, h(Slide, { id: "s" }, h(Loaded, { id: "label" })))),
  );
  assert.equal(texts(root).label, "tone:bold");
});

test("a rejected load surfaces its error with the presentation prefix", async () => {
  async function Broken() {
    await tick();
    throw new Error("warehouse offline");
  }
  await assert.rejects(
    renderReactTreeAsync(h(Deck, { id: "broken" }, h(Slide, { id: "s" }, h(Broken)))),
    /Unable to evaluate React presentation\. warehouse offline/u,
  );
});

test("the synchronous evaluator names the async entry points", () => {
  async function Remote() {
    return h(Text, { id: "remote" }, "later");
  }
  const originalError = console.error;
  console.error = () => undefined;
  try {
    assert.throws(
      () => renderReactTree(h(Deck, { id: "sync" }, h(Slide, { id: "s" }, h(Remote)))),
      /Remote is an async component.*renderReactTreeAsync/u,
    );
  } finally {
    console.error = originalError;
  }
});

test("compilePresentation accepts a deck with async components", async () => {
  async function Headline() {
    await tick();
    return h(Text, { id: "headline", role: "title" }, "Fetched at build time");
  }
  const result = await compilePresentation(
    h(Deck, { id: "compiled" }, h(Slide, { id: "s", title: "Async" }, h(Headline))),
    {
      layout: "static",
      text: "heuristic",
    },
  );
  const node = result.deck.slides[0].nodes.find((candidate) => candidate.id === "headline");
  assert.equal(node.text.text, "Fetched at build time");
});
