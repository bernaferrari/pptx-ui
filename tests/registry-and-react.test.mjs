import test from "node:test";
import assert from "node:assert/strict";
import { mkdir, mkdtemp, readFile, symlink, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { normalizeDeck } from "@pptx-ui/core";
import { installFromRegistry, loadRegistryIndex, validateRegistryItem } from "@pptx-ui/registry";
import { Box, Deck, Slide, Text, renderReactTree } from "@pptx-ui/react";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const registryPath = resolve(root, "registry/registry.json");

test("source registry validates and installs dependencies in dependency-first order", async () => {
  const registry = await loadRegistryIndex(registryPath);
  assert.equal(registry.name, "pptx-ui-alpha");
  assert.ok(registry.items.some((item) => item.name === "evidence-gap-contribution"));

  const projectRoot = await mkdtemp(resolve(tmpdir(), "pptx-ui-registry-"));
  const result = await installFromRegistry(registryPath, "evidence-gap-contribution", {
    projectRoot,
  });
  assert.deepEqual(result.items, ["base-primitives", "evidence-gap-contribution"]);
  assert.ok(result.files.every((file) => ["installed", "unchanged"].includes(file.status)));
  assert.match(
    await readFile(resolve(projectRoot, "components/presentation/blocks.tsx"), "utf8"),
    /EvidenceGapContributionSlide/u,
  );

  const unchanged = await installFromRegistry(registryPath, "evidence-gap-contribution", { projectRoot });
  assert.ok(unchanged.files.every((file) => file.status === "unchanged"));

  await installFromRegistry(registryPath, "zinc-theme", { projectRoot });
  assert.match(
    await readFile(resolve(projectRoot, "themes/zinc.ts"), "utf8"),
    /export const zincTheme/u,
    "a theme is copied into themes/ as source the project owns",
  );
  await writeFile(resolve(projectRoot, "themes/zinc.ts"), "changed\n", "utf8");
  await assert.rejects(
    () => installFromRegistry(registryPath, "zinc-theme", { projectRoot }),
    /Refusing to overwrite/iu,
  );
});

test("registry validation rejects a target that escapes the project root", () => {
  assert.throws(
    () =>
      validateRegistryItem({
        schemaVersion: 1,
        name: "unsafe",
        title: "Unsafe",
        description: "Unsafe test item",
        type: "registry:lib",
        files: [{ path: "a.ts", target: "../outside.ts", type: "registry:lib" }],
      }),
    /stay inside the project root/iu,
  );
});

test("registry installation validates the full plan before writing any file", async () => {
  const source = await mkdtemp(resolve(tmpdir(), "pptx-ui-registry-source-"));
  const projectRoot = await mkdtemp(resolve(tmpdir(), "pptx-ui-registry-target-"));
  await writeFile(resolve(source, "first.ts"), "first\n", "utf8");
  await writeFile(resolve(source, "second.ts"), "second\n", "utf8");
  await writeFile(
    resolve(source, "item.json"),
    JSON.stringify({
      schemaVersion: 1,
      name: "transaction",
      title: "Transaction",
      description: "Transaction",
      type: "registry:lib",
      files: [
        { path: "first.ts", target: "generated/first.ts", type: "registry:lib" },
        { path: "second.ts", target: "generated/second.ts", type: "registry:lib" },
      ],
    }),
    "utf8",
  );
  await writeFile(
    resolve(source, "registry.json"),
    JSON.stringify({
      schemaVersion: 1,
      name: "test",
      items: [{ name: "transaction", path: "item.json" }],
    }),
    "utf8",
  );
  await mkdir(resolve(projectRoot, "generated"), { recursive: true });
  await writeFile(resolve(projectRoot, "generated", "second.ts"), "consumer-owned\n", "utf8");

  await assert.rejects(
    () => installFromRegistry(resolve(source, "registry.json"), "transaction", { projectRoot }),
    /Refusing to overwrite/u,
  );
  await assert.rejects(() => readFile(resolve(projectRoot, "generated", "first.ts")), /ENOENT/u);
  assert.equal(await readFile(resolve(projectRoot, "generated", "second.ts"), "utf8"), "consumer-owned\n");
});

test("registry rejects cross-origin and file URL references from remote indexes", async () => {
  const originalFetch = globalThis.fetch;
  const projectRoot = await mkdtemp(resolve(tmpdir(), "pptx-ui-registry-remote-"));
  globalThis.fetch = async (input) => {
    const url = String(input);
    if (url === "https://trusted.test/registry.json") {
      return new Response(
        JSON.stringify({
          schemaVersion: 1,
          name: "remote",
          items: [{ name: "unsafe", path: "https://evil.test/item.json" }],
        }),
        { status: 200, headers: { "content-type": "application/json" } },
      );
    }
    throw new Error(`unexpected fetch ${url}`);
  };
  try {
    await assert.rejects(
      () => installFromRegistry("https://trusted.test/registry.json", "unsafe", { projectRoot }),
      /must stay on https:\/\/trusted\.test/u,
    );
  } finally {
    globalThis.fetch = originalFetch;
  }
});

test("registry refuses targets reached through symlinks", async () => {
  const source = await mkdtemp(resolve(tmpdir(), "pptx-ui-registry-source-"));
  const projectRoot = await mkdtemp(resolve(tmpdir(), "pptx-ui-registry-target-"));
  const outside = await mkdtemp(resolve(tmpdir(), "pptx-ui-registry-outside-"));
  await writeFile(resolve(source, "value.ts"), "value\n", "utf8");
  await writeFile(
    resolve(source, "item.json"),
    JSON.stringify({
      schemaVersion: 1,
      name: "symlink",
      title: "Symlink",
      description: "Symlink",
      type: "registry:lib",
      files: [{ path: "value.ts", target: "linked/value.ts", type: "registry:lib" }],
    }),
    "utf8",
  );
  await writeFile(
    resolve(source, "registry.json"),
    JSON.stringify({ schemaVersion: 1, name: "test", items: [{ name: "symlink", path: "item.json" }] }),
    "utf8",
  );
  await symlink(outside, resolve(projectRoot, "linked"));
  await assert.rejects(
    () => installFromRegistry(resolve(source, "registry.json"), "symlink", { projectRoot }),
    /escapes project root/u,
  );
});

test("React adapter evaluates pure components into the same semantic tree", () => {
  function Title({ children }) {
    return { type: Text, props: { id: "react-title", role: "title", children } };
  }
  const reactTree = {
    type: Deck,
    props: {
      id: "react-deck",
      children: {
        type: Slide,
        props: {
          id: "react-slide",
          children: {
            type: Box,
            props: {
              id: "react-content",
              children: { type: Title, props: { children: "Created through React" } },
            },
          },
        },
      },
    },
  };
  const raw = renderReactTree(reactTree);
  const normalized = normalizeDeck(raw);
  assert.equal(normalized.id, "react-deck");
  assert.equal(normalized.slides[0].nodes[0].children[0].id, "react-title");
  assert.equal(normalized.slides[0].nodes[0].children[0].text, "Created through React");
});
