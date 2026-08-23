import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, readFile, writeFile } from "node:fs/promises";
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
  assert.deepEqual(result.items, ["base-primitives", "research-theme", "evidence-gap-contribution"]);
  assert.ok(result.files.every((file) => ["installed", "unchanged"].includes(file.status)));
  assert.match(await readFile(resolve(projectRoot, "components/presentation/blocks.tsx"), "utf8"), /EvidenceGapContributionSlide/u);

  const unchanged = await installFromRegistry(registryPath, "evidence-gap-contribution", { projectRoot });
  assert.ok(unchanged.files.every((file) => file.status === "unchanged"));

  await writeFile(resolve(projectRoot, "components/presentation/themes.ts"), "changed\n", "utf8");
  await assert.rejects(
    () => installFromRegistry(registryPath, "research-theme", { projectRoot }),
    /Refusing to overwrite/iu,
  );
});

test("registry validation rejects a target that escapes the project root", () => {
  assert.throws(() => validateRegistryItem({
    schemaVersion: 1,
    name: "unsafe",
    title: "Unsafe",
    description: "Unsafe test item",
    type: "registry:lib",
    files: [{ path: "a.ts", target: "../outside.ts", type: "registry:lib" }],
  }), /stay inside the project root/iu);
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
