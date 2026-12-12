import { readFileSync } from "node:fs";
import type { RegistryIndex, RegistryItem } from "@pptx-ui/cli/registry";

// Both the site and the starter archives use the same files as the bundled CLI.
const registry = new URL("../../registry/registry.json", import.meta.url);
const index: RegistryIndex = JSON.parse(readFileSync(registry, "utf8"));
export const templates = index.items
  .filter(({ name }) => name.endsWith("-template"))
  .map(({ name, path }) => {
    const item: RegistryItem = JSON.parse(readFileSync(new URL(path, registry), "utf8"));
    const { collection, group } = item.metadata ?? {};
    if (typeof collection !== "string" || typeof group !== "string")
      throw new Error(`Missing collection or group in ${name}`);
    const slug = name.slice(0, -"-template".length);
    return { slug, deck: slug + "-deck", name, collection, group, title: item.title, description: item.description };
  });
