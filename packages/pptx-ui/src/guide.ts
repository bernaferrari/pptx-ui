import { readFile } from "node:fs/promises";

const guideFiles = {
  components: null,
  index: "llms.txt",
  authoring: "authoring.md",
  editing: "editing.md",
  theming: "theming.md",
  typography: "typography.md",
  example: "briefing.tsx",
  illustration: "illustration.tsx",
  capabilities: "renderer-conformance.v1.json",
} as const;

export type GuideTopic = keyof typeof guideFiles;
export const guideTopics = Object.freeze(Object.keys(guideFiles) as GuideTopic[]);

export function isGuideTopic(topic: unknown): topic is GuideTopic {
  return typeof topic === "string" && Object.hasOwn(guideFiles, topic);
}

/** Read the same offline reference used by the CLI and MCP server. */
export async function readGuide(topic: GuideTopic = "index", component?: string): Promise<string> {
  if (!isGuideTopic(topic)) throw new Error(`Unknown guide topic. Choose ${guideTopics.join(", ")}.`);
  if (topic === "components") {
    const { componentExamples, exampleDeckSource } = await import("./component-examples.js");
    const names = Object.keys(componentExamples).sort();
    if (component === undefined) {
      return [
        "Run pptx-ui guide components <name> for a complete TSX deck. Supply local files for image examples.",
        "",
        ...names.map((name) => name + "  " + componentExamples[name]![0]),
        "",
      ].join("\n");
    }
    const name = names.find((key) => key.toLowerCase() === component.trim().toLowerCase());
    if (!name) throw new Error(`Unknown component "${component}". Choose ${names.join(", ")}.`);
    return exampleDeckSource(componentExamples[name]![1], name);
  }
  if (component !== undefined) throw new Error("Use the components topic to request an example by name.");
  return readFile(new URL(`../docs/${guideFiles[topic]}`, import.meta.url), "utf8");
}

export { search, plan, component, listComponents, type AuthoringDetail } from "./authoring.js";
