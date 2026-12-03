import { readFile } from "node:fs/promises";

const guideFiles = {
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
export function readGuide(topic: GuideTopic = "index"): Promise<string> {
  if (!isGuideTopic(topic)) throw new Error(`Unknown guide topic. Choose ${guideTopics.join(", ")}.`);
  return readFile(new URL(`../docs/${guideFiles[topic]}`, import.meta.url), "utf8");
}
