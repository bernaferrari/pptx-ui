import { mkdir, readdir, readFile, writeFile } from "node:fs/promises";
import { basename, dirname, resolve } from "node:path";
import { scaffoldInstructions } from "./agents.js";
export {
  doctor,
  setupAgents,
  type AgentSetupOptions,
  type AgentSetupResult,
  type DoctorCheck,
  type DoctorResult,
} from "./agents.js";

export interface ScaffoldDeckProjectOptions {
  /** Project name written into the generated package.json. */
  readonly name: string;
  /** Directory that receives the scaffold; created when missing. */
  readonly directory: string;
  /** Overwrite existing files instead of refusing. */
  readonly force?: boolean;
  /** Write workspace:* dependency versions for in-repository scaffolding. */
  readonly workspace?: boolean;
  /** Bundled template name, e.g. "swiss". Omit for the two-slide starter. */
  readonly template?: string;
}

export interface ScaffoldResult {
  /** Absolute paths of every file written by this scaffold run. */
  readonly files: readonly string[];
  /** Ready-to-run commands for this project's package manager. */
  readonly nextSteps: string;
}

interface Starter {
  description: string;
  source: string;
}

async function starters(): Promise<Record<string, Starter>> {
  return JSON.parse(await readFile(new URL("./starters.json", import.meta.url), "utf8"));
}

export async function templateCatalog(): Promise<{ name: string; description: string }[]> {
  return Object.entries(await starters()).map(([name, { description }]) => ({ name, description }));
}

function templateName(name: string): string {
  return name
    .trim()
    .toLowerCase()
    .replace(/-template$/u, "");
}

export async function templateSource(name: string): Promise<string> {
  const key = templateName(name);
  const choices = await starters();
  if (!Object.hasOwn(choices, key))
    throw new Error(`Unknown template "${key}". Choose ${Object.keys(choices).join(", ")}.`);
  return choices[key]!.source;
}

export async function listTemplates(): Promise<string> {
  return (await templateCatalog()).map(({ name, description }) => name.padEnd(14) + description).join("\n");
}

const PPTX_UI_DEPENDENCIES = ["@pptx-ui/cli", "pptx-ui"] as const;

function deckSource(name: string): string {
  const deckId =
    name
      .replace(/[^a-zA-Z0-9]+/gu, "-")
      .replace(/^-+|-+$/gu, "")
      .toLowerCase() || "deck";
  // The raw project name is interpolated into generated TSX. A JSX
  // expression container {"..."} carries a JSON string literal verbatim:
  // TSX string escapes are not processed there, so backslashes and quotes
  // in the name can neither terminate the attribute nor inject markup.
  const safeName = JSON.stringify(name);
  return `import {
  Column, Deck, Eyebrow, Footnote, Inset, Kpi, Paragraph, Shape, Slide, Split, Text,
} from "pptx-ui";

// Replace the sample visits with your own weekly counts.
const visits = [64, 72, 69, 85, 93, 108];
const ink = "#172348";
const cream = "#FFF5D9";
const gold = "#FFD066";

export const deck = (
  <Deck id="${deckId}" title={${safeName}} layout="wide">
    <Slide id="title-slide" background={ink} style={{ padding: 64, justifyContent: "center" }}>
      <Split id="cover" ratio="60:40" gap={40} style={{ alignItems: "center" }}>
        <Column id="title-column" style={{ gap: 16 }}>
          <Eyebrow id="title-label" style={{ color: gold, fontSize: 14 }}>RIVER LIBRARY</Eyebrow>
          <Text id="title-headline" role="title" style={{ color: cream, fontSize: 68 }}>
            After hours
          </Text>
          <Paragraph id="title-subline" style={{ color: cream, fontSize: 22 }}>
            Six weeks of late nights in the reading room.
          </Paragraph>
        </Column>
        <Column id="books" style={{ gap: 8, alignItems: "center" }}>
          <Shape id="moon" kind="ellipse" fill={gold} style={{ width: 164, height: 164 }} />
          <Shape id="book-one" fill={cream} style={{ width: 220, height: 34 }} />
          <Shape id="book-two" fill="#FF8768" style={{ width: 292, height: 46 }} />
          <Shape id="book-three" fill="#94B7FF" style={{ width: 254, height: 28 }} />
        </Column>
      </Split>
    </Slide>

    <Slide id="content-slide" background={cream} style={{ padding: 64, justifyContent: "center" }}>
      <Split id="content-row" ratio="55:45" gap={48} style={{ alignItems: "center" }}>
        <Column id="overview-column" style={{ gap: 18 }}>
          <Text id="overview-heading" role="title" style={{ color: ink, fontSize: 42 }}>
            A place to study after work
          </Text>
          <Paragraph id="overview-body" style={{ color: ink, fontSize: 20 }}>
            We stayed open until 9 pm on Tuesdays. By week six, we needed a second room.
          </Paragraph>
          <Footnote id="source">Sample data from a fictional library.</Footnote>
        </Column>
        <Inset id="aside-column" padding={36} style={{ backgroundColor: "#FFFFFF" }}>
          <Kpi id="overview-metric" label="Evening visits in week six" value={visits[visits.length - 1]} trend={visits} />
        </Inset>
      </Split>
    </Slide>
  </Deck>
);
`;
}

function tsconfigSource(): string {
  return `{
  "compilerOptions": {
    "target": "ES2022",
    "module": "NodeNext",
    "moduleResolution": "NodeNext",
    "jsx": "react-jsx",
    "strict": true,
    "skipLibCheck": true,
    "noEmit": true
  },
  "include": [
    "**/*.tsx"
  ]
}
`;
}

async function packageJsonSource(name: string, workspace: boolean): Promise<string> {
  const { version: release } = JSON.parse(await readFile(new URL("../package.json", import.meta.url), "utf8")) as {
    version: string;
  };
  const version = workspace ? "workspace:*" : `^${release}`;
  const dependencies = [
    ...PPTX_UI_DEPENDENCIES.map((dependency) => `    "${dependency}": "${version}"`),
    `    "react": "^19.3.1"`,
    `    "react-dom": "^19.3.1"`,
  ].join(",\n");
  return `{
  "name": ${JSON.stringify(name)},
  "version": "0.0.0",
  "private": true,
  "engines": {
    "node": ">=22.15"
  },
  "type": "module",
  "scripts": {
    "build": "pptx-ui build deck.tsx --out dist",
    "dev": "pptx-ui dev deck.tsx",
    "preview": "pptx-ui preview deck.tsx",
    "lint": "pptx-ui lint deck.tsx",
    "check": "tsc --noEmit && pptx-ui lint deck.tsx",
    "typecheck": "tsc --noEmit"
  },
  "dependencies": {
${dependencies}
  },
  "devDependencies": {
    "@types/react": "^19.3.3",
    "typescript": "^7.0.2"
  }
}
`;
}

function readmeSource(name: string, workspace: boolean, template?: string): string {
  const manager = workspace ? "pnpm" : "npm";
  const installNote = workspace
    ? "Run these commands from this deck’s directory. pnpm links the local PPTX UI packages declared with `workspace:*`."
    : "This project uses versioned PPTX UI packages. Until the alpha is on your package registry, start from the PPTX UI checkout and scaffold under `examples/`.";
  return `# ${name}

Edit \`deck.tsx\` to change your presentation. Use Node.js 22.15 or newer.

## Install and preview

${installNote}

\`\`\`sh
${manager} install
${manager} run preview
\`\`\`

Open the local URL printed by the preview server. The browser refreshes when you save the source.

## Try an edit

${template ? "Open the " + template + " template in `deck.tsx`. Edit a headline, save, and check the live preview. Keep existing IDs so edits and diagnostics still point to the same objects." : `Change the headline in \`title-headline\` and the six weekly counts in \`visits\`. The last number drives the displayed value, and all six shape the trend line. Change the second \`Split\` ratio from \`55:45\` to \`50:50\` to give both sides equal space.`}

Run \`${manager} run check\` for TypeScript and slide diagnostics. Use \`${manager} run dev\` to start the preview again.

## Export

\`\`\`sh
${manager} run typecheck
${manager} run build
\`\`\`

Open \`dist/deck.pptx\` in your presentation app. The HTML preview shares compiled geometry with the PPTX output, but PowerPoint rendering may differ.

## Authoring and edits

Run \`${manager === "pnpm" ? "pnpm exec" : "npm exec --"} pptx-ui doctor\` to check this project. Use \`pptx-ui setup --agents --skill\` through the same local CLI to add or update the project instructions and skill. Use \`--dry-run\` to preview changes.

Run \`${manager === "pnpm" ? "pnpm exec" : "npm exec --"} pptx-ui guide\` for the guide shipped with this installation. The editing topic shows how to change one value by ID and undo the change.
`;
}

// The source checkout includes examples/* and packages/* as workspace members.
async function isLocalPackageDirectory(directory: string): Promise<boolean> {
  const parent = dirname(directory);
  if (!["examples", "packages"].includes(basename(parent))) return false;
  try {
    const manifest = JSON.parse(await readFile(resolve(parent, "..", "package.json"), "utf8"));
    return (
      manifest.name === "pptx-ui-monorepo" &&
      Array.isArray(manifest.workspaces) &&
      manifest.workspaces.includes(`${basename(parent)}/*`)
    );
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") return false;
    throw error;
  }
}

export async function scaffoldDeckProject(options: ScaffoldDeckProjectOptions): Promise<ScaffoldResult> {
  const root = resolve(options.directory);
  const workspace = options.workspace ?? (await isLocalPackageDirectory(root));
  const template = options.template === undefined ? undefined : templateName(options.template);
  const source = options.template === undefined ? deckSource(options.name) : await templateSource(options.template);
  const files: Array<[string, string]> = [
    [resolve(root, "package.json"), await packageJsonSource(options.name, workspace)],
    [resolve(root, "deck.tsx"), source],
    [resolve(root, "tsconfig.json"), tsconfigSource()],
    [resolve(root, ".gitignore"), "dist/\nnode_modules/\n"],
    [resolve(root, "README.md"), readmeSource(options.name, workspace, template)],
  ];

  if (!options.force) {
    const existing = await readdir(root).catch(() => []);
    for (const entry of existing) {
      if (files.some(([path]) => path === resolve(root, entry))) {
        throw new Error(`Refusing to overwrite existing file ${entry}. Pass --force to overwrite.`);
      }
    }
  }

  await mkdir(root, { recursive: true });
  for (const [path, content] of files) {
    await mkdir(dirname(path), { recursive: true });
    await writeFile(path, content, "utf8");
  }
  const written = files.map(([path]) => path);
  const instructions = resolve(root, "AGENTS.md");
  try {
    await writeFile(instructions, await scaffoldInstructions(workspace), { flag: "wx" });
    written.push(instructions);
  } catch (error) {
    // Existing project instructions can describe additional decks and workflows.
    if ((error as NodeJS.ErrnoException).code !== "EEXIST") throw error;
  }
  const manager = workspace ? "pnpm" : "npm";
  const cd = root === process.cwd() ? "" : `cd '${root.replaceAll("'", "'\\''")}'\n`;
  const nextSteps = `\n${cd}${manager} install\n${manager} run dev\n\nEdit deck.tsx and save to refresh. Run ${manager} run check to validate and ${manager} run build to export dist/deck.pptx.`;
  return { files: written, nextSteps };
}
