import { mkdir, readdir, readFile, writeFile } from "node:fs/promises";
import { basename, dirname, resolve } from "node:path";

export interface ScaffoldDeckProjectOptions {
  /** Project name written into the generated package.json. */
  readonly name: string;
  /** Directory that receives the scaffold; created when missing. */
  readonly directory: string;
  /** Overwrite existing files instead of refusing. */
  readonly force?: boolean;
  /** Write workspace:* dependency versions for in-repository scaffolding. */
  readonly workspace?: boolean;
}

export interface ScaffoldResult {
  /** Absolute paths of every file written by this scaffold run. */
  readonly files: readonly string[];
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
  return `import { Column, Deck, MetricCard, Row, Slide, Text } from "pptx-ui";

export const deck = (
  <Deck id="${deckId}" title={${safeName}} layout="wide">
    <Slide id="title-slide" title="Title">
      <Column id="title-column" style={{ height: "100%", justifyContent: "center", padding: 64 }}>
        <Text id="title-headline" role="title">
          {${safeName}}
        </Text>
        <Text id="title-subline" role="body">
          Built with PPTX UI — edit this deck and rebuild.
        </Text>
      </Column>
    </Slide>
    <Slide id="content-slide" title="Overview">
      <Row id="content-row" style={{ gap: 24, padding: 48, flexGrow: 1 }}>
        <Column id="overview-column" style={{ flexBasis: "60%", rowGap: 12 }}>
          <Text id="overview-heading" role="heading">
            Overview
          </Text>
          <Text id="overview-body" role="body">
            Replace this copy with your own content.
          </Text>
        </Column>
        <Column id="aside-column" style={{ flexBasis: "40%", rowGap: 12 }}>
          <MetricCard
            id="overview-metric"
            value="100%"
            label="native and editable"
            detail="Every meaningful node carries a stable explicit id."
          />
        </Column>
      </Row>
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

function packageJsonSource(name: string, workspace: boolean): string {
  const version = workspace ? "workspace:*" : "^0.0.0-alpha.3";
  const dependencies = [
    ...PPTX_UI_DEPENDENCIES.map((dependency) => `    "${dependency}": "${version}"`),
    `    "react": "^19.3.1"`,
    `    "react-dom": "^19.3.1"`,
  ].join(",\n");
  return `{
  "name": ${JSON.stringify(name)},
  "version": "0.0.0-alpha.3",
  "private": true,
  "engines": {
    "node": "^24.15.0 || >=26"
  },
  "type": "module",
  "scripts": {
    "build": "pptx-ui build deck.tsx --out dist",
    "preview": "pptx-ui preview deck.tsx",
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

function readmeSource(name: string, workspace: boolean): string {
  const manager = workspace ? "pnpm" : "npm";
  const installNote = workspace
    ? "Run these commands from this deck’s directory. pnpm links the local PPTX UI packages declared with `workspace:*`."
    : "This project uses versioned PPTX UI packages. Until the alpha is on your package registry, start from the PPTX UI checkout and scaffold under `examples/`.";
  return `# ${name}

Edit \`deck.tsx\` to change your presentation. Use Node.js 24.15+ (24.x) or 26+.

## Install and preview

${installNote}

\`\`\`sh
${manager} install
${manager} run preview
\`\`\`

Open the local URL printed by the preview server. The browser refreshes when you save the source.

## Export

\`\`\`sh
${manager} run typecheck
${manager} run build
\`\`\`

Open \`dist/deck.pptx\` in your presentation app. The HTML preview shares compiled geometry with the PPTX output, but PowerPoint rendering may differ.

## Authoring and edits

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
  const files: Array<[string, string]> = [
    [resolve(root, "package.json"), packageJsonSource(options.name, workspace)],
    [resolve(root, "deck.tsx"), deckSource(options.name)],
    [resolve(root, "tsconfig.json"), tsconfigSource()],
    [resolve(root, ".gitignore"), "dist/\n"],
    [resolve(root, "README.md"), readmeSource(options.name, workspace)],
  ];

  if (!options.force) {
    const existing = await readdir(root).catch(() => []);
    for (const entry of existing) {
      if (files.some(([path]) => path === resolve(root, entry))) {
        throw new Error(`Refusing to overwrite existing file ${entry}. Pass force to overwrite.`);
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
  const template = await readFile(new URL("../templates/AGENTS.md", import.meta.url), "utf8");
  try {
    await writeFile(instructions, template, { flag: "wx" });
    written.push(instructions);
  } catch (error) {
    // Existing project instructions can describe additional decks and workflows.
    if ((error as NodeJS.ErrnoException).code !== "EEXIST") throw error;
  }
  return { files: written };
}
