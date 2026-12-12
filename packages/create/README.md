# create-pptx-ui

Scaffold ready-to-edit PPTX UI deck projects.

## Usage

```sh
# Standalone scaffold (after publication, uses the installed release)
npm create pptx-ui my-deck

# Inside the pptx-ui workspace (writes workspace:* versions)
pnpm exec pptx-ui init --list
pnpm exec pptx-ui init examples/my-deck --template swiss
```

Both CLIs accept `--list` and `--template <name>`. Without a template you get a two-slide starter. Use `npm run dev` for live preview, `npm run check` for TypeScript and slide diagnostics, and `npm run build` for PowerPoint. Inside the checkout use pnpm.

Both commands generate `package.json`, `deck.tsx`, `tsconfig.json`, `.gitignore`, a `README.md`, and an `AGENTS.md` pointing to the installed guides in the target directory. Existing agent instructions are preserved even with `--force`.

## Library API

```ts
import { scaffoldDeckProject } from "create-pptx-ui";

const result = await scaffoldDeckProject({
  name: "my-deck",
  directory: "my-deck",
  workspace: true, // write workspace:* dependency versions
  template: "swiss",
  force: false,
});

console.log(result.nextSteps);
result.files; // absolute paths of every created file
```

> Note: PPTX UI packages are not yet published to npm — npm publishing lands in ROADMAP 0.1. From the checkout root, build the packages, then run `pnpm exec pptx-ui init examples/my-deck`.
