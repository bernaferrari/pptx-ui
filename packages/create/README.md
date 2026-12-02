# @pptx-ui/create

Scaffold ready-to-edit PPTX UI deck projects.

## Usage

```sh
# Standalone scaffold (once the package is published; writes ^0.0.0-alpha.3 dependency versions)
npx --yes @pptx-ui/create my-deck

# Inside the pptx-ui workspace (writes workspace:* versions)
pnpm exec pptx-ui init examples/my-deck
```

Both commands generate `package.json`, `deck.tsx`, `tsconfig.json`, `.gitignore`, a `README.md`, and an `AGENTS.md` pointing to the installed guides in the target directory. Existing agent instructions are preserved even with `--force`.

## Library API

```ts
import { scaffoldDeckProject } from "@pptx-ui/create";

const result = await scaffoldDeckProject({
  name: "my-deck",
  directory: "my-deck",
  workspace: true, // write workspace:* dependency versions
  force: false,
});

result.files; // absolute paths of every created file
```

> Note: PPTX UI packages are not yet published to npm — npm publishing lands in ROADMAP 0.1. From the checkout root, build the packages, then run `pnpm exec pptx-ui init examples/my-deck`.
