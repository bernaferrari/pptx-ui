# create-pptx-ui

Create a PowerPoint project with a two-slide starter deck.

```sh
npm create pptx-ui my-deck
cd my-deck
npm install
npm run dev
```

Edit `deck.tsx` and save to refresh the preview. Run `npm run check` to validate the slides and `npm run build` to export `dist/deck.pptx`.

## Choose a template

```sh
npx create-pptx-ui@latest --list
npx create-pptx-ui@latest workshop --template swiss
```

The generator writes `package.json`, `deck.tsx`, `tsconfig.json`, `.gitignore`, a README and an `AGENTS.md` pointing to the installed guides. Existing agent instructions are preserved even with `--force`.

## Library API

```ts
import { scaffoldDeckProject } from "create-pptx-ui";

const result = await scaffoldDeckProject({
  name: "my-deck",
  directory: "my-deck",
  template: "swiss",
  force: false,
});

console.log(result.nextSteps);
result.files; // absolute paths of every created file
```
