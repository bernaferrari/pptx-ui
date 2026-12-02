# Contributing

PPTX UI is in alpha. Changes to the compiler, slide components and experimental Studio share the semantic deck and export contracts in [AGENTS.md](AGENTS.md).

## Setup

Preferred:

```bash
pnpm install --frozen-lockfile
pnpm verify
```

Offline artifact environment:

```bash
npm run bootstrap:local
npm run verify
```

## Quality gate

Every change must preserve:

```bash
pnpm build
pnpm test
pnpm example
```

TypeScript scripts and integration tests run directly on Node 24.15+ and are checked by `pnpm typecheck:tools` during verification. The JavaScript entry points in the published packages include the CLI launchers and the plain JavaScript export example.

Changes to rendering should also regenerate the sample PPTX, convert it to PDF through LibreOffice and inspect the slide montage.

## API changes

- Keep package boundaries narrow.
- Avoid public `any`.
- Add typed errors or diagnostics for unsupported behavior.
- Preserve source compatibility when practical.
- Add an ADR for architectural changes.
- Add a fixture for every layout or compatibility edge case.

## Components

A new reusable slide pattern should include:

- a meaningful semantic API;
- content budgets;
- theme-token usage;
- stable IDs for meaningful subregions;
- an example slide;
- a no-overflow regression test;
- compatibility notes.

## Dependencies

Do not add a dependency merely to save a few lines. New runtime dependencies need a documented reason, license review, bundle/runtime impact and an exit strategy behind an interface where appropriate.
