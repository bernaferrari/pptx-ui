# Contributing

PPTX UI is in alpha. Changes to the compiler, slide components and experimental Studio share the semantic deck and export contracts in [AGENTS.md](AGENTS.md).

## Setup

Preferred:

```bash
pnpm install --frozen-lockfile
pnpm verify
```

Offline environment, with dependencies already in the store:

```bash
pnpm bootstrap:local
pnpm verify
```

## Quality gate

Every change must preserve:

```bash
pnpm build
pnpm test
pnpm example
```

TypeScript scripts and integration tests run directly on Node 24.15+ and are checked by `pnpm typecheck:tools` during verification. The JavaScript entry points in the published packages include the CLI launchers and the plain JavaScript export example.

Changes to rendering should also regenerate the sample PPTX, convert it to PDF through LibreOffice and inspect the slide montage. Changes to text layout should rerun `pnpm viewers:gallery` on a host with Keynote, PowerPoint or LibreOffice and compare the drift numbers with [VIEWER_VALIDATION.md](docs/VIEWER_VALIDATION.md).

Changes to Tailwind utilities should run `pnpm docs:tailwind` and commit the regenerated [utility reference](docs/TAILWIND_REFERENCE.md).

## Changesets

Every pull request that changes a published package adds a changeset:

```bash
pnpm changeset
```

The six public packages version together. Below `1.0`, a breaking change is a
`minor` bump and everything else is a `patch`. Merging to `main` opens a
"Version packages" pull request; merging that one publishes to npm. See
[.changeset/README.md](.changeset/README.md).

## API changes

Every subpath export has a stability tier in [api/stability.json](api/stability.json)
(`stable`, `experimental` or `internal`, see
[ADR 0025](docs/decisions/0025-api-tiers-and-reports.md)). After changing an export, signature or type, run

```bash
pnpm build
pnpm api:report
```

Review the name reports and the stable declarations under `api/` before committing. `pnpm test` fails when a report is stale or a
new subpath has no tier. Changing a `stable` name needs a changeset that says
what users must change.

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
