# Plan 022 — Wire the verification gate into GitHub Actions CI

**Status:** DONE (2026-08-25)
**Written against commit:** `5560d5b` (2026-08-24)
**Category:** DX & tooling
**Effort:** S · **Risk of fix:** Low · **Confidence:** High

## Why this matters

The repo's single strongest asset is `npm run verify`: a portable, deterministic,
21-second gate (clean → bootstrap → `tsc -b` → 158 tests → example deck build)
that already encodes every architectural invariant — renderer conformance, ID
collision safety, layout determinism, text honesty. Today it runs only when a
developer remembers to run it. The repo has **no `.github/workflows/`** and no
other CI. Every future contribution lands unverified; the conformance matrix can
silently rot.

This is deliberately scoped as *gate on GitHub Actions*, not "add a full CI
platform." The gate already exists and is proven portable (plan 015 did that
work). This plan wires it up and nothing more.

## Current state

- Root `package.json` scripts (all verified working at HEAD):
  - `typecheck` → `tsc -b --pretty false`
  - `test` → `node --test tests/*.test.mjs`
  - `verify` → `npm run clean && npm run bootstrap:local && npm run build && npm test && npm run example`
  - `docs:check` → `node scripts/check-docs.mjs`
  - `security:audit` → `node scripts/audit-production.mjs`
- Package manager pinned: `"packageManager": "pnpm@10.33.0"` in root
  `package.json`; `engines` field present.
- No `.github/` directory exists.
- Two tests skip themselves when LibreOffice is unavailable
  (`tests/owned-pptx-roundtrip.test.mjs:288`, `tests/template-bridge.test.msh:234`)
  — expected and acceptable in CI; do not try to install LibreOffice in this plan.

## Constraints

- Repo rule (AGENTS.md): generated files must be reproducible from source; the
  workflow must not upload or hand-modify build artifacts as if they were source.
- Keep the workflow boring: one job, stock actions, no third-party actions beyond
  `actions/checkout` and `pnpm/action-setup`.
- Do NOT add caching layers, matrix builds, release jobs, or artifact uploads in
  this plan. Those are follow-ups once the gate is green.

## Steps

1. Create `.github/workflows/verify.yml`:

   ```yaml
   name: verify

   on:
     push:
       branches: [main]
     pull_request:

   jobs:
     verify:
       runs-on: ubuntu-latest
       timeout-minutes: 15
       steps:
         - uses: actions/checkout@v4
         - uses: pnpm/action-setup@v4
           # version is read from package.json packageManager field
         - uses: actions/setup-node@v4
           with:
             node-version: 22
             cache: pnpm
         - run: pnpm install --frozen-lockfile
         - run: pnpm verify
         - run: pnpm docs:check
         - run: pnpm security:audit
   ```

2. Confirm locally that each workflow step works with pnpm semantics:
   `pnpm install --frozen-lockfile` must succeed without altering
   `pnpm-lock.yaml`. If bootstrap (`scripts/link-local-deps.mjs`) writes inside
   the workspace during install, that is fine — but the step must exit 0.

3. Add a status badge for the workflow to the top of `README.md` (one line,
   next to the existing title paragraph).

## Out of scope

- Publishing packages, changesets, release automation (ROADMAP §0.1 owns that).
- LibreOffice or PowerPoint render workers (ROADMAP §0.2).
- Windows/macOS runner matrices — Node test suite is platform-neutral today;
  add a matrix only when a platform-specific failure actually appears.

## Done criteria

- [ ] `.github/workflows/verify.yml` exists and passes on a push to a scratch branch.
- [ ] `pnpm-lock.yaml` is unchanged after `pnpm install --frozen-lockfile`.
- [ ] Local equivalents all pass: `pnpm verify && pnpm docs:check && pnpm security:audit`.
- [ ] README shows a passing badge.

## Maintenance notes

- When ROADMAP §0.1 adds publishing, extend this workflow with a tagged-release
  job rather than creating a second workflow file.
- The two LibreOffice-gated skips will show as `# skipped 2` in test output;
  that is the expected CI baseline. If skips grow, investigate.

## Escape hatches

- If `bootstrap:local` fails under frozen lockfile in a clean environment, STOP
  and report — that means the gate is not actually portable and plan 015 has a
  gap; do not patch the workflow to paper over it.
- If any test is flaky in CI but green locally twice in a row, mark the test
  `t.skip` with an issue reference and report; never retry-loop in the workflow.
