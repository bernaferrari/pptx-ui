# Plan 021: Reconcile capabilities, documentation, and release evidence

> **Executor instructions**: This is the final audit-remediation gate. Describe
> only behavior proven by completed plans and commands. Do not publish packages
> or a site without separate operator authorization.
>
> **Drift check (run first)**:
> `shasum -a 256 README.md docs/ROADMAP.md docs/FIRST_TWO_WEEKS.md docs/SEMANTIC_DIRECT_MANIPULATION.md docs/STUDIO_CAPABILITIES.md scripts/check-docs.mjs plans/README.md`
> Planned hashes include README
> `c3d6d65ff311c597a2a5fb6f400fffd4640900a689be372d84717b3a3d4abbcf`,
> roadmap
> `4c1ad6d2af10759331370ef1ed0cc5c21c871fed8d391f70870f20d1a8e79030`,
> direct-manipulation doc
> `3ab2d8ab78312f3c6e720be30955c321d7f2cc98f98a016c7cfe5fade707d439`,
> and docs checker
> `b4d762dde088a4dde5f1394527d05cdac239f4dd9400002350c15b873418b767`.
> Prerequisite plans legitimately change claims; compare their done criteria
> rather than treating those changes as drift.

## Status

- **Priority**: P1
- **Effort**: M
- **Risk**: LOW
- **Depends on**: 011, 012, 013, 014, 015, 016, 017, 018, 019, 020
- **Category**: docs, dx, tests
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

The documentation gate currently fails on 54 prefixed local links, while the
README/roadmap simultaneously understate shipped features and overstate preview
confidence. Plan 010 is marked done, but the present snapshot cannot pass the
first release gate. One capability source of truth and fresh evidence are needed
before the alpha can make a credible React Email-style promise.

## Current state

- `scripts/check-docs.mjs:18-33` checks every Markdown link.
- `docs/SEMANTIC_DIRECT_MANIPULATION.md` contains many obsolete
  `pptx-ui-alpha-v2/` link targets.
- `README.md:388` says hooks/context are absent although the React adapter tests
  them; roadmap sections list native tables/charts, MCP, source maps, and the
  template bridge as future despite shipped packages/tests.
- `docs/FIRST_TWO_WEEKS.md` is a delivery log but lacks a prominent frozen-date
  warning and now reads like current capability documentation.
- `scripts/release-studio-alpha.mjs` already sequences docs, compiler/visual,
  dependency, Studio unit/E2E, smoke, benchmark, and package gates.

## Commands you will need

| Purpose          | Command                                                                                  | Expected on success                 |
| ---------------- | ---------------------------------------------------------------------------------------- | ----------------------------------- |
| Docs             | `npm run docs:check`                                                                     | exit 0; no broken/prohibited claims |
| Source/tests     | `pnpm exec tsc -b --pretty false --noEmit && env -u PPTX_UI_SCRATCH npm test`            | all pass                            |
| Studio           | `pnpm --dir website typecheck && pnpm --dir website test && pnpm --dir website test:e2e` | all pass                            |
| Release evidence | `npm run release:check`                                                                  | exit 0; fresh evidence JSON written |

## Scope

**In scope**: README, roadmap, historical/capability/compatibility docs, broken
links, docs/capability check scripts, plan index status/dependencies, changelog
only if current behavior changed, and generated ignored release evidence.

**Out of scope**: new compiler features, arbitrary PPTX claims, publication,
hand-editing PPTX artifacts, or marking a prerequisite done without its gates.

## Steps

### Step 1: Repair the documentation gate

Remove obsolete repository prefixes from local links in
`SEMANTIC_DIRECT_MANIPULATION.md`; verify every target resolves relative to the
document. Search all docs for stale copied workspace prefixes and absolute local
paths. Run `docs:check` until it passes without excluding the document.

### Step 2: Establish one capability ledger

Make `docs/STUDIO_CAPABILITIES.md` or a new focused capability document the
authoritative current ledger. For each primitive/authoring/runtime/import/viewer
feature record: shipped status, package/command, proof test, compatibility tier,
and known limits. Link README and roadmap to it instead of duplicating large
status lists. A check script should fail on specifically prohibited stale claims
and missing ledger links, while avoiding brittle prose snapshots.

### Step 3: Reconcile current and historical documents

Update README's React, Yoga, tables/charts, preview-conformance, source-location,
and package status to match plans 011-020. Move shipped roadmap entries into a
dated Delivered section; retain genuinely future viewer CI, multi-file bundling,
registry hosting, and unsupported arbitrary import. Mark FIRST_TWO_WEEKS as a
frozen historical delivery record with a prominent current-ledger link rather
than silently rewriting history.

### Step 4: Reconcile plan and release status

Keep plans 001-010 as historical completed work, add a note that audit
remediation is tracked in 011-021, and ensure every prerequisite row reflects its
actual result. Do not mark 021 done while any dependency is TODO/BLOCKED.

### Step 5: Produce fresh release evidence

Run docs, source/tests, Studio unit/E2E, then `npm run release:check`. Inspect the
content-free evidence JSON for `ok: true` and every named gate. Record current
proprietary viewers as unverified unless the command actually automated them.
Do not publish.

## Done criteria

- [ ] `npm run docs:check` passes with all Markdown documents included.
- [ ] One current capability ledger links behavior to proof and limitations.
- [ ] README and roadmap contain no known stale shipped/future claims.
- [ ] Historical docs are clearly dated and point to current truth.
- [ ] All plans 011-020 are DONE or 021 remains blocked with the exact dependency.
- [ ] `npm run release:check` exits 0 and writes fresh `ok: true` evidence.
- [ ] No proprietary viewer is claimed without real automated evidence.
- [ ] Plan 021 is marked `DONE` only after all items above pass.

## STOP conditions

Stop if any prerequisite plan is incomplete, a release gate is red, a claim
cannot be tied to code/test evidence, or publication would occur without explicit
authorization. Record the exact blocked gate instead of weakening it.

## Maintenance notes

Treat the capability ledger as the release source of truth. Feature changes must
update implementation, proof, ledger, and roadmap status together.
