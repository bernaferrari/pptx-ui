# Plan 015: Make the required verification gate portable

> **Executor instructions**: Fix test evidence locations without weakening or
> skipping viewer, MCP, or Yoga assertions. Update the index after a clean run
> with `PPTX_UI_SCRATCH` unset.
>
> **Drift check (run first)**:
> `shasum -a 256 tests/mcp.test.mjs tests/viewer-matrix.test.mjs tests/yoga-flex.test.mjs package.json`
> Planned hashes: `mcp.test.mjs`
> `5eba55cc9c614842ed15654e7dcc24050747f368ef9a1988f2ef0d2dd47aec4a`,
> `viewer-matrix.test.mjs`
> `ceeb3080ed7918bec7f70996e0e638451bfdb3c73a4ed66df97b61c9ad1aa313`,
> `yoga-flex.test.mjs`
> `742f835dedb21105f794513e653607816dbe3a98b312d61eefb6c5e8ceb1fdec`.

## Status

- **Priority**: P0
- **Effort**: S
- **Risk**: LOW
- **Depends on**: 014
- **Category**: tests, dx
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

Three required tests default to absolute scratch paths captured from previous
agent sessions. On a clean machine, `npm test` fails with `ENOENT` after 120
passing tests, so `npm run verify` cannot establish a trustworthy baseline. With
a valid override all 122 tests pass; the product behavior is healthy and only
the evidence plumbing is broken.

## Current state

- `tests/mcp.test.mjs:13-14`, `viewer-matrix.test.mjs:10-11`, and
  `yoga-flex.test.mjs:13-14` contain `/var/folders/.../grok-goal...` fallbacks.
- Tests use `mkdtemp(tmpdir())` elsewhere; that is the repository exemplar.
- Evidence files are test diagnostics, not committed artifacts. An explicit
  `PPTX_UI_SCRATCH` remains useful when a release operator wants retention.

## Commands you will need

| Purpose         | Command                                                                | Expected on success                   |
| --------------- | ---------------------------------------------------------------------- | ------------------------------------- |
| Clean-env tests | `env -u PPTX_UI_SCRATCH npm test`                                      | 122+ tests pass                       |
| Override tests  | `PPTX_UI_SCRATCH="$(mktemp -d /tmp/pptx-ui-evidence.XXXXXX)" npm test` | pass; evidence written under override |
| Full gate       | `env -u PPTX_UI_SCRATCH npm run verify`                                | exit 0                                |

## Scope

**In scope**: the three named test files and an optional new
`tests/helpers/scratch.mjs` private helper.

**Out of scope**: removing viewer probes, suppressing filesystem errors, writing
test evidence into the repository, or changing production temp-directory logic.

## Steps

### Step 1: Add one portable scratch helper

Create a test-only helper that uses a supplied override after validating/creating
it, otherwise creates a unique directory under `tmpdir()`. Return an absolute
path. Keep cleanup behavior explicit: ordinary ephemeral runs may clean up;
operator-supplied directories retain evidence.

### Step 2: Remove every captured path

Replace all three hardcoded fallbacks with the helper. Search the whole test and
script tree for `/var/folders`, `grok-goal`, and `/implementer`; no executable
test fallback may remain.

**Verify**: `rg -n '/var/folders|grok-goal|/implementer' tests scripts` returns no
matches except intentionally quoted regression assertions, preferably none.

### Step 3: Prove both modes

Run the clean-env test command and explicit-override command. Confirm MCP and
viewer evidence exists in override mode, then run the full gate without the env
variable.

## Done criteria

- [ ] `npm test` passes with `PPTX_UI_SCRATCH` unset.
- [ ] Explicit scratch retention still works.
- [ ] No machine-specific scratch path remains.
- [ ] No test assertion was removed or skipped.
- [ ] Full gate passes and plan 015 is marked `DONE`.

## STOP conditions

Stop if a test requires a repository-local artifact for a documented release
contract; route that case through an explicit release command rather than
silently changing evidence retention.

## Maintenance notes

Test modules must allocate their own portable temporary state. Environment
overrides are optional output controls, never hidden prerequisites.
