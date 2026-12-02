# Plan 020: Bound queued Studio work and terminate timed-out renders

> **Executor instructions**: Preserve loopback authentication, fixed artifact
> paths, and exact cleanup. Add admission bounds before introducing cancellation.
> Update the index only after saturation and timeout recovery tests pass.
>
> **Drift check (run first)**:
> `shasum -a 256 packages/cli/src/studio-server.ts packages/core/src/studio-protocol.ts tests/studio-server.test.mjs`
> Planned hashes: server
> `f0cf1c4927247cf0c4fb6522b6cbdff22fcbfb0c33f59f2c30580608516b6365`,
> protocol
> `0c611b7efc1d0bd9e098747ec0ed1008c7cf7df33a907ef13be5e51dfbe6c1ce`,
> tests
> `cca2a15fe7e3398f413cc4378bcb1ee262b38e6bca413ff819b7b1246713e0f5`.

## Status

- **Priority**: P1
- **Effort**: L
- **Risk**: HIGH
- **Depends on**: 014, 015, 016
- **Category**: security, performance
- **Planned at**: unversioned workspace snapshot, 2026-08-23

## Why this matters

Studio serializes compilation through one active job and an unbounded pending
array. Timeouts settle the HTTP result but do not stop the render, so one stuck
job blocks all later work while distinct authenticated document keys can retain
many pending DeckSpecs. A local compiler still needs availability boundaries
against accidental floods and malicious localhost clients that acquire access.

## Current state

- `packages/cli/src/studio-server.ts:558-560` defines one active job and an
  unbounded pending array.
- `studio-server.ts:620-642` marks a timeout but awaits
  `renderPresentationRun` to finish before pumping the next job.
- `studio-server.ts:698-717` deduplicates only matching document IDs; distinct
  IDs append indefinitely.
- Existing limits bound request bytes, node/slide counts, completed runs, and
  template sessions. Follow that typed `StudioServerLimits` pattern.
- ADR 0007 requires synchronous `POST /api/studio/runs`: `201` only after the
  complete fixed artifact set. Do not silently convert it to a queued API.

## Commands you will need

| Purpose           | Command                                                                                                      | Expected on success  |
| ----------------- | ------------------------------------------------------------------------------------------------------------ | -------------------- |
| Focused tests     | `node --test tests/studio-server.test.mjs tests/studio-protocol.test.mjs tests/studio-artifact-run.test.mjs` | all pass             |
| Studio unit tests | `pnpm --dir website test`                                                                                    | all pass             |
| Smoke/benchmark   | `npm run studio:smoke && npm run benchmark:studio`                                                           | exit 0; budgets pass |
| Full gate         | `npm run bootstrap:local && npm run verify`                                                                  | exit 0               |

## Scope

**In scope**: Studio server limits/job lifecycle, a private terminable render
worker under `packages/cli/src/`, protocol failure/status handling if required,
server tests, smoke and benchmark assertions.

**Out of scope**: hosted multi-tenant queues, changing the synchronous API into
polling, browser-controlled output paths, multiple concurrent native renderers,
or weakening input limits/authentication.

## Steps

### Step 1: Add admission-control limits

Extend `StudioServerLimits` with explicit `maxPendingJobs` and
`maxQueueWaitMs` defaults. Validate positive bounded values alongside existing
limits. Same-document replacement may stay in-place, but a new distinct job over
the cap must receive an immediate named `LIMIT_EXCEEDED` response/status without
being retained. Track enqueue time and expire a job before it starts if queue
wait exceeds its bound.

Add tests for cap-1/cap/cap+1, replacement at capacity, and FIFO behavior among
distinct documents.

### Step 2: Isolate render execution in a terminable worker

Move `renderPresentationRun` execution behind a private worker-thread or child-
process boundary loaded from the compiled CLI package. Send only validated
DeckSpec, target-derived document, fixed internal output directory, and trusted
options. On timeout or server close, terminate the worker, await termination,
and remove exactly its direct-child run directory before pumping another job.

Do not send authentication tokens, project roots, arbitrary paths, or HTTP
objects to the worker. Preserve structured diagnostics on normal completion.

### Step 3: Prove timeout recovery and cleanup

Create a deterministic test fixture that exceeds a very small configured timeout
without depending on a slow machine. Assert: client gets `LIMIT_EXCEEDED`, the
worker terminates, no partial run is served, session cleanup remains confined,
and a subsequent small compile completes promptly. Add server-close coverage
with active and pending jobs; every promise must settle.

### Step 4: Measure saturation behavior

Extend Studio benchmark/smoke with rapid distinct-document submissions and
same-document supersession. Assert bounded pending count, bounded memory/run
directories, no stale artifact publication, and recovery after timeout.

## Done criteria

- [ ] Pending job count and queue wait are bounded by typed configuration.
- [ ] Timed-out render execution is actually terminated.
- [ ] Later jobs proceed after timeout without waiting for abandoned work.
- [ ] Every rejected/pending request settles and no partial artifact is served.
- [ ] Cleanup remains direct-child confined.
- [ ] Focused, Studio, benchmark, and full gates pass; plan 020 is `DONE`.

## STOP conditions

Stop if cancellation can corrupt another run, requires browser-supplied paths,
or cannot guarantee worker cleanup. Stop if the only implementation changes the
documented synchronous API; that requires a new ADR/protocol version.

## Maintenance notes

Input-size bounds and execution-time bounds solve different risks; retain both.
Any future parallelism needs measured CPU/memory budgets and per-session fairness.
