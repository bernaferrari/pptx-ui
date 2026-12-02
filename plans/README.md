# PPTX UI implementation records

The original Studio-alpha executor plans 001–010 were completed and removed on
2026-08-23. Their durable architecture, compatibility, security, and product
contracts live in `docs/` and the regression suites rather than stale plans.

## Audit remediation status

The 2026-08-23 audit produced 11 remediation plans. All have been implemented
and verified; the plan files remain as an implementation and review record.

| Plan | Title                                                          | Status |
| ---- | -------------------------------------------------------------- | ------ |
| 011  | Make generated semantic IDs collision-safe                     | DONE   |
| 012  | Make truncate and clip honor text-box height                   | DONE   |
| 013  | Reject semantic children that DeckSpec would discard           | DONE   |
| 014  | Make layout selection and `LayoutNode` output deterministic    | DONE   |
| 015  | Make the required verification gate portable                   | DONE   |
| 016  | Apply compatibility conversion to data-URL images              | DONE   |
| 017  | Attach portable `file:line` locations in normal authoring flow | DONE   |
| 018  | Replace the deprecated production React evaluator              | DONE   |
| 019  | Make renderer parity an explicit tested contract               | DONE   |
| 020  | Bound queued Studio work and terminate timed-out renders       | DONE   |
| 021  | Reconcile capabilities, documentation, and release evidence    | DONE   |

## Advisor plans (2026-08-24 audit)

Written against commit `5560d5b`. Focus: external adoption surface (CI,
demonstration, onboarding) — no compiler-architecture changes.

| Plan | Title                                                            | Status | Depends on |
| ---- | ---------------------------------------------------------------- | ------ | ---------- |
| 022  | Wire the verification gate into GitHub Actions CI                | DONE   | —          |
| 023  | Upgrade `pptx-ui preview` into a hot-reload demo-grade workbench | DONE   | —          |
| 024  | Showcase gallery: one deck that makes people want it             | DONE   | —          |

All three advisor plans were implemented and verified on 2026-08-25. Plan 025
(scaffold + first-deck funnel) was delivered as the `@pptx-ui/create` package
and `pptx-ui init` and its plan file has been removed.

Execution order was 022 → 023 → 024: the CI gate first because it protects
everything after it, then the preview workbench, with the gallery landing last
on top of both.

## Durable contract

- The semantic deck tree is canonical; HTML and PPTX are render targets.
- Geometry uses points and meaningful content remains native and editable.
- Unsupported behavior is diagnosed, explicitly converted, or rejected.
- Stable explicit IDs address meaningful slides, regions, and editable text.
- Studio edits use revision-checked `DeckPatch` operations.
- The compiler owns layout, preview, diagnostics, manifests, and PPTX output.
- Target composition is explicit; it is not browser-style responsive reflow.

New work should start from the current documentation and tests. Add a new plan
only when implementation cannot be completed safely in one working session.
