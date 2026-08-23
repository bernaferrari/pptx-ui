# PPTX UI implementation records

The original Studio-alpha executor plans 001–010 were completed and removed on
2026-08-23. Their durable architecture, compatibility, security, and product
contracts live in `docs/` and the regression suites rather than stale plans.

## Audit remediation status

The 2026-08-23 audit produced 11 remediation plans. All have been implemented
and verified; the plan files remain as an implementation and review record.

| Plan | Title | Status |
|---|---|---|
| 011 | Make generated semantic IDs collision-safe | DONE |
| 012 | Make truncate and clip honor text-box height | DONE |
| 013 | Reject semantic children that DeckSpec would discard | DONE |
| 014 | Make layout selection and `LayoutNode` output deterministic | DONE |
| 015 | Make the required verification gate portable | DONE |
| 016 | Apply compatibility conversion to data-URL images | DONE |
| 017 | Attach portable `file:line` locations in normal authoring flow | DONE |
| 018 | Replace the deprecated production React evaluator | DONE |
| 019 | Make renderer parity an explicit tested contract | DONE |
| 020 | Bound queued Studio work and terminate timed-out renders | DONE |
| 021 | Reconcile capabilities, documentation, and release evidence | DONE |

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
