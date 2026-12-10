# ADR 0024: Explicit content-budget fallbacks

- Status: accepted
- Date: 2026-12-09

## Context

Slide patterns declare content budgets and threw when content exceeded them.
Data-driven decks (a quarter with six metrics instead of four) had to
special-case every pattern before calling it.

## Decision

Item-based patterns (`MetricGridSlide`, `PipelineSlide`,
`EvidenceGapContributionSlide`) accept two opt-in props through
`ContentBudgetOptions`:

- `overBudget: "split"` spreads repeated items over the fewest balanced slides
  that each respect the item budget's `min` and `max`. Later parts get ids
  `${id}--part-N` and titles suffixed `(N of M)`, so slide titles stay unique.
  Splitting never applies to text over budget.
- `fallback(issues)` renders an alternate pattern when content is over budget
  and splitting cannot fix it.

`chooseByBudget(content, candidates)` picks the first pattern whose budget the
content fits. The default stays `error`: nothing converts unless the author asks,
consistent with invariant 6.

## Consequences

- Patterns return `RawChild` (one slide or several) instead of `RawElement`.
- Item node ids on continuation slides use the part's slide id.
