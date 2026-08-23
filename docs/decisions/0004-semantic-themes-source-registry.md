# ADR 0004: Semantic themes and a source-owned registry

- **Status:** accepted
- **Date:** 2026-08-20

## Decision

Global themes use semantic token pairs, typography roles and policy tokens. Reusable slide patterns are distributed through a registry that copies source into the consumer project.

## Rationale

Semantic tokens allow global brand changes without coupling components to hues. Source ownership keeps customization transparent to humans and agents and avoids an opaque component package with excessive configuration.

## Consequences

- Components consume semantic tokens by default.
- Registry items declare files, dependencies and metadata.
- Content budgets are part of component quality.
- Registry installation must be safe, deterministic and reviewable.
