# Releasing the Studio alpha

This checklist prepares release evidence; it does not publish packages, deploy a
site, create a tag, or change an external system. Those actions require separate
operator authorization.

## One release gate

From a clean working tree and the documented Node/pnpm baseline, run:

```bash
pnpm install --frozen-lockfile
pnpm release:check
```

The command runs documentation and production-advisory checks, the compiler and
viewer/visual matrix, Studio unit and real-browser tests, a real authenticated
three-target artifact smoke, performance budgets, and a packed-package install
in a clean temporary consumer. It stops on the first failed gate and writes a
content-free summary to `artifacts/studio-alpha-release-check.json`.

Do not convert a security, artifact-integrity, data-loss, accessibility, viewer,
or package-consumer failure into a documentation-only exception. Dependency
exceptions are allowed only by exact package/version/advisory in
[the security model](STUDIO_SECURITY.md).

## Evidence to review

- `artifacts/studio-smoke.json`: three target compiles, fixed artifact kinds,
  patch/undo, recovery tier, and temp cleanup.
- `artifacts/studio-benchmark.json`: budgets, measurements, bounded run count,
  initial site bytes, and reference machine.
- `artifacts/security-audit.json`: advisory IDs and exact accepted mitigations.
- `artifacts/package-smoke.json`: packed public packages and clean-consumer
  output.
- `artifacts/studio-alpha-release-check.json`: ordered gate completion.
- The current rendered showcase, generated PowerPoint, manifest, diagnostics,
  and layout sidecars must come from the same build.

Evidence JSON must remain content-free. Do not add slide text, filenames, paths,
document/draft/revision/actor IDs, source locations, asset URLs, bearer tokens,
or serialized errors.

## Human checks

1. Follow [the five-minute quickstart](STUDIO_QUICKSTART.md) without undocumented
   environment variables.
2. Complete [the accessibility scripts](STUDIO_ACCESSIBILITY.md) at desktop,
   390px, keyboard-only, and 200% zoom.
3. Compare landing and README statements with
   [the capability matrix](STUDIO_CAPABILITIES.md). Do not claim arbitrary PPTX
   reconstruction, universal viewer equality, or unverified lossless behavior.
4. Open the generated `.pptx` in every proprietary viewer available to the
   release operator and record versions/results without weakening the documented
   automated matrix.
5. Confirm no local bearer token, project path, temporary source, user deck, or
   browser draft appears in a packed tarball or evidence artifact.

## Version and compatibility changes

Every persisted or cross-process contract has an explicit version:

- DeckSpec schema and format;
- Studio HTTP protocol;
- owned-PPTX source envelope;
- source-map sidecar;
- browser draft storage;
- template and binding specs;
- metrics events.

Never reinterpret old bytes under a new meaning. A compatible additive change
keeps the version and adds tolerant readers first. A breaking change introduces
a new version, an explicit parser/migration, fixtures for both versions, and a
named refusal for unsupported future versions. Update the capability matrix,
security model, quickstart, and changelog in the same release.

## Rollback

If a release gate or external viewer reveals corruption after versioning but
before publication, do not publish; restore the last known-good package versions
and regenerate all evidence. If a published alpha must be superseded, publish a
new version rather than mutating an existing package or schema.

For a browser-draft schema regression, retain the old reader and export path,
disable writes for the unsupported version, and ask the user to export DeckSpec
before migration. Never clear IndexedDB as a migration strategy. For an HTTP
protocol regression, reject mismatched versions explicitly and keep client and
service upgrades paired. For an owned-PPTX or template bridge regression, keep
the original upload/download path available and fall back to DeckSpec JSON; do
not reconstruct or overwrite unknown OOXML.

Document the affected version, gate, rollback version, recovery path, and whether
any external artifact could have been produced. Never include user content in the
incident record without explicit permission.
