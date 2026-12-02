# Dependency spike: foreign PPTX template bridge

Date: 2026-08-21

> Runtime note (2026-08-29): the repository baseline subsequently moved to
> Node >=22. The original comparison below is retained as historical spike
> evidence; the bridge still requires Node >=22.18.

## Decision

Select `@office-kit/pptx` **0.12.0 exactly** for an isolated, optional Node
template adapter. Do not raise PPTX UI's Node `>=20` engine. The template bridge
checks for Node `>=22.18.0` before loading the adapter and returns the named
`TEMPLATE_RUNTIME_UNAVAILABLE` diagnostic on older runtimes. The rest of PPTX UI
continues to install and run on Node 20.

The selected package is MIT, ESM-only, and has one runtime dependency,
`fflate ^0.8.3` (MIT). The published package declares Node `>=22.18.0`; it has no
native dependency. The adapter uses only documented public free-function APIs:
`loadPresentation`, `savePresentation`, layout/placeholder/theme/font readers,
placeholder setters, package-part inspection, and validation. It never uses the
underscore-prefixed internal package escape hatch.

Primary metadata checked on 2026-08-21:

- [published npm package](https://www.npmjs.com/package/@office-kit/pptx) and
  [official repository](https://github.com/office-kit/pptx);
- [official API reference](https://office-kit.github.io/pptx/api) and
  [official recipes](https://office-kit.github.io/pptx/docs/recipes);
- [Pagus official repository](https://github.com/pagus-kit/Pagus) as the
  parser-only comparison.

## Candidate matrix

Scores are 0–5 for the foreign-template bridge, with preservation and runtime weighted
most heavily.

| Candidate                       |  Exact version | License/runtime                                       | Read APIs | Preservation writer | Safety/API stability | Score | Decision                                                          |
| ------------------------------- | -------------: | ----------------------------------------------------- | --------: | ------------------: | -------------------: | ----: | ----------------------------------------------------------------- |
| `@office-kit/pptx`              |         0.12.0 | MIT; ESM; Node >=22.18; `fflate` only                 |         5 |                   5 |                    3 |   4.3 | selected behind runtime gate                                      |
| `@pagus-kit/core`               |          0.1.1 | MIT; ESM; no engine declared; JSZip + fast-xml-parser |         4 |                   0 |                    2 |   2.0 | rejected: parser/renderer, no preservation save                   |
| PptxGenJS                       | existing 4.0.1 | MIT; current repo dependency                          |         2 |                   0 |                    4 |   2.1 | rejected: authors new packages, cannot load/save foreign packages |
| new local PresentationML parser |            n/a | repository-owned                                      |         1 |                   0 |                    0 |   0.4 | prohibited by plan; not attempted                                 |

`@office-kit/pptx` is pre-1.0 and its public API may change in a minor release,
so the dependency is exact-pinned and fixture gates are mandatory for upgrades.
The npm release inspected was published 2026-08-01. Pagus 0.1.1 was published
2026-04-20 and exposes parsing/SVG-oriented IR, but no load→save package writer.
Its two runtime dependencies were `fast-xml-parser ^5.2.0` (MIT) and JSZip
`^3.10.1` (`MIT OR GPL-3.0-or-later`). OfficeKit's sole runtime dependency was
`fflate ^0.8.3` (MIT). No candidate in the scored set required native code.

## Preservation proof

A PptxGenJS-generated, PPTX UI-owned package was loaded and saved through the
public OfficeKit API. All three foreign custom XML parts, including the arbitrary
source payload, retained byte-identical SHA-256 hashes. The input/output payload
part hash was:

```text
3fed6cb904890793d7d5d5a23eaa8ccf31a7e8499731c839813df6217d5e4363
```

The no-op save normalizes insignificant whitespace in `[Content_Types].xml` and
omits an empty ZIP directory entry. No referenced native part or unknown custom
part changed. This is treated as an explained package-metadata rewrite, not an
unknown-content change. Production preservation reports hash every input and
output part and fail if an untouched/unknown part disappears or changes.

Generated performance fixtures and their SHA-256 hashes:

| Slides | Fixture SHA-256                                                    |   Bytes |     Load |     Save |
| -----: | ------------------------------------------------------------------ | ------: | -------: | -------: |
|      1 | `ffd5037c6dffa67348c13978b4f951989ab7db8716182022e89e3c2587ab8011` |  51,135 |  2.25 ms | 15.51 ms |
|     20 | `ad93a13cb5af0ec206e9babf228418a13a50cc2a41852e330e5500eb649c47e2` | 175,638 |  1.33 ms | 21.70 ms |
|    100 | `bedc10b7b19946362525e7f73e2ca06689f7220c30c39da35d5fa7e963802884` | 700,551 | 14.08 ms | 32.94 ms |

Timings are one local Node 22.23.2 run and are evidence of bounded suitability,
not a benchmark guarantee. The fixture exposed wide slide size, two layouts,
three layout placeholders, theme colors, and major/minor fonts through public
APIs.

The automated fixture corpus is generated from source at test time, so it carries
no customer or proprietary template. It covers PptxGenJS-produced 16:9, 4:3, and
custom portrait packages plus a LibreOffice-produced save copy. A registered
opaque sentinel part stands in for unsupported extension content and must remain
byte-identical. Duplicate display names and unsafe, macro, encrypted, malformed,
and decompression-ratio mutations are checked without committing foreign binaries.

## Capability and threat findings

- Masters/layouts/placeholders: public enumeration, layout names/types,
  placeholder types/indices/names/bounds, and slide→master queries are present.
- Theme/fonts/background: public read APIs are present. Embedded fonts are
  metadata only; PPTX UI never extracts or redistributes font programs.
- Authoring: public add-slide, placeholder lookup, text replacement, and image
  replacement APIs are present.
- Unknown content: official policy and the byte-level probe agree that unmodeled
  parts are preserved. Production tests add a sentinel unknown part.
- Encrypted/password-protected CFB input is rejected. PPTX UI also rejects ZIP
  encryption before library parsing.
- Macro-enabled packages are rejected from `[Content_Types].xml`; the bridge
  never accepts `.pptm` semantics merely because the upload was named `.pptx`.
- The existing bounded central-directory scanner runs before OfficeKit inflation,
  enforcing entry, size, duplicate-name, traversal, encryption, and ratio limits.
- Malformed packages are converted into named diagnostics without library errors,
  stack traces, or local paths crossing the browser boundary.

## Viewer matrix at the decision gate

| Viewer path                                     | Result                                                             |
| ----------------------------------------------- | ------------------------------------------------------------------ |
| PptxGenJS 4.0.1 → OfficeKit 0.12.0 → `unzip -t` | structurally valid; placeholders/theme/fonts readable              |
| LibreOfficeDev 26.8.0.0.alpha0                  | available for automated open/save probes in the fixture suite      |
| Microsoft PowerPoint 14.5 for macOS             | installation detected; automated save not available, so unverified |
| Keynote                                         | unavailable; unverified                                            |
| Google Slides                                   | authenticated manual import/export unavailable; unverified         |

The supported promise is therefore deliberately narrow: inspect template/theme/
font/layout/placeholder metadata, explicitly bind DeckSpec text or embedded images,
add a slide through a selected layout, and export a **new copy** while preserving
unknown parts. It is not arbitrary PPTX-to-DeckSpec conversion and it is not a
claim that all viewers preserve every unknown extension after they resave it.
