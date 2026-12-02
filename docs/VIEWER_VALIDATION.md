# Proprietary viewer validation

This document describes the viewer-matrix harness: what it runs, how to run
it on each platform, what the evidence files mean, and which proprietary
viewers remain unverified.

## What the harness does

`scripts/viewer-matrix.mjs` renders a one-slide fixture deck (Text, Table,
and Chart objects) through `@pptx-ui/node` with the same static-layout /
heuristic-text settings used by `tests/viewer-matrix.test.mjs`, then probes
each proprietary viewer in order:

1. **keynote-macos** — real automation via AppleScript: opens the fixture
   PPTX in Keynote, counts slides, matches the newly opened fixture by its unique name,
   and uses its document ID for PDF export and close. Every step is bounded by timeouts (45s for the
   automation script, 15s for identity/version probes) so an unanswered
   permission prompt or a hung app degrades to an honest error record
   instead of blocking.
2. **powerpoint-macos** — availability probe only (installed / version).
   Automated fixture rendering is not implemented yet.
3. **libreoffice** — availability probe only. Headless PDF conversion is
   covered by the renderer suite, not this evidence runner.
4. **google-slides** — recorded as manual-procedure-only. It is a web
   viewer and is never automatable from this runner.

The script always exits 0: it is an evidence runner, not a gate. It prints
a summary table and writes machine-readable JSON under `artifacts/viewers/`.

## Running it

macOS (Keynote installed):

```sh
node scripts/viewer-matrix.mjs
```

On first run macOS may prompt for Automation permission ("osascript wants
to control Keynote"). Grant it; if a run times out while the prompt was on
screen, re-run after approving under System Settings → Privacy & Security →
Automation.

Other platforms: the same command works anywhere Node 24.15+ runs. Targets not
present on the host are reported as `"unavailable"` with the reason; they
are never silently omitted from `report.json`.

## Evidence files

- `artifacts/viewers/report.json` — consolidated record for every target:
  `{ schema, generatedAt, host, targets[] }`. Each target carries a
  `status` of exactly one of:
  - `verified` — the full automation ran on this host and produced its
    artifacts (includes versions, SHA-256 hashes of source PPTX and
    exported PDF, slide count, timestamp);
  - `error` — the target exists but automation failed; `detail` explains;
  - `unavailable` — the target is absent or out of scope on this host;
    absence is stated, never inferred as success.
- `artifacts/viewers/keynote-macos.json` — standalone record of the most
  recent verified Keynote run (same shape as the matching report entry).

Evidence is host-specific and timestamped. Do not copy stale evidence into
documentation claims; re-run the harness.

## Still UNVERIFIED

- **PowerPoint Windows/macOS** — remains UNVERIFIED until a dedicated
  automation worker exists. GitHub-hosted runners do not ship Microsoft
  Office, so PowerPoint CI verification requires a self-hosted runner (or a
  local macOS/Windows machine) with Office installed.
- **Google Slides** — remains UNVERIFIED until a human performs the manual
  import procedure below on a representative account/browser combination.

## Google Slides manual import procedure

Perform on a desktop browser signed into a Google account:

1. Open <https://slides.google.com> and create a blank presentation.
2. Menu **File → Import slides**, then **Upload** tab.
3. Select the fixture PPTX (**Upload** tab). To produce one locally, run
   `node --input-type=module -e "import { renderViewerFixture } from './tests/helpers/viewer-probes.mjs'; console.log((await renderViewerFixture('viewer-fixture.pptx')).outputPath)"`
   from the repository root — it writes `viewer-fixture.pptx` into the
   working directory. Click **Open**.
4. In the import dialog choose **All** slides, keep "Keep original theme"
   unchecked, and click **Import slides**.
5. Record observations:
   - slide count matches the source;
   - text boxes are editable text (not flattened images);
   - the table renders with rows/columns intact and editable cells;
   - the chart renders (native chart or image — note which) without data
     corruption;
   - fonts fall back gracefully (no tofu glyphs).
6. Export back out via **File → Download → Microsoft PowerPoint (.pptx)**,
   then diff structurally against the original:
   `unzip -Z1 original.pptx | sort > /tmp/a && unzip -Z1 download.pptx | sort > /tmp/b && diff /tmp/a /tmp/b`.
7. Attach both files plus your notes to the validation ticket so the
   finding can be reflected in `docs/COMPATIBILITY.md`.
