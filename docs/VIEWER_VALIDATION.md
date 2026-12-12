# Proprietary viewer validation

This document describes the viewer-matrix harness: what it runs, how to run
it on each platform, what the evidence files mean, and which proprietary
viewers remain unverified.

## What the harness does

`scripts/viewer-matrix.ts` renders a one-slide fixture deck (Text, Table,
and Chart objects) through `pptx-ui` with the same static-layout /
heuristic-text settings used by `tests/viewer-matrix.test.ts`, then probes
each proprietary viewer in order:

1. **keynote-macos** — real automation via AppleScript: opens the fixture
   PPTX in Keynote, counts slides, matches the newly opened fixture by its unique name,
   and uses its document ID for PDF export and close. Every step is bounded by timeouts (45s for the
   automation script, 15s for identity/version probes) so an unanswered
   permission prompt or a hung app degrades to an honest error record
   instead of blocking.
2. **PowerPoint** opens the fixture and exports a PDF using COM on Windows or AppleScript on macOS when Office is installed.
3. **LibreOffice** exports the fixture with an isolated user profile. The runner checks the PDF signature and uses Poppler's `pdfinfo` to check the page count.
4. **Google Slides** requires a separate import with an authenticated Google account. Inspect the imported slide's page elements to distinguish an editable chart from an image.

The local command records unavailable viewers. The dedicated CI jobs pass `--require=keynote-macos` or `--require=powerpoint-windows` and fail if that viewer cannot export the fixture. Both jobs retain the report, source PPTX and successful PDF exports under `artifacts/viewers/`.

## Running it

macOS (Keynote installed):

```sh
node scripts/viewer-matrix.ts
```

`pnpm test` skips the Keynote leg unless `PPTX_UI_VIEWERS=1` (or `PPTX_UI_REQUIRE_KEYNOTE=1`) is set; a timeout or a missing Automation grant is recorded as `unavailable`, not as an export error.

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
- `artifacts/viewers/keynote-macos.json` — standalone record of the latest Keynote probe (same shape as the matching report entry).

Evidence is host-specific and timestamped. Do not copy stale evidence into
documentation claims; re-run the harness.

## Line-break drift

Opening a file only proves that it opens. Line-break drift measures how far a
viewer's text layout differs from PPTX UI's layout. For each text node it
compares the lines layout computed with the lines the viewer drew, read from the
viewer's PDF with Poppler's `pdftotext -bbox-layout`:

```sh
pnpm drift --layout dist/deck.layout.json --pdf powerpoint.pdf --viewer powerpoint-windows --out drift.json --max-drift 0.1
```

Each node is `exact`, `same-line-count` (same number of lines, different
breaks), `different-line-count`, or `not-found` (no text in the PDF inside or
below its frame, for example when text exported as an image). The summary
reports `driftRate`, the share of compared nodes that did not break exactly,
and the largest line-count delta. `--max-drift` makes the command fail above a
threshold.

`scripts/viewer-matrix.ts` writes `<target>.line-breaks.json` next to every
verified PDF export, so the first PowerPoint run produces drift numbers without
extra steps.

For a larger sample, `pnpm viewers:gallery` builds every gallery deck, exports
each one through every installed viewer and writes per-deck reports plus a
`summary.json` under `artifacts/viewers/gallery/`. Pass `--max-drift 0.05` to
fail above a threshold.

How words are attributed to text frames:

- a word inside a text frame belongs to the deepest, smallest such frame;
- words inside a table or chart frame belong to that object, never to text above it;
- a word below every frame counts as overflow of the nearest text frame above it
  only while the overflow stays contiguous, within 1.5 line heights of the frame
  or of that frame's previous overflow line, so a flowchart label further down
  the slide is not mistaken for a wrapped title;
- letter-spaced text that the PDF splits into one word per glyph compares
  without whitespace;
- hidden slides take no page, and outside the `native` profile a slide with
  reveal steps pairs with its last, fully revealed page.

### Why Keynote fits more words per line

The default theme measures text 3.5% wider than the font's advance widths
(`textMetrics.horizontalSafety: 1.035`). That margin keeps text inside its frame
in viewers that set type wider than the measurer. A viewer that sets type at
the font's true widths, such as Keynote, can therefore fit an extra word on
some lines. That drift is in the safe direction: the viewer draws the same
number of lines or fewer, never more. Do not reduce the margin until
PowerPoint drift numbers exist; lowering it trades a measured, safe drift for
an unmeasured overflow risk. If one viewer needs more room than the others,
raise its profile's margin with `textMetrics.targets` instead of changing the
global value (see [Theming](THEMING.md#text-metrics-are-theme-policy)).

## LibreOffice in CI

LibreOffice is the one viewer GitHub-hosted runners can install, so
`.github/workflows/libreoffice.yml` runs on every change to the packages or the
gallery. It exports the viewer fixture (`--require=libreoffice`) and every
gallery deck to PDF and uploads the line-break drift report as an artifact. No
drift budget is enforced yet: add `--max-drift` once the first runs have
measured the baseline on that runner.

## Gallery drift, 10 December 2026

Keynote 14.5 on macOS (arm64), Node 24.22, `pnpm viewers:gallery`, seven
gallery decks built with Skia text measurement:

| Deck             | Exact breaks | Max line delta |
| ---------------- | ------------ | -------------- |
| data-deck        | 22/22        | 0              |
| hero-deck        | 3/3          | 0              |
| metrics-deck     | 32/32        | 0              |
| quarterly-review | 13/13        | 0              |
| quote-deck       | 19/21        | 1              |
| timeline-deck    | 36/36        | 0              |
| title-deck       | 16/18        | 1              |
| **Total**        | **141/145**  | **1**          |

All four differences are narrow paragraphs where Keynote fits one more word on
a line, ending with the same number of lines or one fewer. None overflowed.
PowerPoint and LibreOffice were not installed on this host and remain
unmeasured.

## Fixture results, 2 December 2026

The source fixture SHA-256 was `e9ace0d5ab85eaf07314c53453ede094d15237ee8bb03617803d2442fd07c9ad`.

| Viewer                | Observed result                                                                                                                                                                                       |
| --------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Keynote 14.5 on macOS | Opened the one-slide fixture and exported one slide to PDF.                                                                                                                                           |
| Google Slides         | Drive converted the PPTX to one slide. The Slides API returned the original title as text, a native 3-row, 2-column table and an image for the chart. The chart data cannot be edited in this import. |
| PowerPoint            | Unverified. The macOS test host had no PowerPoint installation. Run the evidence workflow on an Office-equipped runner.                                                                               |

The eight-slide showcase also imported as eight Google Slides pages. Its data slide contained one native table, one image and no linked Google Sheets chart.

## Google Slides manual import procedure

Perform on a desktop browser signed into a Google account:

1. Open <https://slides.google.com> and create a blank presentation.
2. Menu **File → Import slides**, then **Upload** tab.
3. Select the fixture PPTX (**Upload** tab). To produce one locally, run
   `node --input-type=module -e "import { renderViewerFixture } from './tests/helpers/viewer-probes.ts'; console.log((await renderViewerFixture('viewer-fixture.pptx')).outputPath)"`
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

### Quarterly review reveal check, 2 December 2026

Google Drive converted the portable quarterly review to six Google Slides pages. The Slides API returned two, three and four page elements on the three discussion pages. The first displayed the question, the second added the largest regional change, and the third added the account-owner action. The ledger remained a native table and the chart imported as an image. LibreOffice opened the native file and preserved both on-click Appear effects when saving as ODP. The portable file also rendered to PDF. Desktop PowerPoint playback needs a PowerPoint-equipped runner.

### Paired first-use trial

Recruit five consenting developer and account-manager pairs. Give each pair the sample revenue CSV and a customer name. Ask the developer to produce a branded review, change one number, and hand off the PPTX. Ask the account manager to edit a ledger cell and present the discussion one click at a time in their usual viewer. Observe without directing them. Record viewer/version, minutes to first usable export, whether each task succeeded unaided, the first point of confusion and any editing or playback defect. Report per-pair results before aggregating them. No participant sessions have been run.
