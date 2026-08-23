# Studio troubleshooting

Studio keeps failures explicit because a believable preview is not enough—the
PowerPoint and its proof bundle must come from the same successful compile.

## Studio says “Start the local compiler”

Start the complete local workflow from the repository root:

```bash
pnpm studio
```

Do not run the Vite command alone when you need compile, import, preview, or
export. The launcher creates a loopback service and an in-memory bearer token,
then passes the token to the browser through the local Vite boundary without
putting it in the URL or terminal output. If the port is busy, stop the older
Studio process cleanly with `Ctrl+C` and start again.

## A change is queued or artifacts are stale

Studio disables export while the current source revision is waiting for a
compile or while the selected target differs from the completed run. Wait for
**Verified** or open **Proof** and resolve the named blocking diagnostic. It is
intentional that an older PowerPoint cannot be downloaded as if it represented
the current editor.

If compilation remains unavailable, confirm that the terminal running Studio is
still open and that the browser is using the exact URL printed by that process.
Another localhost origin cannot reuse the token.

## Text wraps differently in PowerPoint, Google Slides, or Keynote

Install the authored fonts on the viewer machine or choose broadly available
fonts. PowerPoint, Google Slides, Keynote, HTML, and the local measurement engine
can substitute or shape fonts differently. Use explicit content budgets,
maximum lines, and minimum font sizes; treat an overflow diagnostic as a source
fix instead of reducing the text box after export.

Use `powerpoint-safe`, `google-slides-safe`, or `portable` compatibility when the
receiving viewer matters more than preserving a modern source asset verbatim.
The proprietary-viewer screenshot matrix is not automated in this alpha, so
perform a final check in the actual delivery viewer.

## An image is rejected or normalized

Compilation does not fetch arbitrary remote URLs. Use a local path available to
the trusted Node process or an allowed data URL. SVG, WebP, and AVIF may be
normalized to PNG for conservative viewer profiles. Encrypted, disguised, or
unsafe image/container signatures are refused before they reach downstream
metadata parsers.

Inspect the manifest to see the authored source reference and emitted media
type. Absolute build-machine paths are not written into the portable manifest.

## DeckSpec import is refused

DeckSpec import requires valid schema-v1 JSON, one rooted acyclic graph, supported
node types, bounded content, and a revision matching the canonical graph. Import
is preview-first and never mutates the current draft on failure. Re-export the
file from the same version or use the named validation error to repair the
producer; do not delete the revision to bypass integrity validation.

## A PPTX UI-owned file opens as foreign or invalid

Owned recovery requires the registered custom XML relationship, content type,
canonical DeckSpec envelope, and hash to remain intact. Some viewers remove
custom XML when saving. If that happens, restore from the separate `.pptx-ui.json`
export. Studio does not guess semantics from native objects.

`invalid` means a file claimed the owned format but failed integrity validation;
it is refused. `no-source` means it is a valid PowerPoint without a PPTX UI-owned
source part and may be considered for the narrower template bridge.

## The foreign-template bridge is unavailable

The optional bridge requires Node 22.18 or newer and exact
`@office-kit/pptx` 0.12.0 support. The rest of PPTX UI remains compatible with
Node 20. A template must be a bounded, unencrypted standard `.pptx`; macro files,
password-protected files, ZIP-limit violations, and malformed packages are
refused.

The bridge maps source-owned text or embedded images into supported placeholders
and preserves unrelated package parts. It does not turn arbitrary shapes,
charts, SmartArt, animation, media, OLE, or unknown extensions into DeckSpec.

## TSX write-back is unavailable or refused

The launcher must be configured with a trusted project root before source routes
exist. Studio can always generate deterministic primitive TSX as a new file. An
in-place edit additionally needs a fresh source map and hash plus a supported
literal target. Expressions, spreads, dynamic IDs, ambiguous components, and
unsupported structural edits return a named refusal.

Review the diff before confirming. If source changes after analysis, request a
new preview; the one-use token and hash check deliberately prevent applying a
stale edit.

## Collecting a safe bug report

Include the command, package version, Node/OS/viewer versions, diagnostic codes,
and the content-free smoke or benchmark JSON when relevant. Do not attach a deck,
source file, absolute path, bearer token, or browser draft unless the owner has
explicitly approved sharing it.

See [Studio security](STUDIO_SECURITY.md), [Compatibility](COMPATIBILITY.md), and
the [capability matrix](STUDIO_CAPABILITIES.md) for exact boundaries.
