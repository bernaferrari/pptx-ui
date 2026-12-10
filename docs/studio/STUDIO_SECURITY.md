# Studio security and local-data model

PPTX UI Studio is a local authoring application. The browser holds a JSON-safe
`DeckSpec`; a loopback-only Node service owns compilation, temporary files,
PowerPoint import, and the deliberately limited source write-back boundary.
Studio has no hosted account, cloud storage, analytics endpoint, or remote asset
fetcher in this alpha.

## Trust boundaries

| Boundary                 | Control                                                                                                                                                                                                                                                                                                                                                                                                            | Verification                                                                                                                       |
| ------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ | ---------------------------------------------------------------------------------------------------------------------------------- |
| Malicious localhost page | The service binds only `127.0.0.1` or `::1`, requires an exact allowlisted `Origin`, and requires a 256-bit bearer token using timing-safe comparison. The token is never put in a URL or logged.                                                                                                                                                                                                                  | `tests/studio-server.test.mjs` authentication/origin and loopback tests                                                            |
| Browser to compiler      | Requests accept a versioned `DeckSpec`, target, source revision, and opaque document key. Callers cannot submit an output path.                                                                                                                                                                                                                                                                                    | Studio protocol parsers and fixed-route tests                                                                                      |
| Request exhaustion       | Body, import, node, slide, string, embedded-asset, pending-job, queue-wait, and request-time limits are enforced. Distinct overflow work is refused; a newer pending revision replaces the older revision for the same document. Rendering runs in a worker that is terminated on timeout or close.                                                                                                                | `tests/studio-server.test.mjs` limit, queue, timeout, cleanup, and recovery tests                                                  |
| PPTX/ZIP import          | Imports have compressed and uncompressed byte limits and reject traversal, duplicates, encryption, unsupported compression, missing parts, altered hashes, and invalid DeckSpec.                                                                                                                                                                                                                                   | `tests/owned-pptx-roundtrip.test.mjs` adversarial fixtures                                                                         |
| Artifact filesystem      | Every run uses an opaque direct child of one session temp directory. Routes resolve a fixed artifact-kind allowlist and refuse symlinks.                                                                                                                                                                                                                                                                           | artifact traversal/guessing tests and `pnpm studio:smoke` cleanup check                                                            |
| Preview iframe           | The authenticated HTML artifact is stripped of scripts and inline handlers, then displayed with `srcDoc`, `sandbox="allow-same-origin"`, a no-referrer policy, and an accessible title. Same-origin is granted so the parent can map `data-node-id` to semantic selection and run the closed verb overlay (manipulation layer on compiler HTML). Scripts, forms, popups, and top navigation are still not granted. | `website/src/editor.test.tsx` and clean-browser Studio QA                                                                          |
| Diagnostics              | Browser responses contain semantic IDs and compiler messages, never absolute artifact paths, bearer tokens, or source file contents.                                                                                                                                                                                                                                                                               | malformed request/path-leak tests                                                                                                  |
| Source write-back        | Disabled unless the launcher supplies an explicit project root. Analysis only handles mapped literal edits. Apply requires explicit confirmation of a one-use preview token. Validation reads a staged sibling file. The service rechecks the authored content immediately before atomic replacement. A validation failure discards the staged copy.                                                               | `tests/tsx-writeback.test.mjs` and `tests/studio-source-writeback.test.mjs`                                                        |
| Foreign templates        | The template bridge accepts only its documented theme/master/placeholder tier. Unknown OOXML must be preserved or diagnosed, never silently treated as editable DeckSpec.                                                                                                                                                                                                                                          | `tests/template-bridge.test.mjs`, [ADR 0008](../decisions/0008-isolate-the-foreign-template-adapter.md), and the capability matrix |

## Local data lifecycle

- The service creates one OS-temporary session directory when Studio starts.
- The scheduler admits a bounded number of pending documents. Queue expiry,
  supersession, worker timeout, and service close settle affected requests and
  remove partial output before the scheduler proceeds.
- Completed runs are bounded by count and TTL; superseded runs are not presented
  as current output.
- Closing Studio removes the complete session directory. `pnpm studio:smoke`
  verifies this after a real three-target compile.
- Browser drafts stay in local IndexedDB. They are not transmitted anywhere
  except to the loopback compiler when that draft is compiled.
- Import input is read into the bounded local process. The original file is never
  modified.
- Source write-back touches a mapped file only after a confirmed diff transaction;
  failure preserves or restores the original bytes.

## Dependency audit policy

Run:

```bash
pnpm security:audit
```

The command fails for every new production advisory. Two exact transitive
`image-size@1.2.1` advisories are temporarily accepted because PptxGenJS has no
patched transitive release:

- `GHSA-w3rx-r6r6-pgpr` (malformed ICNS loop)
- `GHSA-5p2g-fcmc-qvqq` (malformed JXL/HEIF loop)

They are mitigated before that dependency boundary: unsupported extensions and
media types are refused, explicit AVIF/WebP files are normalized through the
patched Sharp runtime, and ICNS, HEIF/AVIF-container, and JPEG XL signatures are
rejected even when disguised as PNG/JPEG/GIF. The regression test is named
`image preparation refuses vulnerable ICNS, HEIF, and JPEG XL containers before
PptxGenJS`. Remove the exception as soon as PptxGenJS ships a non-vulnerable
dependency.

`fast-xml-parser` is pinned to `5.12.1` and Sharp to `0.35.6`; do not downgrade
either without rerunning the production audit and the adversarial import suite.

## Reporting and response

Treat token/origin bypass, arbitrary filesystem access, source overwrite without
confirmed diff, ZIP/resource exhaustion, artifact integrity loss, or active code
inside the preview as release blockers. Record the failing command, affected
version, and a content-free reproduction. Do not attach a user's deck or source
file to a report without their explicit permission.
