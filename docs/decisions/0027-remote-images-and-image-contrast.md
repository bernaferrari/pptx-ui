# ADR 0027: Host-controlled remote images and pixel-aware contrast

- Status: accepted
- Date: 2026-12-10

## Context

An `https:` image source failed with a file-not-found error, and nothing
stated whether a build may download. A deck can come from an agent or another
untrusted author, so letting the deck decide what to fetch would let it make a
build server request arbitrary URLs. Separately, text over a photograph was
never checked for contrast: lint skipped it because the core cannot decode
images.

## Decision

Remote images:

- Refused unless the code running the build passes
  `remoteImages: { allow: [...] }` (`--allow-image-host` in the CLI). The deck
  source cannot widen the list.
- `https:` only; `http:` is a lint error (`asset/insecure-image-url`).
- Hosts match exactly or by `*.example.com` subdomain wildcard.
- The default fetcher refuses hosts that resolve to loopback, private,
  link-local or multicast addresses, does not follow redirects, stops after
  15 s, caps bodies at 25 MB and checks magic bytes.
- `<Image integrity="sha256-…">` pins the bytes; a mismatch fails the build
  and prints the actual digest. An unpinned remote image is reported as
  `asset/remote-image-unpinned` (info), since rebuilds may differ.

Image contrast:

- `lintDeck` stays decoder-free and still skips text over images.
- `lintImageContrast(deck, pixels)` in `@pptx-ui/core` takes decoded RGBA
  thumbnails and samples a 9 × 5 grid under each text node through the image's
  `fit`, compositing any surfaces painted between image and text.
- `pptx-ui` decodes with `sharp` in Node and `OffscreenCanvas` in browsers,
  and runs the pass inside `compilePresentation`, `toPptx`, the CLI and MCP.
- An image that cannot be decoded yields `a11y/contrast-unchecked` (info)
  rather than silence.

## Consequences

- Rebuilding a deck with unpinned remote images is not reproducible; the
  diagnostic says so and the fix is one attribute.
- DNS is resolved once before the request, so a host that changes its answer
  between the check and the connection is not caught. Builds that need a hard
  boundary should run behind an egress proxy.
- Contrast sampling uses a 96-pixel thumbnail: fine detail such as thin lines
  in a photo can be missed.
