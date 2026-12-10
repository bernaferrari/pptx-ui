# ADR 0023: Accessible slide titles and reading order

- Status: accepted
- Date: 2026-12-09

## Context

Screen readers and PowerPoint's Accessibility Checker find a slide's title
through its title placeholder, and they read objects in shape-tree order.
PPTX UI wrote every text box as a plain text box, charts without alt text, and
did not check whether paint order matched visual order.

## Decision

1. The first visible text node with role `title` or `display` is the slide's
   accessible title. The PPTX renderer promotes that text box to a title
   placeholder (`<p:ph type="title"/>`). Its explicit position, size and run
   properties stay, so the master title style does not change its appearance.
2. A slide with `<Slide title>` but no title-role text gets an off-slide title
   placeholder above the canvas, following Microsoft's guidance for hidden titles.
3. Reading order is paint order. PPTX UI does not reorder the shape tree,
   because that would change z-order. Lint reports `a11y/reading-order` when a
   later object sits entirely above an earlier one in the same column. A region
   can declare `style.readingOrder: "source"` when its source order is the
   intended reading order (`Flowchart` does).
4. Charts write alt text from `alt` or a generated data summary. Images can be
   `decorative`, which writes Office's decorative flag and needs no alt.
5. Lint adds `a11y/missing-slide-title` (warning) and `a11y/chart-summary` (info).
   The manifest records each slide's title source, title node id and reading
   order by id, never deck text.

## Consequences

- Title placeholder rendering in PowerPoint, Keynote and Google Slides is
  unverified until the viewer matrix runs. LibreOffice and the OOXML schema
  validate the markup locally.
- Slides without any title now warn. Examples, docs and tests give their
  slides titles.
