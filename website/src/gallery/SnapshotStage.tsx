/** Compiled slides are 960x540pt (16:9). */
const SLIDE_WIDTH = 960;
const SLIDE_HEIGHT = 540;

export function SnapshotStage({ html, accessible = false }: { html: string; accessible?: boolean }) {
  return (
    <div
      className="gallery-snapshot"
      aria-hidden={accessible ? undefined : true}
      data-slide-width={SLIDE_WIDTH}
      data-slide-height={SLIDE_HEIGHT}
    >
      <div
        className="gallery-snapshot-scale"
        style={{
          width: SLIDE_WIDTH,
          // .gallery-snapshot is an inline-size container, so 100cqi is its
          // rendered width; dividing by the slide width in px yields the
          // unitless ratio scale() requires.
          transform: `scale(calc(100cqi / ${SLIDE_WIDTH}px))`,
        }}
        // The markup is compiler output from our own build pipeline
        // including escaped text and data cells from the live review.
        dangerouslySetInnerHTML={{ __html: html }}
      />
    </div>
  );
}
