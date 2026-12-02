import { Download, FileCode2 } from "lucide-react";
import { useId, useState } from "react";
import type { ReactNode } from "react";

import { galleryDecks } from "./gallery-data";
import type { GalleryDeck } from "./gallery-data";

import { SnapshotStage } from "./SnapshotStage";

function DeckCard({ deck }: { deck: GalleryDeck }) {
  const [slideIndex, setSlideIndex] = useState(0);
  const [sourceOpen, setSourceOpen] = useState(false);
  const baseId = useId();
  const slide = deck.slides[Math.min(slideIndex, deck.slides.length - 1)] ?? deck.slides[0];
  if (!slide) return null;

  return (
    <article className="gallery-card">
      <header className="gallery-card-heading">
        <div>
          <h3>{deck.name}</h3>
          <p>{deck.blurb}</p>
          {deck.id === "quarterly-review" && <a href="#quarterly-review">Customize this review</a>}
        </div>
        <a className="button button-secondary button-small" href={deck.downloadUrl} download={`${deck.id}.pptx`}>
          <Download aria-hidden="true" />
          .pptx
        </a>
      </header>

      <div
        className="gallery-stage"
        role="img"
        aria-label={`Compiled presentation snapshot, slide ${(slide.index ?? 0) + 1} of ${deck.slides.length}`}
      >
        <SnapshotStage html={slide.html} />
      </div>

      {deck.slides.length > 1 && (
        <div className="gallery-dots" role="tablist" aria-label="Slides for this gallery deck">
          {deck.slides.map((entry) => (
            <button
              key={entry.index}
              type="button"
              role="tab"
              aria-selected={entry.index === slide.index}
              aria-label={`Show slide ${entry.index + 1}`}
              className={entry.index === slide.index ? "is-active" : undefined}
              onClick={() => setSlideIndex(entry.index)}
            >
              {entry.index + 1}
            </button>
          ))}
        </div>
      )}

      <div className="gallery-source">
        <button
          type="button"
          aria-expanded={sourceOpen}
          aria-controls={`${baseId}-source`}
          onClick={() => setSourceOpen((open) => !open)}
        >
          <FileCode2 aria-hidden="true" />
          View source
        </button>
        <div id={`${baseId}-source`} className="gallery-source-panel" hidden={!sourceOpen}>
          <pre>
            <code>{deck.source}</code>
          </pre>
        </div>
      </div>
    </article>
  );
}

export function GallerySection(): ReactNode {
  return (
    <section id="gallery" className="gallery-section section-frame" aria-labelledby="gallery-title">
      <div className="section-heading">
        <div>
          <p className="eyebrow">Gallery</p>
          <h2 id="gallery-title">More examples</h2>
        </div>
        <p>
          Each preview is the HTML the compiler wrote for that deck. Download the PowerPoint to edit it, or open the
          source to see the TSX that produced it.
        </p>
      </div>
      <div className="gallery-grid">
        {galleryDecks.map((deck) => (
          <DeckCard key={deck.id} deck={deck} />
        ))}
      </div>
    </section>
  );
}
