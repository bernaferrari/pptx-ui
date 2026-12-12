import { Download, FileCode2 } from "lucide-react";
import { lazy, Suspense, useId, useState } from "react";
import type { ReactNode } from "react";

import { galleryDecks } from "./gallery-data";
import type { GalleryDeck } from "./gallery-data";

import { Showcase } from "./Showcase";
import { SnapshotStage } from "./SnapshotStage";

const TemplateLibrary = lazy(async () => ({ default: (await import("./TemplateLibrary")).TemplateLibrary }));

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
        <div className="gallery-dots" role="group" aria-label={`Slides for ${deck.name}`}>
          {deck.slides.map((entry) => (
            <button
              key={entry.index}
              type="button"
              aria-pressed={entry.index === slide.index}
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
    <section id="gallery" className="gallery-section section-frame" aria-label="Templates and examples">
      <Suspense
        fallback={
          <div className="gallery-loading" role="status">
            Loading templates…
          </div>
        }
      >
        <TemplateLibrary />
      </Suspense>
      <div className="section-heading">
        <div>
          <p className="eyebrow">Showcase</p>
          <h2 id="gallery-title">The editable slide</h2>
        </div>
        <p>
          Explore eight slides made with React. Download the deck to rearrange the cover art, edit the chart or try your
          own colors.
        </p>
      </div>
      <Showcase />
      <h3 className="gallery-more">More examples</h3>
      <div className="gallery-grid">
        {galleryDecks.map((deck) => (
          <DeckCard key={deck.id} deck={deck} />
        ))}
      </div>
    </section>
  );
}
