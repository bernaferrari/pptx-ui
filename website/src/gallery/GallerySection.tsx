import { ArrowLeft, ArrowRight, Download, FileCode2, X } from "lucide-react";
import { useRef, useState } from "react";
import type { ReactNode } from "react";

import { SourceCode } from "../landing/SourceCode";
import { galleryDecks } from "./gallery-data";
import type { GalleryDeck } from "./gallery-data";

import { Showcase } from "./Showcase";
import { SnapshotStage } from "./SnapshotStage";
import { TemplateLibrary } from "./TemplateLibrary";

function DeckCard({ deck }: { deck: GalleryDeck }) {
  const [slideIndex, setSlideIndex] = useState(0);
  const [sourceOpen, setSourceOpen] = useState(false);
  const dialog = useRef<HTMLDialogElement>(null);
  const slide = deck.slides[Math.min(slideIndex, deck.slides.length - 1)] ?? deck.slides[0];
  if (!slide) return null;
  const step = (direction: number) =>
    setSlideIndex((index) => (index + direction + deck.slides.length) % deck.slides.length);

  return (
    <article className="gallery-card">
      <header className="gallery-card-heading">
        <h3>{deck.name}</h3>
        <p>
          {deck.blurb} {deck.id === "quarterly-review" && <a href="#quarterly-review">Customize this review</a>}
        </p>
      </header>

      <div
        className="gallery-stage"
        role="img"
        aria-label={`Compiled presentation snapshot, slide ${(slide.index ?? 0) + 1} of ${deck.slides.length}`}
      >
        <SnapshotStage html={slide.html} />
      </div>

      {deck.slides.length > 1 && (
        <div
          className="gallery-dots"
          role="group"
          aria-label={`Slides for ${deck.name}`}
          onKeyDown={(event) => {
            if (event.altKey || event.ctrlKey || event.metaKey) return;
            if (event.key !== "ArrowLeft" && event.key !== "ArrowRight") return;
            event.preventDefault();
            step(event.key === "ArrowLeft" ? -1 : 1);
          }}
        >
          <button type="button" className="gallery-arrow" aria-label="Previous slide" onClick={() => step(-1)}>
            <ArrowLeft size={18} aria-hidden="true" />
          </button>
          <span className="visually-hidden" aria-live="polite" aria-atomic="true">
            Slide {slideIndex + 1} of {deck.slides.length}
          </span>
          {deck.slides.map((entry) => (
            <button
              key={entry.index}
              type="button"
              aria-pressed={entry.index === slide.index}
              aria-label={`Show slide ${entry.index + 1}`}
              onClick={() => setSlideIndex(entry.index)}
            >
              {entry.index + 1}
            </button>
          ))}
          <button type="button" className="gallery-arrow" aria-label="Next slide" onClick={() => step(1)}>
            <ArrowRight size={18} aria-hidden="true" />
          </button>
        </div>
      )}

      <div className="gallery-actions">
        <button
          type="button"
          aria-haspopup="dialog"
          onClick={() => {
            setSourceOpen(true);
            dialog.current?.showModal();
          }}
        >
          <FileCode2 aria-hidden="true" />
          View source
        </button>
        <a href={deck.downloadUrl} download={`${deck.id}.pptx`}>
          <Download aria-hidden="true" />
          Download .pptx
        </a>
      </div>
      <dialog
        ref={dialog}
        className="source-dialog"
        aria-label={`${deck.name} source`}
        onClick={(event) => {
          if (event.target === event.currentTarget) event.currentTarget.close();
        }}
        onClose={() => setSourceOpen(false)}
      >
        <div>
          <button
            type="button"
            className="source-close"
            aria-label="Close source"
            onClick={() => dialog.current?.close()}
          >
            <X size={18} />
          </button>
          {sourceOpen && <SourceCode label={`${deck.id}.tsx`} source={deck.source} />}
        </div>
      </dialog>
    </article>
  );
}

export function GallerySection(): ReactNode {
  return (
    <section id="gallery" className="gallery-section section-frame" aria-label="Templates and examples">
      <TemplateLibrary />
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
