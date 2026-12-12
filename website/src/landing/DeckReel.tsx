import { ArrowLeft, ArrowRight, ArrowUpRight } from "lucide-react";
import { useEffect, useRef, useState } from "react";
import { library, TemplatePreview } from "../gallery/TemplateLibrary";
import { SnapshotStage } from "../gallery/SnapshotStage";

// Keep the opening spread in warm, cool and pink tones.
const first = ["swiss", "editorial", "venture"];
const order = (slug: string) => (first.includes(slug) ? first.indexOf(slug) : first.length);
const decks = [...library].sort((a, b) => order(a.slug) - order(b.slug));

export function DeckReel() {
  const [index, setIndex] = useState(1);
  const [preview, setPreview] = useState<(typeof library)[number]>();
  const opener = useRef<HTMLButtonElement | null>(null);
  useEffect(() => {
    if (!preview && opener.current) {
      opener.current.focus({ preventScroll: true });
      opener.current = null;
    }
  }, [preview]);
  const start = useRef<number | null>(null);
  const at = (offset: number) => (index + offset + decks.length) % decks.length;
  const current = decks[index]!;
  return (
    <section
      className="deck-reel"
      aria-label="Featured presentations"
      onKeyDown={(event) => {
        if (preview || event.altKey || event.ctrlKey || event.metaKey) return;
        if (event.key === "ArrowRight") setIndex(at(1));
        if (event.key === "ArrowLeft") setIndex(at(-1));
      }}
    >
      <div
        className="deck-line"
        onTouchStart={(event) => {
          start.current = event.touches[0]?.clientX ?? null;
        }}
        onTouchEnd={(event) => {
          if (start.current === null) return;
          const distance = (event.changedTouches[0]?.clientX ?? start.current) - start.current;
          if (Math.abs(distance) > 48) setIndex(at(distance < 0 ? 1 : -1));
          start.current = null;
        }}
      >
        {[-2, -1, 0, 1, 2].map((offset) => {
          const item = decks[at(offset)]!;
          return (
            <button
              type="button"
              key={item.slug}
              inert={Math.abs(offset) > 1}
              data-position={offset}
              className="deck-tile"
              aria-label={"Open " + item.title + " presentation"}
              onClick={(event) => {
                opener.current = event.currentTarget;
                setPreview(item);
              }}
            >
              <SnapshotStage html={item.cover} />
              <span className="reel-open">
                View deck <ArrowUpRight size={16} />
              </span>
            </button>
          );
        })}
      </div>
      <div className="reel-bar">
        <button aria-label="Previous presentation" onClick={() => setIndex(at(-1))}>
          <ArrowLeft size={18} />
        </button>
        <span aria-live="polite">
          {current.title} <small>{current.count} slides</small>
        </span>
        <button aria-label="Next presentation" onClick={() => setIndex(at(1))}>
          <ArrowRight size={18} />
        </button>
      </div>
      {preview && (
        <TemplatePreview
          item={preview}
          dismiss={() => {
            setPreview(undefined);
          }}
        />
      )}
    </section>
  );
}
