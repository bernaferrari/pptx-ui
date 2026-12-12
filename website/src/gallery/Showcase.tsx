import { ArrowLeft, ArrowRight, Download, FileCode2 } from "lucide-react";
import { useState } from "react";
import slides from "../../../examples/gallery/dist/showcase/showcase.slides.json";
import { SnapshotStage } from "./SnapshotStage";

const chapters = [
  "The editable slide",
  "What you can change",
  "From React to PowerPoint",
  "The color palette",
  "Portable artwork",
  "Writing with data",
  "Tables and charts",
  "Build your own slide",
];

export function Showcase() {
  const [index, setIndex] = useState(0);
  const slide = slides[index]!;
  const step = (offset: number) => setIndex((current) => (current + offset + slides.length) % slides.length);
  return (
    <article
      className="showcase"
      aria-label="The editable slide"
      onKeyDown={(event) => {
        if (event.altKey || event.metaKey || event.ctrlKey) return;
        if (event.key === "ArrowRight" || event.key === "ArrowLeft") {
          event.preventDefault();
          step(event.key === "ArrowRight" ? 1 : -1);
        }
      }}
    >
      <div className="showcase-viewer">
        <SnapshotStage html={slide.html} accessible />
        <div className="showcase-controls">
          <button type="button" aria-label="Previous slide" onClick={() => step(-1)}>
            <ArrowLeft />
          </button>
          <span aria-live="polite" aria-atomic="true">
            {index + 1} / {slides.length} <strong>{chapters[index]}</strong>
          </span>
          <button type="button" aria-label="Next slide" onClick={() => step(1)}>
            <ArrowRight />
          </button>
        </div>
      </div>
      <div className="showcase-side">
        <ol aria-label="Choose a slide">
          {slides.map(({ index: i }) => (
            <li key={i}>
              <button type="button" aria-current={index === i ? "step" : undefined} onClick={() => setIndex(i)}>
                <span>{String(i + 1).padStart(2, "0")}</span>
                {chapters[i]}
              </button>
            </li>
          ))}
        </ol>
        <div className="showcase-downloads">
          <a className="button button-dark" download="the-editable-slide.pptx" href="/gallery/showcase/showcase.pptx">
            <Download aria-hidden="true" />
            PowerPoint
          </a>
          <a className="button button-secondary" download="the-editable-slide.zip" href="/gallery/showcase/starter.zip">
            <FileCode2 aria-hidden="true" />
            Source
          </a>
        </div>
      </div>
    </article>
  );
}
