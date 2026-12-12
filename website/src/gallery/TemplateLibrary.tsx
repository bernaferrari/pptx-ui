import { ArrowLeft, ArrowRight, ArrowUpRight, Check, Copy, Download, FileCode2, X } from "lucide-react";
import { useEffect, useRef, useState } from "react";
import entries from "../../../examples/gallery/dist/templates.catalog.json";
import type { SlideSnapshot } from "./gallery-data";
import { SnapshotStage } from "./SnapshotStage";

interface Template {
  slug: string;
  name: string;
  deck: string;
  title: string;
  collection: string;
  group: string;
  count: number;
  components: string[];
  cover: string;
  description: string;
}
export const library: Template[] = entries;
const filters = ["All", ...new Set(library.map((item) => item.group))];
const previews = import.meta.glob<string>("../../../examples/gallery/dist/*/*.slides.json", {
  query: "?url",
  import: "default",
  eager: true,
});

export function TemplatePreview({ item, dismiss }: { item: Template; dismiss: () => void }) {
  const dialog = useRef<HTMLDialogElement>(null);
  const [index, setIndex] = useState(0);
  const [slides, setSlides] = useState<SlideSnapshot[]>();
  const [attempt, setAttempt] = useState(0);
  const [failed, setFailed] = useState(false);
  const [copy, setCopy] = useState<"idle" | "done" | "manual">("idle");
  const command = "npx pptx-ui add " + item.name;
  const base = "/gallery/" + item.deck + "/";
  const step = (amount: number) => setIndex((current) => (current + amount + item.count) % item.count);
  useEffect(() => {
    const panel = dialog.current!;
    panel.showModal();
    return () => panel.close();
  }, []);
  useEffect(() => {
    const controller = new AbortController();
    const url = previews[`../../../examples/gallery/dist/${item.deck}/${item.deck}.slides.json`];
    async function load() {
      if (!url) throw new Error("Missing slide previews");
      const response = await fetch(url, { signal: controller.signal });
      if (!response.ok) throw new Error("Could not load slides");
      const frames: SlideSnapshot[] = await response.json();
      if (frames.length !== item.count) throw new Error("Incomplete deck");
      if (!controller.signal.aborted) setSlides(frames);
    }
    void load().catch(() => {
      if (!controller.signal.aborted) setFailed(true);
    });
    return () => controller.abort();
  }, [item, attempt]);
  useEffect(() => {
    if (copy !== "done") return;
    const timer = setTimeout(() => setCopy("idle"), 2000);
    return () => clearTimeout(timer);
  }, [copy]);
  return (
    <dialog
      className="template-dialog"
      ref={dialog}
      aria-labelledby="template-name"
      onCancel={dismiss}
      onClick={(event) => {
        if (event.target === event.currentTarget) dismiss();
      }}
      onKeyDown={(event) => {
        if (!slides || event.altKey || event.ctrlKey || event.metaKey) return;
        if (event.key === "ArrowLeft" || event.key === "ArrowRight") {
          event.preventDefault();
          step(event.key === "ArrowLeft" ? -1 : 1);
        }
        if (event.key === "Home" || event.key === "End") {
          event.preventDefault();
          setIndex(event.key === "Home" ? 0 : item.count - 1);
        }
      }}
    >
      <div className="template-inner">
        <header>
          <h3 id="template-name">{item.title}</h3>
          <button type="button" aria-label="Close preview" onClick={dismiss}>
            <X />
          </button>
        </header>
        <div className="template-detail">
          <div className="template-canvas">
            <SnapshotStage html={slides?.[index]?.html ?? item.cover} accessible />
            <div className="showcase-controls">
              <button type="button" disabled={!slides} aria-label="Previous slide" onClick={() => step(-1)}>
                <ArrowLeft />
              </button>
              {failed ? (
                <button
                  className="template-retry"
                  type="button"
                  onClick={() => {
                    setFailed(false);
                    setAttempt((n) => n + 1);
                  }}
                >
                  Retry preview
                </button>
              ) : (
                <span aria-live="polite">{slides ? `Slide ${index + 1} of ${item.count}` : "Loading slides…"}</span>
              )}
              <button type="button" disabled={!slides} aria-label="Next slide" onClick={() => step(1)}>
                <ArrowRight />
              </button>
            </div>
          </div>
          <aside>
            <p className="eyebrow">{item.collection}</p>
            <p>{item.description}</p>
            <div className="template-files">
              <a className="button button-dark" download={item.slug + ".pptx"} href={base + item.deck + ".pptx"}>
                <Download aria-hidden="true" />
                PowerPoint
              </a>
              <a className="button button-secondary" download={item.slug + ".zip"} href={base + "starter.zip"}>
                <FileCode2 aria-hidden="true" />
                Source ZIP
              </a>
            </div>
            <h4>Reusable components</h4>
            <p className="template-exports">{item.components.join(" · ")}</p>
            <h4>Add to your project</h4>
            <button
              type="button"
              className="template-command"
              onClick={async () => {
                try {
                  await navigator.clipboard.writeText(command);
                  setCopy("done");
                } catch {
                  setCopy("manual");
                }
              }}
              aria-label={"Copy " + command}
            >
              <code>{command}</code>
              {copy === "done" ? <Check /> : <Copy />}
            </button>
            <span role="status">
              {copy === "done" ? "Command copied" : copy === "manual" ? "Select the command to copy it manually." : ""}
            </span>
          </aside>
        </div>
      </div>
    </dialog>
  );
}

export function TemplateLibrary() {
  const [filter, setFilter] = useState("All");
  const [current, setCurrent] = useState<Template>();
  const opener = useRef<HTMLButtonElement | null>(null);
  useEffect(() => {
    if (!current && opener.current) {
      opener.current.focus({ preventScroll: true });
      opener.current = null;
    }
  }, [current]);
  const visible = library.filter((item) => filter === "All" || item.group === filter);
  return (
    <section className="template-library" aria-labelledby="templates-title">
      <div className="section-heading">
        <div>
          <p className="eyebrow">Templates</p>
          <h2 id="templates-title">Start with a full deck</h2>
        </div>
        <p>
          Explore {library.length} collections and {library.reduce((n, item) => n + item.count, 0)} slides. Edit the
          artwork in PowerPoint or reuse the React components in your own deck.
        </p>
      </div>
      <div className="template-toolbar">
        <div className="template-filters" role="group" aria-label="Filter templates">
          {filters.map((group) => (
            <button key={group} type="button" aria-pressed={group === filter} onClick={() => setFilter(group)}>
              {group}
            </button>
          ))}
        </div>
        <a
          className="button button-secondary button-small"
          href="/gallery/templates.zip"
          download="pptx-ui-templates.zip"
        >
          <Download aria-hidden="true" />
          Download all templates
        </a>
      </div>
      <div className="template-grid">
        {visible.map((item) => (
          <button
            type="button"
            className="template-cover"
            key={item.slug}
            aria-label={"Preview " + item.title}
            onClick={(event) => {
              opener.current = event.currentTarget;
              setCurrent(item);
            }}
          >
            <SnapshotStage html={item.cover} />
            <span className="template-info">
              <strong>{item.title}</strong>
              <span>
                {item.collection} · {item.count} slides
              </span>
              <ArrowUpRight aria-hidden="true" />
            </span>
          </button>
        ))}
      </div>
      {current && <TemplatePreview item={current} dismiss={() => setCurrent(undefined)} />}
    </section>
  );
}
