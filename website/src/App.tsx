import { ArrowRight, Check, Copy, Download } from "lucide-react";
import { lazy, Suspense, useEffect, useRef, useState } from "react";

import { heroDeck } from "./gallery/hero-deck";
import { SnapshotStage } from "./gallery/SnapshotStage";
import { SourceCode, Terminal } from "./landing/SourceCode";
import { enterStudioStageIfHosted } from "./studio/stage";

const EditorStudio = lazy(async () => {
  const module = await import("./editor");
  return { default: module.EditorStudio };
});

const GallerySection = lazy(async () => {
  const module = await import("./gallery/GallerySection");
  return { default: module.GallerySection };
});

const SETUP_COMMANDS = [
  "pnpm install --frozen-lockfile",
  "pnpm build",
  "cp examples/gallery/hero-deck/deck.tsx seeds.tsx",
  "pnpm exec pptx-ui preview seeds.tsx",
] as const;

const EDIT_CALL = `{
  "deck": "deck.tsx",
  "baseRevision": "<revision from open_deck>",
  "reason": "State the covered-bench result",
  "operations": [
    { "type": "set-text", "targetId": "finding",
      "text": "Covering the bench raised every mix." }
  ]
}`;

const MCP_CONFIG = `{
  "mcpServers": {
    "pptx-ui": { "command": "pnpm", "args": ["exec", "pptx-ui", "mcp"] }
  }
}`;

function DeferredGallery() {
  const boundary = useRef<HTMLElement>(null);
  const [ready, setReady] = useState(false);
  useEffect(() => {
    if (ready) return undefined;
    const target = boundary.current;
    // A link straight to the examples should not wait for a scroll.
    if (!target || typeof IntersectionObserver !== "function" || window.location.hash === "#gallery") {
      setReady(true);
      return undefined;
    }
    const observer = new IntersectionObserver(
      (entries) => {
        if (!entries.some((entry) => entry.isIntersecting)) return;
        setReady(true);
        observer.disconnect();
      },
      { rootMargin: "600px 0px" },
    );
    observer.observe(target);
    return () => observer.disconnect();
  }, [ready]);
  if (ready)
    return (
      <Suspense
        fallback={
          <section id="gallery" className="gallery-loading section-frame" role="status">
            Loading examples…
          </section>
        }
      >
        <GallerySection />
      </Suspense>
    );
  return <section ref={boundary} id="gallery" className="gallery-loading section-frame" aria-label="Examples" />;
}

const QuarterlyReview = lazy(() => import("./gallery/QuarterlyReview"));

function ReviewExample() {
  const [open, setOpen] = useState(window.location.hash === "#quarterly-review");
  useEffect(() => {
    const followLink = () => {
      if (window.location.hash === "#quarterly-review") setOpen(true);
    };
    window.addEventListener("hashchange", followLink);
    return () => window.removeEventListener("hashchange", followLink);
  }, []);
  return (
    <section id="quarterly-review" className="section-frame review-example" aria-labelledby="review-title">
      <h2 id="review-title">Build your quarterly review</h2>
      <p>
        Turn regional sales into a branded deck with an editable revenue chart, a ledger and a click-through discussion.
      </p>
      <p>
        <a href="/gallery/quarterly-review/starter.zip" download>
          Download the quarterly review starter
        </a>{" "}
        · Unzip, run <code>npm install</code>, then <code>npm run build</code>.
      </p>
      {open ? (
        <Suspense fallback={<p role="status">Loading review…</p>}>
          <QuarterlyReview />
        </Suspense>
      ) : (
        <button className="button button-primary" onClick={() => setOpen(true)}>
          Edit review data
        </button>
      )}
    </section>
  );
}

function BrandMark() {
  return <img className="brand-mark" src="/favicon.svg" alt="" width="28" height="28" />;
}

function Hero() {
  return (
    <section id="top" className="hero section-frame" aria-labelledby="hero-title">
      <div className="hero-copy">
        <p className="eyebrow">Open source · alpha</p>
        <h1 id="hero-title">Write slides in React. Ship a real PowerPoint file.</h1>
        <div className="hero-side">
          <p className="hero-description">
            PPTX UI compiles TSX into a <code>.pptx</code> made of native text boxes, tables and charts that anyone can
            edit. Text is measured before export, so a title that doesn’t fit fails the build instead of spilling off
            the slide.
          </p>
          <div className="hero-actions">
            <a className="button button-primary" href="/docs/">
              Get started <ArrowRight aria-hidden="true" />
            </a>
            <a className="button button-secondary" href="#quarterly-review">
              Try the quarterly review
            </a>
            <a className="button button-secondary" href={heroDeck.downloadUrl} download="hero-deck.pptx">
              <Download aria-hidden="true" /> Download this slide (.pptx)
            </a>
          </div>
        </div>
      </div>
      <figure className="hero-example">
        <SourceCode source={heroDeck.source} label="deck.tsx" />
        <div className="hero-arrow" aria-hidden="true">
          <ArrowRight />
        </div>
        <div className="hero-slide">
          <div
            role="img"
            aria-label="The compiled slide: a label, the title “Every mix grew better under cover.” and a three-column table of seedling counts for three seed mixes"
          >
            <SnapshotStage html={heroDeck.slide.html} />
          </div>
          <p className="hero-slide-note">
            <Check aria-hidden="true" /> In PowerPoint the table is a table. Click a cell to change a count.
          </p>
        </div>
        <figcaption>
          Left: the complete source. Right: the slide it compiles to, drawn from the same measured layout the{" "}
          <code>.pptx</code> is written from.
        </figcaption>
      </figure>
    </section>
  );
}

function HowItWorks() {
  return (
    <section id="how-it-works" className="how-section section-frame" aria-labelledby="how-title">
      <div className="section-heading">
        <div>
          <p className="eyebrow">How it works</p>
          <h2 id="how-title">The compiler checks the slide before PowerPoint opens it.</h2>
        </div>
        <p>
          A deck is a tree of components with stable IDs. The compiler lays it out in points, measures every line of
          text, reports what doesn’t fit, then writes the file.
        </p>
      </div>
      <div className="how-layout">
        <ol className="how-steps">
          <li>
            <b>Write</b>
            <p>
              Compose <code>Slide</code>, <code>Text</code>, <code>Table</code>, <code>Chart</code> and <code>Box</code>
              , or the patterns built from them. Style with flexbox props in points, theme tokens or Tailwind classes.
            </p>
          </li>
          <li>
            <b>Lay out</b>
            <p>
              Yoga computes the flexbox layout. Skia measures text with the deck’s fonts, so the compiler knows where
              each line breaks and shrinks text only down to the <code>minFontSize</code> you allow.
            </p>
          </li>
          <li>
            <b>Check</b>
            <p>
              Lint runs on the measured layout: <code>text/overflow</code>, <code>text/small-font</code>,{" "}
              <code>layout/out-of-bounds</code>, <code>a11y/low-contrast</code>, <code>font/missing</code> and more.
              Each diagnostic names the source line and element ID.
            </p>
          </li>
          <li>
            <b>Export</b>
            <p>
              One build writes the <code>.pptx</code>, an HTML preview, a layout snapshot in points and a manifest of
              every object. <code>pptx-ui diff</code> compares two snapshots in CI.
            </p>
          </li>
        </ol>
        <div className="how-proof">
          <Terminal
            label="Terminal"
            lines={[
              { text: "pptx-ui build deck.tsx --out dist", kind: "command" },
              { text: "PPTX UI compilation failed with 1 error(s):" },
              {
                text: 'ERROR text/overflow (deck.tsx:17 <Text id="finding"> slide=results): Text does not fit at 25.0pt.',
                kind: "error",
              },
            ]}
          />
          <p>
            The same slide with a two-line title in a 44pt-high box. The compiler shrank it from 36pt to the title
            role’s 25pt floor, it still didn’t fit, and the strict build stopped.
          </p>
        </div>
      </div>
    </section>
  );
}

function Agents() {
  return (
    <section id="agents" className="agents-section section-frame" aria-labelledby="agents-title">
      <div className="agents-layout">
        <div className="agents-copy">
          <p className="eyebrow eyebrow-on-dark">For agents</p>
          <h2 id="agents-title">Agents edit by ID, against a revision they’ve read.</h2>
          <p>
            <code>pptx-ui mcp</code> starts an MCP server over stdio with nine tools: open, inspect, check, edit, undo,
            render, save and export a deck, plus the authoring guide.
          </p>
          <ul className="agents-list">
            <li>
              Every edit names its base revision. A stale one is refused, so an agent can’t overwrite a change it hasn’t
              seen.
            </li>
            <li>
              Edits return diagnostics for the slides they touched, and <code>render_slide</code> returns a PNG the
              agent can look at.
            </li>
            <li>
              <code>save_deck</code> writes text and prop changes back into your TSX. Run it with <code>dryRun</code>{" "}
              first to see the diff.
            </li>
            <li>
              The server reads and writes only inside the folder it started in, and won’t replace a file unless asked
              to.
            </li>
          </ul>
          <a className="button button-light" href="/docs/guides/edit-one-slide/">
            Read the editing guide <ArrowRight aria-hidden="true" />
          </a>
        </div>
        <div className="agents-code">
          <SourceCode source={EDIT_CALL} label="edit_deck arguments" />
          <SourceCode source={MCP_CONFIG} label="MCP client config" />
        </div>
      </div>
    </section>
  );
}

function StudioNote() {
  return (
    <section id="studio" className="studio-note section-frame" aria-labelledby="studio-title">
      <div>
        <p className="eyebrow">Experimental</p>
        <h2 id="studio-title">Studio, a local editor</h2>
      </div>
      <p>
        Studio connects to the compiler on your machine. Select an element, change its text or spacing, and each change
        becomes a patch on the deck, never a pixel move. Start it from a checkout with <code>pnpm studio</code>.
      </p>
      <a className="button button-secondary" href="#editor">
        Open Studio <ArrowRight aria-hidden="true" />
      </a>
    </section>
  );
}

function GetStarted({ onCopy }: { onCopy: () => void }) {
  return (
    <section id="get-started" className="closing-cta section-frame" aria-labelledby="closing-title">
      <div>
        <p className="eyebrow eyebrow-on-dark">Get started</p>
        <h2 id="closing-title">Run the slide above on your machine.</h2>
        <p>
          Packages aren’t on npm yet. Clone the repository with Node.js 24.15+ and pnpm 12, copy the seed-trial deck and
          open the preview URL it prints. Edit the TSX and the preview updates.
        </p>
        <a className="button button-light" href="/docs/">
          Read the guide <ArrowRight aria-hidden="true" />
        </a>
      </div>
      <div className="closing-commands">
        <pre>
          <code>
            {SETUP_COMMANDS.map((command) => (
              <span key={command}>
                <span className="term-prompt" aria-hidden="true">
                  ${" "}
                </span>
                {command}
                {"\n"}
              </span>
            ))}
          </code>
        </pre>
        <button className="button button-on-dark button-small" type="button" onClick={onCopy}>
          <Copy aria-hidden="true" /> Copy commands
        </button>
      </div>
    </section>
  );
}

export function App() {
  const [menuOpen, setMenuOpen] = useState(false);
  const [toast, setToast] = useState<string>();
  const [stage, setStage] = useState(() => typeof window !== "undefined" && enterStudioStageIfHosted());

  useEffect(() => {
    const sync = () => setStage(enterStudioStageIfHosted());
    sync();
    window.addEventListener("hashchange", sync);
    return () => window.removeEventListener("hashchange", sync);
  }, []);

  useEffect(() => {
    const skip = document.querySelector(".skip-link");
    if (skip instanceof HTMLAnchorElement) skip.href = stage ? "#studio-canvas" : "#main-content";
  }, [stage]);

  useEffect(() => {
    if (!toast) return undefined;
    const timer = window.setTimeout(() => setToast(undefined), 3000);
    return () => window.clearTimeout(timer);
  }, [toast]);

  const copyCommands = async () => {
    const text = SETUP_COMMANDS.join("\n");
    try {
      await navigator.clipboard.writeText(text);
      setToast("Commands copied.");
    } catch {
      setToast("Copy failed. Select the commands and copy them.");
    }
  };

  const closeMenu = () => setMenuOpen(false);

  if (stage) {
    return (
      <div className="page-shell" data-stage="editor">
        <header className="site-header">
          <a className="brand" href="#top" aria-label="PPTX UI home">
            <BrandMark />
            <span>PPTX UI</span>
          </a>
          <nav className="site-nav" aria-label="Main navigation">
            <a href="/docs/">Docs</a>
          </nav>
        </header>
        <main id="main-content">
          <section id="editor" className="studio-section" aria-label="Studio">
            <Suspense
              fallback={
                <div className="studio studio-loading" role="status">
                  Loading Studio…
                </div>
              }
            >
              <EditorStudio onToast={setToast} />
            </Suspense>
          </section>
        </main>
        {toast && (
          <div className="toast is-visible" role="status" aria-live="polite" aria-atomic="true">
            {toast}
          </div>
        )}
      </div>
    );
  }

  return (
    <div className="page-shell">
      <header className={`site-header ${menuOpen ? "nav-open" : ""}`}>
        <a className="brand" href="#top" aria-label="PPTX UI home">
          <BrandMark />
          <span>PPTX UI</span>
        </a>
        <button
          className="menu-toggle"
          type="button"
          aria-label="Toggle navigation"
          aria-expanded={menuOpen}
          aria-controls="site-nav"
          onClick={() => setMenuOpen((open) => !open)}
        >
          <span />
          <span />
        </button>
        <nav id="site-nav" className="site-nav" aria-label="Main navigation">
          <a href="#how-it-works" onClick={closeMenu}>
            How it works
          </a>
          <a href="#agents" onClick={closeMenu}>
            Agents
          </a>
          <a href="#gallery" onClick={closeMenu}>
            Templates
          </a>
          <a href="/docs/components/">Components</a>
          <a href="/docs/">Docs</a>
          <a href="https://github.com/bernaferrari/pptx-ui">GitHub</a>
          <a className="button button-dark button-small nav-cta" href="#get-started" onClick={closeMenu}>
            Get started
          </a>
        </nav>
      </header>
      <main id="main-content">
        <Hero />
        <HowItWorks />
        <Agents />
        <ReviewExample />
        <DeferredGallery />
        <StudioNote />
        <GetStarted onCopy={() => void copyCommands()} />
      </main>
      <footer className="site-footer">
        <a className="brand" href="#top" aria-label="PPTX UI home">
          <BrandMark />
          <span>PPTX UI</span>
        </a>
        <p>Alpha software. Check exported decks in the apps your audience uses.</p>
        <div>
          <a href="https://github.com/bernaferrari/pptx-ui">GitHub</a>
          <a href="/docs/">Getting started</a>
          <a href="/docs/components/">Components</a>
          <a href="/docs/guides/agent-guide/">Agent guide</a>
          <a href="/docs/guides/compatibility/">Compatibility</a>
        </div>
      </footer>
      {toast && (
        <div className="toast is-visible" role="status" aria-live="polite" aria-atomic="true">
          {toast}
        </div>
      )}
    </div>
  );
}
