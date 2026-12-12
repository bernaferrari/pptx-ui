import { ArrowRight, ArrowUpRight, Copy, Download } from "lucide-react";
import { lazy, Suspense, useEffect, useRef, useState } from "react";

import { heroDeck } from "./gallery/hero-deck";
import { SnapshotStage } from "./gallery/SnapshotStage";
import { ThemeSwitch, useAppearance } from "./landing/ThemeSwitch";
import { DeckReel } from "./landing/DeckReel";
import { SourceCode } from "./landing/SourceCode";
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
  "pnpm exec pptx-ui preview examples/gallery/hero-deck/deck.tsx",
] as const;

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
      <h2 id="review-title">Make the numbers yours</h2>
      <p>
        Try the quarterly review with your own sales data. Preview the slides here, then download your presentation.
      </p>
      <p>
        <a href="/gallery/quarterly-review/starter.zip" download>
          Download starter ZIP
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
    <section id="top" className="intro" aria-labelledby="hero-title">
      <h1 id="hero-title">
        PowerPoint in <em>React.</em>
      </h1>
      <p>Build slides with components. Export a PowerPoint file your team can edit, right down to the chart data.</p>
      <div className="intro-actions">
        <a className="button button-dark" href="/docs/">
          Get started <ArrowRight aria-hidden="true" />
        </a>
        <a className="button button-secondary" href="#gallery">
          Browse templates
        </a>
      </div>
      <DeckReel />
    </section>
  );
}

function HowItWorks() {
  return (
    <section id="how-it-works" className="walkthrough section-frame" aria-labelledby="how-title">
      <div className="section-heading">
        <div>
          <p className="eyebrow">How it works</p>
          <h2 id="how-title">
            From JSX to <em>.pptx</em>
          </h2>
        </div>
        <p>
          One array feeds the table and chart. Change the data in React, or open the exported file and edit a cell
          directly in PowerPoint.
        </p>
      </div>
      <figure className="hero-example">
        <SourceCode source={heroDeck.source} label="deck.tsx" />
        <div className="hero-slide">
          <div role="img" aria-label="Seedling counts in a native table and a paired bar chart">
            <SnapshotStage html={heroDeck.slide.html} />
          </div>
          <a className="slide-download" href={heroDeck.downloadUrl} download="hero-deck.pptx">
            <Download size={16} aria-hidden="true" /> Download this slide (.pptx)
          </a>
        </div>
      </figure>
    </section>
  );
}

function Agents() {
  return (
    <section id="agents" className="agent-guide section-frame" aria-labelledby="agents-title">
      <div>
        <p className="eyebrow">For AI agents</p>
        <h2 id="agents-title">
          Edit one slide <em>at a time.</em>
        </h2>
        <p>
          Connect your agent to the MCP server. It can find a chart by ID, update its values, and render the slide for
          review. Every edit checks the current revision and can be undone.
        </p>
        <a className="button button-secondary" href="/docs/guides/agent-guide/">
          Agent guide <ArrowRight aria-hidden="true" />
        </a>
      </div>
      <SourceCode source={MCP_CONFIG} label="MCP client config" />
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
        <h2 id="closing-title">Build your first slide.</h2>
        <p>
          From a local checkout, run these commands to open the seed trial example. Save a change to the TSX to see the
          preview update.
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
  const { appearance, system, choose } = useAppearance();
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
    <div className="page-shell landing" data-appearance={appearance}>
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
          <a href="#gallery" onClick={closeMenu}>
            Templates
          </a>
          <a href="/docs/components/">Components</a>
          <a href="#agents" onClick={closeMenu}>
            AI agents
          </a>
          <a href="/docs/">Docs</a>
          <a className="button button-secondary button-small nav-cta" href="https://github.com/bernaferrari/pptx-ui">
            GitHub <ArrowUpRight aria-hidden="true" />
          </a>
        </nav>
        <ThemeSwitch appearance={appearance} system={system} choose={choose} />
      </header>
      <main id="main-content">
        <Hero />
        <HowItWorks />
        <Agents />
        <DeferredGallery />
        <ReviewExample />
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
