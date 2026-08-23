import { ArrowDown, ArrowRight, ArrowUpRight, Check, Copy } from "lucide-react";
import { lazy, Suspense, useEffect, useState } from "react";

import { enterStudioStageIfHosted } from "./studio/stage";

const EditorStudio = lazy(async () => {
  const module = await import("./editor");
  return { default: module.EditorStudio };
});

function BrandMark() {
  return <span className="brand-mark" aria-hidden="true"><span /></span>;
}

function Hero() {
  return <section id="top" className="hero section-frame">
    <div className="hero-copy">
      <p className="eyebrow"><span className="eyebrow-dot" /> Presentation infrastructure</p>
      <h1>Build slides people <em>can edit.</em> Ship decks agents can prove.</h1>
      <p className="hero-description">The React Email of presentations. Compose in React, compile to native editable PowerPoint, and preview the same HTML the compiler writes.</p>
      <div className="hero-actions"><a className="button button-primary" href="#get-started">See the compose loop <ArrowDown aria-hidden="true" /></a><a className="button button-secondary" href="#editor">Optional local Studio <ArrowRight aria-hidden="true" /></a></div>
      <div className="hero-assurances" aria-label="PPTX UI highlights"><span><i className="assurance-icon"><Check aria-hidden="true" /></i> Native editable output</span><span><i className="assurance-icon"><Check aria-hidden="true" /></i> Semantic source ownership</span><span><i className="assurance-icon"><Check aria-hidden="true" /></i> Agent-ready proof bundles</span></div>
    </div>
    <div className="hero-object" role="img" aria-label="Abstract stack of a slide, semantic source, and native PowerPoint output">
      <div className="hero-object-note note-one"><span className="note-dot" /> source owned</div><div className="hero-object-note note-two"><span className="note-dot note-purple" /> native objects</div><div className="hero-card hero-card-back"><span className="hero-card-index">03</span></div><div className="hero-card hero-card-middle"><span className="hero-card-index">02</span></div>
      <div className="hero-card hero-card-front"><div className="mini-topline"><span /><b>Q3 board update</b><i>16:9</i></div><div className="mini-title">The work is<br /><strong>ready to review.</strong></div><div className="mini-metrics"><span><b>42%</b><i>growth</i></span><span><b>0</b><i>overflows</i></span><span><b>1</b><i>source</i></span></div><div className="mini-footer"><span /><span /><span /></div></div>
    </div>
  </section>;
}

function Workflow() {
  return <section id="workflow" className="workflow-section section-frame" aria-labelledby="workflow-title">
    <div className="section-heading"><div><p className="eyebrow"><span className="eyebrow-dot" /> The build loop</p><h2 id="workflow-title">Make presentations feel as reviewable as code.</h2></div><p>No flattened screenshots. No mystery tweaks. Just a clear path from intent to an editable artifact.</p></div>
    <ol className="workflow-grid">
      <li><span className="workflow-number">01</span><div className="workflow-icon source-icon" aria-hidden="true"><span /><span /><span /></div><h3>Compose</h3><p>Write a <code>.tsx</code> deck, then keep that source with the PowerPoint.</p><a href="#get-started" className="inline-link">Preview hello.tsx <ArrowRight aria-hidden="true" /></a></li>
      <li><span className="workflow-number">02</span><div className="workflow-icon compile-icon" aria-hidden="true"><span /><span /></div><h3>Compile</h3><p>Resolve theme tokens, layout, fonts, native objects, compatibility rules, and budgets.</p><span className="inline-stat"><i /> Native editable .pptx</span></li>
      <li><span className="workflow-number">03</span><div className="workflow-icon proof-icon" aria-hidden="true"><span>✓</span></div><h3>Prove</h3><p>Review diagnostics, semantic diffs, rendered output, and the exact source revision behind it.</p><span className="inline-stat"><i /> Proof attached to the deck</span></li>
    </ol>
  </section>;
}

function Patterns() {
  return <section id="patterns" className="patterns-section section-frame" aria-labelledby="patterns-title"><div className="patterns-layout"><div className="patterns-copy"><p className="eyebrow"><span className="eyebrow-dot" /> Source-owned patterns</p><h2 id="patterns-title">A better starting point than an empty slide.</h2><p>Every pattern carries its source, visual fixtures, content budget, and compatibility notes. Humans get confidence; agents get constraints.</p><a className="button button-secondary" href="#editor">Browse the registry <ArrowRight aria-hidden="true" /></a></div><div className="pattern-stack" aria-label="Presentation pattern cards"><a className="pattern-card pattern-board" href="#editor"><span className="pattern-label">BOARD UPDATE</span><b>Growth with<br />discipline.</b><i>Metric Grid</i><span className="pattern-arrow"><ArrowUpRight aria-hidden="true" /></span></a><a className="pattern-card pattern-research" href="#editor"><span className="pattern-label">RESEARCH BRIEF</span><b>Evidence in<br />the open.</b><i>Evidence Gap</i><span className="pattern-arrow"><ArrowUpRight aria-hidden="true" /></span></a><a className="pattern-card pattern-review" href="#editor"><span className="pattern-label">CUSTOMER REVIEW</span><b>One clear<br />takeaway.</b><i>QBR Summary</i><span className="pattern-arrow"><ArrowUpRight aria-hidden="true" /></span></a></div></div></section>;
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

  const copyInstall = async () => {
    const command = "pptx-ui preview examples/hello/deck.tsx";
    try {
      await navigator.clipboard.writeText(command);
      setToast("Preview command copied.");
    } catch {
      setToast(`Preview command: ${command}`);
    }
  };

  return <div className="page-shell" {...(stage ? { "data-stage": "editor" } : {})}>
    <header className={`site-header ${menuOpen ? "nav-open" : ""}`}>
      <a className="brand" href="#top" aria-label="PPTX UI home"><BrandMark /><span>PPTX UI</span></a>
      <button className="menu-toggle" type="button" aria-label="Toggle navigation" aria-expanded={menuOpen} aria-controls="site-nav" onClick={() => setMenuOpen((open) => !open)}><span /><span /></button>
      <nav id="site-nav" className="site-nav" aria-label="Main navigation"><a href="#get-started" onClick={() => setMenuOpen(false)}>Compose</a><a href="#workflow" onClick={() => setMenuOpen(false)}>How it works</a><a href="#patterns" onClick={() => setMenuOpen(false)}>Patterns</a><a href="#editor" onClick={() => setMenuOpen(false)}>Studio</a></nav>
      <div className="header-actions"><a className="text-link" href="#get-started">Read the docs</a><a className="button button-dark button-small" href="#get-started">Preview a deck <ArrowUpRight aria-hidden="true" /></a></div>
    </header>
    <main id="main-content">
      <Hero />
      <section id="editor" className="studio-section section-frame" aria-labelledby="studio-title"><div className="section-heading studio-heading"><div><p className="eyebrow"><span className="eyebrow-dot" /> Optional compiler client</p><h2 id="studio-title">Studio previews the artifact. It is not the document.</h2></div><p>The iframe is the compiled HTML. Semantic edits patch the deck and recompile. Use it to inspect targets and proof; author in React when the deck is real work.</p></div><Suspense fallback={<div className="studio studio-loading" role="status">Loading Studio…</div>}><EditorStudio onToast={setToast} /></Suspense></section>
      <Workflow />
      <Patterns />
      <section id="get-started" className="closing-cta section-frame" aria-labelledby="closing-title"><div><p className="eyebrow eyebrow-on-dark"><span className="eyebrow-dot" /> Make the next deck better</p><h2 id="closing-title">Write React. Preview the artifact.</h2><p>Compose a semantic deck, compile it, and inspect the same HTML and native PowerPoint the CLI writes. Studio is optional.</p></div><div className="closing-actions"><a className="button button-light" href="#editor">Open Studio <ArrowUpRight aria-hidden="true" /></a><button className="button button-on-dark" type="button" onClick={() => void copyInstall()}><code>pptx-ui preview examples/hello/deck.tsx</code><Copy aria-hidden="true" /></button></div></section>
    </main>
    <footer className="site-footer"><a className="brand" href="#top" aria-label="PPTX UI home"><BrandMark /><span>PPTX UI</span></a><p>The open presentation compiler for people and agents.</p><div><a href="#workflow">Architecture</a><a href="#patterns">Registry</a><a href="#get-started">Documentation</a></div></footer>
    {toast && <div className="toast is-visible" role="status" aria-live="polite" aria-atomic="true">{toast}</div>}
  </div>;
}
