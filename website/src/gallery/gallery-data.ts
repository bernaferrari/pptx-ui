// Gallery data — static, build-time snapshot of compiled gallery decks.
//
// Contract (local://gallery-contract.md): examples/gallery/build.ts emits per deck
//   examples/gallery/dist/<deck>/<deck>.slides.json  [{ index: number; html: string }]
//   where html is the slide canvas element's outerHTML (`<div class="slide" ...>`)
//   in slide order, exactly as renderHtml emits it.
// The raw deck sources and the .pptx artifacts are imported/copied the same way.
//
// NOTE: these imports resolve at Vite build time. Run `pnpm gallery` first if the
// dist artifacts have not been produced yet.

export interface SlideSnapshot {
  /** Zero-based slide position within the deck. */
  index: number;
  /** Outer HTML of the slide canvas element (`<div class="slide" ...>`). */
  html: string;
}

export interface GalleryDeck {
  /** Directory + artifact stem, e.g. "title-deck". */
  id: string;
  /** Display name shown on the card. */
  name: string;
  /** One-line description of what the deck showcases. */
  blurb: string;
  slides: SlideSnapshot[];
  source: string;
  downloadUrl: string;
}

import titleSlides from "../../../examples/gallery/dist/title-deck/title-deck.slides.json";
import titleSource from "../../../examples/gallery/title-deck/deck.tsx?raw";

const titleDeck: GalleryDeck = {
  id: "title-deck",
  name: "Title and divider",
  blurb: "A clinic network’s 2027 plan: the HeroSlide cover and a numbered section divider on a dark theme.",
  slides: titleSlides,
  source: titleSource,
  downloadUrl: "/gallery/title-deck/title-deck.pptx",
};

import metricsSlides from "../../../examples/gallery/dist/metrics-deck/metrics-deck.slides.json";
import metricsSource from "../../../examples/gallery/metrics-deck/deck.tsx?raw";

const metricsDeck: GalleryDeck = {
  id: "metrics-deck",
  name: "Metric grid",
  blurb:
    "Bike-share results from the MetricGridSlide pattern on the neutral zinc theme. Every number is editable text.",
  slides: metricsSlides,
  source: metricsSource,
  downloadUrl: "/gallery/metrics-deck/metrics-deck.pptx",
};

import timelineSlides from "../../../examples/gallery/dist/timeline-deck/timeline-deck.slides.json";
import timelineSource from "../../../examples/gallery/timeline-deck/deck.tsx?raw";

const timelineDeck: GalleryDeck = {
  id: "timeline-deck",
  name: "Process flow",
  blurb: "A grant review drawn by Flowchart, plus season cards joined by connectors. Shapes and arrows stay native.",
  slides: timelineSlides,
  source: timelineSource,
  downloadUrl: "/gallery/timeline-deck/timeline-deck.pptx",
};

import quoteSlides from "../../../examples/gallery/dist/quote-deck/quote-deck.slides.json";
import quoteSource from "../../../examples/gallery/quote-deck/deck.tsx?raw";

const quoteDeck: GalleryDeck = {
  id: "quote-deck",
  name: "Pull quote",
  blurb: "Patient feedback as a pull quote and three quote cards built from Card, Badge and Separator.",
  slides: quoteSlides,
  source: quoteSource,
  downloadUrl: "/gallery/quote-deck/quote-deck.pptx",
};

import { dataDeck } from "./data-deck";

import reviewSlides from "../../../examples/gallery/dist/quarterly-review/quarterly-review.slides.json";
import reviewSource from "../../../examples/gallery/quarterly-review/deck.tsx?raw";
const reviewDeck: GalleryDeck = {
  id: "quarterly-review",
  name: "Quarterly business review",
  blurb:
    "Regional revenue, an editable ledger and two discussion reveals. Customize the customer, brand and data in the review playground.",
  slides: reviewSlides,
  source: reviewSource,
  downloadUrl: "/gallery/quarterly-review/quarterly-review.pptx",
};
export const galleryDecks: readonly GalleryDeck[] = [
  reviewDeck,
  titleDeck,
  metricsDeck,
  timelineDeck,
  quoteDeck,
  dataDeck,
];
