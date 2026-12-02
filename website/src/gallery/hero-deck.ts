import heroSlides from "../../../examples/gallery/dist/hero-deck/hero-deck.slides.json";
import heroSource from "../../../examples/gallery/hero-deck/deck.tsx?raw";

/** The one-slide deck the homepage shows beside its own source. */
export const heroDeck = {
  id: "hero-deck",
  slide: heroSlides[0]!,
  source: heroSource.trimEnd(),
  downloadUrl: "/gallery/hero-deck/hero-deck.pptx",
} as const;
