import type { GalleryDeck } from "./gallery-data";
import dataSlides from "../../../examples/gallery/dist/data-deck/data-deck.slides.json";
import dataSource from "../../../examples/gallery/data-deck/deck.tsx?raw";

export const dataDeck: GalleryDeck = {
  id: "data-deck",
  name: "Table and charts",
  blurb:
    "A co-op’s quarterly review in Card, Badge and a native table, plus two charts whose data opens in PowerPoint’s chart editor.",
  slides: dataSlides,
  source: dataSource,
  downloadUrl: "/gallery/data-deck/data-deck.pptx",
};
