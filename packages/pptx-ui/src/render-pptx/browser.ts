import { revealFrames, type LayoutDeck } from "@pptx-ui/core";
import { drawPresentation, strokedLineIds } from "./drawing.js";
import { serializeGeneratedPackage } from "./generated-package.js";

/** Export a laid-out deck locally. Browser images must be embedded PNG or JPEG. */
export async function renderBrowserPptx(deck: LayoutDeck) {
  if (deck.compatibility !== "native") deck = revealFrames(deck);
  const { bytes, marker } = await drawPresentation(deck, async (src) => {
    const match = /^data:(image\/(?:png|jpeg));base64,/iu.exec(src);
    const mime = match?.[1]?.toLowerCase();
    if (!match || !mime) throw new Error("The browser exporter supports embedded PNG and JPEG images.");
    const prefix = atob(src.slice(match[0].length, match[0].length + 12));
    const signature = mime === "image/png" ? "\x89PNG\r\n\x1a\n" : "\xff\xd8\xff";
    if (!prefix.startsWith(signature)) throw new Error("Embedded image bytes do not match their media type.");
    const image = new Image();
    image.src = src;
    await image.decode();
    return {
      width: image.naturalWidth,
      height: image.naturalHeight,
      data: src,
      converted: false,
      source: src,
      manifestSource: "embedded image",
      mediaType: mime,
    };
  });
  return serializeGeneratedPackage(bytes, true, strokedLineIds(deck), marker, deck.slides);
}
