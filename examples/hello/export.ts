// Type-checked by `pnpm verify`: the README's calls must accept a React deck.
import { render, toHtml, toPptx, toPptxResponse } from "pptx-ui";
import { deck } from "./deck.tsx";

export const bytes: Promise<Uint8Array> = toPptx(deck);
export const html: Promise<string> = toHtml(deck);
export const rendered: Promise<Uint8Array> = render(deck);
export const GET = (): Promise<Response> => toPptxResponse(deck, { filename: "hello.pptx" });
