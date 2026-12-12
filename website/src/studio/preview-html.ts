import type { StudioArtifactDescriptor } from "pptx-ui/studio-protocol";
import { useEffect, useState } from "react";
import type { StudioClient } from "./client";

// Loads the compiler's HTML preview artifact and strips anything that could
// run code or navigate before it reaches the sandboxed preview iframe.

export function readBlobText(blob: Blob): Promise<string> {
  const text = Reflect.get(blob, "text");
  if (typeof text === "function") return Promise.resolve(text.call(blob) as Promise<string>);
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener("load", () => resolve(String(reader.result ?? "")), { once: true });
    reader.addEventListener(
      "error",
      () => reject(reader.error ?? new Error("The HTML preview artifact could not be read.")),
      { once: true },
    );
    reader.readAsText(blob);
  });
}

const NAVIGATION_URL_ATTRIBUTES = new Set(["href", "xlink:href", "action", "formaction"]);
const RESOURCE_URL_ATTRIBUTES = new Set(["src", "poster", "data"]);

function isUnsafePreviewUrl(attribute: string, value: string): boolean {
  const normalized = value.replace(/[\u0000-\u0020]+/gu, "").toLowerCase();
  if (normalized.startsWith("javascript:") || normalized.startsWith("vbscript:")) return true;
  if (NAVIGATION_URL_ATTRIBUTES.has(attribute)) {
    return normalized.startsWith("data:");
  }
  if (RESOURCE_URL_ATTRIBUTES.has(attribute)) {
    return (
      normalized.startsWith("data:") && !/^data:image\/(?:png|jpeg|jpg|gif|webp|avif|svg\+xml)[;,]/u.test(normalized)
    );
  }
  return false;
}

export function inertPreviewHtml(html: string): string {
  const document = new DOMParser().parseFromString(html, "text/html");
  document
    .querySelectorAll("script, iframe, object, embed, base, meta[http-equiv='refresh' i]")
    .forEach((element) => element.remove());
  for (const element of document.querySelectorAll("*")) {
    for (const attribute of element.getAttributeNames()) {
      const lower = attribute.toLowerCase();
      if (/^on/iu.test(lower) || lower === "srcdoc") {
        element.removeAttribute(attribute);
        continue;
      }
      if (NAVIGATION_URL_ATTRIBUTES.has(lower) || RESOURCE_URL_ATTRIBUTES.has(lower)) {
        const value = element.getAttribute(attribute) ?? "";
        if (isUnsafePreviewUrl(lower, value)) element.removeAttribute(attribute);
      }
    }
  }
  return `<!doctype html>${document.documentElement.outerHTML}`;
}

export function usePreviewHtml(
  client: StudioClient | undefined,
  descriptor: StudioArtifactDescriptor | undefined,
): {
  readonly html?: string;
  readonly error?: string;
  readonly loadedDescriptor?: StudioArtifactDescriptor;
  readonly refreshing: boolean;
} {
  const [state, setState] = useState<{
    readonly html?: string;
    readonly error?: string;
    readonly loadedDescriptor?: StudioArtifactDescriptor;
    readonly refreshing: boolean;
  }>({ refreshing: false });
  useEffect(() => {
    if (!client || !descriptor) {
      setState({ refreshing: false });
      return;
    }
    const controller = new AbortController();
    setState((previous) =>
      previous.html === undefined
        ? { refreshing: true }
        : {
            html: previous.html,
            ...(previous.loadedDescriptor === undefined ? {} : { loadedDescriptor: previous.loadedDescriptor }),
            refreshing: true,
          },
    );
    void client
      .artifact(descriptor, { signal: controller.signal })
      .then(readBlobText)
      .then((html) => {
        if (controller.signal.aborted) return;
        const normalized = html.trimStart().toLowerCase();
        if (!normalized.startsWith("<!doctype html") && !normalized.startsWith("<html")) {
          throw new Error("The compiler returned an invalid HTML preview artifact.");
        }
        setState({ html: inertPreviewHtml(html), loadedDescriptor: descriptor, refreshing: false });
      })
      .catch((error: unknown) => {
        if (controller.signal.aborted) return;
        const message = error instanceof Error ? error.message : "Preview artifact could not be loaded.";
        setState((previous) =>
          previous.html === undefined
            ? { error: message, refreshing: false }
            : {
                html: previous.html,
                error: message,
                ...(previous.loadedDescriptor === undefined ? {} : { loadedDescriptor: previous.loadedDescriptor }),
                refreshing: false,
              },
        );
      });
    return () => {
      controller.abort();
    };
  }, [client, descriptor]);
  return state;
}
