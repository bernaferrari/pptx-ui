// A fresh native loader per rebuild preserves import.meta.url, require(), and
// Node's resolution semantics without leaking old ESM or CommonJS modules.
import { realpathSync } from "node:fs";
import { registerHooks } from "node:module";
import { fileURLToPath, pathToFileURL } from "node:url";
import { parentPort, workerData } from "node:worker_threads";
import { serializeRawElement } from "@pptx-ui/core";
import { importDeckExport } from "./deck-export.js";

const port = parentPort;
const { entry, trackSources } = workerData ?? {};
if (!port || typeof entry !== "string") throw new Error("Expected a deck module path.");
const sources = new Set([pathToFileURL(realpathSync(entry)).href]);
if (trackSources)
  registerHooks({
    resolve(specifier, context, nextResolve) {
      const local =
        context.parentURL &&
        sources.has(context.parentURL.split("?")[0] ?? "") &&
        /^(?:\.{1,2}\/|file:|\/)/u.test(specifier);
      if (local) {
        const candidate = new URL(specifier, context.parentURL);
        if (candidate.protocol === "file:") port.postMessage({ file: fileURLToPath(candidate) });
      }
      const result = nextResolve(specifier, context);
      if (local && result.url.startsWith("file:")) {
        sources.add(result.url);
        port.postMessage({ file: fileURLToPath(result.url) });
      }
      return result;
    },
  });
port.postMessage({ element: serializeRawElement(await importDeckExport(entry, "")) });
