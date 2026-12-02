import { generatePrimitiveTsx, type DeckSpec } from "@pptx-ui/core";
import { Check, Copy, FileCode2 } from "lucide-react";
import { useEffect, useMemo, useState } from "react";
import { serializeDeckSpec } from "./serialization";

export default function CodePanel({ document }: { readonly document: DeckSpec }) {
  const [format, setFormat] = useState<"deckspec" | "tsx">("deckspec");
  const [copied, setCopied] = useState(false);
  const generated = useMemo(() => generatePrimitiveTsx(document), [document]);
  const source = format === "tsx" ? generated.code : serializeDeckSpec(document);
  const lineCount = source.split("\n").length;
  const fileName = format === "tsx" ? "deck.generated.tsx" : "deck.pptx-ui.json";
  useEffect(() => {
    if (!copied) return;
    const timeout = globalThis.setTimeout(() => setCopied(false), 1_600);
    return () => globalThis.clearTimeout(timeout);
  }, [copied]);
  const copySource = async () => {
    try {
      await navigator.clipboard.writeText(source);
      setCopied(true);
    } catch {
      setCopied(false);
    }
  };
  return (
    <section className="editor-code-panel" aria-label="Canonical source">
      <div className="editor-code-toolbar">
        <div className="editor-code-file">
          <FileCode2 aria-hidden="true" />
          <span>
            <strong>{fileName}</strong>
            <small>{format === "tsx" ? "Primitive-only fallback" : "Canonical semantic source"}</small>
          </span>
        </div>
        <div className="editor-code-formats" role="group" aria-label="Source format">
          <button
            type="button"
            className={format === "deckspec" ? "is-active" : ""}
            aria-pressed={format === "deckspec"}
            onClick={() => setFormat("deckspec")}
          >
            Data
          </button>
          <button
            type="button"
            className={format === "tsx" ? "is-active" : ""}
            aria-pressed={format === "tsx"}
            onClick={() => setFormat("tsx")}
          >
            React
          </button>
        </div>
        <div className="editor-code-meta">
          <span>{lineCount} lines</span>
          <button type="button" onClick={() => void copySource()} aria-label="Copy canonical source">
            {copied ? <Check aria-hidden="true" /> : <Copy aria-hidden="true" />} {copied ? "Copied" : "Copy"}
          </button>
        </div>
      </div>
      {format === "tsx" && generated.diagnostics.length > 0 ? (
        <div className="editor-code-diagnostics" role="status">
          {generated.diagnostics.map((diagnostic) => (
            <p key={`${diagnostic.code}-${diagnostic.nodeId ?? diagnostic.path ?? diagnostic.message}`}>
              {diagnostic.message}
            </p>
          ))}
        </div>
      ) : null}
      <pre
        className="editor-code"
        aria-label={format === "tsx" ? "Generated React source" : "Structured presentation data"}
      >
        <code>{source}</code>
      </pre>
    </section>
  );
}
