import type { ReactNode } from "react";

// A deliberately small highlighter for the handful of TSX, JSON and shell
// snippets on the homepage. It emits React text nodes only, never HTML.
const TOKEN =
  /(\/\/[^\n]*|\/\*[\s\S]*?\*\/)|("(?:[^"\\\n]|\\.)*")|(<\/?[A-Z][A-Za-z]*|\/?>)|\b(import|from|export|const|true|false)\b|(\b\d+(?:\.\d+)?\b)/gu;
const CLASSES = ["code-comment", "code-string", "code-tag", "code-keyword", "code-number"] as const;

function highlight(source: string): ReactNode[] {
  const parts: ReactNode[] = [];
  let last = 0;
  for (const match of source.matchAll(TOKEN)) {
    const index = match.index ?? 0;
    if (index > last) parts.push(source.slice(last, index));
    const group = match.slice(1).findIndex((value) => value !== undefined);
    parts.push(
      <span key={index} className={CLASSES[group]}>
        {match[0]}
      </span>,
    );
    last = index + match[0].length;
  }
  if (last < source.length) parts.push(source.slice(last));
  return parts;
}

export function SourceCode({ source, label }: { source: string; label: string }) {
  return (
    <div className="code-window">
      <div className="code-window-bar">
        <span className="code-window-dots" aria-hidden="true">
          <i />
          <i />
          <i />
        </span>
        <span>{label}</span>
      </div>
      <pre tabIndex={0} aria-label={label}>
        <code>{highlight(source)}</code>
      </pre>
    </div>
  );
}

export function Terminal({
  lines,
  label,
}: {
  lines: readonly { text: string; kind?: "command" | "error" | "muted" }[];
  label: string;
}) {
  return (
    <div className="code-window code-window-terminal">
      <div className="code-window-bar">
        <span className="code-window-dots" aria-hidden="true">
          <i />
          <i />
          <i />
        </span>
        <span>{label}</span>
      </div>
      <pre tabIndex={0} aria-label={label}>
        <code>
          {lines.map((line, index) => (
            <span key={index} className={line.kind ? `term-${line.kind}` : undefined}>
              {line.kind === "command" ? "$ " : ""}
              {line.text}
              {"\n"}
            </span>
          ))}
        </code>
      </pre>
    </div>
  );
}
