import { createHighlighterCoreSync } from "shiki/core";
import { createJavaScriptRegexEngine } from "shiki/engine/javascript";
import javascript from "shiki/langs/javascript.mjs";
import json from "shiki/langs/json.mjs";
import shell from "shiki/langs/shellscript.mjs";
import tsx from "shiki/langs/tsx.mjs";
import typescript from "shiki/langs/typescript.mjs";
import dark from "shiki/themes/github-dark-default.mjs";
import light from "shiki/themes/github-light-default.mjs";

// Only the generated spans ship to the browser. Shiki escapes the source.
export function createDocsHighlight() {
  const highlighter = createHighlighterCoreSync({
    engine: createJavaScriptRegexEngine(),
    langs: [javascript, json, shell, tsx, typescript],
    themes: [light, dark],
  });
  const languages = new Set(highlighter.getLoadedLanguages());
  return (source: string, lang: string) =>
    highlighter
      .codeToHtml(source, {
        lang: languages.has(lang) ? lang : "text",
        themes: { light: "github-light-default", dark: "github-dark-default" },
        defaultColor: false,
        structure: "inline",
      })
      // Preserve literal newlines for preformatted text and clipboard access.
      .replaceAll("<br>", "\n");
}
