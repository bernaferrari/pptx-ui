import type { Diagnostic } from "@pptx-ui/core";

export interface DiagnosticGuidance {
  readonly whatHappened: string;
  readonly howToFix: string;
}

const exact: Readonly<Record<string, DiagnosticGuidance>> = Object.freeze({
  CONTENT_OVER_BUDGET: Object.freeze({
    whatHappened: "This content is larger than the pattern or placeholder budget.",
    howToFix: "Shorten the named field, split the idea, or choose a roomier pattern before compiling again.",
  }),
  "text/overflow": Object.freeze({
    whatHappened: "The text cannot fit inside its verified box at the configured readability limits.",
    howToFix: "Shorten the copy or use a layout with more space; do not shrink the exported PowerPoint object by hand.",
  }),
  "text/small-font": Object.freeze({
    whatHappened: "The fitted text reached a font size that may be hard to read in a presentation.",
    howToFix:
      "Remove copy, split the content, or increase the available area so the compiler can keep a readable size.",
  }),
  DECKSPEC_REVISION_MISMATCH: Object.freeze({
    whatHappened: "The source revision and semantic graph no longer describe the same document.",
    howToFix: "Reopen or re-export the current source, then retry instead of applying an older artifact or patch.",
  }),
  STALE_DOCUMENT: Object.freeze({
    whatHappened: "This mapping was prepared for an older DeckSpec revision.",
    howToFix: "Reinspect the current document and recreate the mapping before exporting or applying source changes.",
  }),
  STALE_TEMPLATE: Object.freeze({
    whatHappened: "The template bytes changed after their placeholders were inspected.",
    howToFix: "Inspect the current template again and review every mapping before exporting a new copy.",
  }),
  MISSING_LAYOUT: Object.freeze({
    whatHappened: "The selected template layout is not available in the inspected file.",
    howToFix: "Choose a supported layout from the current template or reinspect the file if it changed.",
  }),
  MISSING_PLACEHOLDER: Object.freeze({
    whatHappened: "A required mapped placeholder or semantic node is no longer available.",
    howToFix: "Review the template mappings and bind the named field to a compatible placeholder.",
  }),
  INVALID_BINDING_KIND: Object.freeze({
    whatHappened: "The selected semantic value does not match the placeholder's supported content type.",
    howToFix: "Map text to a text placeholder or an embedded PNG/JPEG image to a picture placeholder.",
  }),
  UNSUPPORTED_TARGET_PATTERN: Object.freeze({
    whatHappened: "This source-owned pattern has no deliberate composition for the selected target.",
    howToFix: "Choose a supported target or add and test a target composer for this pattern.",
  }),
});

export function guidanceForDiagnostic(diagnostic: Pick<Diagnostic, "code" | "message">): DiagnosticGuidance {
  const known = exact[diagnostic.code];
  if (known) return known;
  if (
    /duplicate|missing[-_ ]?id|invalid-document|DECKSPEC_INVALID/iu.test(`${diagnostic.code} ${diagnostic.message}`)
  ) {
    return {
      whatHappened: "The semantic graph cannot address every object with one stable ID.",
      howToFix: "Add or repair the named ID in source; IDs must be explicit, unique, and stable across targets.",
    };
  }
  if (/asset|image|media|unsupported.*(?:format|profile)/iu.test(`${diagnostic.code} ${diagnostic.message}`)) {
    return {
      whatHappened: "The asset cannot be emitted safely for this compatibility target.",
      howToFix:
        "Use a local supported asset, embed PNG/JPEG, or choose a profile that documents the required normalization.",
    };
  }
  if (/revision|stale/iu.test(`${diagnostic.code} ${diagnostic.message}`)) {
    return {
      whatHappened: "This result belongs to an older source revision.",
      howToFix: "Wait for the current compile or request a new inspection/diff; Studio will not reuse stale output.",
    };
  }
  if (/overflow|out-of-bounds|parent-overflow/iu.test(diagnostic.code)) {
    return {
      whatHappened: "A verified layout boundary was exceeded.",
      howToFix: "Reduce the named content or adjust its source-owned pattern; then recompile the same target.",
    };
  }
  return {
    whatHappened: "The compiler found an issue in this exact source revision and target.",
    howToFix: "Use the raw message and semantic ID below to repair the source, then compile again.",
  };
}
