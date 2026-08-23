import { describe, expect, it } from "vitest";
import { guidanceForDiagnostic } from "./diagnostic-guidance";

describe("diagnostic guidance", () => {
  it.each([
    ["CONTENT_OVER_BUDGET", "pattern or placeholder budget", "Shorten"],
    ["text/overflow", "cannot fit", "layout with more space"],
    ["text/small-font", "hard to read", "readable size"],
    ["asset/unsupported-profile", "cannot be emitted safely", "supported asset"],
    ["deck/duplicate-id", "one stable ID", "explicit, unique"],
    ["DECKSPEC_REVISION_MISMATCH", "no longer describe", "current source"],
    ["STALE_TEMPLATE", "template bytes changed", "Inspect"],
    ["MISSING_PLACEHOLDER", "no longer available", "bind"],
  ])("maps %s to recovery-oriented copy", (code, happened, fix) => {
    const guidance = guidanceForDiagnostic({ code, message: code });
    expect(guidance.whatHappened).toContain(happened);
    expect(guidance.howToFix).toContain(fix);
  });

  it("keeps an actionable fallback for future compiler codes", () => {
    expect(guidanceForDiagnostic({ code: "future/code", message: "Future issue" })).toEqual({
      whatHappened: "The compiler found an issue in this exact source revision and target.",
      howToFix: "Use the raw message and semantic ID below to repair the source, then compile again.",
    });
  });
});
