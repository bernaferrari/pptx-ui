import { describe, expect, it } from "vitest";
import { applyDeckPatch } from "@pptx-ui/core";
import { createSetPropsPatch } from "./patches";
import { studioStarterDeckSpec } from "@pptx-ui/components/studio-starter";
import { studioTestDocument } from "./test-fixture";
import { inspectorLayoutKicker } from "./layout-mode";

describe("inspector layout kicker", () => {
  it("names flow vs placed without leaking node ids", () => {
    const document = studioTestDocument();
    expect(inspectorLayoutKicker(document, "slide-one", "slide-one--metric-revenue")).toBe("In flow");
    expect(inspectorLayoutKicker(document, "slide-one", "slide-one--header--title")).toBe("In flow");
    expect(inspectorLayoutKicker(document, "slide-one", undefined)).toBe("Inspector");

    const placed = applyDeckPatch(
      document,
      createSetPropsPatch(document, "slide-one--metric-revenue", {
        style: { position: "absolute", left: 40, top: 80, width: 200, height: 120 },
      }),
    ).document;
    expect(inspectorLayoutKicker(placed, "slide-one", "slide-one--metric-revenue")).toBe("Placed");
  });

  it("does not call the Metric Grid header a grid item", () => {
    expect(inspectorLayoutKicker(studioStarterDeckSpec, "studio-metrics", "studio-metrics--header--title")).toBe(
      "In flow",
    );
    expect(inspectorLayoutKicker(studioStarterDeckSpec, "studio-metrics", "studio-metrics--metric-revenue")).toBe(
      "In flow · Metric Grid",
    );
  });
});
