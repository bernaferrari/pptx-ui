/** @jsxImportSource @pptx-ui/core */
import { toDeckSpec, type DeckSpec, type RawElement } from "@pptx-ui/core";
import { Column, Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { MetricGridSlide } from "../components/blocks.js";
import { SlideFooter, SlideHeader, Surface } from "../components/primitives.js";
import { createBrandTheme } from "../components/themes.js";

// The starter carries its own palette; themes are source a project owns.
const starterTheme = createBrandTheme({
  name: "Studio starter",
  primary: "176B68",
  accent: "6657D9",
  background: "F6F8FA",
  foreground: "142638",
  fontFamily: "Liberation Sans",
  slidePadding: 40,
});

const starterSource = (
  <Deck
    id="studio-starter"
    title="PPTX UI Studio starter"
    author="PPTX UI"
    compatibility="portable"
    layout="wide"
    theme={starterTheme}
  >
    <MetricGridSlide
      id="studio-metrics"
      eyebrow="BOARD UPDATE"
      title="A responsive source with native PowerPoint output."
      description="Edit semantic content once, then compile a deliberate composition for each presentation target."
      page="01 / 02"
      metrics={[
        { id: "revenue", value: "$4.2M", label: "revenue", detail: "Up 18% year over year.", tone: "primary" },
        {
          id: "retention",
          value: "96%",
          label: "retention",
          detail: "Enterprise cohort remained strong.",
          tone: "accent",
        },
        {
          id: "pipeline",
          value: "3.1×",
          label: "pipeline coverage",
          detail: "Qualified demand for next quarter.",
          tone: "info",
        },
        {
          id: "releases",
          value: "24",
          label: "releases",
          detail: "Shipped with zero critical rollbacks.",
          tone: "warning",
        },
      ]}
    />
    <Slide id="studio-narrative" title="The semantic document stays canonical." style={{ padding: 40, gap: 20 }}>
      <SlideHeader
        id="studio-narrative--header"
        eyebrow="ONE SOURCE OF TRUTH"
        title="The semantic document stays canonical."
        description="Target layout is a derived compile patch, never an edit hidden in undo history."
        page="02 / 02"
      />
      <Surface id="studio-narrative--body" tone="muted" style={{ flexGrow: 1, minHeight: 0, padding: 24 }}>
        <Column
          id="studio-narrative--copy"
          style={{ width: "100%", height: "100%", justifyContent: "center", gap: 16 }}
        >
          <Text
            id="studio-narrative--copy--heading"
            role="heading"
            style={{ height: 42, maxLines: 2, overflow: "shrink" }}
          >
            Edit DeckSpec. Derive layout. Compile native slides.
          </Text>
          <Text
            id="studio-narrative--copy--body"
            role="body"
            style={{ height: 86, fontSize: 18, minFontSize: 16, lineHeight: 1.4, maxLines: 4, overflow: "shrink" }}
          >
            Stable IDs keep visual edits, agent patches, diagnostics, HTML previews, and PowerPoint objects connected
            across every target.
          </Text>
        </Column>
      </Surface>
      <SlideFooter id="studio-narrative--footer" right="DeckSpec is canonical; target composition is disposable." />
    </Slide>
  </Deck>
) as RawElement;

/** Canonical, immutable source document used by Studio and its target tests. */
export const studioStarterDeckSpec: DeckSpec = toDeckSpec(starterSource, { source: "studio-starter" });
