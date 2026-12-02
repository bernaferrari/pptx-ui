/** @jsxImportSource @pptx-ui/jsx */
import type { RawElement } from "@pptx-ui/core";
import { Box, Deck, Row, Slide, Text } from "@pptx-ui/jsx";
import { Tailwind } from "@pptx-ui/tailwind";
import { EvidenceGapContributionSlide, HeroSlide, MetricGridSlide, PipelineSlide } from "@pptx-ui/components";
import { researchTheme } from "./theme.js";
import { CompatibilitySlide, NativeDataSlide, ThemeSystemSlide } from "./showcase.js";

export const deck = (
  <Tailwind
    config={{
      theme: {
        extend: {
          colors: {
            utility: "38BDF8",
            "utility-deep": "1D4ED8",
          },
        },
      },
    }}
  >
    <Deck
      id="pptx-ui-alpha-showcase"
      title="PPTX UI — React Email for presentations"
      subject="Semantic React in. Native PowerPoint out."
      author="PPTX UI"
      company="Open source"
      language="en-US"
      compatibility="portable"
      theme={researchTheme}
      layout="wide"
    >
      <HeroSlide
        id="hero"
        eyebrow="THE REACT EMAIL LAYER FOR PRESENTATIONS"
        title="Build beautiful, editable decks from a semantic React component system."
        description="Write slides the way you write email: typed components, honest errors, and native output you can still edit."
        footer="Semantic React · native PowerPoint"
        brand="PPTX UI"
        badge="NATIVE · EDITABLE PPTX"
        tags={["Native objects", "Semantic layout", "Agent-ready"]}
        code={`<Deck theme={brand} layout="wide">\n  <Slide id="growth">\n    <Text id="title" role="title">\n      One semantic source\n    </Text>\n    <Row>\n      <MetricCard id="growth--conversion" value="42%" label="growth" />\n      <Table rows={metrics} />\n    </Row>\n  </Slide>\n</Deck>`}
      />

      <MetricGridSlide
        id="contract"
        eyebrow="THE PRODUCT CONTRACT"
        title="Not another AI slide app. Presentation infrastructure."
        description="The first release optimizes for deterministic code, source ownership and reliable native output—not a WYSIWYG editor."
        page="02 / 08"
        metrics={[
          {
            id: "source-tree",
            value: "1",
            label: "semantic source tree",
            detail: "Stable IDs and meaningful roles instead of anonymous coordinates.",
            tone: "primary",
          },
          {
            id: "profiles",
            value: "4",
            label: "compatibility profiles",
            detail: "Native, PowerPoint-safe, Google Slides-safe and portable.",
            tone: "accent",
          },
          {
            id: "overflows",
            value: "0",
            label: "silent overflows",
            detail: "Text is measured, constrained and reported before export.",
            tone: "warning",
          },
        ]}
      />

      <PipelineSlide
        id="architecture"
        eyebrow="COMPILER ARCHITECTURE"
        title="One semantic tree, deliberately separated stages."
        description="Each boundary is replaceable, testable and usable by agents without coupling the project to PowerPoint internals."
        page="03 / 08"
        steps={[
          {
            number: 1,
            title: "Author",
            description: "JSX primitives and source-owned slide patterns produce a semantic tree.",
            output: "RawElement tree",
            tone: "primary",
          },
          {
            number: 2,
            title: "Normalize",
            description: "Themes cascade, IDs stabilize and typography roles resolve.",
            output: "Semantic IR",
            tone: "accent",
          },
          {
            number: 3,
            title: "Layout",
            description: "Yoga or the static fallback computes fixed-point frames with measured text.",
            output: "Layout IR",
            tone: "info",
          },
          {
            number: 4,
            title: "Render + lint",
            description: "Native PPTX and HTML renderers emit artifacts plus machine-readable diagnostics.",
            output: "PPTX · HTML · manifest",
            tone: "warning",
          },
        ]}
      />

      <ThemeSystemSlide id="theming" title="Global theming behaves like a semantic design system." page="04 / 08" />

      <CompatibilitySlide
        id="compatibility"
        title="Compatibility is a build target, not an afterthought."
        assetSrc="assets/compatibility-mark.svg"
        page="05 / 08"
      />

      <EvidenceGapContributionSlide
        id="case-study"
        eyebrow="REAL-DECK REPAIR PATTERN"
        title="What the literature evidences—and what the contribution resolves"
        page="06 / 08"
        evidence={[
          { badge: "49 / 63", text: "The corpus is dominated by GDPR-focused studies.", tone: "accent" },
          {
            badge: "10 / 63",
            text: "Few studies provide patterns that operationalize privacy requirements.",
            tone: "warning",
          },
          {
            badge: "GAP",
            text: "There is no systematic bridge between LGPD requirements and software patterns.",
            tone: "danger",
          },
        ]}
        contributionTitle="A validated catalog of patterns for LGPD privacy requirements"
        contribution="Map legal non-functional requirements to reusable software patterns, then make the catalog usable in an agile development workflow."
        validation="Validated with requirements specialists and software professionals; refined through structured feedback."
        footerLeft="LGPD / GDPR · Requirements Engineering"
        footerRight="Native shapes only · no missing icons"
      />

      <NativeDataSlide id="native-data" page="07 / 08" />

      <Slide
        id="tailwind"
        title="Tailwind is an optional authoring syntax—not a browser runtime."
        className="p-10 gap-4 bg-background"
      >
        <Row className="h-[22pt] items-center justify-between">
          <Text role="label" className="h-full text-xs font-bold tracking-widest text-primary-ink max-lines-1">
            OPTIONAL TAILWIND AUTHORING
          </Text>
          <Text role="caption" className="h-full w-[64pt] text-right text-muted-foreground max-lines-1">
            08 / 08
          </Text>
        </Row>

        <Text
          role="title"
          className="h-[46pt] font-display text-4xl font-bold tracking-tight text-foreground max-lines-1 pptx-overflow-shrink"
        >
          Familiar utilities compile into native presentation styles.
        </Text>
        <Text
          role="body"
          className="h-[38pt] text-base leading-normal text-muted-foreground max-lines-2 pptx-overflow-shrink"
        >
          The syntax feels like Tailwind, but every supported class has a deterministic PPTX meaning in points, semantic
          tokens and fixed-layout primitives.
        </Text>

        <Row className="flex-1 min-h-0 gap-5">
          <Box className="w-[430pt] h-full flex-col bg-[#0D1B2A] border border-[#24364A] rounded-xl p-5 shadow-lg">
            <Text
              role="mono"
              className="w-full h-full font-mono text-sm leading-relaxed text-[#DDE9F3] pptx-overflow-shrink"
            >{`<Tailwind config={{ theme: {
  extend: { colors: { brand: "#176B68" } }
} }}>
  <Slide className="p-10 gap-5 bg-background">
    <Text className="text-4xl font-bold text-brand">
      Native, editable output
    </Text>
    <Row className="flex-1 gap-4">…</Row>
  </Slide>
</Tailwind>`}</Text>
          </Box>

          <Box className="flex-1 min-w-0 h-full flex-col gap-3">
            <Box className="flex-1 min-h-0 flex-col surface-card p-3 gap-1">
              <Text role="label" className="h-[16pt] text-xs font-bold tracking-wide text-primary-ink max-lines-1">
                SAFE BY CONSTRUCTION
              </Text>
              <Text
                role="body"
                className="flex-1 min-h-0 text-xs leading-normal text-muted-foreground max-lines-3 pptx-overflow-shrink"
              >
                Unsupported responsive, hover and browser-only utilities fail loudly instead of disappearing during
                export.
              </Text>
            </Box>
            <Box className="flex-1 min-h-0 flex-col surface-card p-3 gap-1">
              <Text role="label" className="h-[16pt] text-xs font-bold tracking-wide text-utility-deep max-lines-1">
                THEME-AWARE
              </Text>
              <Text
                role="body"
                className="flex-1 min-h-0 text-xs leading-normal text-muted-foreground max-lines-3 pptx-overflow-shrink"
              >
                Utilities reference the same semantic theme tokens used by source-owned components and scoped theme
                overrides.
              </Text>
            </Box>
            <Box className="flex-1 min-h-0 flex-col surface-card p-3 gap-1">
              <Text role="label" className="h-[16pt] text-xs font-bold tracking-wide text-accent-ink max-lines-1">
                ZERO RUNTIME CSS
              </Text>
              <Text
                role="body"
                className="flex-1 min-h-0 text-xs leading-normal text-muted-foreground max-lines-3 pptx-overflow-shrink"
              >
                Classes are compiled before layout. PowerPoint receives ordinary editable text boxes, shapes and
                images—not HTML.
              </Text>
            </Box>
          </Box>
        </Row>

        <Row className="h-[22pt] items-center justify-between">
          <Text role="caption" className="h-full flex-1 min-w-0 text-muted-foreground max-lines-1 pptx-overflow-shrink">
            PPTX UI · presentation-safe Tailwind subset
          </Text>
          <Text
            role="caption"
            className="h-full w-[330pt] text-right text-muted-foreground max-lines-1 pptx-overflow-shrink"
          >
            Explicit style props remain the final escape hatch.
          </Text>
        </Row>
      </Slide>
    </Deck>
  </Tailwind>
) as RawElement;

export default deck;
