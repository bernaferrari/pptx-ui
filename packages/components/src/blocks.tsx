/** @jsxImportSource @pptx-ui/jsx */
import { token, type ColorValue, type RawElement, type ThemeOverride } from "@pptx-ui/core";
import { Box, Chart, Column, Image, Line, Row, Shape, Slide, Table, Text, ThemeProvider } from "@pptx-ui/jsx";
import { assertContentBudget, type ContentBudget } from "./budget.js";
import { CodeBlock, FeatureRow, Mark, MetricCard, Pill, SlideFooter, SlideHeader, StepCard, Surface } from "./primitives.js";
import { metricGridPattern, patternRole } from "./target-composition.js";

const heroBudget: ContentBudget = {
  title: { maxCharacters: 78, maxWords: 12, maxLines: 2 },
  description: { maxCharacters: 190, maxWords: 30, maxLines: 3 },
};

export interface HeroSlideProps {
  id: string;
  eyebrow: string;
  title: string;
  description: string;
  badge?: string;
  code?: string;
  footer?: string;
}

export function HeroSlide({ id, eyebrow, title, description, badge = "NATIVE · EDITABLE PPTX", code, footer }: HeroSlideProps): RawElement {
  assertContentBudget("HeroSlide", { title, description }, heroBudget);
  const darkOverride: ThemeOverride = {
    colors: {
      background: "081423",
      foreground: "F5F8FB",
      muted: "1A2B3E",
      mutedForeground: "D1DDE7",
      card: "102033",
      cardForeground: "F5F8FB",
      border: "294157",
    },
  };
  return (
    <Slide id={id} title={title} background="081423" style={{ padding: 42, gap: 24 }}>
      <ThemeProvider value={darkOverride}>
        <Shape kind="ellipse" fill="123553" style={{ position: "absolute", right: -88, top: -118, width: 330, height: 330, opacity: 0.58, allowOutside: true }} />
        <Shape kind="ellipse" fill="194C54" style={{ position: "absolute", right: 70, bottom: -150, width: 310, height: 310, opacity: 0.34, allowOutside: true }} />
        <Row style={{ height: 38, alignItems: "center", justifyContent: "space-between", zIndex: 2 }}>
          <Row style={{ width: 250, height: 36, alignItems: "center", gap: 12 }}>
            <Mark id={`${id}--brand-mark`} size={34} tone="primary" />
            <Text role="heading" style={{ width: 96, height: 26, color: "FFFFFF", fontSize: 17, maxLines: 1, flexShrink: 0, overflow: "shrink" }}>PPTX UI</Text>
          </Row>
          <Pill tone="primary" style={{ width: 146 }}>{badge}</Pill>
        </Row>

        <Row style={{ flexGrow: 1, gap: 38, alignItems: "center", zIndex: 2 }}>
          <Column style={{ flexGrow: 1.08, flexBasis: 0, height: 316, gap: 16, justifyContent: "center" }}>
            <Text role="label" style={{ height: 18, color: "69E5CF", maxLines: 1 }}>{eyebrow}</Text>
            <Text role="display" style={{ height: 128, color: "FFFFFF", fontSize: 44, minFontSize: 32, maxLines: 3, overflow: "shrink" }}>{title}</Text>
            <Text role="body" style={{ height: 76, color: "B9CAD8", fontSize: 16, minFontSize: 14, lineHeight: 1.35, maxLines: 4, overflow: "shrink" }}>{description}</Text>
            <Row style={{ height: 30, gap: 10 }}>
              <Pill tone="success" style={{ width: 112 }}>Native objects</Pill>
              <Pill tone="accent" style={{ width: 118 }}>Semantic layout</Pill>
              <Pill tone="neutral" style={{ width: 110 }}>Agent-ready</Pill>
            </Row>
          </Column>
          <CodeBlock style={{ flexGrow: 0.92, flexBasis: 0, height: 294, shadow: token("shadows.lg") }}>
            {code ?? `<Deck theme={brand} layout="wide">\n  <Slide id="growth">\n    <Text id="title" role="title">\n      One semantic source\n    </Text>\n    <Row>\n      <MetricCard id="growth--conversion" value="42%" label="growth" />\n      <Table rows={metrics} />\n    </Row>\n  </Slide>\n</Deck>`}
          </CodeBlock>
        </Row>
        <SlideFooter id={`${id}--footer`} invert left={footer ?? "Open presentation infrastructure"} right="Write React. Compile native PowerPoint." />
      </ThemeProvider>
    </Slide>
  ) as RawElement;
}

export interface MetricGridSlideProps {
  id: string;
  eyebrow: string;
  title: string;
  description?: string;
  metrics: Array<{ id: string; value: string; label: string; detail?: string; tone?: "primary" | "accent" | "info" | "warning" }>;
  page?: string;
}

export function MetricGridSlide({ id, eyebrow, title, description, metrics, page }: MetricGridSlideProps): RawElement {
  const metricIds = new Set<string>();
  for (const metric of metrics) {
    if (!/^[A-Za-z0-9][A-Za-z0-9_-]*$/u.test(metric.id)) {
      throw new Error(`MetricGridSlide metric id must be a non-empty stable segment using letters, numbers, "_", or "-"; received ${JSON.stringify(metric.id)}.`);
    }
    if (metricIds.has(metric.id)) {
      throw new Error(`MetricGridSlide metric ids must be unique within slide ${id}; duplicate ${JSON.stringify(metric.id)}.`);
    }
    metricIds.add(metric.id);
  }
  assertContentBudget("MetricGridSlide", { title, ...(description === undefined ? {} : { description }), itemCount: metrics.length }, {
    title: { maxCharacters: 82, maxWords: 13 },
    description: { maxCharacters: 180, maxWords: 28 },
    items: { min: 2, max: 4 },
  });
  return (
    <Slide id={id} title={title} style={{ padding: 40, gap: 22 }}>
      <SlideHeader id={`${id}--header`} eyebrow={eyebrow} title={title} {...(description === undefined ? {} : { description })} {...(page === undefined ? {} : { page })} />
      <Row id={`${id}--metrics--layout-wide`} role={patternRole(metricGridPattern)} style={{ flexGrow: 1, gap: 16, minHeight: 0 }}>
        {metrics.map((metric) => (
          <MetricCard
            id={`${id}--metric-${metric.id}`}
            value={metric.value}
            label={metric.label}
            {...(metric.detail === undefined ? {} : { detail: metric.detail })}
            {...(metric.tone === undefined ? {} : { tone: metric.tone })}
          />
        ))}
      </Row>
      <SlideFooter id={`${id}--footer`} right="Components enforce hierarchy, spacing and content budgets." />
    </Slide>
  ) as RawElement;
}

export interface PipelineSlideProps {
  id: string;
  eyebrow: string;
  title: string;
  description?: string;
  steps: Array<{ number: number; title: string; description: string; output?: string; tone?: "primary" | "accent" | "info" | "warning" | "danger" }>;
  page?: string;
}

export function PipelineSlide({ id, eyebrow, title, description, steps, page }: PipelineSlideProps): RawElement {
  assertContentBudget("PipelineSlide", { title, ...(description === undefined ? {} : { description }), itemCount: steps.length }, {
    title: { maxCharacters: 80, maxWords: 13 },
    description: { maxCharacters: 180, maxWords: 28 },
    items: { min: 3, max: 4 },
  });
  return (
    <Slide id={id} title={title} style={{ padding: 40, gap: 18 }}>
      <SlideHeader id={`${id}--header`} eyebrow={eyebrow} title={title} {...(description === undefined ? {} : { description })} {...(page === undefined ? {} : { page })} compact />
      <Box style={{ position: "relative", flexGrow: 1, allowOverlap: true }}>
        <Line color={token("colors.border")} width={2} style={{ position: "absolute", left: 65, top: 37, width: 750, height: 0, zIndex: 0 }} />
        <Row style={{ width: "100%", height: "100%", gap: 14, zIndex: 1 }}>
          {steps.map((step, index) => (
            <StepCard
              id={`${id}-step-${index + 1}`}
              number={step.number}
              title={step.title}
              description={step.description}
              {...(step.output === undefined ? {} : { output: step.output })}
              {...(step.tone === undefined ? {} : { tone: step.tone })}
            />
          ))}
        </Row>
      </Box>
      <SlideFooter id={`${id}--footer`} right="The semantic IR remains independent from layout and renderers." />
    </Slide>
  ) as RawElement;
}

export interface ThemeSystemSlideProps {
  id: string;
  title: string;
  page?: string;
}

export function ThemeSystemSlide({ id, title, page }: ThemeSystemSlideProps): RawElement {
  const swatches = [
    ["background", token("colors.background")],
    ["foreground", token("colors.foreground")],
    ["primary", token("colors.primary")],
    ["accent", token("colors.accent")],
    ["muted", token("colors.muted")],
  ] as const;
  return (
    <Slide id={id} title={title} style={{ padding: 40, gap: 20 }}>
      <SlideHeader id={`${id}--header`} eyebrow="GLOBAL THEMING" title={title} description="A small semantic contract controls every slide, component and renderer—without exposing arbitrary CSS." {...(page === undefined ? {} : { page })} />
      <Row style={{ flexGrow: 1, gap: 20 }}>
        <Surface style={{ flexGrow: 1.08, flexBasis: 0, height: "100%", padding: 20, gap: 14 }}>
          <Text role="heading" style={{ height: 28 }}>Semantic color pairs</Text>
          <Column style={{ flexGrow: 1, gap: 9 }}>
            {swatches.map(([name, color]) => (
              <Row style={{ height: 42, alignItems: "center", gap: 12 }}>
                <Shape kind="roundRect" fill={color} stroke={token("colors.border")} strokeWidth={1} style={{ width: 46, height: 30, borderRadius: token("radii.md"), flexShrink: 0 }} />
                <Text role="body" style={{ height: 22, flexGrow: 1, fontWeight: 600 }}>{name}</Text>
                <Text role="mono" style={{ height: 20, width: 180, textAlign: "right", color: token("colors.mutedForeground"), fontSize: 11 }}>{`token("colors.${name}")`}</Text>
              </Row>
            ))}
          </Column>
        </Surface>
        <Column style={{ flexGrow: 0.92, flexBasis: 0, height: "100%", gap: 14 }}>
          <CodeBlock style={{ height: 160 }}>{`const theme = createBrandTheme({
  primary: "#176B68",
  accent: "#6657D9",
})

<Deck theme={theme}>
  <ThemeProvider value={campaign}>…</ThemeProvider>
</Deck>`}</CodeBlock>
          <Surface tone="muted" style={{ flexGrow: 1, padding: 14, gap: 6 }}>
            <Row style={{ height: 28, alignItems: "center", gap: 9 }}>
              <Pill tone="primary" style={{ width: 28, height: 24 }}>1</Pill>
              <Text role="body" style={{ height: 22, flexGrow: 1, fontSize: 12, fontWeight: 700, maxLines: 1 }}>Deck defaults: type, spacing, radii and policy</Text>
            </Row>
            <Row style={{ height: 28, alignItems: "center", gap: 9 }}>
              <Pill tone="accent" style={{ width: 28, height: 24 }}>2</Pill>
              <Text role="body" style={{ height: 22, flexGrow: 1, fontSize: 12, fontWeight: 700, maxLines: 1 }}>Scoped overrides cascade predictably</Text>
            </Row>
            <Row style={{ height: 28, alignItems: "center", gap: 9 }}>
              <Pill tone="warning" style={{ width: 28, height: 24 }}>3</Pill>
              <Text role="body" style={{ height: 22, flexGrow: 1, fontSize: 12, fontWeight: 700, maxLines: 1 }}>Registry blocks remain source-owned</Text>
            </Row>
          </Surface>
        </Column>
      </Row>
      <SlideFooter id={`${id}--footer`} right="Inspired by semantic token pairs and source-distributed component registries." />
    </Slide>
  ) as RawElement;
}

export interface CompatibilitySlideProps {
  id: string;
  title: string;
  assetSrc: string;
  page?: string;
}

export function CompatibilitySlide({ id, title, assetSrc, page }: CompatibilitySlideProps): RawElement {
  return (
    <Slide id={id} title={title} style={{ padding: 40, gap: 20 }}>
      <SlideHeader id={`${id}--header`} eyebrow="PORTABLE OUTPUT" title={title} description="Risky assets are normalized at build time, while text and meaningful shapes stay natively editable." {...(page === undefined ? {} : { page })} />
      <Row style={{ flexGrow: 1, gap: 22 }}>
        <Surface style={{ width: 300, height: "100%", alignItems: "center", justifyContent: "center", gap: 16 }}>
          <Box style={{ width: 166, height: 166, backgroundColor: token("colors.secondary"), borderRadius: token("radii.xl"), alignItems: "center", justifyContent: "center" }}>
            <Image src={assetSrc} alt="PPTX UI compatibility mark" exportAs="safe-raster" fit="contain" style={{ width: 116, height: 116 }} />
          </Box>
          <Pill tone="success" style={{ width: 168 }}>SVG → safe PNG</Pill>
          <Text role="caption" style={{ width: 230, height: 34, textAlign: "center", color: token("colors.mutedForeground"), maxLines: 2 }}>The manifest records every conversion and its source node.</Text>
        </Surface>
        <Surface tone="muted" style={{ flexGrow: 1, height: "100%", padding: 22, gap: 13 }}>
          <FeatureRow mark="A" title="Compatibility profiles" detail="Native, PowerPoint-safe, Google Slides-safe and portable targets." />
          <FeatureRow mark="B" title="No silent degradation" detail="Unsupported assets are converted or rejected with diagnostics." tone="accent" />
          <FeatureRow mark="C" title="Stable object names" detail="Semantic IDs survive as editable PowerPoint object names." tone="warning" />
          <FeatureRow mark="D" title="Build manifest" detail="Agents can inspect frames, types, roles and converted media." tone="danger" />
        </Surface>
      </Row>
      <SlideFooter id={`${id}--footer`} right="Portable profile is intentionally conservative for Google Slides/mobile import." />
    </Slide>
  ) as RawElement;
}

export interface EvidenceGapContributionSlideProps {
  id: string;
  eyebrow?: string;
  title: string;
  evidence: Array<{ badge: string; text: string; tone?: "primary" | "accent" | "warning" | "danger" }>;
  contributionTitle: string;
  contribution: string;
  validation?: string;
  footerLeft?: string;
  footerRight?: string;
  page?: string;
}

export function EvidenceGapContributionSlide({
  id,
  eyebrow = "SYNTHESIS",
  title,
  evidence,
  contributionTitle,
  contribution,
  validation,
  footerLeft,
  footerRight,
  page,
}: EvidenceGapContributionSlideProps): RawElement {
  assertContentBudget("EvidenceGapContributionSlide", { title, itemCount: evidence.length }, {
    title: { maxCharacters: 70, maxWords: 11 },
    items: { min: 2, max: 4 },
  });
  const darkOverride: ThemeOverride = {
    colors: {
      background: "081423",
      foreground: "F6F9FC",
      mutedForeground: "AFC1D2",
      card: "102033",
      cardForeground: "F6F9FC",
      border: "385066",
    },
  };
  return (
    <Slide id={id} title={title} background="081423" style={{ padding: 40, gap: 18 }}>
      <ThemeProvider value={darkOverride}>
        <SlideHeader id={`${id}--header`} eyebrow={eyebrow} title={title} {...(page === undefined ? {} : { page })} invert compact />
        <Row style={{ flexGrow: 1, gap: 22 }}>
          <Column style={{ flexGrow: 1.22, flexBasis: 0, height: "100%", gap: 11, justifyContent: "center" }}>
            {evidence.map((item, index) => {
              const badgeBackground: ColorValue = item.tone === "accent"
                ? token("colors.accent")
                : item.tone === "warning"
                  ? token("colors.warning")
                  : item.tone === "danger"
                    ? token("colors.destructive")
                    : token("colors.primary");
              const badgeForeground: ColorValue = item.tone === "accent"
                ? token("colors.accentForeground")
                : item.tone === "warning"
                  ? token("colors.warningForeground")
                  : item.tone === "danger"
                    ? token("colors.destructiveForeground")
                    : token("colors.primaryForeground");
              return (
                <Box id={`${id}-evidence-${index + 1}`} style={{ minHeight: 62, flexGrow: 1, maxHeight: 78, backgroundColor: "102033", borderColor: "385066", borderWidth: 1, borderRadius: token("radii.md"), padding: [12, 14] }}>
                  <Row style={{ width: "100%", height: "100%", gap: 13, alignItems: "center" }}>
                    <Box style={{ width: 64, height: 30, backgroundColor: badgeBackground, borderRadius: token("radii.md"), alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
                      <Text role="label" style={{ width: 54, height: 18, color: badgeForeground, textAlign: "center", verticalAlign: "middle", maxLines: 1, overflow: "shrink" }}>{item.badge}</Text>
                    </Box>
                    <Text role="body" style={{ flexGrow: 1, height: 42, color: "EFF5FA", fontSize: 13, minFontSize: 12, fontWeight: 600, maxLines: 3, overflow: "shrink" }}>{item.text}</Text>
                  </Row>
                </Box>
              );
            })}
          </Column>
          <Box style={{ width: 1, height: "100%", backgroundColor: "385066" }} />
          <Surface tone="dark" style={{ flexGrow: 0.78, flexBasis: 0, height: "100%", padding: 22, gap: 14, borderColor: "6F8DA8", shadow: token("shadows.lg") }}>
            <Pill tone="primary" style={{ width: 148 }}>Proposed contribution</Pill>
            <Mark size={56} tone="primary" />
            <Text role="heading" style={{ height: 58, color: "FFFFFF", fontSize: 19, minFontSize: 17, maxLines: 3, overflow: "shrink" }}>{contributionTitle}</Text>
            <Text role="body" style={{ flexGrow: 1, color: "C5D4E0", fontSize: 14, minFontSize: 12, lineHeight: 1.35, maxLines: 6, overflow: "shrink" }}>{contribution}</Text>
            {validation ? <Text role="caption" style={{ height: 34, color: "8FA7BA", fontSize: 10, maxLines: 3, overflow: "shrink" }}>{validation}</Text> : null}
          </Surface>
        </Row>
        <SlideFooter id={`${id}--footer`} invert left={footerLeft ?? "PPTX UI case study"} right={footerRight ?? "Evidence → gap → contribution"} />
      </ThemeProvider>
    </Slide>
  ) as RawElement;
}

export interface NativeDataSlideProps {
  id: string;
  title?: string;
  page?: string;
}

export function NativeDataSlide({
  id,
  title = "Tables and charts stay native Office objects.",
  page,
}: NativeDataSlideProps): RawElement {
  return (
    <Slide id={id} title={title} style={{ padding: 40, gap: 16 }}>
      <SlideHeader
        id={`${id}--header`}
        eyebrow="NATIVE DATA OBJECTS"
        title={title}
        description="Authors write semantic rows and series. PowerPoint still gets an editable table and chart."
        {...(page === undefined ? {} : { page })}
      />
      <Row style={{ flexGrow: 1, gap: 16, minHeight: 0 }}>
        <Surface style={{ flexGrow: 1.04, flexBasis: 0, height: "100%", padding: 16, gap: 12 }}>
          <Row style={{ height: 18, alignItems: "center", justifyContent: "space-between" }}>
            <Text role="label" style={{ height: 16, color: token("colors.primaryInk"), letterSpacing: 1, maxLines: 1 }}>QUARTERLY RELIABILITY</Text>
            <Text role="caption" style={{ height: 16, width: 92, textAlign: "right", color: token("colors.mutedForeground"), maxLines: 1 }}>editable table</Text>
          </Row>
          <Table
            id={`${id}-metrics-table`}
            header
            fontSize={12}
            headerFill={token("colors.muted")}
            headerColor={token("colors.mutedForeground")}
            borderColor={token("colors.border")}
            borderWidth={0.75}
            columns={[
              { header: "Quarter", width: 86 },
              { header: "Uptime", width: 92, align: "right" },
              { header: "Jobs", width: 72, align: "right" },
              { header: "Unit $", width: 72, align: "right" },
            ]}
            rows={[
              ["Q1", { text: "99.91%", align: "right" }, { text: "12", align: "right" }, { text: "1.4", align: "right" }],
              ["Q2", { text: "99.96%", align: "right" }, { text: "18", align: "right" }, { text: "1.3", align: "right" }],
              ["Q3", { text: "99.98%", align: "right", bold: true, color: token("colors.primaryInk") }, { text: "24", align: "right" }, { text: "1.1", align: "right" }],
              ["Q4", { text: "99.99%", align: "right", bold: true, fill: token("colors.secondary"), color: token("colors.secondaryForeground") }, { text: "31", align: "right" }, { text: "1.0", align: "right" }],
            ]}
            style={{ width: "100%", flexGrow: 1, minHeight: 168 }}
          />
        </Surface>
        <Surface style={{ flexGrow: 0.96, flexBasis: 0, height: "100%", padding: 16, gap: 12 }}>
          <Row style={{ height: 18, alignItems: "center", justifyContent: "space-between" }}>
            <Text role="label" style={{ height: 16, color: token("colors.accentInk"), letterSpacing: 1, maxLines: 1 }}>VOLUME VS UPTIME</Text>
            <Text role="caption" style={{ height: 16, width: 92, textAlign: "right", color: token("colors.mutedForeground"), maxLines: 1 }}>editable chart</Text>
          </Row>
          <Chart
            id={`${id}-growth-chart`}
            kind="bar"
            title="Jobs shipped"
            showLegend
            legendPos="b"
            categories={["Q1", "Q2", "Q3", "Q4"]}
            series={[
              { name: "Jobs", values: [12, 18, 24, 31], color: token("colors.primary") },
              { name: "Incidents", values: [4, 3, 2, 1], color: token("colors.accent") },
            ]}
            style={{ width: "100%", flexGrow: 1, minHeight: 168 }}
          />
        </Surface>
      </Row>
      <SlideFooter id={`${id}--footer`} right="Inspect by semantic ID. Edit the objects in PowerPoint." />
    </Slide>
  ) as RawElement;
}
