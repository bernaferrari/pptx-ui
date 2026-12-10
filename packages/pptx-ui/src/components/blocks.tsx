/** @jsxImportSource @pptx-ui/core */
import { token, type ColorValue, type RawChild, type RawElement, type ThemeOverride } from "@pptx-ui/core";
import { Box, Column, Connector, Row, Shape, Slide, Text, ThemeProvider } from "@pptx-ui/core/jsx";
import { assertContentBudget, renderWithinBudget, type ContentBudget, type ContentBudgetOptions } from "./budget.js";
import { CodeBlock, Mark, MetricCard, Pill, SlideFooter, SlideHeader, StepCard, Surface } from "./primitives.js";
import { metricGridPattern, patternRole } from "./target-composition.js";

const heroBudget: ContentBudget = {
  title: { maxCharacters: 78, maxWords: 12, maxLines: 2 },
  description: { maxCharacters: 190, maxWords: 30, maxLines: 3 },
};

/** Footer text for a slide pattern. Patterns render no footer unless you pass one. */
export interface PatternFooter {
  left?: string;
  right?: string;
}

function patternFooter(id: string, footer: PatternFooter | undefined, invert = false): RawElement | null {
  if (!footer?.left && !footer?.right) return null;
  return (
    <SlideFooter
      id={`${id}--footer`}
      invert={invert}
      {...(footer.left ? { left: footer.left } : {})}
      {...(footer.right ? { right: footer.right } : {})}
    />
  ) as RawElement;
}

export interface HeroSlideProps {
  id: string;
  eyebrow?: string;
  title: string;
  description?: string;
  /** Name shown beside a small mark in the top-left corner. */
  brand?: string;
  /** Short status pill in the top-right corner, such as "DRAFT" or "Q3 2027". */
  badge?: string;
  /** Up to four short tags under the description. */
  tags?: readonly string[];
  /** Source code shown in a panel to the right of the title. */
  code?: string;
  footer?: string;
}

/** A dark opening slide. Brand, badge, tags and code are all optional. */
export function HeroSlide({
  id,
  eyebrow,
  title,
  description,
  brand,
  badge,
  tags = [],
  code,
  footer,
}: HeroSlideProps): RawElement {
  assertContentBudget(
    "HeroSlide",
    { title, ...(description === undefined ? {} : { description }), itemCount: tags.length },
    heroBudget,
  );
  const darkOverride: ThemeOverride = {
    colors: {
      background: "081423",
      foreground: "F5F8FB",
      primaryInk: "69E5CF",
      muted: "1A2B3E",
      mutedForeground: "D1DDE7",
      card: "102033",
      cardForeground: "F5F8FB",
      border: "294157",
    },
  };
  const tagTones = ["success", "accent", "neutral", "warning"] as const;
  return (
    <Slide id={id} title={title} background="081423" style={{ padding: 48, gap: 24 }}>
      <ThemeProvider value={darkOverride}>
        <Shape
          kind="ellipse"
          fill="123553"
          style={{
            position: "absolute",
            right: -88,
            top: -118,
            width: 330,
            height: 330,
            opacity: 0.58,
            allowOutside: true,
          }}
        />
        <Shape
          kind="ellipse"
          fill="194C54"
          style={{
            position: "absolute",
            right: 70,
            bottom: -150,
            width: 310,
            height: 310,
            opacity: 0.34,
            allowOutside: true,
          }}
        />
        {brand || badge ? (
          <Row style={{ alignItems: "center", justifyContent: "space-between" }}>
            {brand ? (
              <Row style={{ alignItems: "center", gap: 12 }}>
                <Mark id={`${id}--brand-mark`} size={30} tone="primary" />
                <Text
                  id={`${id}--brand`}
                  role="heading"
                  style={{ color: token("colors.foreground"), fontSize: 16, maxLines: 1 }}
                >
                  {brand}
                </Text>
              </Row>
            ) : (
              <Box />
            )}
            {badge ? (
              <Pill id={`${id}--badge`} tone="primary" style={{ width: Math.max(80, badge.length * 7 + 26) }}>
                {badge}
              </Pill>
            ) : null}
          </Row>
        ) : null}

        <Row style={{ flexGrow: 1, gap: 40, alignItems: code ? "center" : "end" }}>
          <Column style={{ flexGrow: 1.08, flexBasis: 0, gap: 16 }}>
            {eyebrow ? (
              <Text
                id={`${id}--eyebrow`}
                role="label"
                style={{ flexShrink: 0, color: token("colors.primaryInk"), letterSpacing: 1.4 }}
              >
                {eyebrow}
              </Text>
            ) : null}
            <Text
              id={`${id}--title`}
              role="display"
              style={{
                flexShrink: 0,
                color: token("colors.foreground"),
                fontSize: code ? 44 : 54,
                minFontSize: 32,
                maxLines: 3,
                overflow: "shrink",
                textWrap: "balance",
              }}
            >
              {title}
            </Text>
            {description ? (
              <Text
                id={`${id}--description`}
                role="body"
                style={{
                  flexShrink: 0,
                  maxWidth: 640,
                  color: token("colors.mutedForeground"),
                  fontSize: 17,
                  minFontSize: 14,
                  lineHeight: 1.45,
                  maxLines: 4,
                  overflow: "shrink",
                }}
              >
                {description}
              </Text>
            ) : null}
            {tags.length > 0 ? (
              <Row style={{ gap: 8, margin: [6, 0, 0, 0] }}>
                {tags.map((tag, index) => (
                  <Pill
                    id={`${id}--tag-${index + 1}`}
                    tone={tagTones[index % tagTones.length]!}
                    style={{ width: Math.max(64, tag.length * 6.6 + 26) }}
                  >
                    {tag}
                  </Pill>
                ))}
              </Row>
            ) : null}
          </Column>
          {code ? (
            <CodeBlock
              id={`${id}--code`}
              style={{ flexGrow: 0.92, flexBasis: 0, height: 300, shadow: token("shadows.lg") }}
            >
              {code}
            </CodeBlock>
          ) : null}
        </Row>
        {patternFooter(id, footer === undefined ? undefined : { left: footer }, true)}
      </ThemeProvider>
    </Slide>
  ) as RawElement;
}

export interface MetricGridSlideProps extends ContentBudgetOptions {
  id: string;
  eyebrow: string;
  title: string;
  description?: string;
  metrics: Array<{
    id: string;
    value: string;
    label: string;
    detail?: string;
    tone?: "primary" | "accent" | "info" | "warning";
  }>;
  page?: string;
  /** Optional footer text. No footer is drawn when omitted. */
  footer?: PatternFooter;
}

export function MetricGridSlide({
  id,
  eyebrow,
  title,
  description,
  metrics,
  page,
  footer,
  overBudget,
  fallback,
}: MetricGridSlideProps): RawChild {
  const metricIds = new Set<string>();
  for (const metric of metrics) {
    if (!/^[A-Za-z0-9][A-Za-z0-9_-]*$/u.test(metric.id)) {
      throw new Error(
        `MetricGridSlide metric id must be a non-empty stable segment using letters, numbers, "_", or "-"; received ${JSON.stringify(metric.id)}.`,
      );
    }
    if (metricIds.has(metric.id)) {
      throw new Error(
        `MetricGridSlide metric ids must be unique within slide ${id}; duplicate ${JSON.stringify(metric.id)}.`,
      );
    }
    metricIds.add(metric.id);
  }
  return renderWithinBudget(
    "MetricGridSlide",
    { id, title, ...(description === undefined ? {} : { description }), items: metrics },
    {
      title: { maxCharacters: 82, maxWords: 13 },
      description: { maxCharacters: 180, maxWords: 28 },
      items: { min: 2, max: 4 },
    },
    { ...(overBudget === undefined ? {} : { overBudget }), ...(fallback === undefined ? {} : { fallback }) },
    ({ id, title, items: metrics }) =>
      (
        <Slide id={id} title={title} style={{ padding: 44, gap: 28 }}>
          <SlideHeader
            id={`${id}--header`}
            eyebrow={eyebrow}
            title={title}
            {...(description === undefined ? {} : { description })}
            {...(page === undefined ? {} : { page })}
          />
          <Row
            id={`${id}--metrics--layout-wide`}
            role={patternRole(metricGridPattern)}
            style={{ flexGrow: 1, gap: 16, minHeight: 0 }}
          >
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
          {patternFooter(id, footer)}
        </Slide>
      ) as RawElement,
  );
}

export interface PipelineSlideProps extends ContentBudgetOptions {
  id: string;
  eyebrow: string;
  title: string;
  description?: string;
  steps: Array<{
    number: number;
    title: string;
    description: string;
    output?: string;
    tone?: "primary" | "accent" | "info" | "warning" | "danger";
  }>;
  page?: string;
  /** Optional footer text. No footer is drawn when omitted. */
  footer?: PatternFooter;
}

export function PipelineSlide({
  id,
  eyebrow,
  title,
  description,
  steps,
  page,
  footer,
  overBudget,
  fallback,
}: PipelineSlideProps): RawChild {
  return renderWithinBudget(
    "PipelineSlide",
    { id, title, ...(description === undefined ? {} : { description }), items: steps },
    {
      title: { maxCharacters: 80, maxWords: 13 },
      description: { maxCharacters: 180, maxWords: 28 },
      items: { min: 3, max: 4 },
    },
    { ...(overBudget === undefined ? {} : { overBudget }), ...(fallback === undefined ? {} : { fallback }) },
    ({ id, title, items: steps }) =>
      (
        <Slide id={id} title={title} style={{ padding: 44, gap: 26 }}>
          <SlideHeader
            id={`${id}--header`}
            eyebrow={eyebrow}
            title={title}
            {...(description === undefined ? {} : { description })}
            {...(page === undefined ? {} : { page })}
          />
          <Row id={`${id}--steps`} style={{ flexGrow: 1, gap: 36, minHeight: 0 }}>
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
          {steps.slice(1).map((_, index) => (
            <Connector
              id={`${id}-link-${index + 1}`}
              from={{ node: `${id}-step-${index + 1}`, point: "right" }}
              to={{ node: `${id}-step-${index + 2}`, point: "left" }}
            />
          ))}
          {patternFooter(id, footer)}
        </Slide>
      ) as RawElement,
  );
}

export interface EvidenceGapContributionSlideProps extends ContentBudgetOptions {
  id: string;
  eyebrow?: string;
  title: string;
  evidence: Array<{ badge: string; text: string; tone?: "primary" | "accent" | "warning" | "danger" }>;
  contributionLabel?: string;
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
  contributionLabel = "Proposed contribution",
  contributionTitle,
  contribution,
  validation,
  footerLeft,
  footerRight,
  page,
  overBudget,
  fallback,
}: EvidenceGapContributionSlideProps): RawChild {
  return renderWithinBudget(
    "EvidenceGapContributionSlide",
    { id, title, items: evidence },
    {
      title: { maxCharacters: 70, maxWords: 11 },
      items: { min: 2, max: 4 },
    },
    { ...(overBudget === undefined ? {} : { overBudget }), ...(fallback === undefined ? {} : { fallback }) },
    ({ id, title, items: evidence }) => {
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
            <SlideHeader
              id={`${id}--header`}
              eyebrow={eyebrow}
              title={title}
              {...(page === undefined ? {} : { page })}
              invert
              compact
            />
            <Row style={{ flexGrow: 1, gap: 22 }}>
              <Column style={{ flexGrow: 1.22, flexBasis: 0, height: "100%", gap: 11, justifyContent: "center" }}>
                {evidence.map((item, index) => {
                  const badgeBackground: ColorValue =
                    item.tone === "accent"
                      ? token("colors.accent")
                      : item.tone === "warning"
                        ? token("colors.warning")
                        : item.tone === "danger"
                          ? token("colors.destructive")
                          : token("colors.primary");
                  const badgeForeground: ColorValue =
                    item.tone === "accent"
                      ? token("colors.accentForeground")
                      : item.tone === "warning"
                        ? token("colors.warningForeground")
                        : item.tone === "danger"
                          ? token("colors.destructiveForeground")
                          : token("colors.primaryForeground");
                  return (
                    <Box
                      id={`${id}--evidence-${index + 1}`}
                      style={{
                        minHeight: 62,
                        flexGrow: 1,
                        maxHeight: 78,
                        backgroundColor: token("colors.card"),
                        borderColor: token("colors.border"),
                        borderWidth: 1,
                        borderRadius: token("radii.md"),
                        padding: [12, 14],
                      }}
                    >
                      <Row style={{ width: "100%", height: "100%", gap: 13, alignItems: "center" }}>
                        <Box
                          style={{
                            width: 64,
                            height: 30,
                            backgroundColor: badgeBackground,
                            borderRadius: token("radii.md"),
                            alignItems: "center",
                            justifyContent: "center",
                            flexShrink: 0,
                          }}
                        >
                          <Text
                            id={`${id}--evidence-${index + 1}--badge`}
                            role="label"
                            style={{
                              width: 54,
                              height: 18,
                              color: badgeForeground,
                              textAlign: "center",
                              verticalAlign: "middle",
                              maxLines: 1,
                              overflow: "shrink",
                            }}
                          >
                            {item.badge}
                          </Text>
                        </Box>
                        <Text
                          id={`${id}--evidence-${index + 1}--text`}
                          role="body"
                          style={{
                            flexGrow: 1,
                            height: 42,
                            color: token("colors.cardForeground"),
                            fontSize: 13,
                            minFontSize: 12,
                            fontWeight: 600,
                            maxLines: 3,
                            overflow: "shrink",
                          }}
                        >
                          {item.text}
                        </Text>
                      </Row>
                    </Box>
                  );
                })}
              </Column>
              <Box style={{ width: 1, height: "100%", backgroundColor: token("colors.border") }} />
              <Surface
                id={`${id}--contribution`}
                tone="dark"
                style={{
                  flexGrow: 0.78,
                  flexBasis: 0,
                  height: "100%",
                  padding: 22,
                  gap: 14,
                  borderColor: token("colors.mutedForeground"),
                  shadow: token("shadows.lg"),
                }}
              >
                <Pill id={`${id}--contribution--label`} tone="primary" style={{ width: 148 }}>
                  {contributionLabel}
                </Pill>
                <Mark size={56} tone="primary" />
                <Text
                  id={`${id}--contribution--title`}
                  role="heading"
                  style={{
                    height: 58,
                    color: token("colors.cardForeground"),
                    fontSize: 19,
                    minFontSize: 17,
                    maxLines: 3,
                    overflow: "shrink",
                  }}
                >
                  {contributionTitle}
                </Text>
                <Text
                  id={`${id}--contribution--text`}
                  role="body"
                  style={{
                    flexGrow: 1,
                    color: token("colors.mutedForeground"),
                    fontSize: 14,
                    minFontSize: 12,
                    lineHeight: 1.35,
                    maxLines: 6,
                    overflow: "shrink",
                  }}
                >
                  {contribution}
                </Text>
                {validation ? (
                  <Text
                    id={`${id}--contribution--validation`}
                    role="caption"
                    style={{
                      height: 34,
                      color: token("colors.mutedForeground"),
                      fontSize: 10,
                      maxLines: 3,
                      overflow: "shrink",
                    }}
                  >
                    {validation}
                  </Text>
                ) : null}
              </Surface>
            </Row>
            {patternFooter(
              id,
              { ...(footerLeft ? { left: footerLeft } : {}), ...(footerRight ? { right: footerRight } : {}) },
              true,
            )}
          </ThemeProvider>
        </Slide>
      ) as RawElement;
    },
  );
}
