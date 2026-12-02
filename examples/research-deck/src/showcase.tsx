/** @jsxImportSource @pptx-ui/jsx */
// Product-demo slides used only by this showcase deck. They carry PPTX UI's own
// copy, so they live here rather than in the reusable @pptx-ui/components library.
import { token, type RawElement } from "@pptx-ui/core";
import { Box, Chart, Column, Image, Row, Shape, Slide, Table, Text } from "@pptx-ui/jsx";
import {
  CodeBlock,
  FeatureRow,
  Pill,
  SlideFooter,
  SlideHeader,
  Surface,
  type PatternFooter,
} from "@pptx-ui/components";

function patternFooter(id: string, footer: PatternFooter | undefined): RawElement | null {
  if (!footer?.left && !footer?.right) return null;
  return (
    <SlideFooter
      id={`${id}--footer`}
      {...(footer.left ? { left: footer.left } : {})}
      {...(footer.right ? { right: footer.right } : {})}
    />
  ) as RawElement;
}

export interface ThemeSystemSlideProps {
  id: string;
  title: string;
  page?: string;
  /** Optional footer text. No footer is drawn when omitted. */
  footer?: PatternFooter;
}

export function ThemeSystemSlide({ id, title, page, footer }: ThemeSystemSlideProps): RawElement {
  const swatches = [
    ["background", token("colors.background")],
    ["foreground", token("colors.foreground")],
    ["primary", token("colors.primary")],
    ["accent", token("colors.accent")],
    ["muted", token("colors.muted")],
  ] as const;
  return (
    <Slide id={id} title={title} style={{ padding: 40, gap: 20 }}>
      <SlideHeader
        id={`${id}--header`}
        eyebrow="GLOBAL THEMING"
        title={title}
        description="A small semantic contract controls every slide, component and renderer—without exposing arbitrary CSS."
        {...(page === undefined ? {} : { page })}
      />
      <Row style={{ flexGrow: 1, gap: 20 }}>
        <Surface style={{ flexGrow: 1.08, flexBasis: 0, height: "100%", padding: 20, gap: 14 }}>
          <Text role="heading" style={{ height: 28 }}>
            Semantic color pairs
          </Text>
          <Column style={{ flexGrow: 1, gap: 9 }}>
            {swatches.map(([name, color]) => (
              <Row style={{ height: 42, alignItems: "center", gap: 12 }}>
                <Shape
                  kind="roundRect"
                  fill={color}
                  stroke={token("colors.border")}
                  strokeWidth={1}
                  style={{ width: 46, height: 30, borderRadius: token("radii.md"), flexShrink: 0 }}
                />
                <Text role="body" style={{ height: 22, flexGrow: 1, fontWeight: 600 }}>
                  {name}
                </Text>
                <Text
                  role="mono"
                  style={{
                    height: 20,
                    width: 180,
                    textAlign: "right",
                    color: token("colors.mutedForeground"),
                    fontSize: 11,
                  }}
                >{`token("colors.${name}")`}</Text>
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
              <Pill tone="primary" style={{ width: 28, height: 24 }}>
                1
              </Pill>
              <Text role="body" style={{ height: 22, flexGrow: 1, fontSize: 12, fontWeight: 700, maxLines: 1 }}>
                Deck defaults: type, spacing, radii and policy
              </Text>
            </Row>
            <Row style={{ height: 28, alignItems: "center", gap: 9 }}>
              <Pill tone="accent" style={{ width: 28, height: 24 }}>
                2
              </Pill>
              <Text role="body" style={{ height: 22, flexGrow: 1, fontSize: 12, fontWeight: 700, maxLines: 1 }}>
                Scoped overrides cascade predictably
              </Text>
            </Row>
            <Row style={{ height: 28, alignItems: "center", gap: 9 }}>
              <Pill tone="warning" style={{ width: 28, height: 24 }}>
                3
              </Pill>
              <Text role="body" style={{ height: 22, flexGrow: 1, fontSize: 12, fontWeight: 700, maxLines: 1 }}>
                Registry blocks remain source-owned
              </Text>
            </Row>
          </Surface>
        </Column>
      </Row>
      {patternFooter(id, footer)}
    </Slide>
  ) as RawElement;
}

export interface CompatibilitySlideProps {
  id: string;
  title: string;
  assetSrc: string;
  page?: string;
  /** Optional footer text. No footer is drawn when omitted. */
  footer?: PatternFooter;
}

export function CompatibilitySlide({ id, title, assetSrc, page, footer }: CompatibilitySlideProps): RawElement {
  return (
    <Slide id={id} title={title} style={{ padding: 40, gap: 20 }}>
      <SlideHeader
        id={`${id}--header`}
        eyebrow="PORTABLE OUTPUT"
        title={title}
        description="Risky assets are normalized at build time, while text and meaningful shapes stay natively editable."
        {...(page === undefined ? {} : { page })}
      />
      <Row style={{ flexGrow: 1, gap: 22 }}>
        <Surface style={{ width: 300, height: "100%", alignItems: "center", justifyContent: "center", gap: 16 }}>
          <Box
            style={{
              width: 166,
              height: 166,
              backgroundColor: token("colors.secondary"),
              borderRadius: token("radii.xl"),
              alignItems: "center",
              justifyContent: "center",
            }}
          >
            <Image
              src={assetSrc}
              alt="PPTX UI compatibility mark"
              exportAs="safe-raster"
              fit="contain"
              style={{ width: 116, height: 116 }}
            />
          </Box>
          <Pill tone="success" style={{ width: 168 }}>
            SVG → safe PNG
          </Pill>
          <Text
            role="caption"
            style={{ width: 230, height: 34, textAlign: "center", color: token("colors.mutedForeground"), maxLines: 2 }}
          >
            The manifest records every conversion and its source node.
          </Text>
        </Surface>
        <Surface tone="muted" style={{ flexGrow: 1, height: "100%", padding: 22, gap: 13 }}>
          <FeatureRow
            mark="A"
            title="Compatibility profiles"
            detail="Native, PowerPoint-safe, Google Slides-safe and portable targets."
          />
          <FeatureRow
            mark="B"
            title="No silent degradation"
            detail="Unsupported assets are converted or rejected with diagnostics."
            tone="accent"
          />
          <FeatureRow
            mark="C"
            title="Stable object names"
            detail="Semantic IDs survive as editable PowerPoint object names."
            tone="warning"
          />
          <FeatureRow
            mark="D"
            title="Build manifest"
            detail="Agents can inspect frames, types, roles and converted media."
            tone="danger"
          />
        </Surface>
      </Row>
      {patternFooter(id, footer)}
    </Slide>
  ) as RawElement;
}

export interface NativeDataSlideProps {
  id: string;
  title?: string;
  page?: string;
  /** Optional footer text. No footer is drawn when omitted. */
  footer?: PatternFooter;
}

export function NativeDataSlide({
  id,
  title = "Tables and charts stay native Office objects.",
  page,
  footer,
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
            <Text role="label" style={{ height: 16, color: token("colors.primaryInk"), letterSpacing: 1, maxLines: 1 }}>
              QUARTERLY RELIABILITY
            </Text>
            <Text
              role="caption"
              style={{ height: 16, width: 92, textAlign: "right", color: token("colors.mutedForeground"), maxLines: 1 }}
            >
              editable table
            </Text>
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
              [
                "Q1",
                { text: "99.91%", align: "right" },
                { text: "12", align: "right" },
                { text: "1.4", align: "right" },
              ],
              [
                "Q2",
                { text: "99.96%", align: "right" },
                { text: "18", align: "right" },
                { text: "1.3", align: "right" },
              ],
              [
                "Q3",
                { text: "99.98%", align: "right", bold: true, color: token("colors.primaryInk") },
                { text: "24", align: "right" },
                { text: "1.1", align: "right" },
              ],
              [
                "Q4",
                {
                  text: "99.99%",
                  align: "right",
                  bold: true,
                  fill: token("colors.secondary"),
                  color: token("colors.secondaryForeground"),
                },
                { text: "31", align: "right" },
                { text: "1.0", align: "right" },
              ],
            ]}
            style={{ width: "100%", flexGrow: 1, minHeight: 168 }}
          />
        </Surface>
        <Surface style={{ flexGrow: 0.96, flexBasis: 0, height: "100%", padding: 16, gap: 12 }}>
          <Row style={{ height: 18, alignItems: "center", justifyContent: "space-between" }}>
            <Text role="label" style={{ height: 16, color: token("colors.accentInk"), letterSpacing: 1, maxLines: 1 }}>
              VOLUME VS UPTIME
            </Text>
            <Text
              role="caption"
              style={{ height: 16, width: 92, textAlign: "right", color: token("colors.mutedForeground"), maxLines: 1 }}
            >
              editable chart
            </Text>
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
      {patternFooter(id, footer)}
    </Slide>
  ) as RawElement;
}
