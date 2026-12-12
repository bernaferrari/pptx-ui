import { Box, Chart, Column, Row, Shape, Slide, Table, Text } from "pptx-ui";
import { coral, gold, ink, iris, lilac, paper } from "./theme.js";

/** A stack of offset discs. Each crescent is the exposed edge of a native ellipse. */
export function Orbit({ id }: { id: string }) {
  const inks = [iris, "#7855EB", "#9774FB", lilac, "#F4B2D7", "#FF9595", coral, "#FF994D", gold, paper, ink];
  return (
    <Box id={id} style={{ width: 432, height: 432, allowOverlap: true, flexShrink: 0 }}>
      {inks.map((fill, i) => {
        const size = 432 - i * 32;
        const shift = 43 * Math.sin((i * Math.PI) / 10);
        return (
          <Shape
            key={fill}
            id={`${id}--disc-${i}`}
            kind="ellipse"
            fill={fill}
            style={{
              position: "absolute",
              width: size,
              height: size,
              left: 16 * i + shift,
              top: 16 * i + shift * 0.48,
            }}
          />
        );
      })}
    </Box>
  );
}

export function Folio({ id, page, label, color = ink }: { id: string; page: number; label: string; color?: string }) {
  const style = { fontSize: 13, letterSpacing: 1.4, color, fontWeight: 700, maxLines: 1 } as const;
  return (
    <Row id={`${id}--folio`} style={{ height: 24, justifyContent: "space-between" }}>
      <Text id={`${id}--section`} role="label" style={{ ...style, width: 640 }}>{`PPTX UI     /     ${label}`}</Text>
      <Text
        id={`${id}--page`}
        role="label"
        style={{ ...style, width: 112, textAlign: "right" }}
      >{`0${page}   /   08`}</Text>
    </Row>
  );
}

export const heading = { fontSize: 46, lineHeight: 1.08, fontWeight: 700, letterSpacing: -1.6, maxLines: 2 } as const;
export const body = { fontSize: 20, lineHeight: 1.32, maxLines: 4 } as const;

const quarters = ["Q1", "Q2", "Q3", "Q4"];
const jobs = [12, 18, 24, 31];
const incidents = [4, 3, 2, 1];

export function NativeDataSlide() {
  return (
    <Slide id="native-data" style={{ gap: 16 }}>
      <Folio id="native-data" page={7} label="EDITABLE DATA" />
      <Text id="native-data--title" role="title" style={heading}>
        Releases rose from 12 to 31.
      </Text>
      <Row id="native-data--figures" style={{ height: 260, gap: 42, alignItems: "center" }}>
        <Table
          id="native-data-metrics-table"
          header
          fontSize={16}
          headerFill={ink}
          headerColor={paper}
          borderColor="#D9D3C9"
          borderWidth={0.75}
          columns={[
            { header: "Quarter" },
            { header: "Releases", align: "right" },
            { header: "Incidents", align: "right" },
          ]}
          rows={quarters.map((q, i) => [q, String(jobs[i]), String(incidents[i])])}
          style={{ width: 350, height: 220 }}
        />
        <Chart
          id="native-data-growth-chart"
          kind="bar"
          categories={quarters}
          showLegend
          legendPos="b"
          alt="Quarterly releases rose from 12 to 31 as incidents fell from four to one."
          series={[
            { name: "Releases", values: jobs, color: iris },
            { name: "Incidents", values: incidents, color: coral },
          ]}
          style={{ width: 470, height: 260 }}
        />
      </Row>
      <Text id="native-data--note" role="body" style={{ fontSize: 17, lineHeight: 1.3 }}>
        Edit a table cell in PowerPoint. To change the chart separately, select it and choose Edit Data.
      </Text>
    </Slide>
  );
}

export function ThemeSystemSlide() {
  const palette = [
    ["Ink", ink, paper],
    ["Iris", iris, paper],
    ["Lilac", lilac, ink],
    ["Coral", coral, ink],
    ["Gold", gold, ink],
  ] as const;
  return (
    <Slide id="theming" style={{ gap: 24 }}>
      <Folio id="theming" page={4} label="THEME" />
      <Text id="theming--title" role="title" style={heading}>
        Five inks for eight slides.
      </Text>
      <Row id="theming--palette" style={{ height: 232 }}>
        {palette.map(([name, fill, color], i) => (
          <Column
            key={name}
            id={`theming--${name}`}
            style={{ width: 172.8, height: 232, backgroundColor: fill, padding: 16, justifyContent: "space-between" }}
          >
            <Text
              id={`theming--${name}-index`}
              role="display"
              style={{ fontSize: 54, color, letterSpacing: -2 }}
            >{`0${i + 1}`}</Text>
            <Box id={`theming--${name}-label`} style={{ gap: 4 }}>
              <Text id={`theming--${name}-name`} role="heading" style={{ fontSize: 22, color }}>
                {name}
              </Text>
              <Text id={`theming--${name}-hex`} role="mono" style={{ fontSize: 15, color }}>
                {fill}
              </Text>
            </Box>
          </Column>
        ))}
      </Row>
      <Text id="theming--body" role="body" style={body}>
        Iris marks releases in the chart. Coral marks incidents. Change either color in the theme file and the artwork,
        swatches and chart update together.
      </Text>
    </Slide>
  );
}
