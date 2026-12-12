import { Box, Chart, Column, Deck, Row, Shape, Slide, Table, Text, createBrandTheme } from "pptx-ui";

// Illustrative paired counts. Each pair comes from the same camera on the same date.
const counts = [
  { day: "03", noon: 11, dusk: 14 },
  { day: "05", noon: 14, dusk: 22 },
  { day: "07", noon: 10, dusk: 12 },
  { day: "09", noon: 8, dusk: 8 },
  { day: "11", noon: 13, dusk: 18 },
  { day: "13", noon: 16, dusk: 22 },
];
const mean = (period: "noon" | "dusk") => counts.reduce((sum, pair) => sum + pair[period], 0) / counts.length;

const deep = "#052842";
const sea = "#006879";
const blue = "#2858CE";
const surf = "#6FE4CE";
const salt = "#F4FAFC";
const fog = "#C9E4EE";
const marker = "#FFAC66";
const theme = createBrandTheme({
  name: "Pelagic",
  foreground: deep,
  background: salt,
  primary: blue,
  accent: sea,
  fontFamily: "Arial",
  slidePadding: 44,
});
const tag = { fontSize: 12, letterSpacing: 1.3, fontWeight: 700, maxLines: 1, color: sea } as const;
const title = { fontSize: 43, lineHeight: 1.1, letterSpacing: -1.4, fontWeight: 700, maxLines: 2 } as const;
const body = { fontSize: 19, lineHeight: 1.32, maxLines: 4 } as const;
const absolute = { position: "absolute" } as const;

// A small school of native fish. The diagram uses a 150 × 72 point design grid.
export function Fish({ id, fill, scale = 1 }: { id: string; fill: string; scale?: number }) {
  return (
    <Box id={id} style={{ width: 150 * scale, height: 72 * scale, allowOverlap: true }}>
      <Shape
        id={`${id}-tail`}
        kind="triangle"
        fill={fill}
        style={{ ...absolute, left: 8 * scale, top: 15 * scale, width: 56 * scale, height: 42 * scale, rotate: 90 }}
      />
      <Shape
        id={`${id}-body`}
        kind="ellipse"
        fill={fill}
        style={{ ...absolute, left: 40 * scale, top: 4 * scale, width: 108 * scale, height: 64 * scale }}
      />
      <Shape
        id={`${id}-eye`}
        kind="ellipse"
        fill={deep}
        style={{ ...absolute, left: 121 * scale, top: 25 * scale, width: 9 * scale, height: 9 * scale }}
      />
      {[68, 82, 96].map((left, i) => (
        <Shape
          key={left}
          id={`${id}-bar-${i}`}
          kind="ellipse"
          fill={deep}
          style={{
            ...absolute,
            left: left * scale,
            top: (i === 0 ? 14 : 11) * scale,
            width: 6 * scale,
            height: (i === 0 ? 34 : 43) * scale,
            rotate: 14,
          }}
        />
      ))}
    </Box>
  );
}

export function ResearchHeader({
  id,
  page,
  section,
  dark = false,
}: {
  id: string;
  page: number;
  section: string;
  dark?: boolean;
}) {
  const color = dark ? surf : sea;
  return (
    <Column id={`${id}-header`} style={{ gap: 12 }}>
      <Row id={`${id}-folio`} style={{ justifyContent: "space-between" }}>
        <Text
          id={`${id}-section`}
          role="label"
          style={{ ...tag, color, width: 640 }}
        >{`TIDELINE LAB    /    ${section}`}</Text>
        <Text
          id={`${id}-page`}
          role="label"
          style={{ ...tag, color, width: 120, textAlign: "right" }}
        >{`0${page}    /    05`}</Text>
      </Row>
      <Shape id={`${id}-rule`} kind="rect" fill={color} style={{ height: 1, width: 872 }} />
    </Column>
  );
}

export function Observation({
  id,
  label,
  detail,
  dark = false,
}: {
  id: string;
  label: string;
  detail: string;
  dark?: boolean;
}) {
  return (
    <Column id={id} style={{ gap: 8 }}>
      <Text id={`${id}-label`} role="label" style={{ ...tag, color: dark ? surf : sea }}>
        {label}
      </Text>
      <Text id={`${id}-detail`} role="body" style={{ ...body, color: dark ? salt : deep }}>
        {detail}
      </Text>
    </Column>
  );
}

export const deck = (
  <Deck
    id="research-deck"
    title="Reef at dusk"
    subject="Illustrative study of fish counts from a fixed underwater camera"
    author="Tideline Lab"
    layout="wide"
    theme={theme}
    compatibility="portable"
    language="en-US"
  >
    <Slide id="reef" background={deep} style={{ justifyContent: "space-between" }}>
      <ResearchHeader id="reef" section="ILLUSTRATIVE STUDY" page={1} dark />
      <Row id="reef-layout" style={{ alignItems: "center", gap: 20 }}>
        <Column id="reef-copy" style={{ width: 432, gap: 23 }}>
          <Text
            id="reef-title"
            role="title"
            style={{ ...title, fontSize: 89, letterSpacing: -4, lineHeight: 1, color: salt }}
          >
            {"Reef\nat dusk"}
          </Text>
          <Text id="reef-question" role="body" style={{ ...body, fontSize: 22, color: fog, width: 385 }}>
            Does the same camera see more fish at noon or just before sunset?
          </Text>
        </Column>
        <Column id="reef-school" style={{ width: 420, gap: 5 }}>
          {(
            [
              ["top", 100, surf, surf],
              ["middle", 0, surf, marker],
              ["bottom", 80, fog, surf],
            ] as const
          ).map(([row, offset, first, second]) => (
            <Row key={row} id={`reef-${row}`} style={{ padding: [0, 0, 0, offset], gap: 12 }}>
              <Fish id={`reef-${row}-a`} fill={first} />
              <Fish id={`reef-${row}-b`} fill={second} />
            </Row>
          ))}
        </Column>
      </Row>
      <Text id="reef-location" role="label" style={{ ...tag, color: surf }}>
        NORTH COVE / JUNE 2026 / SIMULATED DATA
      </Text>
    </Slide>

    <Slide id="protocol" style={{ gap: 25 }}>
      <ResearchHeader id="protocol" section="METHODS" page={2} />
      <Text id="protocol-title" role="title" style={title}>
        One camera, two daily recordings
      </Text>
      <Row id="protocol-layout" style={{ gap: 48, flexGrow: 1, alignItems: "center" }}>
        <Column id="protocol-notes" style={{ width: 380, gap: 26 }}>
          <Observation
            id="protocol-site"
            label="SITE"
            detail="A fixed camera faced the same patch of reef at North Cove for six survey days."
          />
          <Observation
            id="protocol-sample"
            label="SAMPLING"
            detail="Each ten-minute clip began at local noon or ten minutes before sunset."
          />
          <Observation
            id="protocol-count"
            label="COUNT"
            detail="For each clip, we recorded the largest number of fish visible in a single frame."
          />
        </Column>
        <Column id="protocol-frame" style={{ width: 444, gap: 12 }}>
          <Box id="protocol-image" style={{ width: 444, height: 240, allowOverlap: true, backgroundColor: deep }}>
            {(
              [
                [31, 44, surf],
                [157, 59, marker],
                [250, 137, surf],
                [88, 144, surf],
              ] as const
            ).map(([left, top, fill], i) => (
              <Box key={i} id={`protocol-slot-${i}`} style={{ ...absolute, left, top, width: 117, height: 57 }}>
                <Fish id={`protocol-fish-${i}`} fill={fill} scale={0.78} />
              </Box>
            ))}
          </Box>
          <Text id="protocol-caption" role="caption" style={{ fontSize: 15, color: sea }}>
            Example frame with four fish in view.
          </Text>
        </Column>
      </Row>
    </Slide>

    <Slide id="pairs" style={{ gap: 24 }}>
      <ResearchHeader id="pairs" section="PAIRED OBSERVATIONS" page={3} />
      <Text id="pairs-title" role="title" style={title}>
        Dusk counts were higher on five days
      </Text>
      <Text id="pairs-unit" role="body" style={body}>
        Maximum fish visible in one frame per clip, June 2026
      </Text>
      <Row id="pairs-figures" style={{ gap: 34, alignItems: "center", height: 266 }}>
        <Chart
          id="pairs-chart"
          kind="bar"
          alt="Dusk counts exceeded noon counts on five dates. Both counts were eight on June 9."
          categories={counts.map((pair) => pair.day)}
          series={[
            { name: "Noon", values: counts.map((pair) => pair.noon), color: blue },
            { name: "Dusk", values: counts.map((pair) => pair.dusk), color: sea },
          ]}
          showLegend
          legendPos="b"
          style={{ width: 508, height: 266 }}
        />
        <Table
          id="pairs-table"
          header
          headerFill={deep}
          headerColor={salt}
          fontSize={15}
          borderColor={fog}
          borderWidth={1}
          columns={[{ header: "June" }, { header: "Noon", align: "right" }, { header: "Dusk", align: "right" }]}
          rows={counts.map(({ day, noon, dusk }) => [day, String(noon), String(dusk)])}
          style={{ width: 330, height: 252 }}
        />
      </Row>
    </Slide>

    <Slide id="difference" background={deep} style={{ gap: 28 }}>
      <ResearchHeader id="difference" section="MEAN COUNTS" page={4} dark />
      <Text id="difference-title" role="title" style={{ ...title, color: salt }}>
        Four more fish per clip at dusk
      </Text>
      <Row id="difference-values" style={{ gap: 42, flexGrow: 1, alignItems: "center" }}>
        {(["noon", "dusk"] as const).map((period) => (
          <Column key={period} id={`difference-${period}`} style={{ width: 192, gap: 12 }}>
            <Text id={`difference-${period}-label`} role="label" style={{ ...tag, color: salt }}>
              {period.toUpperCase()}
            </Text>
            <Text
              id={`difference-${period}-mean`}
              role="display"
              style={{ fontSize: 122, letterSpacing: -5, lineHeight: 1, color: period === "noon" ? fog : surf }}
            >
              {String(mean(period))}
            </Text>
          </Column>
        ))}
        <Column id="difference-copy" style={{ width: 404, gap: 24 }}>
          <Observation
            dark
            id="difference-summary"
            label="WHAT WE MEASURED"
            detail="The average of six frame maxima rose from 12 at noon to 16 at dusk."
          />
          <Observation
            dark
            id="difference-caution"
            label="WHAT REMAINS UNKNOWN"
            detail="Fish can reappear across clips. These counts cannot tell us how many individual fish live on the reef."
          />
        </Column>
      </Row>
    </Slide>

    <Slide id="limits" style={{ gap: 30 }}>
      <ResearchHeader id="limits" section="LIMITATIONS" page={5} />
      <Text id="limits-title" role="title" style={title}>
        Would the pattern hold at other sites?
      </Text>
      <Column id="limits-list" style={{ gap: 26, flexGrow: 1, justifyContent: "center" }}>
        {(
          [
            [
              "site",
              "One viewpoint",
              "Place cameras at three more reefs and repeat the paired recordings at each site.",
            ],
            [
              "visibility",
              "Changing light",
              "Log visibility and water clarity alongside each clip. A darker frame may hide fish.",
            ],
            [
              "season",
              "Short survey",
              "Repeat the survey in another season before drawing conclusions about the year.",
            ],
          ] as const
        ).map(([id, heading, detail], i) => (
          <Row key={id} id={`limits-${id}`} style={{ gap: 20, alignItems: "center" }}>
            <Text
              id={`limits-${id}-number`}
              role="heading"
              style={{ width: 68, fontSize: 37, color: sea }}
            >{`0${i + 1}`}</Text>
            <Text id={`limits-${id}-heading`} role="heading" style={{ width: 226, fontSize: 23 }}>
              {heading}
            </Text>
            <Text id={`limits-${id}-detail`} role="body" style={{ width: 538, ...body }}>
              {detail}
            </Text>
          </Row>
        ))}
      </Column>
      <Text id="limits-source" role="caption" style={{ fontSize: 14, color: sea }}>
        Teaching example. The site, laboratory and observations are fictional.
      </Text>
    </Slide>
  </Deck>
);
