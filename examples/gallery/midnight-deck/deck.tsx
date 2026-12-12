import { Box, Chart, Column, Deck, Row, Shape, Slide, Table, Text, createBrandTheme } from "pptx-ui";

// Fictional ferry terminal. Both the chart and the demand charges use the same two charging windows.
const night = "#071427";
const foam = "#EAF5FF";
const mint = "#75F4D5";
const blue = "#6996FF";
const mist = "#AFBED7";
const tide = "#253B5E";
export const midnightTheme = createBrandTheme({
  name: "Midnight",
  mode: "dark",
  primary: mint,
  accent: blue,
  background: night,
  foreground: foam,
  fontFamily: "Arial",
  monoFontFamily: "Courier New",
  slidePadding: 48,
});
const windows = ["22–23", "23–00", "00–01", "01–02"];
const simultaneous = [6, 6, 0, 0];
const staggered = [3.6, 3.6, 2.4, 2.4];
const rate = 15; // USD per kW per month
const charges = [simultaneous, staggered].map((values) => Math.max(...values) * 1000 * rate);
const saved = charges[0]! - charges[1]!;
const dollars = (value: number) => "$" + value.toLocaleString("en-US");
const tag = { fontSize: 14, letterSpacing: 1.2, fontWeight: 700, color: mint, maxLines: 1 } as const;
const heading = { fontSize: 43, letterSpacing: -1.6, lineHeight: 1.08, maxLines: 2, color: foam } as const;
const body = { fontSize: 20, color: mist, lineHeight: 1.35, maxLines: 4 } as const;

export function Beacon({
  id,
  section,
  page,
  total = 5,
}: {
  id: string;
  section: string;
  page: number;
  total?: number;
}) {
  return (
    <Row id={id + "-folio"} style={{ height: 24, alignItems: "center", gap: 12 }}>
      <Shape id={id + "-light"} kind="ellipse" fill={mint} style={{ width: 10, height: 10 }} />
      <Text id={id + "-section"} role="mono" style={{ ...tag, flexGrow: 1 }}>
        {section}
      </Text>
      <Text
        id={id + "-page"}
        role="mono"
        style={{ ...tag, color: mist, width: 104, textAlign: "right" }}
      >{`${String(page).padStart(2, "0")} / ${String(total).padStart(2, "0")}`}</Text>
    </Row>
  );
}

// The moon, shore and its broken reflection are all editable PowerPoint shapes.
export function Moonrise({ id }: { id: string }) {
  const lights = [
    [44, 77],
    [395, 61],
    [98, 16],
    [426, 186],
    [343, 36],
    [51, 159],
    [380, 114],
  ] as const;
  return (
    <Box id={id} style={{ width: 444, height: 432, allowOverlap: true, flexShrink: 0 }}>
      {lights.map(([x, y], i) => (
        <Shape
          key={x}
          id={id + "-star-" + i}
          kind="ellipse"
          fill={i % 2 ? foam : blue}
          style={{ position: "absolute", left: x, top: y, width: i % 2 ? 3 : 5, height: i % 2 ? 3 : 5 }}
        />
      ))}
      <Shape
        id={id + "-moon"}
        kind="ellipse"
        fill={mint}
        style={{ position: "absolute", left: 101, top: 28, width: 242, height: 242 }}
      />
      <Shape
        id={id + "-sea"}
        fill={night}
        kind="rect"
        style={{ position: "absolute", left: 0, top: 228, width: 444, height: 204 }}
      />
      {Array.from({ length: 17 }, (_, i) => {
        const width = 178 - i * 8 + 27 * Math.sin(i * 7.6);
        const x = 222 - width / 2 + Math.sin(i * 3.8) * i * 2;
        return (
          <Shape
            key={i}
            id={id + "-swell-" + i}
            kind="rect"
            fill={i < 5 ? mint : i < 10 ? "#54C6DA" : blue}
            style={{ position: "absolute", top: 231 + 11.5 * i, left: x, width, height: 8 - i * 0.32 }}
          />
        );
      })}
      {Array.from({ length: 13 }, (_, i) => {
        const width = 42 + (52 * (1 + Math.cos(13.8 * i))) / 2;
        return (
          <Shape
            key={i}
            id={id + "-wake-" + i}
            kind="rect"
            fill={i % 4 ? tide : blue}
            style={{
              position: "absolute",
              left: i % 2 ? 15 + ((i * 11) % 42) : 315 + ((i * 9) % 31),
              top: 229 + i * 14,
              width,
              height: 2.5,
            }}
          />
        );
      })}
    </Box>
  );
}

/** Use a short two-line title and up to four lines of supporting copy. */
export function MidnightCover({
  id,
  brand,
  title,
  description,
  edition,
}: {
  id: string;
  brand: string;
  title: string;
  description: string;
  edition: string;
}) {
  return (
    <Slide id={id} background={night} style={{ flexDirection: "row", alignItems: "center" }}>
      <Column id={id + "-story"} style={{ width: 420, height: 432, justifyContent: "space-between" }}>
        <Text id={id + "-brand"} role="mono" style={tag}>
          {brand}
        </Text>
        <Column id={id + "-lead"} style={{ gap: 22 }}>
          <Text
            id={id + "-title"}
            role="title"
            style={{ fontSize: 92, letterSpacing: -4, lineHeight: 0.98, color: foam, maxLines: 2 }}
          >
            {title}
          </Text>
          <Text id={id + "-description"} role="body" style={{ ...body, width: 340 }}>
            {description}
          </Text>
        </Column>
        <Text id={id + "-edition"} role="mono" style={{ ...tag, color: mist }}>
          {edition}
        </Text>
      </Column>
      <Moonrise id={id + "-harbor"} />
    </Slide>
  );
}

export const deck = (
  <Deck
    id="midnight-deck"
    title="Night current"
    subject="Illustrative charging model for the North Quay ferry fleet"
    author="North Quay Ferries"
    theme={midnightTheme}
    compatibility="portable"
    layout="wide"
  >
    <MidnightCover
      id="cover"
      brand="NORTH QUAY FERRIES"
      title={"Night\ncurrent"}
      description="A new charging schedule for five electric ferries."
      edition="FLEET STUDY / OCT 2026"
    />

    <Slide id="peak" style={{ gap: 28 }}>
      <Beacon id="peak" section="01   OVERNIGHT LOAD" page={2} />
      <Text id="peak-title" role="title" style={heading}>
        Two shifts cut peak demand by 40%.
      </Text>
      <Row id="peak-evidence" style={{ alignItems: "center", gap: 42, flexGrow: 1 }}>
        <Column id="peak-figures" style={{ width: 268, gap: 14 }}>
          <Text
            id="peak-value"
            role="display"
            style={{ color: mint, fontSize: 65, lineHeight: 1.02, letterSpacing: -2, maxLines: 1 }}
          >
            3.6 MW
          </Text>
          <Text id="peak-copy" role="body" style={body}>
            Peak load falls from 6 MW. The fleet still takes on 12 MWh overnight.
          </Text>
        </Column>
        <Column id="peak-chart-region" style={{ width: 554, gap: 12 }}>
          <Text id="peak-unit" role="mono" style={{ ...tag, color: mist }}>
            HOURLY LOAD / MW
          </Text>
          <Chart
            id="load"
            kind="bar"
            categories={windows}
            showLegend
            legendPos="b"
            alt="All five ferries together draw 6 MW for two hours. Two groups draw 3.6 MW, then 2.4 MW for two hours each."
            series={[
              { name: "All at once", values: simultaneous, color: blue },
              { name: "Two shifts", values: staggered, color: mint },
            ]}
            style={{ height: 244, width: 554 }}
          />
        </Column>
      </Row>
    </Slide>

    <Slide id="dispatch" style={{ gap: 22 }}>
      <Beacon id="dispatch" section="02   BERTH PLAN" page={3} />
      <Text id="dispatch-title" role="title" style={heading}>
        Three ferries start at ten. Two at midnight.
      </Text>
      <Column id="dispatch-bands" style={{ gap: 10 }}>
        <Row id="dispatch-hours" style={{ height: 26, margin: [0, 0, 0, 144] }}>
          {windows.map((hour) => (
            <Text
              key={hour}
              id={"hour-" + hour.slice(0, 2)}
              role="mono"
              style={{ ...tag, width: 180, color: mist, textAlign: "center" }}
            >
              {hour}
            </Text>
          ))}
        </Row>
        {["A", "B", "C", "D", "E"].map((berth, i) => (
          <Row key={berth} id={"row-" + berth} style={{ height: 32, alignItems: "center" }}>
            <Text id={"berth-" + berth} role="mono" style={{ ...tag, width: 144, color: foam }}>
              {"BERTH " + berth}
            </Text>
            {windows.map((hour, j) => (
              <Box key={hour} id={`slot-${berth}-${hour.slice(0, 2)}`} style={{ width: 180, padding: [0, 2] }}>
                <Shape
                  id={`bar-${berth}-${hour.slice(0, 2)}`}
                  kind="rect"
                  fill={i < 3 === j < 2 ? (i < 3 ? mint : blue) : tide}
                  style={{ width: 176, height: 30 }}
                />
              </Box>
            ))}
          </Row>
        ))}
      </Column>
      <Text id="dispatch-detail" role="body" style={{ ...body, fontSize: 18 }}>
        Each ferry draws 1.2 MW for two hours. The last pair finishes at 02:00, three hours before the first sailing.
      </Text>
    </Slide>

    <Slide id="charges" style={{ gap: 24 }}>
      <Beacon id="charges" section="03   COST MODEL" page={4} />
      <Text id="charges-title" role="title" style={heading}>
        {dollars(saved) + " less per month in demand charges."}
      </Text>
      <Table
        id="charges-table"
        header
        headerColor={mist}
        borderColor="#375070"
        fontSize={18}
        columns={[
          { header: "Terminal usage", width: 376 },
          { header: "All at once", align: "right", width: 244 },
          { header: "Two shifts", align: "right", width: 244 },
        ]}
        rows={[
          ["Peak demand", "6,000 kW", "3,600 kW"],
          ["Monthly rate per kW", "$15", "$15"],
          ["Monthly demand charge", dollars(charges[0]!), dollars(charges[1]!)],
          [
            { text: "Annual demand charge", bold: true },
            dollars(charges[0]! * 12),
            { text: dollars(charges[1]! * 12), bold: true, color: mint },
          ],
        ]}
        style={{ height: 236 }}
      />
      <Text id="charges-assumption" role="body" style={{ ...body, fontSize: 17 }}>
        The model assumes a dedicated meter and the same peak every month. Energy charges stay flat because the ferries
        use the same amount of electricity at a fixed rate.
      </Text>
    </Slide>

    <Slide id="decision" style={{ gap: 22 }}>
      <Beacon id="decision" section="04   INVESTMENT DECISION" page={5} />
      <Text id="decision-title" role="title" style={heading}>
        Approve a $216,000 control system.
      </Text>
      <Row id="decision-layout" style={{ gap: 50, flexGrow: 1, alignItems: "center" }}>
        <Column id="decision-case" style={{ width: 382, gap: 16 }}>
          <Text
            id="decision-number"
            role="display"
            style={{ fontSize: 70, letterSpacing: -3, lineHeight: 1.02, color: mint, maxLines: 1 }}
          >
            6 months
          </Text>
          <Text id="decision-explanation" role="body" style={body}>
            Projected payback if the new schedule holds every night and operating costs stay flat.
          </Text>
        </Column>
        <Column id="decision-chart-region" style={{ gap: 12, width: 432 }}>
          <Text id="decision-unit" role="mono" style={{ ...tag, color: mist }}>
            CUMULATIVE SAVINGS / $ THOUSANDS
          </Text>
          <Chart
            id="decision-chart"
            kind="line"
            showLegend
            categories={["Start", "3 mo", "6 mo", "9 mo", "12 mo"]}
            series={[
              { name: "Gross savings", values: [0, 3, 6, 9, 12].map((month) => (month * saved) / 1000), color: mint },
              { name: "System cost", values: [216, 216, 216, 216, 216], color: blue },
            ]}
            alt="Cumulative savings reach the 216 thousand dollar installation cost in month six and double it by year end."
            style={{ width: 432, height: 216 }}
          />
        </Column>
      </Row>
      <Text id="decision-next" role="body" style={{ ...body, fontSize: 17 }}>
        Before placing the order, test a late arrival and confirm that every ferry can still depart on time.
      </Text>
    </Slide>
  </Deck>
);
