import { Box, Column, Deck, Row, Shape, Slide, Table, Text } from "pptx-ui";

// Shoal is a fictional survey app. The same sample records populate the
// route, field notes and exported table. Change a reading once, at its source.
const sites = [
  { id: "west", name: "West inlet", time: "07:10", temp: "16.8", sample: "040", x: 48, y: 114 },
  { id: "reef", name: "North reef", time: "07:45", temp: "16.2", sample: "041", x: 159, y: 52 },
  { id: "east", name: "East beach", time: "08:20", temp: "17.1", sample: "042", x: 307, y: 111 },
] as const;
const reef = sites[1];

const navy = "#073B4D";
const blue = "#005DC7";
const sea = "#93DAF9";
const sky = "#DCF4FF";
const mint = "#B3F8D7";
const snow = "#FAFDFC";
const white = "#FFFFFF";
const darkGreen = "#056549";
const type = { fontFamily: "Arial", color: navy } as const;
const label = { ...type, fontWeight: 700, fontSize: 14, letterSpacing: 0.8, maxLines: 1 } as const;
const title = { ...type, fontWeight: 700, fontSize: 56, letterSpacing: -2.1, lineHeight: 1.03, maxLines: 3 } as const;
const body = { ...type, fontSize: 21, lineHeight: 1.34, maxLines: 5 } as const;
const screen = { padding: 22, backgroundColor: white, borderRadius: 26, borderColor: navy, borderWidth: 5 } as const;
const split = { padding: 52, flexDirection: "row", alignItems: "center", justifyContent: "space-between" } as const;
const absolute = { position: "absolute" } as const;

export function SurveyMap({ id, active = 1 }: { id: string; active?: number }) {
  // A schematic bay. Nested ellipses trace shallow water around two islands.
  const islands = [
    [72, 42, 49, 25],
    [204, 121, 72, 23],
    [270, 41, 24, 13],
  ] as const;
  return (
    <Box id={id} style={{ width: 360, height: 168, backgroundColor: sea, borderRadius: 14, allowOverlap: true }}>
      {islands.map(([cx, cy, w, h], i) =>
        ["#A7E9F5", "#C4F4F4", snow, mint].map((fill, j) => {
          const rx = w * (1.34 - j * 0.21);
          const ry = h * (1.5 - j * 0.25);
          return (
            <Shape
              key={`${i}-${j}`}
              id={`${id}-island-${i}-${j}`}
              kind="ellipse"
              fill={fill}
              style={{ ...absolute, left: cx - rx, top: cy - ry, width: rx * 2, height: ry * 2, rotate: -12 }}
            />
          );
        }),
      )}
      {sites.slice(1).map((site, i) => {
        const prev = sites[i]!;
        const length = Math.hypot(site.x - prev.x, site.y - prev.y);
        return (
          <Shape
            key={site.id}
            id={`${id}-route-${site.id}`}
            kind="rect"
            fill={blue}
            style={{
              ...absolute,
              left: (site.x + prev.x - length) / 2,
              top: (site.y + prev.y) / 2 - 1.5,
              width: length,
              height: 3,
              rotate: ((Math.atan2(site.y - prev.y, site.x - prev.x) * 180) / Math.PI + 360) % 360,
            }}
          />
        );
      })}
      {sites.map(({ id: key, x, y }, i) =>
        [blue, white, i === active ? darkGreen : blue].map((fill, j) => {
          const r = [i === active ? 19 : 11, i === active ? 16 : 9, i === active ? 11 : 5][j]!;
          return (
            <Shape
              key={`${key}-${j}`}
              id={`${id}-site-${key}-${j}`}
              kind="ellipse"
              fill={fill}
              style={{ ...absolute, left: x - r, top: y - r, width: r * 2, height: r * 2 }}
            />
          );
        }),
      )}
    </Box>
  );
}

export function SurveyScreen({ id, active = 1 }: { id: string; active?: number }) {
  return (
    <Column
      id={id}
      style={{ ...screen, width: 414, height: 424, justifyContent: "space-between", alignItems: "center" }}
    >
      <Row id={`${id}-bar`} style={{ width: 360, alignItems: "center", justifyContent: "space-between" }}>
        <Text id={`${id}-route`} role="heading" style={{ ...title, fontSize: 24, letterSpacing: -0.5 }}>
          Kelp Bay
        </Text>
        <Text id={`${id}-count`} role="label" style={{ ...label, color: blue }}>
          {sites.length} SITES
        </Text>
      </Row>
      <SurveyMap id={`${id}-map`} active={active} />
      <Column id={`${id}-list`} style={{ gap: 3 }}>
        {sites.map(({ name, time, id: key }, i) => (
          <Row
            key={key}
            id={`${id}-row-${key}`}
            style={{
              width: 360,
              height: 42,
              padding: [0, 12],
              backgroundColor: i === active ? mint : white,
              borderRadius: 9,
              alignItems: "center",
              gap: 12,
            }}
          >
            <Shape
              id={`${id}-dot-${key}`}
              kind="ellipse"
              fill={i === active ? darkGreen : blue}
              style={{ width: 10, height: 10 }}
            />
            <Text id={`${id}-name-${key}`} role="body" style={{ ...type, fontSize: 17, fontWeight: 700, width: 224 }}>
              {name}
            </Text>
            <Text id={`${id}-time-${key}`} role="body" style={{ ...type, fontSize: 16, width: 62, textAlign: "right" }}>
              {time}
            </Text>
          </Row>
        ))}
      </Column>
    </Column>
  );
}

function Brand({ id }: { id: string }) {
  return (
    <Row id={id} style={{ gap: 5, alignItems: "center", height: 58, allowOverlap: true }}>
      {[23, 40, 54, 40, 23].map((height, i) => (
        <Shape
          key={i}
          id={`${id}-wave-${i}`}
          kind="roundRect"
          fill={blue}
          style={{ width: 10, height, borderRadius: 5, rotate: 22 }}
        />
      ))}
    </Row>
  );
}

export const deck = (
  <Deck
    id="product-deck"
    title="Shoal — Coastal surveys"
    author="Shoal"
    subject="Fictional fieldwork app launch"
    language="en-US"
    compatibility="portable"
    layout="wide"
  >
    <Slide id="shoal" background={sky} style={split}>
      <Column id="shoal-story" style={{ width: 404, gap: 22 }}>
        <Brand id="shoal-symbol" />
        <Text id="shoal-title" role="title" style={{ ...title, fontSize: 112, letterSpacing: -5 }}>
          Shoal
        </Text>
        <Text id="shoal-description" role="body" style={{ ...body, fontSize: 29, width: 360 }}>
          Plan a coastal survey and log each sample at sea.
        </Text>
      </Column>
      <SurveyScreen id="shoal-route" />
    </Slide>
    <Slide id="origin" background={mint} style={split}>
      <Box id="origin-bottle" style={{ width: 310, height: 412, allowOverlap: true }}>
        <Shape
          id="origin-glass"
          kind="roundRect"
          fill={white}
          style={{ ...absolute, left: 39, top: 72, width: 232, height: 333, borderRadius: 42 }}
        />
        <Shape
          id="origin-neck"
          kind="rect"
          fill={white}
          style={{ ...absolute, left: 67, top: 40, width: 176, height: 64 }}
        />
        <Shape
          id="origin-water"
          kind="roundRect"
          fill={sea}
          style={{ ...absolute, left: 51, top: 149, width: 208, height: 244, borderRadius: 32 }}
        />
        <Shape
          id="origin-label"
          kind="rect"
          fill={navy}
          style={{ ...absolute, left: 39, top: 177, width: 232, height: 136 }}
        />
        <Text
          id="origin-sample"
          role="heading"
          style={{
            ...type,
            ...absolute,
            left: 50,
            top: 198,
            width: 210,
            height: 86,
            fontSize: 70,
            fontWeight: 700,
            letterSpacing: -3,
            textAlign: "center",
            color: white,
          }}
        >
          {reef.sample}
        </Text>
        <Shape
          id="origin-cap"
          kind="roundRect"
          fill={blue}
          style={{ ...absolute, left: 56, top: 0, width: 198, height: 71, borderRadius: 10 }}
        />
        {Array.from({ length: 14 }, (_, i) => (
          <Shape
            key={i}
            id={`origin-ridge-${i}`}
            kind="rect"
            fill="#3D88D8"
            style={{ ...absolute, left: 68 + i * 13, top: 11, width: 4, height: 49 }}
          />
        ))}
      </Box>
      <Column id="origin-story" style={{ width: 475, gap: 25 }}>
        <Text id="origin-caption" role="label" style={{ ...label, color: darkGreen }}>
          FIELD NOTES / KELP BAY
        </Text>
        <Text id="origin-title" role="title" style={title}>
          Where did sample {reef.sample} come from?
        </Text>
        <Text id="origin-description" role="body" style={{ ...body, width: 438 }}>
          The bottle has a number. The coordinates are on the boat’s GPS. The temperature is in a damp notebook.
        </Text>
      </Column>
    </Slide>
    <Slide id="plan" background={snow} style={split}>
      <Column id="plan-story" style={{ width: 395, gap: 24 }}>
        <Text id="plan-caption" role="label" style={{ ...label, color: blue }}>
          01 / PLAN
        </Text>
        <Text id="plan-title" role="title" style={title}>
          Plan the route on shore.
        </Text>
        <Text id="plan-description" role="body" style={body}>
          Tap the map to add a site. The crew gets a route and a sampling time for each stop, even out of signal range.
        </Text>
      </Column>
      <SurveyScreen id="plan-route" active={0} />
    </Slide>
    <Slide id="record" background={navy} style={split}>
      <Column
        id="record-screen"
        style={{
          width: 404,
          height: 412,
          padding: 28,
          backgroundColor: white,
          borderRadius: 24,
          justifyContent: "space-between",
        }}
      >
        <Text id="record-site" role="heading" style={{ ...title, fontSize: 32, letterSpacing: -1 }}>
          {reef.name}
        </Text>
        {(
          [
            ["number", "Bottle", reef.sample],
            ["time", "Local time", reef.time],
            ["temperature", "Water", `${reef.temp} °C`],
          ] as const
        ).map(([id, name, value]) => (
          <Row
            key={id}
            id={`record-field-${id}`}
            style={{
              height: 60,
              padding: [0, 16],
              backgroundColor: sky,
              borderRadius: 10,
              justifyContent: "space-between",
              alignItems: "center",
            }}
          >
            <Text id={`record-name-${id}`} role="body" style={{ ...type, fontSize: 18 }}>
              {name}
            </Text>
            <Text id={`record-value-${id}`} role="body" style={{ ...type, fontWeight: 700, fontSize: 21 }}>
              {value}
            </Text>
          </Row>
        ))}
        <Box
          id="record-action"
          style={{ height: 56, backgroundColor: mint, borderRadius: 28, justifyContent: "center" }}
        >
          <Text id="record-save" role="label" style={{ ...label, fontSize: 17, width: 348, textAlign: "center" }}>
            Save sample
          </Text>
        </Box>
      </Column>
      <Column id="record-story" style={{ width: 398, gap: 24 }}>
        <Text id="record-caption" role="label" style={{ ...label, color: mint }}>
          02 / RECORD
        </Text>
        <Text id="record-title" role="title" style={{ ...title, color: white }}>
          One record for every bottle.
        </Text>
        <Text id="record-description" role="body" style={{ ...body, color: white }}>
          Shoal fills in the site and time. Add the bottle number and water temperature, then save the sample offline.
        </Text>
      </Column>
    </Slide>
    <Slide id="share" background={sky} style={{ padding: 52, justifyContent: "space-between" }}>
      <Text id="share-caption" role="label" style={{ ...label, color: blue }}>
        03 / SHARE
      </Text>
      <Text id="share-title" role="title" style={{ ...title, fontSize: 50 }}>
        From the boat to the lab.
      </Text>
      <Table
        id="share-table"
        header
        headerFill={navy}
        headerColor={white}
        borderColor="#BBDAE5"
        borderWidth={0.6}
        fontSize={18}
        columns={[
          { header: "Bottle", align: "left" },
          { header: "Site" },
          { header: "Local time" },
          { header: "Water (°C)", align: "right" },
        ]}
        rows={sites.map(({ sample, name, time, temp }) => [sample, name, time, temp])}
        style={{ width: 856, height: 208 }}
      />
      <Text id="share-description" role="body" style={{ ...body, fontSize: 20 }}>
        Back on shore, export the day’s readings as a CSV. The lab can trace bottle {reef.sample} to {reef.name} at{" "}
        {reef.time} without a single call to the crew.
      </Text>
    </Slide>
  </Deck>
);
export default deck;
