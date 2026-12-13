import { Box, Column, Deck, Row, Shape, Slide, Table, Text, createBrandTheme } from "pptx-ui";

// Fictional figures for a one-year restoration report. The illustrations use only native shapes.
const fir = "#073D2A";
const fern = "#167549";
const grass = "#63B754";
const lime = "#D5F77D";
const paper = "#F4F5E5";
const sky = "#B6E8DF";
const pool = "#55C9B8";
const sun = "#FFCD55";
const clay = "#F98555";
export const annualTheme = createBrandTheme({
  name: "Headwaters",
  primary: fir,
  accent: fern,
  background: paper,
  foreground: fir,
  fontFamily: "Arial",
  slidePadding: 48,
});
const label = { fontSize: 14, fontWeight: 700, letterSpacing: 1.6, color: fir, maxLines: 1 } as const;
const headline = {
  fontSize: 48,
  fontWeight: 700,
  lineHeight: 1.03,
  letterSpacing: -1.9,
  color: fir,
  maxLines: 2,
} as const;
const body = { fontSize: 20, lineHeight: 1.34, color: fir, maxLines: 4 } as const;

type Mark = readonly [string, "ellipse" | "rect" | "triangle", string, number, number, number, number, number?];
function Drawing({ id, width, height, marks }: { id: string; width: number; height: number; marks: readonly Mark[] }) {
  return (
    <Box id={id} style={{ width, height, allowOverlap: true, flexShrink: 0 }}>
      {marks.map(([name, kind, fill, left, top, w, h, rotate = 0]) => (
        <Shape
          id={id + "-" + name}
          key={name}
          kind={kind}
          fill={fill}
          style={{ position: "absolute", left, top, width: w, height: h, rotate }}
        />
      ))}
    </Box>
  );
}

function spruce(id: string, x: number, ground: number, h: number, fill: string): Mark[] {
  return [
    [id + "-trunk", "rect", fill, x - h * 0.022, ground - h * 0.28, h * 0.044, h * 0.28],
    [id + "-crown", "triangle", fill, x - h * 0.135, ground - h, h * 0.27, h * 0.55],
    [id + "-middle", "triangle", fill, x - h * 0.165, ground - h * 0.78, h * 0.33, h * 0.51],
    [id + "-base", "triangle", fill, x - h * 0.2, ground - h * 0.59, h * 0.4, h * 0.48],
  ];
}

/** Full-height half-page landscape. Twilight shifts the sky, sun and reflections. */
export function Watershed({ id, twilight = false }: { id: string; twilight?: boolean }) {
  const light = twilight ? clay : sun;
  const air = twilight ? "#FED9A1" : sky;
  return (
    <Drawing
      id={id}
      width={480}
      height={540}
      marks={[
        ["sky", "rect", air, 0, 0, 480, 540],
        ["sun", "ellipse", light, 177, 63, 174, 174],
        ["west", "triangle", grass, 0, 88, 298, 230],
        ["east", "triangle", fern, 122, 132, 358, 202],
        ["foothills", "ellipse", fern, 0, 191, 258, 184],
        ["ridge", "ellipse", grass, 270, 231, 210, 122],
        ["lake", "rect", pool, 0, 298, 480, 242],
        ["reflection-a", "rect", air, 181, 313, 129, 7],
        ["reflection-b", "rect", air, 198, 329, 78, 6],
        ["reflection-c", "rect", air, 214, 344, 46, 5],
        ["reflection-d", "rect", air, 166, 365, 85, 5],
        ["reflection-e", "rect", air, 148, 385, 78, 4],
        ["reflection-f", "rect", air, 211, 413, 38, 4],
        ["west-bank", "ellipse", fir, 0, 293, 192, 46],
        ["east-bank", "ellipse", fern, 265, 337, 215, 74],
        ...spruce("pine-a", 51, 310, 211, fir),
        ...spruce("pine-b", 110, 318, 147, fir),
        ...spruce("pine-c", 150, 316, 97, fir),
        ...spruce("pine-d", 406, 357, 255, fir),
        ...spruce("pine-e", 342, 357, 168, fir),
        ["hill-a", "ellipse", fern, 0, 412, 254, 128],
        ["hill-b", "ellipse", fern, 314, 438, 166, 70],
        ...spruce("pine-h", 385, 458, 105, fir),
        ...spruce("pine-i", 434, 472, 76, fir),
        ["reflection-g", "rect", air, 274, 469, 24, 4],
        ["reflection-h", "rect", air, 254, 498, 55, 5],
        ...spruce("pine-f", 55, 508, 152, fir),
        ...spruce("pine-g", 136, 520, 123, fir),
      ]}
    />
  );
}

export function Trout({ id }: { id: string }) {
  return (
    <Drawing
      id={id}
      width={394}
      height={276}
      marks={[
        ["wake-top", "rect", sky, 92, 20, 161, 6],
        ["wake-upper", "rect", sky, 249, 43, 74, 5],
        ["tail", "triangle", clay, 22, 85, 106, 108, 90],
        ["dorsal", "triangle", clay, 146, 48, 123, 73],
        ["belly", "ellipse", paper, 76, 85, 298, 119],
        ["back", "ellipse", grass, 76, 78, 298, 106],
        ["stripe", "ellipse", clay, 85, 121, 281, 37],
        ["head", "ellipse", lime, 267, 90, 105, 96],
        ["eye", "ellipse", fir, 324, 117, 17, 17],
        ["fin", "triangle", fern, 194, 148, 72, 62, 180],
        ...Array.from({ length: 6 }, (_, i): Mark => [
          "spot-" + i,
          "ellipse",
          fir,
          125 + 24 * i,
          105 - 10 * Math.sin(i * 0.63),
          10,
          10,
        ]),
        ["wake-bottom", "rect", sky, 81, 232, 111, 5],
        ["wake-lower", "rect", sky, 245, 249, 93, 6],
      ]}
    />
  );
}

export function FieldPage({
  id,
  chapter,
  number,
  color = fir,
}: {
  id: string;
  chapter: string;
  number: string;
  color?: string;
}) {
  return (
    <Row id={id + "-header"} style={{ justifyContent: "space-between", height: 24 }}>
      <Text id={id + "-section"} role="label" style={{ ...label, color, width: 620 }}>
        {chapter}
      </Text>
      <Text id={id + "-page"} role="label" style={{ ...label, color, width: 140, textAlign: "right" }}>
        {number}
      </Text>
    </Row>
  );
}

const projects = [
  ["Culvert removal", 168000],
  ["Planting and aftercare", 96000],
  ["Fish surveys", 36000],
  ["Operations", 24000],
] as const;
const total = projects.reduce((sum, [, cost]) => sum + cost, 0);
const usd = (value: number) => "$" + value.toLocaleString("en-US");

export const deck = (
  <Deck
    id="annual-deck"
    title="A river returns"
    subject="A fictional watershed restoration report"
    author="Clear Fork Trust"
    theme={annualTheme}
    compatibility="portable"
    layout="wide"
  >
    <Slide id="cover" background={fir} style={{ padding: 0, flexDirection: "row" }}>
      <Column id="cover-story" style={{ width: 480, height: 540, padding: 46, justifyContent: "space-between" }}>
        <Text id="cover-trust" role="label" style={{ ...label, color: lime }}>
          CLEAR FORK TRUST
        </Text>
        <Text
          id="cover-title"
          role="title"
          style={{ ...headline, fontSize: 92, letterSpacing: -4, color: lime, lineHeight: 0.99 }}
        >
          {"A river\nreturns"}
        </Text>
        <Text id="cover-edition" role="body" style={{ ...body, color: paper }}>
          2026 annual impact report
        </Text>
      </Column>
      <Watershed id="river" />
    </Slide>

    <Slide id="planting" style={{ gap: 28 }}>
      <FieldPage id="planting" chapter="HABITAT   /   THE RIVERBANK" number="02 / 05" />
      <Text id="planting-title" role="title" style={headline}>
        A new strip of shade along the river
      </Text>
      <Row id="planting-story" style={{ flexGrow: 1, alignItems: "center", gap: 32 }}>
        <Column id="planting-copy" style={{ width: 414, gap: 18 }}>
          <Text
            id="planting-count"
            role="display"
            style={{ ...headline, fontSize: 104, maxLines: 1, letterSpacing: -4 }}
          >
            8,400
          </Text>
          <Text id="planting-detail" role="body" style={body}>
            native trees went into the ground along 12 km of riverbank. Their shade will help keep trout pools cool.
          </Text>
        </Column>
        <Drawing
          id="grove"
          width={418}
          height={296}
          marks={[
            ["sun", "ellipse", sun, 155, 42, 174, 174],
            ...spruce("east", 337, 270, 192, fern),
            ...spruce("west", 61, 270, 155, grass),
            ...spruce("middle", 230, 270, 230, grass),
            ...spruce("tall", 142, 270, 269, fir),
            ...spruce("young", 275, 270, 126, fir),
            ["soil", "rect", fir, 0, 269, 418, 9],
          ]}
        />
      </Row>
    </Slide>

    <Slide id="fish" background={fir} style={{ gap: 22 }}>
      <FieldPage id="fish" chapter="MONITORING   /   FISH PASSAGE" number="03 / 05" color={lime} />
      <Row id="fish-layout" style={{ flexGrow: 1, alignItems: "center", gap: 44 }}>
        <Trout id="trout" />
        <Column id="fish-story" style={{ width: 426, gap: 24 }}>
          <Text id="fish-title" role="title" style={{ ...headline, color: lime }}>
            Trout returned to Mill Creek.
          </Text>
          <Text id="fish-observation" role="body" style={{ ...body, color: paper }}>
            We found 31 young trout above the old crossing in September. Last year, the same survey found none.
          </Text>
          <Text id="fish-context" role="body" style={{ ...body, color: paper }}>
            Removing the culvert in May reopened four kilometres of upstream habitat.
          </Text>
        </Column>
      </Row>
    </Slide>

    <Slide id="spending" style={{ gap: 26 }}>
      <FieldPage id="spending" chapter="FINANCES   /   EXPENDITURE" number="04 / 05" />
      <Text id="spending-title" role="title" style={headline}>
        Where the money went
      </Text>
      <Row id="spending-layout" style={{ flexGrow: 1, alignItems: "center", gap: 40 }}>
        <Column id="spending-figure" style={{ width: 320, gap: 12 }}>
          <Text
            id="spending-total"
            role="display"
            style={{ ...headline, fontSize: 64, letterSpacing: -2.5, maxLines: 1 }}
          >
            {usd(total)}
          </Text>
          <Text id="spending-label" role="label" style={label}>
            TOTAL 2026 SPENDING
          </Text>
        </Column>
        <Table
          id="spending-ledger"
          header
          fontSize={17}
          headerColor={fir}
          borderColor="#9BBA9B"
          columns={[
            { header: "Work", width: 275 },
            { header: "Cost (USD)", width: 135, align: "right" },
            { header: "Share", width: 94, align: "right" },
          ]}
          rows={projects.map(([name, cost]) => [name, usd(cost), Math.round((100 * cost) / total) + "%"])}
          style={{ width: 504, height: 228 }}
        />
      </Row>
      <Text id="spending-note" role="body" style={{ ...body, fontSize: 17 }}>
        The Mill Creek crossing accounted for just over half of spending. Shares are rounded to whole percentages.
      </Text>
    </Slide>

    <Slide id="next" background={lime} style={{ padding: 0, flexDirection: "row" }}>
      <Watershed id="dusk" twilight />
      <Column id="next-story" style={{ width: 480, height: 540, padding: 46, justifyContent: "space-between" }}>
        <Text id="next-label" role="label" style={label}>
          CLEAR FORK TRUST / 2027
        </Text>
        <Column id="next-message" style={{ gap: 22 }}>
          <Text id="next-title" role="title" style={{ ...headline, fontSize: 56, maxLines: 3 }}>
            {"Count with us\nnext spring."}
          </Text>
          <Text id="next-body" role="body" style={body}>
            Help us count surviving saplings and replant gaps along the river.
          </Text>
        </Column>
        <Text id="next-date" role="label" style={label}>
          17 APRIL / MILL CREEK BRIDGE
        </Text>
      </Column>
    </Slide>
  </Deck>
);
