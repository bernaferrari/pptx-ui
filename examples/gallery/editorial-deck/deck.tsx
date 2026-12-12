import { Box, Column, Deck, Row, Shape, Slide, Table, Text, createBrandTheme } from "pptx-ui";

// A fictional neighborhood harvest. All weights are in kilograms.
const crop = [
  { id: "press", destination: "Community press", kg: 800, color: "#243DC4" },
  { id: "pantry", destination: "Food pantry", kg: 320, color: "#EC764D" },
  { id: "homes", destination: "Gardeners’ kitchens", kg: 160, color: "#B3CB54" },
];
const total = crop.reduce((sum, row) => sum + row.kg, 0);
const ink = "#182839";
const blue = "#243DC4";
const leaf = "#163E38";
const paper = "#FFF7E3";
const fruit = "#D5EB72";
const blush = "#FFA782";
const theme = createBrandTheme({
  name: "Orchard",
  background: paper,
  foreground: ink,
  primary: blue,
  accent: blush,
  fontFamily: "Arial",
  displayFontFamily: "Times New Roman",
  slidePadding: 48,
});

const label = { fontSize: 13, fontWeight: 700, letterSpacing: 1.8, maxLines: 1 } as const;
const headline = {
  fontFamily: "Times New Roman",
  fontSize: 58,
  lineHeight: 1.12,
  fontWeight: 400,
  letterSpacing: -1.8,
  maxLines: 2,
} as const;
const copy = { fontSize: 20, lineHeight: 1.36, maxLines: 5 } as const;

export function Folio({
  id,
  page,
  section,
  color = ink,
}: {
  id: string;
  page: number;
  section: string;
  color?: string;
}) {
  return (
    <Row id={`${id}-folio`} style={{ height: 22, justifyContent: "space-between" }}>
      <Text
        id={`${id}-section`}
        role="label"
        style={{ ...label, color, width: 640 }}
      >{`FIELD NOTES     /     ${section}`}</Text>
      <Text
        id={`${id}-number`}
        role="label"
        style={{ ...label, color, width: 96, textAlign: "right" }}
      >{`0${page}   /   06`}</Text>
    </Row>
  );
}

// Each cut-paper element is a native, recolorable PowerPoint shape.
export function Pear({ id, cut = false, skin = fruit }: { id: string; cut?: boolean; skin?: string }) {
  const ellipse = (
    name: string,
    fill: string,
    left: number,
    top: number,
    width: number,
    height: number,
    rotate = 0,
  ) => (
    <Shape
      key={name}
      id={`${id}-${name}`}
      kind="ellipse"
      fill={fill}
      style={{ position: "absolute", left, top, width, height, rotate }}
    />
  );
  return (
    <Box id={id} style={{ width: 376, height: 444, allowOverlap: true }}>
      {ellipse("shadow", ink, 40, 397, 301, 32)}
      <Shape
        id={`${id}-stem`}
        kind="roundRect"
        fill={ink}
        style={{ position: "absolute", left: 200, top: 9, width: 14, height: 108, rotate: 22 }}
      />
      {ellipse("leaf", leaf, 56, 25, 153, 58, 21)}
      {ellipse("vein", fruit, 90, 52, 108, 3, 22)}
      {ellipse("neck", skin, 99, 83, 176, 234)}
      {ellipse("base", skin, 37, 161, 300, 250)}
      {cut ? (
        <>
          {ellipse("inside-neck", paper, 113, 97, 148, 211)}
          {ellipse("inside-base", paper, 52, 174, 270, 222)}
          {ellipse("core", blush, 132, 226, 110, 117)}
          {ellipse("seed-left", ink, 160, 256, 17, 42, 21)}
          {ellipse("seed-right", ink, 197, 256, 17, 42, -21)}
        </>
      ) : (
        <>
          {ellipse("cheek", blush, 208, 212, 105, 127, 21)}
          {ellipse("light", paper, 134, 113, 20, 54, 26)}
          {[
            [83, 268],
            [114, 279],
            [95, 303],
            [119, 322],
            [144, 299],
            [145, 347],
            [168, 325],
            [86, 339],
          ].map(([x, y], i) => ellipse(`spot-${i}`, leaf, x!, y!, 6, 8, -20))}
        </>
      )}
    </Box>
  );
}

export function Bottle({ id, fill }: { id: string; fill: string }) {
  return (
    <Box id={id} style={{ width: 115, height: 264, allowOverlap: true }}>
      <Shape
        id={`${id}-neck`}
        kind="rect"
        fill={fill}
        style={{ position: "absolute", left: 37, top: 8, width: 41, height: 95 }}
      />
      <Shape
        id={`${id}-cap`}
        kind="rect"
        fill={ink}
        style={{ position: "absolute", left: 32, top: 0, width: 51, height: 21 }}
      />
      <Shape
        id={`${id}-shoulder`}
        kind="ellipse"
        fill={fill}
        style={{ position: "absolute", left: 0, top: 57, width: 115, height: 91 }}
      />
      <Shape
        id={`${id}-body`}
        kind="rect"
        fill={fill}
        style={{ position: "absolute", left: 0, top: 103, width: 115, height: 161 }}
      />
      <Shape
        id={`${id}-seal`}
        kind="ellipse"
        fill={paper}
        style={{ position: "absolute", left: 16, top: 132, width: 83, height: 83 }}
      />
      <Shape
        id={`${id}-seed`}
        kind="ellipse"
        fill={ink}
        style={{ position: "absolute", left: 49, top: 153, width: 17, height: 41, rotate: 26 }}
      />
    </Box>
  );
}

export const deck = (
  <Deck
    id="editorial-deck"
    title="The spare pear"
    subject="A fictional harvest report from Calder Street"
    author="Field Notes"
    theme={theme}
    layout="wide"
    compatibility="portable"
    language="en-US"
  >
    <Slide id="cover" background={blue} style={{ flexDirection: "row", alignItems: "center", gap: 32 }}>
      <Column id="cover-story" style={{ width: 456, height: 444, justifyContent: "space-between" }}>
        <Text id="cover-series" role="label" style={{ ...label, color: fruit }}>
          FIELD NOTES / AUTUMN 2026
        </Text>
        <Text
          id="cover-title"
          role="title"
          style={{ ...headline, fontSize: 94, letterSpacing: -4, italic: true, color: paper }}
        >
          {"The spare\npear"}
        </Text>
        <Text id="cover-dek" role="body" style={{ ...copy, color: paper, width: 385 }}>
          How one street turned a glut of garden fruit into a shared harvest.
        </Text>
      </Column>
      <Pear id="cover-pear" />
    </Slide>

    <Slide id="gardens" style={{ gap: 36 }}>
      <Folio id="gardens" page={2} section="CALDER STREET" />
      <Text id="gardens-title" role="title" style={headline}>
        Nine gardens, one orchard.
      </Text>
      <Row id="gardens-story" style={{ gap: 64, alignItems: "center", flexGrow: 1 }}>
        <Box id="gardens-plot" style={{ width: 420, height: 250, allowOverlap: true }}>
          {[0, 1, 2, 3, 4, 5, 6, 7, 8].map((i) => {
            const x = 10 + (i % 3) * 136 + (i >= 3 && i < 6 ? 50 : 0);
            const y = 6 + Math.floor(i / 3) * 81;
            return (
              <Box
                key={i}
                id={`tree-${i}`}
                style={{ position: "absolute", left: x, top: y, width: 78, height: 78, allowOverlap: true }}
              >
                <Shape
                  id={`crown-${i}`}
                  kind="ellipse"
                  fill={i === 4 ? blue : leaf}
                  style={{ position: "absolute", left: 0, top: 0, width: 78, height: 78 }}
                />
                {[
                  [18, 23],
                  [45, 14],
                  [39, 47],
                ].map(([left, top], j) => (
                  <Shape
                    key={j}
                    id={`tree-${i}-fruit-${j}`}
                    kind="ellipse"
                    fill={i === 4 ? blush : fruit}
                    style={{ position: "absolute", left: left!, top: top!, width: 15, height: 16 }}
                  />
                ))}
              </Box>
            );
          })}
        </Box>
        <Column id="gardens-copy" style={{ width: 380, gap: 20 }}>
          <Text id="gardens-start" role="body" style={copy}>
            Every September, Nora Bell left a box of pears by her front gate. By Friday, half the street had done the
            same.
          </Text>
          <Text id="gardens-plan" role="body" style={copy}>
            This year she knocked on eight doors and booked the town press for a Saturday.
          </Text>
        </Column>
      </Row>
    </Slide>

    <Slide id="weigh-in" background={fruit} style={{ gap: 20 }}>
      <Folio id="weigh-in" page={3} section="THE WEIGH-IN" />
      <Row id="weigh-in-ledger" style={{ flexGrow: 1, gap: 40, alignItems: "center" }}>
        <Column id="weigh-in-total" style={{ width: 402, gap: 15 }}>
          <Text
            id="weigh-in-title"
            role="title"
            style={{ ...headline, fontSize: 83, letterSpacing: -3 }}
          >{`${total.toLocaleString("en-US")} kg`}</Text>
          <Text id="weigh-in-description" role="body" style={{ ...copy, width: 354 }}>
            The crew weighed each crate before sorting the crop. Nearly two thirds went to the press.
          </Text>
        </Column>
        <Table
          id="weigh-in-table"
          header
          headerFill={leaf}
          headerColor={paper}
          fontSize={17}
          borderWidth={0.75}
          borderColor={leaf}
          columns={[
            { header: "Destination", width: 280 },
            { header: "Weight", width: 142, align: "right" },
          ]}
          rows={crop.map((row) => [row.destination, `${row.kg} kg`])}
          style={{ width: 422, height: 210 }}
        />
      </Row>
      <Row id="weigh-in-share" style={{ height: 65 }}>
        {crop.map((row) => (
          <Shape
            key={row.id}
            id={`share-${row.id}`}
            kind="rect"
            fill={row.color}
            style={{ width: (864 * row.kg) / total, height: 65 }}
          />
        ))}
      </Row>
    </Slide>

    <Slide id="press" style={{ gap: 26 }}>
      <Folio id="press" page={4} section="PRESS DAY" />
      <Row id="press-story" style={{ flexGrow: 1, gap: 52, alignItems: "center" }}>
        <Column id="press-results" style={{ width: 421, gap: 22 }}>
          <Text id="press-title" role="title" style={headline}>
            {"A bottle for\nevery door."}
          </Text>
          <Text id="press-output" role="body" style={copy}>
            By noon, the press had filled 600 half-liter bottles. Volunteers delivered one to each of the street’s 96
            homes.
          </Text>
          <Text id="press-sale" role="body" style={copy}>
            The other 504 went to the school fair to raise money for next year’s press hire.
          </Text>
        </Column>
        <Row id="press-bottles" style={{ width: 391, gap: 23 }}>
          <Bottle id="press-amber" fill={blush} />
          <Bottle id="press-blue" fill={blue} />
          <Bottle id="press-green" fill={leaf} />
        </Row>
      </Row>
    </Slide>

    <Slide id="nora" background={leaf} style={{ gap: 14 }}>
      <Folio id="nora" page={5} section="AT THE GATE" color={fruit} />
      <Column id="nora-interview" style={{ flexGrow: 1, justifyContent: "center", gap: 28 }}>
        <Text
          id="nora-quote"
          role="title"
          style={{ ...headline, color: paper, fontSize: 61, italic: true, maxLines: 3 }}
        >
          {"“I knew which gardens had pears.\nNow I know the names of the\npeople who live there.”"}
        </Text>
        <Text id="nora-credit" role="body" style={{ ...copy, color: fruit }}>
          Nora Bell, organizer and gardener at No. 12
        </Text>
      </Column>
    </Slide>

    <Slide id="next" background={blush} style={{ flexDirection: "row", gap: 58, alignItems: "center" }}>
      <Pear id="next-pear" cut skin={blue} />
      <Column id="next-story" style={{ width: 430, height: 444, justifyContent: "space-between" }}>
        <Text id="next-label" role="label" style={{ ...label, color: ink }}>
          FIELD NOTES / 06
        </Text>
        <Column id="next-invitation" style={{ gap: 22 }}>
          <Text id="next-title" role="title" style={{ ...headline, fontSize: 64, italic: true }}>
            {"Room for\none more."}
          </Text>
          <Text id="next-ask" role="body" style={copy}>
            Have a pear tree to add to the map? Bring your address to the spring garden swap. Nora will have the sign-up
            book.
          </Text>
        </Column>
        <Text id="next-date" role="label" style={{ ...label, color: ink }}>
          10 APRIL 2027 / CALDER STREET HALL
        </Text>
      </Column>
    </Slide>
  </Deck>
);
