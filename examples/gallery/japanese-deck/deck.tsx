import { Box, Column, Deck, Row, Shape, Slide, Text, createBrandTheme } from "pptx-ui";

// An imagined commission in Kyoto. All drawings are editable studies, not construction plans.
const paper = "#F6F3EB";
const ash = "#DCD8CD";
const sumi = "#292D29";
const kaki = "#DE592F";
const cedar = "#996541";
const sand = "#D3AF86";
const moss = "#666B4E";
const theme = createBrandTheme({
  name: "Engawa",
  background: paper,
  foreground: sumi,
  primary: kaki,
  accent: moss,
  fontFamily: "Arial",
  displayFontFamily: "Times New Roman",
  slidePadding: 48,
});
const title = {
  fontFamily: "Times New Roman",
  fontWeight: 400,
  fontSize: 55,
  lineHeight: 1.06,
  letterSpacing: -1.6,
  maxLines: 2,
} as const;
const body = { fontSize: 18, lineHeight: 1.45, maxLines: 5 } as const;
const note = {
  fontFamily: "Arial",
  fontSize: 12,
  fontWeight: 400,
  letterSpacing: 1.7,
  color: sumi,
  maxLines: 1,
} as const;

// The sheet uses one drawing scale. Coordinates below are points in each diagram.
function Plane({
  id,
  x,
  y,
  w,
  h,
  fill,
  round = false,
}: {
  id: string;
  x: number;
  y: number;
  w: number;
  h: number;
  fill: string;
  round?: boolean;
}) {
  return (
    <Shape
      id={id}
      kind={round ? "ellipse" : "rect"}
      fill={fill}
      style={{ position: "absolute", left: x, top: y, width: w, height: h }}
    />
  );
}

export function GardenView({ id, evening = false }: { id: string; evening?: boolean }) {
  const sky = evening ? "#3E4548" : ash;
  const frame = evening ? "#1E2320" : sumi;
  return (
    <Box id={id} style={{ width: 444, height: 444, allowOverlap: true, backgroundColor: sky }}>
      <Plane
        id={`${id}-sun`}
        x={evening ? 95 : 243}
        y={evening ? 160 : 65}
        w={138}
        h={138}
        fill={evening ? "#FF9364" : kaki}
        round
      />
      <Plane id={`${id}-wall`} x={0} y={249} w={444} h={129} fill={evening ? "#787567" : "#BAB8AA"} />
      <Plane id={`${id}-wall-cap`} x={0} y={246} w={444} h={6} fill={frame} />
      <Plane id={`${id}-trunk`} x={184} y={171} w={5} h={189} fill={frame} />
      {(
        [
          [125, 157, 122, 44],
          [166, 127, 68, 36],
          [94, 208, 112, 38],
          [160, 193, 103, 39],
        ] as const
      ).map(([x, y, w, h], i) => (
        <Plane key={i} id={`${id}-pine-${i}`} x={x} y={y} w={w} h={h} fill={evening ? frame : moss} round />
      ))}
      <Plane id={`${id}-ground`} x={0} y={353} w={444} h={91} fill={evening ? moss : paper} />
      <Plane id={`${id}-stone`} x={138} y={338} w={75} h={27} fill={sumi} round />
      <Plane id={`${id}-pebble`} x={227} y={349} w={37} h={14} fill={moss} round />
      <Plane id={`${id}-deck`} x={0} y={381} w={444} h={63} fill={evening ? cedar : sand} />
      {[388, 403, 422].map((y) => (
        <Plane key={y} id={`${id}-joint-${y}`} x={0} y={y} w={444} h={1} fill={sumi} />
      ))}
      <Plane id={`${id}-overhang`} x={0} y={0} w={444} h={33} fill={frame} />
      <Plane id={`${id}-post`} x={411} y={0} w={33} h={444} fill={frame} />
      <Plane id={`${id}-shutter`} x={0} y={0} w={94} h={444} fill={frame} />
      {Array.from({ length: 9 }, (_, i) => (
        <Plane key={i} id={`${id}-batten-${i}`} x={8 + i * 9} y={0} w={3} h={444} fill={evening ? sand : cedar} />
      ))}
    </Box>
  );
}

export function CourtPlan({ id, courtFill = kaki }: { id: string; courtFill?: string }) {
  return (
    <Box id={id} style={{ width: 524, height: 268, allowOverlap: true, backgroundColor: paper }}>
      <Plane id={`${id}-boundary`} x={0} y={0} w={524} h={268} fill={sumi} />
      <Plane id={`${id}-entry`} x={7} y={7} w={122} h={254} fill={ash} />
      <Plane id={`${id}-living`} x={135} y={7} w={162} h={254} fill={paper} />
      <Plane id={`${id}-passage`} x={297} y={7} w={78} h={254} fill={paper} />
      <Plane id={`${id}-garden`} x={218} y={7} w={157} h={187} fill={courtFill} />
      <Plane id={`${id}-room`} x={381} y={7} w={136} h={254} fill={ash} />
      <Plane id={`${id}-gate`} x={0} y={207} w={390} h={38} fill={paper} />
      <Plane id={`${id}-sightline`} x={0} y={225} w={453} h={2} fill={cedar} />
      <Plane id={`${id}-end`} x={446} y={219} w={14} h={14} fill={cedar} round />
      <Plane id={`${id}-canopy`} x={254} y={41} w={83} h={83} fill={paper} round />
      <Plane id={`${id}-tree`} x={291} y={78} w={9} h={9} fill={sumi} round />
    </Box>
  );
}

export function StudyHeader({ id, page, section }: { id: string; page: number; section: string }) {
  return (
    <Row id={`${id}-index`} style={{ height: 20, justifyContent: "space-between" }}>
      <Text id={`${id}-section`} role="label" style={{ ...note, width: 550 }}>{`NISHI STUDIO    /    ${section}`}</Text>
      <Text
        id={`${id}-page`}
        role="label"
        style={{ ...note, width: 120, textAlign: "right" }}
      >{`0${page}    /    05`}</Text>
    </Row>
  );
}

const materials = [
  { id: "wood", name: "Cedar", use: "Vertical battens filter views from the street.", fill: cedar },
  { id: "plaster", name: "Lime plaster", use: "Pale walls carry light into the passage.", fill: ash },
  { id: "stone", name: "Basalt", use: "A single dark slab marks the step into the house.", fill: sumi },
];

export const deck = (
  <Deck
    id="japanese-deck"
    title="The courtyard house"
    author="Nishi Studio"
    subject="An illustrative residential design study in Kyoto"
    layout="wide"
    compatibility="portable"
    theme={theme}
  >
    <Slide id="courtyard" style={{ flexDirection: "row", gap: 42 }}>
      <Column id="courtyard-copy" style={{ width: 378, height: 444, justifyContent: "space-between" }}>
        <Text id="courtyard-studio" role="label" style={note}>
          NISHI STUDIO / KYOTO
        </Text>
        <Text id="courtyard-title" role="title" style={{ ...title, fontSize: 74, maxLines: 3 }}>
          {"The\ncourtyard\nhouse"}
        </Text>
        <Text id="courtyard-number" role="label" style={note}>
          RESIDENTIAL STUDY 04
        </Text>
      </Column>
      <GardenView id="courtyard-view" />
    </Slide>
    <Slide id="plan" style={{ gap: 30 }}>
      <StudyHeader id="plan" page={2} section="PLAN" />
      <Text id="plan-title" role="title" style={title}>
        A garden halfway home
      </Text>
      <Row id="plan-detail" style={{ gap: 52, alignItems: "center", flexGrow: 1 }}>
        <CourtPlan id="plan-drawing" />
        <Column id="plan-copy" style={{ width: 288, gap: 22 }}>
          <Text id="plan-brief" role="body" style={body}>
            The site is twice as deep as it is wide. The owners wanted a room at the back where they could work in
            quiet.
          </Text>
          <Text id="plan-response" role="body" style={body}>
            A passage leads from the street to the study. Halfway along, the wall opens to a small court.
          </Text>
        </Column>
      </Row>
    </Slide>
    <Slide id="elevation" background={ash} style={{ gap: 28 }}>
      <StudyHeader id="elevation" page={3} section="STREET ELEVATION" />
      <Text id="elevation-title" role="title" style={title}>
        A screen at the street
      </Text>
      <Box id="elevation-facade" style={{ width: 864, height: 202, allowOverlap: true }}>
        <Plane id="elevation-building" x={78} y={27} w={708} h={172} fill={sumi} />
        <Plane id="elevation-roof" x={51} y={14} w={762} h={15} fill={sumi} />
        <Plane id="elevation-plaster" x={89} y={37} w={204} h={162} fill={paper} />
        <Plane id="elevation-door" x={304} y={37} w={85} h={162} fill={kaki} />
        <Plane id="elevation-pull" x={374} y={102} w={4} h={47} fill={sumi} />
        {Array.from({ length: 34 }, (_, i) => (
          <Plane key={i} id={`elevation-batten-${i}`} x={403 + i * 11} y={37} w={6} h={162} fill={sand} />
        ))}
        <Plane id="elevation-step" x={0} y={199} w={864} h={3} fill={sumi} />
      </Box>
      <Text id="elevation-body" role="body" style={{ ...body, width: 714 }}>
        Cedar slats run across the kitchen window. A persimmon door gives visitors one clear point of entry in the long
        facade.
      </Text>
    </Slide>
    <Slide id="materials" style={{ gap: 30 }}>
      <StudyHeader id="materials" page={4} section="MATERIALS" />
      <Text id="materials-title" role="title" style={title}>
        Three surfaces along the way
      </Text>
      <Row id="materials-list" style={{ gap: 24 }}>
        {materials.map(({ id, name, use, fill }) => (
          <Column key={id} id={`material-${id}`} style={{ width: 272, gap: 12 }}>
            <Box id={`${id}-sample`} style={{ width: 272, height: 148, backgroundColor: fill, allowOverlap: true }}>
              {id === "wood" &&
                Array.from({ length: 16 }, (_, i) => (
                  <Plane key={i} id={`wood-grain-${i}`} x={6 + i * 17} y={0} w={5} h={148} fill={sand} />
                ))}
              {id === "plaster" && <Plane id="plaster-light" x={21} y={0} w={94} h={148} fill="#EBE8DF" />}
              {id === "stone" &&
                [32, 81, 113].map((y) => (
                  <Plane key={y} id={`stone-line-${y}`} x={0} y={y} w={272} h={1} fill={moss} />
                ))}
            </Box>
            <Text id={`${id}-name`} role="heading" style={{ ...title, fontSize: 32, letterSpacing: -0.5 }}>
              {name}
            </Text>
            <Text id={`${id}-use`} role="body" style={{ ...body, maxLines: 3 }}>
              {use}
            </Text>
          </Column>
        ))}
      </Row>
    </Slide>
    <Slide id="evening" background={sumi} style={{ flexDirection: "row", gap: 50 }}>
      <GardenView id="evening-view" evening />
      <Column id="evening-copy" style={{ width: 370, height: 444, justifyContent: "space-between" }}>
        <Text id="evening-label" role="label" style={{ ...note, color: paper }}>
          NISHI STUDIO / 05
        </Text>
        <Text id="evening-title" role="title" style={{ ...title, fontSize: 61, italic: true, color: paper }}>
          {"The long\nway back"}
        </Text>
        <Text id="evening-story" role="body" style={{ ...body, color: paper, width: 337 }}>
          At the end of the working day, the walk from desk to kitchen takes the owners past the garden once more.
        </Text>
      </Column>
    </Slide>
  </Deck>
);
