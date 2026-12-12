import { Box, Column, Deck, Row, Shape, Slide, Text } from "pptx-ui";

// A fictional product study. All dimensions are in points except the labels
// on the dimension drawing. Dial positions go clockwise from twelve o'clock.
const paper = "#F5F3EB";
const ink = "#191A18";
const signal = "#FF4825";
const steel = "#B8BCB4";
const type = { fontFamily: "Arial", color: ink, fontWeight: 700 } as const;
const headline = { ...type, fontSize: 55, letterSpacing: -2.4, lineHeight: 1.02, maxLines: 2 } as const;
const caption = { ...type, fontSize: 15, lineHeight: 1.15, maxLines: 1 } as const;
const body = { ...type, fontSize: 21, fontWeight: 400, lineHeight: 1.28, maxLines: 4 } as const;
const page = { padding: 40, justifyContent: "space-between" } as const;
const absolute = { position: "absolute" } as const;

function IndexLine({ id, page, section, color = ink }: { id: string; page: string; section: string; color?: string }) {
  return (
    <Column id={`${id}-index`} style={{ gap: 9 }}>
      <Row id={`${id}-labels`} style={{ justifyContent: "space-between" }}>
        <Text id={`${id}-brand`} role="label" style={{ ...caption, color, width: 290 }}>
          Formwerk
        </Text>
        <Text id={`${id}-section`} role="label" style={{ ...caption, color, width: 450 }}>
          {section}
        </Text>
        <Text id={`${id}-page`} role="label" style={{ ...caption, color, width: 140, textAlign: "right" }}>
          {page} / 06
        </Text>
      </Row>
      <Shape id={`${id}-rule`} kind="rect" fill={color} style={{ width: 880, height: 1.5 }} />
    </Column>
  );
}

export type DialProps = { id: string; size: number; minutes: number; finish?: string };
export function Dial({ id, size, minutes, finish = paper }: DialProps) {
  const mark = finish === ink ? paper : ink;
  const accent = finish === signal ? paper : signal;
  const center = size / 2;
  function disc(name: string, diameter: number, fill: string, down = 0) {
    const edge = (size * (1 - diameter)) / 2;
    return (
      <Shape
        id={`${id}-${name}`}
        kind="ellipse"
        fill={fill}
        style={{ ...absolute, left: edge, top: edge + size * down, width: diameter * size, height: diameter * size }}
      />
    );
  }
  function polar(value: number, radius: number) {
    const a = (value * Math.PI) / 30;
    return { x: center + size * radius * Math.sin(a), y: center - size * radius * Math.cos(a) };
  }
  const pointer = polar(minutes, 0.104);
  const tip = polar(minutes, 0.195);
  return (
    <Box id={id} style={{ width: size, height: size, allowOverlap: true, readingOrder: "source", flexShrink: 0 }}>
      {disc("rim", 1, ink)}
      {disc("edge", 0.991, finish === ink ? "#545652" : "#B3ADA1")}
      {disc("face", 0.978, finish, -0.005)}
      {Array.from({ length: 60 }, (_, i) => {
        const major = i % 5 === 0;
        const width = size * (major ? 0.011 : 0.0045);
        const height = size * (major ? 0.066 : 0.031);
        const { x, y } = polar(i, 0.449 - height / (2 * size));
        return (
          <Shape
            key={i}
            id={`${id}-tick-${i}`}
            kind="rect"
            fill={i === 0 ? accent : mark}
            style={{ ...absolute, left: x - width / 2, top: y - height / 2, width, height, rotate: 6 * i }}
          />
        );
      })}
      {Array.from({ length: 12 }, (_, i) => {
        const value = i * 5;
        const { x, y } = polar(value, 0.334);
        return (
          <Text
            key={value}
            id={`${id}-minute-${value}`}
            role="label"
            style={{
              ...type,
              ...absolute,
              left: x - size * 0.05,
              top: y - size * 0.04,
              width: size * 0.1,
              height: size * 0.08,
              color: mark,
              fontSize: size * 0.053,
              letterSpacing: 0,
              lineHeight: 1,
              textAlign: "center",
              verticalAlign: "middle",
              maxLines: 1,
            }}
          >
            {value}
          </Text>
        );
      })}
      {disc("seat", 0.51, finish === ink ? "#343532" : finish === signal ? "#D53413" : "#D5D2C7", 0.009)}
      {disc("knob", 0.49, mark)}
      {disc("grip", 0.435, finish === ink ? "#E6E5DD" : "#30312F")}
      <Shape
        id={`${id}-hand`}
        kind="rect"
        fill={accent}
        style={{
          ...absolute,
          left: pointer.x - size * 0.012,
          top: pointer.y - size * 0.109,
          width: size * 0.024,
          height: size * 0.218,
          rotate: minutes * 6,
        }}
      />
      <Shape
        id={`${id}-tip`}
        kind="ellipse"
        fill={accent}
        style={{
          ...absolute,
          left: tip.x - size * 0.019,
          top: tip.y - size * 0.019,
          width: size * 0.038,
          height: size * 0.038,
        }}
      />
      {disc("pin", 0.046, accent)}
    </Box>
  );
}

const finishes = [
  ["chalk", "01   Chalk", paper],
  ["poppy", "02   Poppy", signal],
  ["carbon", "03   Carbon", ink],
] as const;
const stages = [
  ["start", 15, "Set the dial"],
  ["turn", 10, "Five minutes later"],
  ["finish", 0, "The bell rings"],
] as const;
const scaleMarks = Array.from({ length: 21 }, (_, i) => i);

export const deck = (
  <Deck
    id="swiss-deck"
    title="Takt 60 — A mechanical kitchen timer"
    author="Formwerk"
    subject="Fictional industrial design study"
    language="en-US"
    compatibility="portable"
    layout="wide"
  >
    <Slide id="takt" background={signal} style={{ padding: 40, flexDirection: "row", alignItems: "center" }}>
      <Column id="takt-story" style={{ width: 420, height: 460, justifyContent: "space-between" }}>
        <Text id="takt-brand" role="label" style={{ ...caption, fontSize: 19 }}>
          Formwerk / Product study
        </Text>
        <Text id="takt-title" role="title" style={{ ...headline, fontSize: 146, letterSpacing: -7, lineHeight: 0.96 }}>
          {"Takt\n60"}
        </Text>
        <Text id="takt-description" role="body" style={{ ...body, fontWeight: 700 }}>
          Mechanical kitchen timer
        </Text>
      </Column>
      <Dial id="takt-dial" size={460} minutes={8} />
    </Slide>

    <Slide id="sequence" background={paper} style={page}>
      <IndexLine id="sequence" page="02" section="Operation" />
      <Text id="sequence-title" role="title" style={headline}>
        One turn starts the clock.
      </Text>
      <Row id="sequence-stages" style={{ gap: 20 }}>
        {stages.map(([id, minutes, label]) => (
          <Column key={id} id={`sequence-${id}`} style={{ width: 280, gap: 20, alignItems: "center" }}>
            <Dial id={`sequence-${id}-dial`} minutes={minutes} size={230} />
            <Text
              id={`sequence-${id}-label`}
              role="heading"
              style={{ ...body, fontWeight: 700, width: 280, textAlign: "center" }}
            >
              {label}
            </Text>
          </Column>
        ))}
      </Row>
    </Slide>

    <Slide id="scale" background={ink} style={page}>
      <IndexLine id="scale" page="03" section="Dial detail" color={paper} />
      <Row id="scale-caption" style={{ gap: 20, alignItems: "center" }}>
        <Text id="scale-title" role="title" style={{ ...headline, color: paper, width: 540 }}>
          {"A mark for\nevery minute."}
        </Text>
        <Text id="scale-description" role="body" style={{ ...body, color: paper, width: 320 }}>
          Long strokes mark five minutes. The red stroke shows where the timer stops.
        </Text>
      </Row>
      <Row id="scale-detail" style={{ width: 880, justifyContent: "space-between", alignItems: "start" }}>
        {scaleMarks.map((i) => (
          <Column key={i} id={`scale-position-${i}`} style={{ width: 40, gap: 16, alignItems: "center" }}>
            <Shape
              id={`scale-tick-${i}`}
              kind="rect"
              fill={i === 0 ? signal : paper}
              style={{ width: i % 5 === 0 ? 14 : 5, height: i % 5 === 0 ? 132 : 62 }}
            />
            {i % 5 === 0 && (
              <Text
                id={`scale-label-${i}`}
                role="heading"
                style={{
                  ...type,
                  fontSize: 28,
                  letterSpacing: -1,
                  color: i === 0 ? signal : paper,
                  width: 40,
                  textAlign: "center",
                }}
              >
                {i}
              </Text>
            )}
          </Column>
        ))}
      </Row>
    </Slide>

    <Slide id="profile" background={paper} style={page}>
      <IndexLine id="profile" page="04" section="Dimensions" />
      <Text id="profile-title" role="title" style={headline}>
        Room for a firm grip.
      </Text>
      <Row id="profile-details" style={{ gap: 20, alignItems: "center" }}>
        <Column id="profile-copy" style={{ width: 280, gap: 24 }}>
          <Text id="profile-knob" role="heading" style={{ ...type, fontSize: 40, letterSpacing: -1.5 }}>
            44 mm
          </Text>
          <Text id="profile-description" role="body" style={body}>
            The knob spans half the face. A raised edge gives wet fingers a place to hold.
          </Text>
        </Column>
        <Column id="profile-front" style={{ width: 280, gap: 18, alignItems: "center" }}>
          <Dial id="profile-dial" size={244} minutes={45} />
          <Text id="profile-diameter" role="label" style={{ ...caption, width: 280, textAlign: "center" }}>
            Diameter / 90 mm
          </Text>
        </Column>
        <Column id="profile-side" style={{ width: 280, gap: 18, alignItems: "center" }}>
          <Box id="profile-drawing" style={{ width: 114, height: 244, allowOverlap: true }}>
            <Shape
              id="profile-base"
              kind="rect"
              fill={ink}
              style={{ ...absolute, left: 0, top: 5, width: 10, height: 234 }}
            />
            <Shape
              id="profile-shell"
              kind="rect"
              fill={steel}
              style={{ ...absolute, left: 10, top: 0, width: 64, height: 244 }}
            />
            <Shape
              id="profile-bezel"
              kind="rect"
              fill={signal}
              style={{ ...absolute, left: 67, top: 0, width: 10, height: 244 }}
            />
            <Shape
              id="profile-shaft"
              kind="rect"
              fill={ink}
              style={{ ...absolute, left: 77, top: 62, width: 37, height: 120 }}
            />
            {Array.from({ length: 16 }, (_, i) => (
              <Shape
                key={i}
                id={`profile-ridge-${i}`}
                kind="rect"
                fill="#52534F"
                style={{ ...absolute, left: 86, top: 68 + 7 * i, width: 22, height: 2 }}
              />
            ))}
          </Box>
          <Text id="profile-depth" role="label" style={{ ...caption, width: 280, textAlign: "center" }}>
            Depth / 42 mm
          </Text>
        </Column>
      </Row>
    </Slide>

    <Slide id="finishes" background="#D5D6CD" style={page}>
      <IndexLine id="finishes" page="05" section="Finishes" />
      <Text id="finishes-title" role="title" style={headline}>
        Three ways to read the dial.
      </Text>
      <Row id="finishes-options" style={{ gap: 20 }}>
        {finishes.map(([id, label, color]) => (
          <Column key={id} id={`finishes-${id}`} style={{ width: 280, gap: 20, alignItems: "center" }}>
            <Dial id={`finishes-${id}-dial`} minutes={8} size={264} finish={color} />
            <Text
              id={`finishes-${id}-label`}
              role="heading"
              style={{ ...body, fontWeight: 700, width: 280, textAlign: "center" }}
            >
              {label}
            </Text>
          </Column>
        ))}
      </Row>
    </Slide>

    <Slide id="bell" background={signal} style={{ padding: 40, flexDirection: "row", alignItems: "center" }}>
      <Column id="bell-caption" style={{ width: 420, height: 460, justifyContent: "space-between" }}>
        <Text id="bell-brand" role="label" style={{ ...caption, fontSize: 19 }}>
          Formwerk / Takt 60
        </Text>
        <Text id="bell-title" role="title" style={{ ...headline, fontSize: 110, letterSpacing: -5, lineHeight: 0.98 }}>
          {"Time’s\nup."}
        </Text>
        <Text id="bell-description" role="body" style={{ ...body, fontWeight: 700 }}>
          One bell at zero.
        </Text>
      </Column>
      <Dial id="bell-dial" size={460} minutes={0} finish={ink} />
    </Slide>
  </Deck>
);
export default deck;
