import { Box, Column, Deck, Row, Shape, Slide, Text } from "pptx-ui";

// Offbeat is a fictional festival. Its artwork is a sequence of editable bars.
const violet = "#5120D2";
const acid = "#F3FF48";
const pink = "#FFADDD";
const ink = "#191328";
const chalk = "#FFF9F1";
const type = { fontFamily: "Arial", fontWeight: 700, color: ink } as const;
const tag = { ...type, fontSize: 16, letterSpacing: 0.5, maxLines: 1 } as const;
const title = { ...type, fontSize: 70, lineHeight: 1, letterSpacing: -3, maxLines: 2 } as const;
const page = { padding: 36, justifyContent: "space-between" } as const;

export type PulseProps = {
  id: string;
  pattern: "drum" | "synth" | "voice";
  color: string;
  width: number;
  height: number;
  bars?: number;
};

// Vary the envelope for each stage. Keep each bar within its own grid track.
export function Pulse({ id, pattern, color, width, height, bars = 31 }: PulseProps) {
  const step = width / bars;
  return (
    <Box id={id} style={{ width, height, flexShrink: 0 }}>
      {Array.from({ length: bars }, (_, i) => {
        const t = (i + 0.5) / bars;
        const amplitude =
          pattern === "drum"
            ? Math.pow(1 - ((t * 3) % 1), 1.7)
            : pattern === "synth"
              ? Math.abs(Math.sin(t * 3 * Math.PI))
              : Math.abs(Math.sin(t * 2 * Math.PI + 0.15)) * (0.7 + 0.3 * Math.sin(t * 9 * Math.PI));
        const length = Math.max(step * 0.72, height * (0.105 + 0.895 * amplitude));
        return (
          <Shape
            key={i}
            id={`${id}-bar-${i}`}
            kind="rect"
            fill={color}
            style={{
              position: "absolute",
              width: step * 0.72,
              height: length,
              top: (height - length) / 2,
              left: i * step + step * 0.14,
            }}
          />
        );
      })}
    </Box>
  );
}

const acts = [
  {
    id: "drum",
    stage: "Press",
    room: "Main hall",
    music: "Percussion",
    color: acid,
    artist: "Half Measure",
    time: "19.30",
  },
  {
    id: "synth",
    stage: "Reel",
    room: "Tape room",
    music: "Synthesis",
    color: pink,
    artist: "Slow Current",
    time: "21.00",
  },
  { id: "voice", stage: "Air", room: "Roof terrace", music: "Voice", color: chalk, artist: "Mira Vale", time: "22.30" },
] as const;

export const deck = (
  <Deck
    id="studio-deck"
    title="Offbeat — Festival identity"
    author="Offbeat"
    subject="Fictional festival design study"
    language="en-US"
    layout="wide"
    compatibility="portable"
  >
    <Slide id="offbeat" background={violet} style={{ padding: [25, 36], justifyContent: "space-between" }}>
      <Row id="offbeat-meta" style={{ justifyContent: "space-between" }}>
        <Text id="offbeat-place" role="label" style={{ ...tag, color: acid }}>
          ROTTERDAM / 18 SEP 2027
        </Text>
        <Text id="offbeat-edition" role="label" style={{ ...tag, color: acid }}>
          LIVE SOUND FESTIVAL
        </Text>
      </Row>
      <Text
        id="offbeat-title"
        role="title"
        style={{
          ...title,
          fontSize: 224,
          lineHeight: 1.02,
          letterSpacing: -7,
          color: acid,
          maxLines: 1,
          width: 888,
          textAlign: "center",
        }}
      >
        Offbeat
      </Text>
      <Pulse id="offbeat-wave" pattern="voice" color={pink} width={888} height={218} bars={55} />
    </Slide>
    <Slide id="signal" background={acid} style={page}>
      <Row id="signal-mast" style={{ justifyContent: "space-between" }}>
        <Text id="signal-brand" role="label" style={tag}>
          OFFBEAT / IDENTITY
        </Text>
        <Text id="signal-page" role="label" style={tag}>
          02 / 05
        </Text>
      </Row>
      <Row id="signal-spread" style={{ gap: 24, alignItems: "center", height: 406 }}>
        <Column id="signal-text" style={{ width: 414, gap: 28 }}>
          <Text id="signal-title" role="title" style={{ ...title, color: violet }}>
            {"A beat you\ncan see."}
          </Text>
          <Text
            id="signal-body"
            role="body"
            style={{ ...type, fontWeight: 400, fontSize: 23, lineHeight: 1.26, maxLines: 5, width: 380 }}
          >
            Each stage gets a pulse. The same shape on a ticket, a poster and a door tells you where to go next.
          </Text>
        </Column>
        <Pulse id="signal-drum" pattern="drum" color={violet} width={450} height={404} bars={27} />
      </Row>
    </Slide>
    <Slide id="stages" background={ink} style={page}>
      <Text id="stages-title" role="title" style={{ ...title, fontSize: 54, color: chalk }}>
        Three rooms. Three pulses.
      </Text>
      <Row id="stages-posters" style={{ gap: 15 }}>
        {acts.map(({ id, stage, room, music, color }) => (
          <Column
            key={id}
            id={`poster-${id}`}
            style={{ width: 286, height: 374, padding: 18, backgroundColor: color, justifyContent: "space-between" }}
          >
            <Text id={`poster-${id}-room`} role="label" style={tag}>
              {room}
            </Text>
            <Pulse id={`poster-${id}-wave`} pattern={id} width={250} height={152} color={ink} bars={21} />
            <Column id={`poster-${id}-caption`} style={{ gap: 5 }}>
              <Text id={`poster-${id}-name`} role="heading" style={{ ...title, fontSize: 58, maxLines: 1 }}>
                {stage}
              </Text>
              <Text id={`poster-${id}-music`} role="body" style={{ ...type, fontWeight: 400, fontSize: 19 }}>
                {music}
              </Text>
            </Column>
          </Column>
        ))}
      </Row>
    </Slide>
    <Slide id="programme" background={chalk} style={page}>
      <Row id="programme-header" style={{ justifyContent: "space-between", alignItems: "center" }}>
        <Text id="programme-title" role="title" style={{ ...title, fontSize: 58, color: violet }}>
          Saturday night
        </Text>
        <Text id="programme-date" role="label" style={tag}>
          18 SEP 2027 / ROTTERDAM
        </Text>
      </Row>
      {acts.map(({ id, time, artist, stage }) => (
        <Column key={id} id={`show-${id}`} style={{ gap: 20 }}>
          <Shape id={`show-${id}-rule`} kind="rect" fill={ink} style={{ width: 888, height: 2 }} />
          <Row id={`show-${id}-line`} style={{ alignItems: "center", gap: 18 }}>
            <Text id={`show-${id}-time`} role="label" style={{ ...type, fontSize: 26, width: 116, color: violet }}>
              {time}
            </Text>
            <Text
              id={`show-${id}-artist`}
              role="heading"
              style={{ ...title, fontSize: 53, width: 426, letterSpacing: -2, maxLines: 1 }}
            >
              {artist}
            </Text>
            <Pulse id={`show-${id}-wave`} pattern={id} color={violet} width={144} height={76} bars={21} />
            <Text
              id={`show-${id}-stage`}
              role="label"
              style={{ ...type, fontSize: 23, width: 148, textAlign: "right" }}
            >
              {stage}
            </Text>
          </Row>
        </Column>
      ))}
    </Slide>
    <Slide id="ticket" background={pink} style={page}>
      <Row id="ticket-admit" style={{ justifyContent: "space-between", alignItems: "center" }}>
        <Text id="ticket-brand" role="heading" style={{ ...title, fontSize: 52, color: violet }}>
          Offbeat
        </Text>
        <Text id="ticket-access" role="label" style={{ ...tag, color: violet }}>
          FESTIVAL PASS / ALL STAGES
        </Text>
      </Row>
      <Text
        id="ticket-title"
        role="title"
        style={{ ...title, fontSize: 150, lineHeight: 1.03, letterSpacing: -6, color: violet, maxLines: 1 }}
      >
        18.09.2027
      </Text>
      <Pulse id="ticket-wave" pattern="synth" color={violet} width={888} height={151} bars={57} />
      <Row id="ticket-details" style={{ justifyContent: "space-between" }}>
        <Text id="ticket-address" role="label" style={{ ...tag, color: violet }}>
          PIER 08 / ROTTERDAM
        </Text>
        <Text id="ticket-doors" role="label" style={{ ...tag, color: violet }}>
          DOORS 18.30
        </Text>
      </Row>
    </Slide>
  </Deck>
);
export default deck;
