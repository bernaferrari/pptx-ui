import { Box, Column, Deck, Row, Shape, Slide, Text } from "@pptx-ui/node";

const paper = "FFF2D9";
const ink = "302523";
const vermilion = "B93B21";

// The body, drumhead, laces and stick remain editable in PowerPoint.
function Beat({ id, count, strike }: { id: string; count: number; strike: boolean }) {
  const paint = strike ? vermilion : "E4CAB1";
  return (
    <Column id={id} style={{ flexBasis: 0, flexGrow: 1, gap: 8, alignItems: "center" }}>
      <Box id={`${id}-mark`} style={{ position: "relative", width: 152, height: 143, allowOverlap: true }}>
        <Shape
          id={`${id}-bottom`}
          kind="ellipse"
          fill={ink}
          style={{ position: "absolute", left: 13, top: 99, width: 126, height: 39 }}
        />
        <Shape
          id={`${id}-shell`}
          kind="rect"
          fill={paint}
          style={{ position: "absolute", left: 13, top: 67, width: 126, height: 49 }}
        />
        {[32, 53, 74, 95, 116].map((left, index) => (
          <Shape
            key={left}
            id={`${id}-lace-${index}`}
            kind="rect"
            fill={ink}
            style={{ position: "absolute", left, top: 73, width: 3, height: 46, rotate: index % 2 ? -20 : 20 }}
          />
        ))}
        <Shape
          id={`${id}-circle`}
          kind="ellipse"
          fill="FFE4AC"
          stroke={ink}
          strokeWidth={3}
          style={{ position: "absolute", left: 13, top: 47, width: 126, height: 40 }}
        />
        {strike && (
          <Shape
            id={`${id}-stick`}
            kind="roundRect"
            fill={ink}
            style={{ position: "absolute", left: 96, top: 6, width: 8, height: 69, rotate: 41 }}
          />
        )}
      </Box>
      <Text
        id={`${id}-count`}
        role="heading"
        style={{ alignSelf: "stretch", textAlign: "center", color: ink, fontSize: 25 }}
      >
        {count}
      </Text>
      <Text
        id={`${id}-action`}
        role="body"
        style={{ alignSelf: "stretch", textAlign: "center", color: ink, fontSize: 19 }}
      >
        {strike ? "Strike" : "Rest"}
      </Text>
    </Column>
  );
}

export const deck = (
  <Deck id="rhythm-room" layout="wide">
    <Slide id="four-count" title="A four-count rhythm" background={paper} style={{ padding: 50, gap: 10 }}>
      <Text id="series" role="label" style={{ color: vermilion, fontSize: 13 }}>
        RHYTHM ROOM
      </Text>
      <Text id="instruction" role="display" style={{ color: ink, fontSize: 50 }}>
        Strike on one and three.
      </Text>
      <Column id="activity" style={{ flexGrow: 1, justifyContent: "center", gap: 26 }}>
        <Row id="counts" style={{ gap: 20, alignItems: "start" }}>
          {[1, 2, 3, 4].map((count) => (
            <Beat key={count} id={`beat-${count}`} count={count} strike={count % 2 === 1} />
          ))}
        </Row>
        <Text id="cue" role="body" style={{ color: ink, fontSize: 20, textAlign: "center" }}>
          Count all four beats aloud. Repeat at the same pace.
        </Text>
      </Column>
    </Slide>
  </Deck>
);
