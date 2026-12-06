/** @jsxImportSource @pptx-ui/core */
import type { RawElement } from "@pptx-ui/core";
import { token } from "@pptx-ui/core";
import { Column, Deck, Row, Shape, Slide, Text } from "@pptx-ui/core/jsx";
import { Card, CardContent, CardDescription, CardTitle, Flowchart, SlideHeader } from "pptx-ui/components";
import { zincTheme } from "../../themes/zinc.ts";

const rounds = [
  {
    id: "spring",
    window: "Jan – Feb",
    months: [0, 1],
    name: "Spring round",
    detail: "Any community arts project.",
    fill: "2A9D90",
  },
  {
    id: "summer",
    window: "Apr – May",
    months: [3, 4],
    name: "Summer round",
    detail: "Outdoor events and festivals.",
    fill: "E8C468",
  },
  {
    id: "autumn",
    window: "Sep – Oct",
    months: [8, 9],
    name: "Autumn round",
    detail: "School partnerships only.",
    fill: "E76E50",
  },
] as const;

const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const roundIn = (month: number) => rounds.find((round) => (round.months as readonly number[]).includes(month));

export const deck = (
  <Deck
    id="timeline-deck"
    title="Riverside Arts Fund — How grants are decided"
    subject="Review process and 2027 calendar for community arts grants."
    author="Grants team"
    company="Riverside Arts Fund"
    language="en-US"
    compatibility="portable"
    theme={zincTheme}
    layout="wide"
  >
    <Slide id="timeline-deck--pipeline" title="How an application is decided" style={{ padding: 44, gap: 30 }}>
      <SlideHeader
        id="timeline-deck--pipeline--header"
        eyebrow="REVIEW PROCESS"
        title="How an application is decided"
        description="Most applications get a decision in six weeks. Unclear ones get a call, not a rejection."
      />
      <Flowchart
        id="timeline-deck--flow"
        width={872}
        height={300}
        nodes={[
          { id: "apply", label: "Apply online", detail: "Budget, plan, two references", shape: "pill" },
          { id: "eligible", label: "Eligible?", shape: "decision", tone: "warning" },
          { id: "panel", label: "Panel scoring", detail: "Three reviewers, one rubric", tone: "primary" },
          { id: "board", label: "Board decision", detail: "Monthly meeting", tone: "accent" },
          { id: "call", label: "Follow-up call", detail: "Then back to the panel" },
        ]}
        edges={[
          { from: "apply", to: "eligible" },
          { from: "eligible", to: "panel", label: "yes" },
          { from: "eligible", to: "call", label: "unclear", dashed: true },
          { from: "panel", to: "board" },
        ]}
      />
    </Slide>

    <Slide id="timeline-deck--sprint" title="Three rounds, one every season" style={{ padding: 44, gap: 40 }}>
      <SlideHeader
        id="timeline-deck--sprint--header"
        eyebrow="2027 CALENDAR"
        title="Three rounds, one every season"
        description="Deadlines close at 5 pm on the last weekday of each window."
      />
      <Column id="timeline-deck--calendar" style={{ gap: 10 }}>
        <Row id="timeline-deck--months" style={{ gap: 6 }}>
          {months.map((month, index) => (
            <Text
              id={`timeline-deck--month-${index + 1}`}
              role="caption"
              style={{
                flexGrow: 1,
                flexBasis: 0,
                fontSize: 13,
                fontWeight: roundIn(index) ? "bold" : "normal",
                color: roundIn(index) ? token("colors.foreground") : token("colors.mutedForeground"),
              }}
            >
              {month}
            </Text>
          ))}
        </Row>
        <Row id="timeline-deck--track" style={{ gap: 6 }}>
          {months.map((_, index) => (
            <Shape
              id={`timeline-deck--track-${index + 1}`}
              kind="roundRect"
              fill={roundIn(index)?.fill ?? "F4F4F5"}
              style={{ flexGrow: 1, flexBasis: 0, height: 12, borderRadius: 6 }}
            />
          ))}
        </Row>
      </Column>
      <Row id="timeline-deck--rounds" style={{ gap: 16 }}>
        {rounds.map((round) => (
          <Card id={`timeline-deck--round-${round.id}`} style={{ flexGrow: 1, flexBasis: 0, gap: 12 }}>
            <Row id={`timeline-deck--round-${round.id}--when`} style={{ gap: 8, alignItems: "center" }}>
              <Shape
                id={`timeline-deck--round-${round.id}--dot`}
                kind="ellipse"
                fill={round.fill}
                style={{ width: 10, height: 10 }}
              />
              <Text
                id={`timeline-deck--round-${round.id}--window`}
                role="caption"
                style={{ fontSize: 13, color: token("colors.mutedForeground") }}
              >
                {round.window}
              </Text>
            </Row>
            <CardContent id={`timeline-deck--round-${round.id}--content`} style={{ gap: 6 }}>
              <CardTitle id={`timeline-deck--round-${round.id}--name`} style={{ fontSize: 22 }}>
                {round.name}
              </CardTitle>
              <CardDescription id={`timeline-deck--round-${round.id}--detail`} style={{ fontSize: 15 }}>
                {round.detail}
              </CardDescription>
            </CardContent>
          </Card>
        ))}
      </Row>
    </Slide>
  </Deck>
) as RawElement;
