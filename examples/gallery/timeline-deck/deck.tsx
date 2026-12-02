/** @jsxImportSource @pptx-ui/jsx */
import type { RawElement } from "@pptx-ui/core";
import { Connector, Deck, Row, Shape, Slide } from "@pptx-ui/jsx";
import { Badge, Card, CardContent, CardDescription, CardTitle, Flowchart, SlideHeader } from "@pptx-ui/components";
import { zincTheme } from "../../themes/zinc.ts";

const rounds = [
  { id: "spring", window: "Jan – Feb", name: "Spring round", detail: "Any community arts project.", fill: "2A9D90" },
  { id: "summer", window: "Apr – May", name: "Summer round", detail: "Outdoor events and festivals.", fill: "E8C468" },
  { id: "autumn", window: "Sep – Oct", name: "Autumn round", detail: "School partnerships only.", fill: "E76E50" },
] as const;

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

    <Slide id="timeline-deck--sprint" title="Three rounds, one every season" style={{ padding: 44, gap: 36 }}>
      <SlideHeader
        id="timeline-deck--sprint--header"
        eyebrow="2027 CALENDAR"
        title="Three rounds, one every season"
        description="Deadlines close at 5 pm on the last weekday of each window."
      />
      <Row id="timeline-deck--rounds" style={{ flexGrow: 1, gap: 56, alignItems: "center" }}>
        {rounds.map((round) => (
          <Card id={`timeline-deck--round-${round.id}`} style={{ flexGrow: 1, flexBasis: 0, height: 200, gap: 14 }}>
            <Badge id={`timeline-deck--round-${round.id}--window`} variant="outline">
              {round.window}
            </Badge>
            <CardContent id={`timeline-deck--round-${round.id}--content`} style={{ gap: 6 }}>
              <CardTitle id={`timeline-deck--round-${round.id}--name`} style={{ fontSize: 22 }}>
                {round.name}
              </CardTitle>
              <CardDescription id={`timeline-deck--round-${round.id}--detail`} style={{ fontSize: 14 }}>
                {round.detail}
              </CardDescription>
            </CardContent>
            <Shape
              id={`timeline-deck--round-${round.id}--bar`}
              kind="roundRect"
              fill={round.fill}
              style={{ height: 4, alignSelf: "stretch", borderRadius: 2 }}
            />
          </Card>
        ))}
      </Row>
      <Connector
        id="timeline-deck--round-link-1"
        from={{ node: "timeline-deck--round-spring", point: "right" }}
        to={{ node: "timeline-deck--round-summer", point: "left" }}
      />
      <Connector
        id="timeline-deck--round-link-2"
        from={{ node: "timeline-deck--round-summer", point: "right" }}
        to={{ node: "timeline-deck--round-autumn", point: "left" }}
      />
    </Slide>
  </Deck>
) as RawElement;
