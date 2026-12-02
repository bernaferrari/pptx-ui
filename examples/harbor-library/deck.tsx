import { Box, Chart, Column, Deck, Row, Slide, Text } from "@pptx-ui/node";

const ink = "133F40";
const teal = "176B68";
const paper = "F9F7F0";
const mint = "D8EDE1";

function Label({ id, children, color = teal }: { id: string; children: string; color?: string }) {
  return (
    <Text id={id} role="label" style={{ color, fontSize: 12, minFontSize: 12, height: 21 }}>
      {children}
    </Text>
  );
}

function ReviewStep({ id, label, title, copy }: { id: string; label: string; title: string; copy: string }) {
  return (
    <Column id={id} style={{ flexBasis: 0, flexGrow: 1, gap: 10, justifyContent: "start" }}>
      <Box id={`${id}-rule`} style={{ height: 2, backgroundColor: teal }} />
      <Label id={`${id}-label`}>{label}</Label>
      <Text id={`${id}-title`} role="heading" style={{ height: 36, fontSize: 22, color: ink }}>
        {title}
      </Text>
      <Text id={`${id}-copy`} role="body" style={{ height: 98, fontSize: 17, color: ink }}>
        {copy}
      </Text>
    </Column>
  );
}

export const deck = (
  <Deck id="harbor-evening-pilot" title="Harbor Library evening pilot" layout="wide">
    <Slide id="decision" title="Evening service extension" background={ink} style={{ padding: [46, 52] }}>
      <Label id="decision-kicker" color={mint}>
        HARBOR LIBRARY / TRUSTEE BRIEFING
      </Label>
      <Column id="decision-body" style={{ flexGrow: 1, justifyContent: "center" }}>
        <Row id="decision-ask" style={{ gap: 42, alignItems: "start" }}>
          <Column id="decision-proposal" style={{ flexGrow: 1, flexBasis: 0, gap: 16 }}>
            <Text
              id="decision-title"
              role="display"
              style={{ color: paper, fontFamily: "Liberation Serif", fontSize: 46, minFontSize: 46, height: 130 }}
            >
              Extend evening hours for ten weeks.
            </Text>
            <Text id="decision-schedule" role="body" style={{ color: paper, fontSize: 21, height: 68 }}>
              Tuesdays and Thursdays, 6–9 pm.
            </Text>
          </Column>
          <Column id="decision-funding" style={{ width: 267, padding: 24, gap: 10, backgroundColor: mint }}>
            <Label id="decision-cap-label">PROPOSED CAP</Label>
            <Text id="decision-budget" role="display" style={{ fontSize: 44, minFontSize: 44, height: 67, color: ink }}>
              $7,200
            </Text>
            <Text id="decision-term" role="body" style={{ height: 48, color: ink }}>
              For the full extension.
            </Text>
          </Column>
        </Row>
      </Column>
      <Text id="decision-check" role="body" style={{ color: mint, fontSize: 16, height: 26 }}>
        The branch manager will report at week five.
      </Text>
    </Slide>

    <Slide id="evidence" title="Evening visits by month" background={paper} style={{ padding: [38, 52], gap: 10 }}>
      <Label id="evidence-kicker">PILOT RESULTS / APRIL–JUNE</Label>
      <Text
        id="evidence-title"
        role="title"
        style={{ fontFamily: "Liberation Serif", fontSize: 35, height: 55, color: ink }}
      >
        Evening visits doubled from April to June.
      </Text>
      <Row id="evidence-body" style={{ flexGrow: 1, gap: 34, alignItems: "start" }}>
        <Column id="evidence-chart-panel" style={{ flexGrow: 1, flexBasis: 0, gap: 6 }}>
          <Text id="evidence-unit" role="body" style={{ fontSize: 16, height: 27, color: ink }}>
            Monthly evening visits
          </Text>
          <Chart
            id="monthly-visits-chart"
            kind="bar"
            showLegend={false}
            categories={["April", "May", "June"]}
            series={[{ name: "Evening visits", values: [96, 144, 192], color: teal }]}
            style={{ height: 243 }}
          />
          <Text id="evidence-counts" role="body" style={{ fontSize: 15, height: 28, color: ink }}>
            April 96 / May 144 / June 192
          </Text>
        </Column>
        <Column id="evidence-ratio" style={{ width: 240, padding: 20, gap: 8, backgroundColor: mint }}>
          <Label id="evidence-ratio-label">VISITS PER STAFF-HOUR</Label>
          <Text id="evidence-rate" role="display" style={{ height: 65, fontSize: 42, color: ink }}>
            2 to 4
          </Text>
          <Text id="evidence-rate-detail" role="body" style={{ fontSize: 17, height: 100, color: ink }}>
            From April to June, with 48 staff-hours in each month.
          </Text>
        </Column>
      </Row>
    </Slide>

    <Slide id="review" title="Keep the pilot accountable" background={paper} style={{ padding: [38, 52], gap: 12 }}>
      <Label id="review-kicker">EXTENSION PLAN / TEN WEEKS</Label>
      <Text
        id="review-title"
        role="title"
        style={{ fontFamily: "Liberation Serif", fontSize: 37, height: 58, color: ink }}
      >
        Keep the pilot accountable.
      </Text>
      <Column id="review-body" style={{ flexGrow: 1, justifyContent: "center" }}>
        <Row id="review-steps" style={{ gap: 28, alignItems: "start" }}>
          <ReviewStep
            id="review-schedule"
            label="SERVICE"
            title="Set the hours"
            copy="Open Tuesday and Thursday evenings, 6–9 pm, for ten weeks."
          />
          <ReviewStep
            id="review-staffing"
            label="OWNER"
            title="Staff the branch"
            copy="The branch manager owns staffing for the evening pilot."
          />
          <ReviewStep
            id="review-report"
            label="WEEK FIVE"
            title="Report to trustees"
            copy="Share evening visits per staff-hour at the midpoint of the extension."
          />
        </Row>
      </Column>
    </Slide>
  </Deck>
);
