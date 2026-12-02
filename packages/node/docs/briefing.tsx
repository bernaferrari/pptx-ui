import { Column, Deck, Row, Slide, Table, Text } from "@pptx-ui/node";

// Fictional brief: reserve a second covered bench for spring. Per 100 seeds,
// Meadow yielded 57 seedlings in the open and 74 under cover; Upland yielded
// 52 and 68. On Monday morning the nursery team will sow 12 trays of both mixes.
// The measurements belong in the evidence table. The quantity belongs in the handoff.
const ink = "183F36";
const paper = "FAF7EC";
const highlight = "D8ED9D";
const sans = "Liberation Sans";
const serif = "Liberation Serif";
const heading = { fontFamily: serif, fontSize: 40, minFontSize: 40, height: 62, color: ink };
const label = { fontFamily: sans, fontSize: 13, minFontSize: 13, height: 22, color: ink };

export const deck = (
  <Deck id="seed-trial" title="Larch Seed Bank" layout="wide">
    <Slide id="proposal" title="Reserve a second bench" background={ink} style={{ padding: 52, gap: 16 }}>
      <Text id="proposal-label" role="label" style={{ ...label, color: highlight }}>
        LARCH SEED BANK / SPRING TRIAL
      </Text>
      <Column id="proposal-body" style={{ flexGrow: 1, justifyContent: "center", gap: 20 }}>
        <Text
          id="proposal-title"
          role="display"
          style={{ fontFamily: serif, fontSize: 58, minFontSize: 58, width: 660, color: paper }}
        >
          Reserve a second bench for spring.
        </Text>
        <Text id="proposal-reason" role="body" style={{ fontSize: 23, width: 760, color: paper }}>
          Both native grass mixes produced more seedlings under cover.
        </Text>
      </Column>
    </Slide>

    <Slide id="counts" title="Seedling counts" background={paper} style={{ padding: 52, gap: 14 }}>
      <Text id="counts-title" role="title" style={heading}>
        Both mixes gained under cover.
      </Text>
      <Column id="counts-body" style={{ flexGrow: 1, justifyContent: "center", gap: 16 }}>
        <Text id="counts-unit" role="body" style={{ fontSize: 18, height: 32, color: ink }}>
          Seedlings counted per 100 seeds sown
        </Text>
        <Table
          id="counts-table"
          header
          fontSize={20}
          headerFill={ink}
          headerColor={paper}
          borderColor="D0D7C5"
          columns={[
            { header: "Seed mix" },
            { header: "Open bench", align: "right" },
            { header: "Covered bench", align: "right" },
          ]}
          rows={[
            ["Meadow", { text: "57", align: "right" }, { text: "74", align: "right", bold: true }],
            ["Upland", { text: "52", align: "right" }, { text: "68", align: "right", bold: true }],
          ]}
          style={{ height: 176 }}
        />
      </Column>
    </Slide>

    <Slide id="handoff" title="Prepare the first sowing" background={paper} style={{ padding: 52, gap: 14 }}>
      <Text id="handoff-title" role="title" style={heading}>
        Prepare the first sowing.
      </Text>
      <Column id="handoff-body" style={{ flexGrow: 1, justifyContent: "center" }}>
        <Row id="handoff-row" style={{ alignItems: "start", gap: 48 }}>
          <Column id="handoff-quantity" style={{ width: 320, backgroundColor: highlight, padding: 22, gap: 8 }}>
            <Text id="handoff-count-label" role="label" style={label}>
              FIRST SOWING
            </Text>
            <Text id="handoff-count" role="display" style={{ fontFamily: serif, fontSize: 52, height: 78, color: ink }}>
              12 trays
            </Text>
          </Column>
          <Column id="handoff-instructions" style={{ flexGrow: 1, flexBasis: 0, gap: 12 }}>
            <Text id="handoff-when" role="heading" style={{ fontSize: 25, height: 45, color: ink }}>
              Monday morning
            </Text>
            <Text id="handoff-task" role="body" style={{ fontSize: 20, height: 95, color: ink }}>
              The nursery team will sow both grass mixes on the covered bench.
            </Text>
          </Column>
        </Row>
      </Column>
    </Slide>
  </Deck>
);
