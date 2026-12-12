import { Chart, Column, Deck, Row, Slide, Table, Text, token } from "pptx-ui";
import { zincTheme } from "../../themes/zinc.ts";

const mixes = ["Meadow mix", "Upland mix", "Coastal mix"];
const open = [57, 52, 41];
const covered = [74, 68, 63];
const columns = [{ header: "Seed mix", width: 170 }, { header: "Open" }, { header: "Covered" }] as const;
const rows = mixes.map((mix, index) => [mix, String(open[index]), String(covered[index])]);

export const deck = (
  <Deck title="Spring seed trial" theme={zincTheme}>
    <Slide id="results" style={{ padding: 56 }}>
      <Row style={{ flexGrow: 1, gap: 48, alignItems: "center" }}>
        <Column style={{ flexGrow: 1, flexBasis: 0, gap: 14 }}>
          <Text role="label">SPRING SEED TRIAL</Text>
          <Text role="title" style={{ fontSize: 40, lineHeight: 1.05 }}>
            Every mix grew better under cover.
          </Text>
          <Text role="body">Seedlings per 100 seeds sown, April to May.</Text>
          <Table header fontSize={16} columns={columns} rows={rows} style={{ margin: [18, 0, 0, 0] }} />
        </Column>
        <Chart
          kind="bar"
          categories={mixes}
          series={[
            { name: "Open bench", values: open, color: "#D4D4D8" },
            { name: "Covered", values: covered, color: token("colors.chart2") },
          ]}
          showLegend
          legendPos="b"
          style={{ flexGrow: 1, flexBasis: 0, height: 380 }}
        />
      </Row>
    </Slide>
  </Deck>
);
