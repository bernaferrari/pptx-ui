import { Deck, Slide, Table, Text } from "@pptx-ui/node";
import { zincTheme } from "../../themes/zinc.ts";
const columns = [
  { header: "Seed mix", width: 360 },
  { header: "Open bench", align: "right" },
  { header: "Covered", align: "right" },
] as const;

const rows = [
  ["Meadow mix", "57", "74"],
  ["Upland mix", "52", "68"],
  ["Coastal mix", "41", "63"],
];

export const deck = (
  <Deck id="seed-trial" title="Spring seed trial" theme={zincTheme}>
    <Slide id="results" style={{ padding: 64, gap: 10, justifyContent: "center" }}>
      <Text id="eyebrow" role="label">
        SPRING SEED TRIAL
      </Text>
      <Text id="finding" role="title" style={{ fontSize: 36 }}>
        Every mix grew better under cover.
      </Text>
      <Text id="units" role="body" style={{ margin: [0, 0, 24, 0] }}>
        Seedlings per 100 seeds sown, April to May.
      </Text>
      <Table id="counts" header fontSize={20} columns={columns} rows={rows} />
    </Slide>
  </Deck>
);
