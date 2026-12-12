import { Deck, Slide, Table, Text } from "pptx-ui";

export default (
  <Deck id="growth">
    <Slide id="trial" style={{ padding: 48, justifyContent: "center" }}>
      <Text id="headline" role="title">
        Every mix grew better under cover.
      </Text>
      <Table
        id="results"
        header
        columns={[{ header: "Seed mix" }, { header: "Open bench" }, { header: "Covered" }]}
        rows={[
          ["Meadow", "57", "74"],
          ["Upland", "52", "68"],
          ["Coastal", "41", "63"],
        ]}
      />
    </Slide>
  </Deck>
);
