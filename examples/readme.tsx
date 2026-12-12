import { Chart, Deck, Slide, Text } from "pptx-ui";

const rides = [42, 65, 58, 82, 74, 158, 104];

export default (
  <Deck>
    <Slide background="#EEE9FF" style={{ padding: 48, gap: 32 }}>
      <Text role="title" style={{ fontSize: 54, color: "#241547" }}>
        Bikes across the bridge
      </Text>
      <Chart
        kind="bar"
        categories={["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]}
        series={[{ name: "Rides", values: rides, color: "#6034E9" }]}
        style={{ height: 320 }}
      />
    </Slide>
  </Deck>
);
