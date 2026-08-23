# @pptx-ui/jsx

Zero-dependency JSX runtime and presentation primitives.

```tsx
/** @jsxImportSource @pptx-ui/jsx */
import { Chart, Deck, Slide, Table, Text } from "@pptx-ui/jsx";

export const deck = (
  <Deck id="review" title="Review" layout="wide">
    <Slide id="numbers">
      <Text id="title" role="title">Q4 held five nines.</Text>
      <Table
        id="uptime"
        header
        columns={[{ header: "Quarter" }, { header: "Uptime" }]}
        rows={[["Q4", "99.99%"]]}
      />
      <Chart
        id="jobs"
        kind="bar"
        categories={["Q1", "Q2", "Q3", "Q4"]}
        series={[{ name: "Jobs", values: [12, 18, 24, 31] }]}
      />
    </Slide>
  </Deck>
);
```

`source` is a first-class prop. Pass it from tests or let `jsxDEV` attach Babel metadata so diagnostics print `file:line`.

Build with `@pptx-ui/node` or `pptx-ui build`.
