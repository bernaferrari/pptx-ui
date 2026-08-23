# @pptx-ui/components

Source-owned themes and slide patterns.

```tsx
/** @jsxImportSource @pptx-ui/jsx */
import { Deck } from "@pptx-ui/jsx";
import { HeroSlide, MetricGridSlide, NativeDataSlide, researchTheme } from "@pptx-ui/components";

export const deck = (
  <Deck theme={researchTheme} layout="wide">
    <HeroSlide
      id="hero"
      eyebrow="QUARTERLY REVIEW"
      title="Reliability improved while volume doubled."
      description="One semantic source. Native PowerPoint out."
    />
    <MetricGridSlide
      id="metrics"
      eyebrow="RESULTS"
      title="The product contract held."
      metrics={[
        { id: "uptime", value: "99.99%", label: "uptime" },
        { id: "jobs", value: "31", label: "jobs shipped", tone: "accent" },
      ]}
    />
    <NativeDataSlide id="data" />
  </Deck>
);
```

Copy a pattern from the registry when you want to own the source:

```bash
pptx-ui add metric-grid --registry registry/registry.json --root .
```
