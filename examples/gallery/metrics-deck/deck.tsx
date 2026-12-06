/** @jsxImportSource @pptx-ui/core */
import type { RawElement } from "@pptx-ui/core";
import { Deck } from "@pptx-ui/core/jsx";
import { MetricGridSlide } from "pptx-ui/components";
import { zincTheme } from "../../themes/zinc.ts";

export const deck = (
  <Deck
    id="metrics-deck"
    title="Citybike — Q4 ridership review"
    subject="Quarterly ridership and 2027 targets for the city bike-share program."
    author="Operations"
    company="Citybike"
    language="en-US"
    compatibility="portable"
    theme={zincTheme}
    layout="wide"
  >
    <MetricGridSlide
      id="metrics-deck--quarterly"
      eyebrow="Q4 RIDERSHIP REVIEW"
      title="Riders came back after the winter dip."
      description="Trips recovered in every district by mid-December. Bike availability at morning peak is the one number still below target."
      page="02 / 03"
      metrics={[
        {
          id: "trips",
          value: "412k",
          label: "trips in Q4",
          detail: "Up 18% on Q4 last year, with December the busiest month on record.",
          tone: "primary",
        },
        {
          id: "members",
          value: "9,840",
          label: "annual members",
          detail: "1,120 new members joined after the student discount launched.",
          tone: "accent",
        },
        {
          id: "availability",
          value: "86%",
          label: "docks stocked at 8 am",
          detail: "Below the 92% target. Rebalancing vans now start an hour earlier.",
          tone: "warning",
        },
        {
          id: "repairs",
          value: "2.1 days",
          label: "median repair time",
          detail: "Down from 3.4 days after the second workshop opened in October.",
          tone: "info",
        },
      ]}
    />

    <MetricGridSlide
      id="metrics-deck--adoption"
      eyebrow="2027 TARGETS"
      title="Four numbers we will report every month."
      description="Targets agreed with the city transport office. Each one has an owner and a monthly check-in on the operations dashboard."
      page="03 / 03"
      metrics={[
        {
          id: "trip-target",
          value: "1.9M",
          label: "trips in 2027",
          detail: "Assumes 14% growth and the twelve new stations opening in May.",
          tone: "primary",
        },
        {
          id: "station-target",
          value: "12",
          label: "new stations",
          detail: "Eight along the river path and four near the two hospital campuses.",
          tone: "accent",
        },
        {
          id: "stock-target",
          value: "92%",
          label: "docks stocked at 8 am",
          detail: "Measured on weekdays across all stations, reported each Monday.",
          tone: "info",
        },
        {
          id: "safety-target",
          value: "0",
          label: "serious injuries",
          detail: "Every incident is reviewed with the city within five working days.",
          tone: "warning",
        },
      ]}
    />
  </Deck>
) as RawElement;
