/// <reference types="pptx-ui/assets" />
import {
  AgendaSlide,
  BulletsSlide,
  ComparisonSlide,
  Deck,
  Em,
  ImageTextSlide,
  Link,
  List,
  ListItem,
  QuoteSlide,
  SectionSlide,
  Strong,
  Table,
  TitleSlide,
  TwoColumnSlide,
} from "pptx-ui";
import { zincTheme } from "../../themes/zinc.ts";
import greenhouse from "./greenhouse.svg";

/** Every everyday slide pattern, filled with one coherent story. */
export const deck = (
  <Deck
    id="patterns-deck"
    title="Northfield Growers — season review"
    author="Operations"
    language="en-US"
    compatibility="portable"
    theme={zincTheme}
    layout="wide"
  >
    <TitleSlide
      id="cover"
      eyebrow="NORTHFIELD GROWERS"
      title="Covered benches paid for themselves in one season"
      subtitle="What we measured across 12 greenhouses, and what we will build next spring."
      byline="Operations review · November 2026"
    />
    <AgendaSlide
      id="agenda"
      items={["Where the yield came from", "Cost of the covers", "Build or buy the next 40", "Decisions for spring"]}
      current={0}
    />
    <SectionSlide
      id="yield-section"
      number="01"
      title="Where the yield came from"
      description="Three seed mixes, two bench types, one growing season."
    />
    <BulletsSlide
      id="findings"
      eyebrow="FINDINGS"
      title="Covered benches grew every mix faster"
      items={[
        {
          id: "meadow",
          content: (
            <>
              Meadow mix: <Strong>+30%</Strong> dry weight under cover
            </>
          ),
        },
        {
          id: "upland",
          content: (
            <>
              Upland mix: <Strong>+31%</Strong>, with fewer losses to frost
            </>
          ),
        },
        { id: "upland-note", level: 1, content: "Two frost nights in April took 9% of open benches" },
        {
          id: "coastal",
          content: (
            <>
              Coastal mix: <Strong>+54%</Strong>, the largest gain
            </>
          ),
        },
        {
          id: "method",
          content: (
            <>
              Method and raw data in the <Link href="https://example.com/season-report">season report</Link>
            </>
          ),
        },
      ]}
    />
    <TwoColumnSlide
      id="cost"
      eyebrow="COST"
      title="Covers cost less than one season of lost seedlings"
      leftHeading="By the numbers"
      rightHeading="What it means"
      split={0.55}
      left={
        <Table
          id="cost-table"
          header
          fontSize={15}
          columns={[{ header: "Item" }, { header: "Per bench", align: "right" }]}
          rows={[
            ["Cover and frame", "$180"],
            ["Install labor", "$45"],
            ["Seedlings saved", "$260"],
          ]}
        />
      }
      right={
        <List id="cost-notes">
          <ListItem>
            Payback inside <Strong>one season</Strong>
          </ListItem>
          <ListItem>Frames last at least five seasons</ListItem>
          <ListItem>Labor drops after the first install</ListItem>
        </List>
      }
    />
    <ImageTextSlide
      id="site"
      eyebrow="SITE"
      title="Bench rows run east to west for even light"
      image={{ src: greenhouse, alt: "A greenhouse with four rows of plants under a covered roof", fit: "cover" }}
      body={[
        "Rows face south for winter sun",
        "Vents open at 24 °C",
        {
          id: "drip",
          content: (
            <>
              Drip lines on a <Em>shared</Em> timer
            </>
          ),
        },
      ]}
    />
    <ComparisonSlide
      id="build-or-buy"
      eyebrow="NEXT 40 BENCHES"
      title="Building our own covers is cheaper and faster"
      left={{ title: "Buy kits", items: ["$240 per bench", "Six-week lead time", "Fixed sizes only"] }}
      right={{
        title: "Build in house",
        tone: "success",
        items: ["$180 per bench", "Two weeks for all 40", "Sized to our rows"],
      }}
      verdict="Recommendation: build in house, starting in February."
    />
    <QuoteSlide
      id="grower-quote"
      quote="We stopped losing seedlings to the first cold snap. That alone changed how we plan the spring."
      author="Ana Ruiz"
      role="Head grower, Mill Street"
    />
  </Deck>
);
