/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { StatCard } from "./components/stat-card.tsx";
import { accentColor } from "./theme.ts";

export const deck = (
  <Deck id="multi-file" title="Multi-file" layout="wide">
    <Slide id="title-slide">
      <Text id="headline" role="title">
        Multi-file decks
      </Text>
    </Slide>
    <Slide id="stats-slide">
      <StatCard id="stat-reach" label="Reach" value="82%" accent={accentColor} />
    </Slide>
  </Deck>
);
