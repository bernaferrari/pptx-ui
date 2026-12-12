/** @jsxImportSource @pptx-ui/core */
// Framework-free semantic JSX: the same primitives without React. Most decks import from `pptx-ui` instead (see examples/hello).
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";

export const deck = (
  <Deck id="hello" title="Hello" layout="wide">
    <Slide id="title-slide">
      <Text id="headline" role="title">
        Hello from PPTX UI
      </Text>
    </Slide>
  </Deck>
);
