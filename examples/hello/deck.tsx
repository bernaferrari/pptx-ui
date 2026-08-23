/** @jsxImportSource @pptx-ui/jsx */
import { Deck, Slide, Text } from "@pptx-ui/jsx";

export const deck = (
  <Deck id="hello" title="Hello" layout="wide">
    <Slide id="title-slide">
      <Text id="headline" role="title">
        Hello from PPTX UI
      </Text>
    </Slide>
  </Deck>
);
