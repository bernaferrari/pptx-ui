/** @jsxImportSource @pptx-ui/core */
import { Deck, Slide, Text } from "@pptx-ui/core/jsx";
import { Tailwind } from "@pptx-ui/core/tailwind";

export const deck = <Tailwind><Deck id="cli-source-deck" layout={{ width: 320, height: 180 }} theme={{ slide: { padding: 0 } }}>
  <Slide id="cli-source-slide" style={{ padding: 0 }}>
    <Text
      id="cli-tight-title"
      className="text-foreground"
      style={{ width: 80, height: 8, fontSize: 20, overflow: "error" }}
    >This title cannot fit</Text>
  </Slide>
</Deck></Tailwind>;
