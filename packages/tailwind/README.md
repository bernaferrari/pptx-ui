# @pptx-ui/tailwind

Optional presentation-safe Tailwind utility authoring for PPTX UI.

```tsx
/** @jsxImportSource @pptx-ui/jsx */
import { Deck, Slide, Text } from "@pptx-ui/jsx";
import { Tailwind } from "@pptx-ui/tailwind";

export const deck = (
  <Tailwind config={{ theme: { extend: { colors: { brand: "176B68" } } } }}>
    <Deck layout="wide">
      <Slide className="p-10 gap-5 bg-background">
        <Text className="text-4xl font-bold text-brand max-lines-1 pptx-overflow-shrink">
          Native, editable output
        </Text>
      </Slide>
    </Deck>
  </Tailwind>
);
```

This package does not run arbitrary CSS. It compiles a static utility subset directly
into PPTX UI semantic styles in point units. Unsupported browser variants fail loudly,
and explicit typed `style` props win over utilities.

See the repository documentation at `docs/TAILWIND.md` for the utility families,
configuration contract and architecture rationale.
