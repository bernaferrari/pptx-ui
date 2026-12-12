# PPTX UI templates

Open any file in `powerpoint/` in the collection ZIP and select a shape, headline or table cell to change it. To change the numbers in a chart, select it and choose **Edit Data**. Each chart has its own workbook. Tables and charts use separate copies of their data after export.

The ten decks use fictional projects and sample figures. All artwork is made from editable PowerPoint objects. Importing into another viewer can change type or chart editability. In particular, Google Slides may convert charts to pictures.

## Pick a starting point

| Collection       | Presentation        | Source in the ZIP         | Components to try                                     |
| ---------------- | ------------------- | ------------------------- | ----------------------------------------------------- |
| Swiss            | Takt 60             | `templates/swiss.tsx`     | Dial                                                  |
| Editorial        | The spare pear      | `templates/editorial.tsx` | Folio, Pear, Bottle                                   |
| Midnight         | Night current       | `templates/midnight.tsx`  | Beacon, Moonrise, MidnightCover                       |
| Venture          | Rerun               | `templates/venture.tsx`   | PitchFolio, ReturnMailer, TractionSlide, FundingSlide |
| Japanese minimal | The courtyard house | `templates/japanese.tsx`  | GardenView, CourtPlan, StudyHeader                    |
| Studio           | Offbeat             | `templates/studio.tsx`    | Pulse                                                 |
| Executive        | The second bakery   | `templates/executive.tsx` | WheatSeal, MemoHeading, MemoPoint                     |
| Research         | Reef at dusk        | `templates/research.tsx`  | Fish, ResearchHeader, Observation                     |
| Product          | Shoal               | `templates/product.tsx`   | SurveyMap, SurveyScreen                               |
| Annual report    | A river returns     | `templates/annual.tsx`    | Watershed, Trout, FieldPage                           |

## Work with the source

Unzip the full collection. With Node.js 22.15 or newer, run `npm install` in that directory. The ZIP includes the local PPTX UI packages. npm downloads their external dependencies.

- Run `npm run build` to rebuild the collection in `dist/`.
- Run `npx pptx-ui preview templates/swiss.tsx` to edit one presentation with live preview.
- Run `npx pptx-ui build templates/swiss.tsx --out dist/swiss` to export it again.

In an existing project with PPTX UI and its CLI installed, run `npx pptx-ui add swiss-template` to copy just the Swiss source. Substitute the file stem from the table for `swiss` to install any collection. The CLI leaves customized files alone unless you explicitly request an overwrite.

## Reuse an illustration

Save this as `timer.tsx` next to the `templates` directory. Each dial has its own ID so both sets of tick marks remain independently addressable. Change `minutes` to move the hand.

```tsx
import { Deck, Row, Slide, Text } from "pptx-ui";
import { Dial } from "./templates/swiss.js";

export default (
  <Deck id="workshop">
    <Slide id="timing" style={{ padding: 48, gap: 32 }}>
      <Text id="timing-heading" role="title">
        Ten minutes to sketch, five to share
      </Text>
      <Row id="timers" style={{ gap: 64, justifyContent: "center" }}>
        <Dial id="sketch" size={300} minutes={10} />
        <Dial id="share" size={300} minutes={5} />
      </Row>
    </Slide>
  </Deck>
);
```

Run `npx pptx-ui build timer.tsx --out dist/timer`. For the eight general-purpose layouts, import `TitleSlide`, `AgendaSlide`, `SectionSlide`, `BulletsSlide`, `TwoColumnSlide`, `ImageTextSlide`, `ComparisonSlide` and `QuoteSlide` from `pptx-ui`. To customize their implementation in a core JSX project, run `npx pptx-ui add slide-patterns`.
