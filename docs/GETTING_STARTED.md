# Getting started

Create a deck, preview it as you edit, then open the exported file in PowerPoint.

## Create a deck

```sh
npm create pptx-ui my-deck
cd my-deck
npm install
npm run dev
```

Open the local URL printed in the terminal. Change a headline in `deck.tsx` and save. The preview updates automatically.

## Export to PowerPoint

In a second terminal, run these commands from `my-deck`.

```sh
npm run check
npm run build
```

Open `dist/deck.pptx` in PowerPoint. Click the headline to edit it directly. To update future exports, make your changes in `deck.tsx`.

## Start with a template

Browse the [template gallery](https://pptx-ui.vercel.app/#gallery) or list the available designs in your terminal.

```sh
npx create-pptx-ui@latest --list
```

To start a new project with the Swiss template, run

```sh
npx create-pptx-ui@latest workshop --template swiss
cd workshop
npm install
npm run dev
```

To add the same template to an existing deck project, run `npx pptx-ui add swiss-template`. This creates `templates/swiss.tsx` and leaves `deck.tsx` in place.

## Add slides to an existing React app

Install the library and the CLI in your app directory.

```sh
npm install pptx-ui
npm install -D @pptx-ui/cli
```

Save this as `report.tsx` in the same directory.

```tsx
import { Deck, Slide, Text } from "pptx-ui";

export default (
  <Deck>
    <Slide style={{ padding: 48 }}>
      <Text role="title">Renewals grew in both regions.</Text>
    </Slide>
  </Deck>
);
```

Build the file and open `dist/report.pptx`.

```sh
npx pptx-ui build report.tsx
```

You can omit `id` on `Deck`, `Slide` and `Text`. Add one when another element needs to refer to it or when you want to [edit it by ID](../packages/pptx-ui/docs/editing.md).

## Choose your next task

- [Compose a deck](../packages/pptx-ui/docs/authoring.md) with rows, text and slides.
- [Set up typography](../packages/pptx-ui/docs/typography.md) and [bring a shadcn theme](../packages/pptx-ui/docs/theming.md).
- [Serve a PowerPoint download](../packages/pptx-ui/README.md) from a React, Vue, Solid or Angular app.
- [Edit one slide by ID](../packages/pptx-ui/docs/editing.md) and keep the undo patch.
- [Give an agent the installed guide](../packages/pptx-ui/docs/llms.txt).
