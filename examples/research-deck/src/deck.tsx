import { Box, Column, Deck, Image, Row, Shape, Slide, Tailwind, Text } from "pptx-ui";
import { coral, gold, ink, iris, lilac, paper, researchTheme } from "./theme.js";
import { body, Folio, heading, NativeDataSlide, Orbit, ThemeSystemSlide } from "./showcase.js";

const steps = [
  ["author", "Author", "Write the headline and data in React."],
  ["normalize", "Normalize", "Resolve the theme, text roles and object IDs."],
  ["layout", "Measure", "Fit the text and place each object in points."],
  ["render", "Export", "Write the PowerPoint file and HTML preview."],
] as const;

export const deck = (
  <Tailwind>
    <Deck
      id="pptx-ui-alpha-showcase"
      title="PPTX UI — The editable slide"
      subject="A field guide to building editable PowerPoint decks in React"
      author="PPTX UI"
      language="en-US"
      compatibility="portable"
      theme={researchTheme}
      layout="wide"
    >
      <Slide id="hero" background={ink} style={{ flexDirection: "row", alignItems: "center" }}>
        <Column id="hero--story" style={{ width: 432, height: 432, justifyContent: "space-between" }}>
          <Text id="hero--brand" role="label" style={{ fontSize: 16, letterSpacing: 2, color: lilac }}>
            PPTX UI / FIELD GUIDE
          </Text>
          <Text
            id="hero--title"
            role="title"
            style={{ fontSize: 82, fontWeight: 700, letterSpacing: -3, lineHeight: 1, color: paper, maxLines: 3 }}
          >
            {"The\neditable\nslide."}
          </Text>
          <Text id="hero--description" role="body" style={{ ...body, color: paper, width: 370 }}>
            {"Write it in React.\nEdit it in PowerPoint."}
          </Text>
        </Column>
        <Orbit id="hero--orbit" />
      </Slide>
      <Slide id="contract" style={{ gap: 30 }}>
        <Folio id="contract" label="HANDOFF" page={2} />
        <Text id="contract--title" role="title" style={{ ...heading, fontSize: 54 }}>
          What can I change after export?
        </Text>
        <Row id="contract--objects" style={{ gap: 24, flexGrow: 1, alignItems: "center" }}>
          {(
            [
              ["text", "Aa", "The words", "Click a headline to rewrite it, change the font or fix a typo.", lilac],
              ["data", "42", "The figures", "Open the chart’s data sheet and replace the sample numbers.", gold],
              [
                "art",
                "●",
                "The artwork",
                "Select a circle on the cover. Move it, resize it or change its fill.",
                coral,
              ],
            ] as const
          ).map(([id, mark, title, copy, fill]) => (
            <Column key={id} id={`contract--${id}`} style={{ width: 272, gap: 12 }}>
              <Box
                id={`contract--${id}-panel`}
                style={{ height: 136, backgroundColor: fill, justifyContent: "center" }}
              >
                <Text
                  id={`contract--${id}-mark`}
                  role="display"
                  style={{ fontSize: 84, color: ink, textAlign: "center", width: 272, lineHeight: 1.1 }}
                >
                  {mark}
                </Text>
              </Box>
              <Text id={`contract--${id}-title`} role="heading" style={{ fontSize: 26 }}>
                {title}
              </Text>
              <Text id={`contract--${id}-detail`} role="body" style={{ ...body, fontSize: 18, height: 96 }}>
                {copy}
              </Text>
            </Column>
          ))}
        </Row>
      </Slide>
      <Slide id="architecture" background={ink} style={{ gap: 25 }}>
        <Folio id="architecture" label="COMPILATION" page={3} color={lilac} />
        <Text id="architecture--title" role="title" style={{ ...heading, color: paper }}>
          From React to PowerPoint
        </Text>
        <Column id="architecture--steps" style={{ gap: 10 }}>
          {steps.map(([id, label, detail], i) => (
            <Row key={id} id={`architecture--${id}`} style={{ height: 70, alignItems: "center", gap: 18 }}>
              <Shape
                id={`architecture--${id}-dot`}
                kind="ellipse"
                fill={[lilac, coral, gold, paper][i]!}
                style={{ width: 18, height: 18 }}
              />
              <Text id={`architecture--${id}--label`} role="heading" style={{ width: 222, fontSize: 30, color: paper }}>
                {label}
              </Text>
              <Text id={`architecture--${id}--description`} role="body" style={{ width: 580, ...body, color: paper }}>
                {detail}
              </Text>
            </Row>
          ))}
        </Column>
      </Slide>
      <ThemeSystemSlide />
      <Slide id="compatibility" background={lilac} style={{ gap: 22 }}>
        <Folio id="compatibility" label="PORTABLE EXPORT" page={5} />
        <Row id="compatibility--layout" style={{ height: 372, alignItems: "center", gap: 52 }}>
          <Column id="compatibility--story" style={{ width: 480, gap: 22 }}>
            <Text id="compatibility--title" role="title" style={{ ...heading, fontSize: 56 }}>
              {"One image,\ntwo formats."}
            </Text>
            <Text id="compatibility--body" role="body" style={body}>
              This mark starts as an SVG. The portable profile converts it to a PNG so viewers can display it without
              SVG support.
            </Text>
            <Text id="compatibility--note" role="body" style={body}>
              The export manifest records the conversion. The words on this slide stay editable.
            </Text>
          </Column>
          <Image
            id="compatibility--mark"
            src="assets/compatibility-mark.svg"
            alt="An iris disc with a golden sun and nested bands of coral and cream."
            exportAs="safe-raster"
            fit="contain"
            style={{ width: 320, height: 320 }}
          />
        </Row>
      </Slide>
      <Slide id="case-study" background={iris} style={{ gap: 20 }}>
        <Folio id="case-study" label="WRITING WITH DATA" page={6} color={paper} />
        <Column id="case-study--story" style={{ flexGrow: 1, justifyContent: "center", gap: 24 }}>
          <Text id="case-study--before" role="label" style={{ fontSize: 16, color: paper, letterSpacing: 1.2 }}>
            FIRST DRAFT / QUARTERLY ENGINEERING REPORT
          </Text>
          <Text
            id="case-study--title"
            role="title"
            style={{ ...heading, fontSize: 66, color: paper, letterSpacing: -2 }}
          >
            {"More releases,\nfewer incidents."}
          </Text>
          <Text id="case-study--body" role="body" style={{ ...body, width: 680, color: paper }}>
            The first draft names the topic. The revision tells the reader what changed. The next slide shows the
            numbers behind it.
          </Text>
        </Column>
      </Slide>
      <NativeDataSlide />
      <Slide id="tailwind" className="bg-foreground p-[48pt] gap-6">
        <Folio id="tailwind" label="TRY IT" page={8} color={lilac} />
        <Row id="tailwind--layout" style={{ height: 372, alignItems: "center", gap: 36 }}>
          <Column id="tailwind--story" style={{ width: 384, gap: 24 }}>
            <Text id="tailwind--title" role="title" style={{ ...heading, fontSize: 56, color: paper }}>
              {"Make the next\nslide yours."}
            </Text>
            <Text id="tailwind--body" role="body" style={{ ...body, color: paper }}>
              Save this as deck.tsx. The Tailwind wrapper converts the padding and type size to points before export.
            </Text>
            <Text id="tailwind--command" role="mono" style={{ fontSize: 16, color: gold }}>
              npx pptx-ui build deck.tsx
            </Text>
          </Column>
          <Box id="tailwind--example" style={{ width: 444, backgroundColor: lilac, padding: 24 }}>
            <Text
              id="tailwind--code"
              role="mono"
              style={{ fontSize: 15, lineHeight: 1.28, color: ink }}
            >{`import { Deck, Slide, Tailwind, Text }
  from "pptx-ui";

export default (
  <Tailwind>
    <Deck id="demo">
      <Slide id="intro" className="p-10">
        <Text id="title" role="title"
          className="text-4xl">
          Hello, PowerPoint.
        </Text>
      </Slide>
    </Deck>
  </Tailwind>
);`}</Text>
          </Box>
        </Row>
      </Slide>
    </Deck>
  </Tailwind>
);
export default deck;
