/** @jsxImportSource @pptx-ui/core */
import type { RawElement } from "@pptx-ui/core";
import { token } from "@pptx-ui/core";
import { Box, Column, Deck, Row, Slide, Text } from "@pptx-ui/core/jsx";
import { Badge, Card, CardContent, CardFooter, Separator } from "pptx-ui/components";
import { zincTheme } from "../../themes/zinc.ts";

const voices = [
  {
    id: "booking",
    topic: "Booking",
    quote: "I called three mornings in a row before someone could book me in.",
    who: "Retired teacher",
    where: "Harbor North",
  },
  {
    id: "phone",
    topic: "Triage",
    quote: "Half my questions could have been a phone call with a nurse.",
    who: "Warehouse shift lead",
    where: "Mill Road",
  },
  {
    id: "wait",
    topic: "Waiting",
    quote: "The waiting room is fine. It's the three weeks before it that hurts.",
    who: "Parent of a newborn",
    where: "Eastside",
  },
] as const;

export const deck = (
  <Deck
    id="quote-deck"
    title="Harbor Clinics — What patients told us"
    subject="Quotes from the winter patient listening sessions."
    author="Patient experience team"
    company="Harbor Clinics"
    language="en-US"
    compatibility="portable"
    theme={zincTheme}
    layout="wide"
  >
    <Slide
      id="quote-deck--pull-one"
      title="Quote — evening hours"
      style={{ padding: [56, 96], justifyContent: "center", gap: 28 }}
    >
      <Badge id="quote-deck--pull-one--topic" variant="outline">
        Evening hours
      </Badge>
      <Text
        id="quote-deck--pull-one--quote"
        role="display"
        style={{
          maxWidth: 760,
          fontSize: 46,
          minFontSize: 32,
          lineHeight: 1.12,
          letterSpacing: -1,
          textWrap: "balance",
        }}
      >
        “I work until six. Every appointment means losing half a day of pay.”
      </Text>
      <Separator
        id="quote-deck--pull-one--rule"
        color={token("colors.foreground")}
        thickness={2}
        style={{ width: 48, alignSelf: "start" }}
      />
      <Column id="quote-deck--pull-one--who" style={{ gap: 4 }}>
        <Text id="quote-deck--pull-one--author" role="heading" style={{ fontSize: 17, maxLines: 1 }}>
          Parent of two, Eastside
        </Text>
        <Text
          id="quote-deck--pull-one--context"
          role="body"
          style={{ fontSize: 14, color: token("colors.mutedForeground"), maxLines: 1 }}
        >
          Winter listening session · January 14
        </Text>
      </Column>
    </Slide>

    <Slide id="quote-deck--pull-two" title="Three things we heard most" style={{ padding: 48, gap: 28 }}>
      <Column id="quote-deck--pull-two--header" style={{ gap: 6 }}>
        <Text id="quote-deck--pull-two--title" role="title" style={{ fontSize: 30, letterSpacing: -0.6, maxLines: 1 }}>
          Three things we heard most
        </Text>
        <Text
          id="quote-deck--pull-two--description"
          role="body"
          style={{ fontSize: 15, color: token("colors.mutedForeground"), maxLines: 1 }}
        >
          From 42 patients across five winter listening sessions.
        </Text>
      </Column>
      <Row id="quote-deck--pull-two--voices" style={{ flexGrow: 1, gap: 18 }}>
        {voices.map((voice) => (
          <Card id={`quote-deck--voice-${voice.id}`} style={{ flexGrow: 1, flexBasis: 0, padding: 24, gap: 20 }}>
            <Badge id={`quote-deck--voice-${voice.id}--topic`} variant="secondary">
              {voice.topic}
            </Badge>
            <CardContent id={`quote-deck--voice-${voice.id}--content`}>
              <Text
                id={`quote-deck--voice-${voice.id}--quote`}
                role="heading"
                style={{
                  fontSize: 20,
                  minFontSize: 16,
                  lineHeight: 1.35,
                  fontWeight: 600,
                  letterSpacing: -0.2,
                  maxLines: 6,
                  overflow: "shrink",
                }}
              >
                {`“${voice.quote}”`}
              </Text>
            </CardContent>
            <Separator id={`quote-deck--voice-${voice.id}--rule`} />
            <CardFooter id={`quote-deck--voice-${voice.id}--footer`} style={{ gap: 12 }}>
              <Box
                id={`quote-deck--voice-${voice.id}--avatar`}
                style={{
                  width: 32,
                  height: 32,
                  borderRadius: 16,
                  backgroundColor: token("colors.muted"),
                  flexShrink: 0,
                }}
              >
                <Text
                  id={`quote-deck--voice-${voice.id}--initials`}
                  role="label"
                  style={{
                    width: 32,
                    height: 32,
                    fontSize: 11,
                    letterSpacing: 0,
                    color: token("colors.foreground"),
                    textAlign: "center",
                    verticalAlign: "middle",
                  }}
                >
                  {voice.who
                    .split(" ")
                    .slice(0, 2)
                    .map((word) => word[0])
                    .join("")
                    .toUpperCase()}
                </Text>
              </Box>
              <Column id={`quote-deck--voice-${voice.id}--who`} style={{ gap: 2 }}>
                <Text
                  id={`quote-deck--voice-${voice.id}--name`}
                  role="body"
                  style={{ fontSize: 13, fontWeight: 700, maxLines: 1 }}
                >
                  {voice.who}
                </Text>
                <Text
                  id={`quote-deck--voice-${voice.id}--where`}
                  role="caption"
                  style={{ fontSize: 12, color: token("colors.mutedForeground"), maxLines: 1 }}
                >
                  {voice.where}
                </Text>
              </Column>
            </CardFooter>
          </Card>
        ))}
      </Row>
    </Slide>
  </Deck>
) as RawElement;
