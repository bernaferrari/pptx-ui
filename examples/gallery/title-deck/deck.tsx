/** @jsxImportSource @pptx-ui/core */
import type { RawElement } from "@pptx-ui/core";
import { Box, Column, Deck, Row, Shape, Slide, Text } from "@pptx-ui/core/jsx";
import { HeroSlide } from "pptx-ui/components";
import { midnightTheme } from "../../themes/midnight.ts";

const changes = [
  { id: "evenings", title: "Evening hours", detail: "Eastside and Mill Road open until 8 pm, four nights a week." },
  { id: "same-day", title: "Same-day booking", detail: "A third of each day's slots held back for morning calls." },
  { id: "triage", title: "Nurse triage line", detail: "Routine questions answered without an appointment." },
] as const;

export const deck = (
  <Deck
    id="title-deck"
    title="Harbor Clinics — 2027 operating plan"
    subject="Board-approved operating plan for the five Harbor Clinics sites."
    author="Operations office"
    company="Harbor Clinics"
    language="en-US"
    compatibility="portable"
    theme={midnightTheme}
    layout="wide"
  >
    <HeroSlide
      id="title-deck--cover"
      brand="Harbor Clinics"
      badge="BOARD REVIEW · MARCH"
      eyebrow="2027 OPERATING PLAN"
      title="Shorter waits at the same five sites."
      description="Evening hours at two clinics, same-day booking everywhere, and no new buildings. This plan covers staffing, budget and the first 90 days."
    />

    <Slide
      id="title-deck--divider"
      title="Section 02 — Patient access"
      background="081423"
      style={{ padding: 56, flexDirection: "row", gap: 56 }}
    >
      <Shape
        id="title-deck--divider--band"
        kind="rect"
        fill="57D6BE"
        style={{ position: "absolute", left: 0, top: 0, width: 8, height: 540 }}
      />
      <Column id="title-deck--divider--lead" style={{ width: 300, justifyContent: "center", gap: 10 }}>
        <Text
          id="title-deck--divider--index"
          role="label"
          style={{ color: "57D6BE", letterSpacing: 2.4, fontSize: 12 }}
        >
          SECTION
        </Text>
        <Text
          id="title-deck--divider--number"
          role="display"
          style={{ color: "57D6BE", fontSize: 150, minFontSize: 120, lineHeight: 0.9, letterSpacing: -6 }}
        >
          02
        </Text>
        <Text
          id="title-deck--divider--heading"
          role="display"
          style={{ color: "F3F7FA", fontSize: 44, lineHeight: 1.05 }}
        >
          Patient access
        </Text>
        <Text
          id="title-deck--divider--body"
          role="body"
          style={{ color: "A9BCCD", fontSize: 16, lineHeight: 1.45, maxLines: 4, overflow: "shrink" }}
        >
          Three changes that bring the median wait for a first appointment under four days.
        </Text>
      </Column>
      <Column id="title-deck--divider--changes" style={{ flexGrow: 1, justifyContent: "center", gap: 14 }}>
        {changes.map((change, index) => (
          <Row
            id={`title-deck--divider--change-${change.id}`}
            style={{
              padding: [18, 22],
              gap: 18,
              alignItems: "center",
              backgroundColor: "102033",
              borderColor: "21384F",
              borderWidth: 1,
              borderRadius: 14,
            }}
          >
            <Box
              id={`title-deck--divider--change-${change.id}--badge`}
              style={{
                width: 40,
                height: 40,
                borderRadius: 20,
                backgroundColor: "173D45",
                alignItems: "center",
                justifyContent: "center",
                flexShrink: 0,
              }}
            >
              <Text
                id={`title-deck--divider--change-${change.id}--number`}
                role="label"
                style={{
                  width: 40,
                  height: 40,
                  color: "57D6BE",
                  fontSize: 14,
                  letterSpacing: 0,
                  textAlign: "center",
                  verticalAlign: "middle",
                }}
              >{`0${index + 1}`}</Text>
            </Box>
            <Column id={`title-deck--divider--change-${change.id}--copy`} style={{ flexGrow: 1, gap: 4 }}>
              <Text
                id={`title-deck--divider--change-${change.id}--title`}
                role="heading"
                style={{ color: "F3F7FA", fontSize: 19 }}
              >
                {change.title}
              </Text>
              <Text
                id={`title-deck--divider--change-${change.id}--detail`}
                role="body"
                style={{ color: "A9BCCD", fontSize: 14, lineHeight: 1.4 }}
              >
                {change.detail}
              </Text>
            </Column>
          </Row>
        ))}
      </Column>
    </Slide>
  </Deck>
) as RawElement;
