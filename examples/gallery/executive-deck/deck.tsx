import { Box, Column, Deck, Row, Shape, Slide, Table, Text, createBrandTheme } from "pptx-ui";

// A fictional investment memo. All operating figures use a four-week trading period.
const wine = "#641D2A";
const claret = "#842D39";
const ivory = "#F9F3E6";
const wheat = "#E1B776";
const ink = "#2E2121";
const muted = "#6F5752";
const rule = "#CAB7A0";
const serif = "Times New Roman";
export const executiveTheme = createBrandTheme({
  name: "Ledger",
  primary: wine,
  accent: claret,
  background: ivory,
  foreground: ink,
  fontFamily: "Arial",
  displayFontFamily: serif,
  slidePadding: 50,
});
const titleStyle = {
  fontFamily: serif,
  fontSize: 45,
  letterSpacing: -1.15,
  fontWeight: 400,
  color: wine,
  lineHeight: 1.06,
  maxLines: 2,
} as const;
const caption = { fontSize: 12, letterSpacing: 1.8, fontWeight: 700, color: wine, maxLines: 1 } as const;
const body = { fontSize: 19, color: ink, lineHeight: 1.36, maxLines: 4 } as const;

export function WheatSeal({ id }: { id: string }) {
  return (
    <Box id={id} style={{ width: 224, height: 224, allowOverlap: true }}>
      {[222, 204].map((size) => (
        <Shape
          key={size}
          id={id + "-rim-" + size}
          kind="ellipse"
          stroke={wheat}
          strokeWidth={size === 222 ? 2 : 1}
          fill={wine}
          style={{ position: "absolute", left: 112 - size / 2, top: 112 - size / 2, width: size, height: size }}
        />
      ))}
      <Shape
        id={id + "-stalk"}
        kind="rect"
        fill={wheat}
        style={{ position: "absolute", left: 110, top: 56, width: 4, height: 131 }}
      />
      <Shape
        id={id + "-tip"}
        kind="ellipse"
        fill={wheat}
        style={{ position: "absolute", left: 104, top: 30, width: 16, height: 37 }}
      />
      {[-1, 1].flatMap((side) =>
        [0, 1, 2, 3].map((i) => (
          <Shape
            key={side + "-" + i}
            id={`${id}-seed-${side}-${i}`}
            kind="ellipse"
            fill={wheat}
            style={{
              position: "absolute",
              left: 104 + side * (20 + i * 1.4),
              top: 51 + i * 23,
              width: 16,
              height: 42 + i * 2,
              rotate: side * 48,
            }}
          />
        )),
      )}
    </Box>
  );
}

export function MemoHeading({ id, label, page, title }: { id: string; label: string; page: string; title: string }) {
  return (
    <Column id={id + "-header"} style={{ gap: 15 }}>
      <Row id={id + "-folio"} style={{ justifyContent: "space-between", height: 20 }}>
        <Text id={id + "-label"} role="label" style={{ ...caption, width: 660 }}>
          {label}
        </Text>
        <Text id={id + "-page"} role="label" style={{ ...caption, textAlign: "right", width: 130 }}>
          {page}
        </Text>
      </Row>
      <Shape id={id + "-rule"} kind="rect" fill={wine} style={{ height: 1.5, width: 860 }} />
      <Text id={id + "-title"} role="title" style={titleStyle}>
        {title}
      </Text>
    </Column>
  );
}

export function MemoPoint({
  id,
  numeral,
  subject,
  detail,
}: {
  id: string;
  numeral: string;
  subject: string;
  detail: string;
}) {
  return (
    <Row id={id} style={{ alignItems: "center", height: 88, gap: 22 }}>
      <Text id={id + "-index"} role="heading" style={{ ...titleStyle, fontSize: 36, width: 66, italic: true }}>
        {numeral}
      </Text>
      <Text id={id + "-subject"} role="heading" style={{ fontSize: 21, color: wine, width: 196, maxLines: 2 }}>
        {subject}
      </Text>
      <Text id={id + "-detail"} role="body" style={{ ...body, fontSize: 18, width: 550, maxLines: 3 }}>
        {detail}
      </Text>
    </Row>
  );
}

const wholesalePrice = 5;
const variableCost = 2.5;
const fixedCost = 16000;
const scenarios = [1600, 2000, 2400].map((weekly) => {
  const volume = weekly * 4;
  const contribution = volume * (wholesalePrice - variableCost);
  return { weekly, volume, contribution, surplus: contribution - fixedCost };
});
const count = (value: number) => value.toLocaleString("en-US");
const usd = (value: number) => "$" + count(value);
const reserve = 120000;

export const deck = (
  <Deck
    id="executive-deck"
    title="The second bakery"
    subject="An illustrative investment memo for a wholesale bakery"
    author="Bell & Rye"
    theme={executiveTheme}
    compatibility="portable"
    layout="wide"
  >
    <Slide id="cover" background={wine} style={{ justifyContent: "space-between" }}>
      <Row id="cover-masthead" style={{ height: 35, alignItems: "center", justifyContent: "space-between" }}>
        <Text id="brand" role="heading" style={{ ...titleStyle, fontSize: 31, color: ivory, width: 360, italic: true }}>
          Bell &amp; Rye
        </Text>
        <Text id="cover-label" role="label" style={{ ...caption, color: wheat, width: 400, textAlign: "right" }}>
          BOARD MEMORANDUM / 06
        </Text>
      </Row>
      <Row id="cover-story" style={{ alignItems: "center", gap: 52 }}>
        <Column id="cover-copy" style={{ width: 562, gap: 20 }}>
          <Text
            id="cover-title"
            role="title"
            style={{ ...titleStyle, fontSize: 84, lineHeight: 0.98, letterSpacing: -2.8, color: ivory }}
          >
            {"The second\nbakery"}
          </Text>
          <Text id="cover-summary" role="body" style={{ ...body, color: ivory }}>
            A proposal to lease the Market Street bakehouse.
          </Text>
        </Column>
        <WheatSeal id="wheat" />
      </Row>
      <Column id="cover-footer" style={{ gap: 14 }}>
        <Shape id="cover-rule" kind="rect" fill={wheat} style={{ height: 1, width: 860 }} />
        <Text id="cover-date" role="label" style={{ ...caption, color: wheat }}>
          FINANCE COMMITTEE / SEPTEMBER 2026
        </Text>
      </Column>
    </Slide>
    <Slide id="proposal" style={{ gap: 24 }}>
      <MemoHeading
        id="proposal"
        label="BELL & RYE     /     THE PROPOSAL"
        page="02 / 05"
        title="We have buyers for a second shift."
      />
      <Row id="proposal-body" style={{ flexGrow: 1, alignItems: "center", gap: 48 }}>
        <Column id="proposal-callout" style={{ width: 338, gap: 8 }}>
          <Text
            id="proposal-volume"
            role="display"
            style={{ ...titleStyle, fontSize: 108, letterSpacing: -4, maxLines: 1 }}
          >
            2,000
          </Text>
          <Text id="proposal-caption" role="label" style={caption}>
            LOAVES PER WEEK
          </Text>
        </Column>
        <Column id="proposal-reasons" style={{ width: 474, gap: 18 }}>
          <Text id="proposal-buyers" role="body" style={body}>
            Two hotel groups have requested standing orders for 1,200 and 800 loaves a week. Both need delivery before
            breakfast.
          </Text>
          <Text id="proposal-site" role="body" style={body}>
            Our ovens already run through the night. Market Street has space for a second crew and a loading bay on the
            hotel route.
          </Text>
        </Column>
      </Row>
      <Text id="proposal-note" role="caption" style={{ fontSize: 15, color: muted }}>
        Both orders are pending. The lease depends on signed purchase commitments.
      </Text>
    </Slide>
    <Slide id="model" style={{ gap: 21 }}>
      <MemoHeading
        id="model"
        label="BELL & RYE     /     OPERATING MODEL"
        page="03 / 05"
        title="Break-even starts at 1,600 loaves a week."
      />
      <Table
        id="economics"
        header
        headerColor={wine}
        borderColor={rule}
        fontSize={17}
        columns={[
          { header: "Four-week period", width: 320 },
          { header: "Break-even", width: 180, align: "right" },
          { header: "Base case", width: 180, align: "right" },
          { header: "Full capacity", width: 180, align: "right" },
        ]}
        rows={[
          ["Loaves per week", ...scenarios.map((s) => count(s.weekly))],
          ["Wholesale revenue", ...scenarios.map((s) => usd(s.volume * wholesalePrice))],
          ["After variable costs", ...scenarios.map((s) => usd(s.contribution))],
          ["Rent and fixed payroll", ...scenarios.map(() => usd(fixedCost))],
          [
            { text: "Operating surplus", bold: true },
            ...scenarios.map((s) => ({ text: usd(s.surplus), bold: true, color: wine })),
          ],
        ]}
        style={{ height: 234 }}
      />
      <Text id="model-assumption" role="body" style={{ ...body, fontSize: 16, color: muted }}>
        Each loaf sells for $5.00. Ingredients, packaging and delivery cost $2.50 per loaf. The surplus excludes tax,
        financing and fit-out costs.
      </Text>
    </Slide>
    <Slide id="terms" style={{ gap: 20 }}>
      <MemoHeading
        id="terms"
        label="BELL & RYE     /     LEASE TERMS"
        page="04 / 05"
        title="Three conditions before we sign"
      />
      <Column id="terms-list" style={{ gap: 6 }}>
        <MemoPoint
          id="orders"
          numeral="i."
          subject="Secure orders"
          detail="Get both hotel contracts in writing for at least 2,000 loaves per week over three years."
        />
        <Shape id="orders-rule" kind="rect" fill={rule} style={{ width: 860, height: 1 }} />
        <MemoPoint
          id="fitout"
          numeral="ii."
          subject="Cap the fit-out"
          detail="Obtain a fixed quote covering the ovens, ventilation and loading bay. Keep the total at or below $120,000."
        />
        <Shape id="fitout-rule" kind="rect" fill={rule} style={{ width: 860, height: 1 }} />
        <MemoPoint
          id="exit"
          numeral="iii."
          subject="Match the term"
          detail="Negotiate a tenant break at the end of year three, when the first hotel contracts expire."
        />
      </Column>
    </Slide>
    <Slide id="vote" background={wine} style={{ justifyContent: "space-between" }}>
      <Row id="vote-header" style={{ justifyContent: "space-between" }}>
        <Text id="vote-label" role="label" style={{ ...caption, width: 640, color: wheat }}>
          BELL &amp; RYE / BOARD RESOLUTION
        </Text>
        <Text id="vote-page" role="label" style={{ ...caption, width: 130, color: wheat, textAlign: "right" }}>
          05 / 05
        </Text>
      </Row>
      <Column id="vote-main" style={{ gap: 22 }}>
        <Text id="vote-title" role="title" style={{ ...titleStyle, fontSize: 60, color: ivory, maxLines: 2 }}>
          {"Reserve " + usd(reserve) + " for the\nMarket Street bakehouse."}
        </Text>
        <Text id="vote-body" role="body" style={{ ...body, color: ivory, width: 716 }}>
          At the requested volume, the bakery earns $4,000 every four weeks. That would recover the fit-out cost in 30
          periods, or about 28 months.
        </Text>
      </Column>
      <Column id="vote-signoff" style={{ gap: 14 }}>
        <Shape id="vote-rule" kind="rect" fill={wheat} style={{ width: 860, height: 1 }} />
        <Text id="vote-next" role="body" style={{ fontSize: 17, color: ivory }}>
          Release funds only when the finance committee confirms all three conditions.
        </Text>
      </Column>
    </Slide>
  </Deck>
);
