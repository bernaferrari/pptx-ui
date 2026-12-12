import { Box, Chart, Column, Deck, Row, Shape, Slide, Text } from "pptx-ui";
import { assertContentBudget, createBrandTheme } from "pptx-ui/components";

// Fictional seed pitch. Change these inputs to update the figures throughout.
const company = "Rerun";
const pilot = [1200, 1700, 2400, 3200, 4200, 5400];
const unit = { fee: 1.4, collection: 0.46, inspection: 0.24, pouch: 0.32 };
const ink = "#381025",
  pink = "#FF88BC",
  lemon = "#FFE956",
  cream = "#FFF5DE";
export const ventureTheme = createBrandTheme({
  name: "Rerun",
  background: cream,
  foreground: ink,
  primary: ink,
  accent: pink,
  fontFamily: "Arial",
  slidePadding: 48,
});
const display = { fontSize: 54, letterSpacing: -2, fontWeight: 700, lineHeight: 1.04, maxLines: 2 } as const;
const copy = { fontSize: 20, lineHeight: 1.3, maxLines: 4 } as const;
const label = { fontSize: 14, fontWeight: 700, letterSpacing: 1.2, maxLines: 1 } as const;
const money = (n: number) => "$" + n.toFixed(2);

export function PitchFolio({
  id,
  step,
  topic,
  color = ink,
}: {
  id: string;
  step: number;
  topic: string;
  color?: string;
}) {
  return (
    <Row id={id} style={{ height: 28, justifyContent: "space-between" }}>
      <Text id={id + "-topic"} role="label" style={{ ...label, width: 690, color }}>
        {company.toUpperCase() + "    /    " + topic}
      </Text>
      <Text id={id + "-page"} role="label" style={{ ...label, width: 95, textAlign: "right", color }}>
        {String(step).padStart(2, "0") + " / 06"}
      </Text>
    </Row>
  );
}

// A shipping pouch drawn entirely in PowerPoint geometry.
export function ReturnMailer({ id }: { id: string }) {
  return (
    <Box id={id} style={{ width: 392, height: 348, allowOverlap: true }}>
      {[ink, lemon, ink, cream].map((fill, i) => (
        <Shape
          key={i}
          id={id + "-layer-" + i}
          kind="roundRect"
          fill={fill}
          style={{
            position: "absolute",
            left: 36 - i * 12,
            top: 40 - i * 12,
            width: 350,
            height: 300,
            borderRadius: 24,
          }}
          stroke={ink}
          strokeWidth={4}
        />
      ))}
      <Shape
        id={id + "-zip"}
        kind="rect"
        fill={ink}
        style={{ position: "absolute", left: 1, top: 42, width: 348, height: 5 }}
      />
      <Shape
        id={id + "-pull"}
        kind="roundRect"
        fill={ink}
        style={{ position: "absolute", left: 24, top: 32, width: 48, height: 24, borderRadius: 12 }}
      />
      <Shape
        id={id + "-patch"}
        kind="ellipse"
        fill={pink}
        style={{ position: "absolute", left: 197, top: 70, width: 125, height: 125 }}
      />
      {[0, 1].map((i) => (
        <Shape
          key={i}
          id={id + "-chevron-" + i}
          kind="chevron"
          fill={ink}
          style={{ position: "absolute", left: 217 + i * 37, top: 105, width: 48, height: 55 }}
        />
      ))}
      {[5, 2, 8, 3, 4, 8, 2, 4, 7, 2, 4, 3, 7, 2].map((width, i, widths) => (
        <Shape
          key={i}
          id={id + "-bar-" + i}
          kind="rect"
          fill={ink}
          style={{
            position: "absolute",
            left: 30 + i * 4 + widths.slice(0, i).reduce((a, b) => a + b, 0),
            top: 223,
            width,
            height: 52,
          }}
        />
      ))}
      <Text
        id={id + "-brand"}
        role="heading"
        style={{
          position: "absolute",
          left: 180,
          top: 225,
          width: 140,
          height: 52,
          fontSize: 37,
          letterSpacing: -1.6,
          textAlign: "right",
          color: ink,
        }}
      >
        {company}
      </Text>
    </Box>
  );
}

export function TractionSlide({ id, values, months }: { id: string; values: number[]; months: string[] }) {
  assertContentBudget("TractionSlide", { itemCount: values.length }, { items: { min: 2, max: 8 } });
  if (values.length !== months.length || values.some((n) => !Number.isFinite(n) || n <= 0))
    throw new Error("Each month needs a positive shipment count.");
  const growth = values.at(-1)! / values[0]!;
  return (
    <Slide id={id} style={{ gap: 22 }}>
      <PitchFolio id={id + "-folio"} step={4} topic="PILOT SHIPMENTS" />
      <Text id={id + "-title"} role="title" style={display}>
        Monthly shipments at six shops
      </Text>
      <Row id={id + "-data"} style={{ height: 306, gap: 32, alignItems: "center" }}>
        <Column id={id + "-metric"} style={{ width: 302, gap: 12 }}>
          <Text id={id + "-growth"} role="display" style={{ ...display, fontSize: 106, letterSpacing: -5 }}>
            {growth.toFixed(1) + "×"}
          </Text>
          <Text
            id={id + "-summary"}
            role="body"
            style={copy}
          >{`From ${values[0]!.toLocaleString("en-US")} shipments in ${months[0]} to ${values.at(-1)!.toLocaleString("en-US")} in ${months.at(-1)} with the same six shops.`}</Text>
        </Column>
        <Chart
          id={id + "-chart"}
          kind="bar"
          categories={months}
          series={[{ name: "Shipments", values, color: ink }]}
          alt="Monthly shipments from the six pilot shops"
          style={{ width: 530, height: 300 }}
        />
      </Row>
    </Slide>
  );
}

type Allocation = { id: string; label: string; share: number };
export function FundingSlide({ id, amount, items }: { id: string; amount: string; items: Allocation[] }) {
  assertContentBudget(
    "FundingSlide",
    { title: amount, itemCount: items.length },
    { title: { maxCharacters: 10 }, items: { min: 3, max: 3 } },
  );
  if (
    items.some((item) => !Number.isInteger(item.share) || item.share <= 0) ||
    items.reduce((n, item) => n + item.share, 0) !== 100
  )
    throw new Error("Use positive whole percentages totaling 100.");
  return (
    <Slide id={id} background={ink} style={{ gap: 24 }}>
      <PitchFolio id={id + "-folio"} step={6} topic="SEED ROUND" color={pink} />
      <Text id={id + "-title"} role="title" style={{ ...display, fontSize: 64, color: cream }}>
        {amount + " for the next 18 months"}
      </Text>
      <Row id={id + "-bar"} style={{ height: 92 }}>
        {items.map((item, i) => (
          <Shape
            key={item.id}
            id={id + "-bar-" + item.id}
            kind="rect"
            fill={[pink, lemon, cream][i]!}
            style={{ width: (864 * item.share) / 100, height: 92 }}
          />
        ))}
      </Row>
      <Row id={id + "-key"} style={{ gap: 18 }}>
        {items.map((item, i) => (
          <Column key={item.id} id={id + "-" + item.id} style={{ width: 276, gap: 6 }}>
            <Text
              id={id + "-" + item.id + "-value"}
              role="heading"
              style={{ fontSize: 36, color: [pink, lemon, cream][i]! }}
            >
              {item.share + "%"}
            </Text>
            <Text id={id + "-" + item.id + "-name"} role="body" style={{ ...copy, color: cream, maxLines: 2 }}>
              {item.label}
            </Text>
          </Column>
        ))}
      </Row>
      <Text id={id + "-goal"} role="body" style={{ ...copy, color: cream }}>
        Our target is 30 shops on two daily collection routes by next summer.
      </Text>
    </Slide>
  );
}

export const deck = (
  <Deck id="venture" title={company + " — Seed pitch"} theme={ventureTheme} language="en-US" compatibility="portable">
    <Slide id="cover" background={pink} style={{ gap: 18 }}>
      <PitchFolio id="cover-folio" step={1} topic="SEED PITCH   /   SAMPLE COMPANY" />
      <Row id="cover-main" style={{ height: 380, gap: 20, alignItems: "center" }}>
        <Column id="cover-lockup" style={{ width: 452, gap: 24 }}>
          <Text id="cover-title" role="title" style={{ ...display, fontSize: 129, letterSpacing: -7, maxLines: 1 }}>
            {company}
          </Text>
          <Text id="cover-line" role="body" style={{ ...copy, fontSize: 32, lineHeight: 1.1, width: 386 }}>
            A shipping pouch with a return ticket.
          </Text>
        </Column>
        <ReturnMailer id="cover-mailer" />
      </Row>
    </Slide>
    <Slide id="problem" background={lemon} style={{ gap: 25 }}>
      <PitchFolio id="problem-folio" step={2} topic="THE PROBLEM" />
      <Text id="problem-title" role="title" style={display}>
        A new bag for every order.
      </Text>
      <Row id="problem-volume" style={{ alignItems: "center", height: 280, gap: 42 }}>
        <Column id="problem-number" style={{ width: 432, gap: 12 }}>
          <Text id="problem-total" role="display" style={{ ...display, fontSize: 104, letterSpacing: -5 }}>
            60,000
          </Text>
          <Text id="problem-context" role="body" style={copy}>
            Six local shops shipped 5,000 orders a month last year. Each mailer made one trip before it went in the bin.
          </Text>
        </Column>
        <Column id="problem-year" style={{ gap: 10, width: 390 }}>
          {Array.from({ length: 3 }, (_, r) => (
            <Row key={r} id={"problem-row-" + r} style={{ gap: 10 }}>
              {Array.from({ length: 4 }, (_, c) => (
                <Box
                  key={c}
                  id={`problem-month-${r * 4 + c}`}
                  style={{
                    width: 90,
                    height: 67,
                    backgroundColor: ink,
                    justifyContent: "center",
                    alignItems: "center",
                  }}
                >
                  <Shape
                    id={`problem-mark-${r * 4 + c}`}
                    kind="chevron"
                    fill={lemon}
                    style={{ width: 32, height: 32 }}
                  />
                </Box>
              ))}
            </Row>
          ))}
          <Text id="problem-key" role="caption" style={{ ...label, color: ink }}>
            ONE BLOCK PER MONTH
          </Text>
        </Column>
      </Row>
    </Slide>
    <Slide id="returns" background={ink} style={{ gap: 30 }}>
      <PitchFolio id="returns-folio" step={3} topic="HOW IT WORKS" color={pink} />
      <Text id="returns-title" role="title" style={{ ...display, color: cream }}>
        One pouch, back in circulation.
      </Text>
      <Row id="returns-steps" style={{ gap: 18, height: 280 }}>
        {(
          [
            ["ship", "01", "Pack", "The shop scans the pouch and seals the order.", pink],
            ["drop", "02", "Return", "The buyer folds it flat and drops it at a pickup box.", lemon],
            ["reuse", "03", "Repeat", "Our crew collects, checks and cleans it for another trip.", cream],
          ] as const
        ).map(([key, num, title, detail, fill]) => (
          <Column
            key={key}
            id={"returns-" + key}
            style={{ width: 276, height: 280, padding: 22, backgroundColor: fill, gap: 15 }}
          >
            <Text id={key + "-num"} role="display" style={{ ...display, fontSize: 68 }}>
              {num}
            </Text>
            <Text id={key + "-name"} role="heading" style={{ fontSize: 29 }}>
              {title}
            </Text>
            <Text id={key + "-detail"} role="body" style={{ ...copy, fontSize: 18 }}>
              {detail}
            </Text>
          </Column>
        ))}
      </Row>
    </Slide>
    <TractionSlide id="pilot" values={pilot} months={["Jan", "Feb", "Mar", "Apr", "May", "Jun"]} />
    <Slide id="margin" background={pink} style={{ gap: 24 }}>
      <PitchFolio id="margin-folio" step={5} topic="UNIT ECONOMICS" />
      <Text id="margin-title" role="title" style={display}>
        What stays after each trip?
      </Text>
      <Row id="margin-layout" style={{ height: 290, alignItems: "center", gap: 32 }}>
        <Column id="margin-result" style={{ width: 400, gap: 14 }}>
          <Text id="margin-value" role="display" style={{ ...display, fontSize: 116, letterSpacing: -5 }}>
            {money(unit.fee - unit.collection - unit.inspection - unit.pouch)}
          </Text>
          <Text id="margin-caption" role="body" style={copy}>
            Contribution per shipment before overhead and taxes.
          </Text>
        </Column>
        <Column id="margin-ledger" style={{ width: 432, gap: 12 }}>
          {Object.entries(unit).map(([id, amount], i) => (
            <Row
              key={id}
              id={"margin-" + id}
              style={{
                height: 52,
                alignItems: "center",
                justifyContent: "space-between",
                borderColor: ink,
                borderWidth: 1,
                padding: [0, 14],
              }}
            >
              <Text id={"margin-" + id + "-name"} role="body" style={{ fontSize: 18, width: 277 }}>
                {["Merchant fee", "Collection", "Cleaning and inspection", "Pouch cost per trip"][i]}
              </Text>
              <Text
                id={"margin-" + id + "-amount"}
                role="body"
                style={{ fontSize: 19, fontWeight: 700, width: 105, textAlign: "right" }}
              >
                {(i ? "−" : "") + money(amount)}
              </Text>
            </Row>
          ))}
        </Column>
      </Row>
    </Slide>
    <FundingSlide
      id="funding"
      amount="$1.2M"
      items={[
        { id: "fleet", label: "Mailers and pickup boxes", share: 50 },
        { id: "routes", label: "Collection routes", share: 30 },
        { id: "tools", label: "Tracking software", share: 20 },
      ]}
    />
  </Deck>
);
