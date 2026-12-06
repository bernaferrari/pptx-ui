/** @jsxImportSource @pptx-ui/core */
import type { RawElement } from "@pptx-ui/core";
import { token } from "@pptx-ui/core";
import { Chart, Column, Deck, Row, Slide, Table, Text } from "@pptx-ui/core/jsx";
import { Badge, Card, CardContent, CardDescription, CardFooter, CardHeader, CardTitle } from "pptx-ui/components";
import { zincTheme } from "../../themes/zinc.ts";

const stats = [
  { id: "sales", label: "Sales", value: "$4.58M", change: "+5.2%", tone: "success" },
  { id: "basket", label: "Average basket", value: "$40.60", change: "+2.1%", tone: "success" },
  { id: "waste", label: "Food waste", value: "2.5%", change: "−0.4 pt", tone: "success" },
] as const;

export const deck = (
  <Deck
    id="data-deck"
    title="Northfield Co-op — Q3 store review"
    subject="Quarterly sales, waste and order mix for the five Northfield Co-op stores."
    author="Finance committee"
    company="Northfield Co-op"
    language="en-US"
    compatibility="portable"
    theme={zincTheme}
    layout="wide"
  >
    <Slide id="data-deck--table" title="Store results" style={{ padding: 44, gap: 20 }}>
      <Column id="data-deck--table--header" style={{ gap: 6 }}>
        <Text id="data-deck--table--title" role="title" style={{ fontSize: 28, letterSpacing: -0.6, maxLines: 1 }}>
          Mill Street grew fastest and wasted least
        </Text>
        <Text
          id="data-deck--table--description"
          role="body"
          style={{ fontSize: 14, color: token("colors.mutedForeground"), maxLines: 1 }}
        >
          Q3 results for all five stores, compared with Q2.
        </Text>
      </Column>

      <Row id="data-deck--table--stats" style={{ gap: 16 }}>
        {stats.map((stat) => (
          <Card id={`data-deck--stat-${stat.id}`} style={{ flexGrow: 1, flexBasis: 0, padding: [16, 20], gap: 6 }}>
            <Text
              id={`data-deck--stat-${stat.id}--label`}
              role="body"
              style={{ fontSize: 13, color: token("colors.mutedForeground"), maxLines: 1 }}
            >
              {stat.label}
            </Text>
            <Row
              id={`data-deck--stat-${stat.id}--row`}
              style={{ alignItems: "center", justifyContent: "space-between" }}
            >
              <Text
                id={`data-deck--stat-${stat.id}--value`}
                role="display"
                style={{ fontSize: 28, minFontSize: 22, letterSpacing: -0.8, maxLines: 1 }}
              >
                {stat.value}
              </Text>
              <Badge id={`data-deck--stat-${stat.id}--change`} variant="outline">
                {stat.change}
              </Badge>
            </Row>
          </Card>
        ))}
      </Row>

      <Card id="data-deck--table--card" style={{ padding: [6, 8], gap: 0 }}>
        <Table
          id="data-deck--table--telemetry"
          header
          striped={false}
          fontSize={13}
          columns={[
            { header: "Store", width: 3 },
            { header: "Sales ($k)", width: 2, align: "right" },
            { header: "Avg. basket ($)", width: 2, align: "right" },
            { header: "Food waste (%)", width: 2, align: "right" },
            { header: "vs Q2", width: 1.4, align: "right" },
          ]}
          rows={[
            ["Harbor Road", "1,412", "38.20", "3.2", { text: "flat", color: "71717A" }],
            ["Elm Park", "1,208", "41.75", "2.4", { text: "+4%", color: "15803D", bold: true }],
            ["Depot Lane", "512", "36.90", "2.9", { text: "−2%", color: "B91C1C", bold: true }],
            ["Ridge Road", "488", "39.40", "2.7", { text: "+1%", color: "15803D", bold: true }],
            [
              { text: "Mill Street", bold: true },
              "964",
              "44.10",
              { text: "1.6", bold: true },
              { text: "+11%", color: "15803D", bold: true },
            ],
          ]}
        />
      </Card>
      <Text
        id="data-deck--table--footnote"
        role="caption"
        style={{ fontSize: 11, color: token("colors.mutedForeground") }}
      >
        Sales exclude the wholesale contract with the school district. Waste is measured by weight.
      </Text>
    </Slide>

    <Slide id="data-deck--charts" title="Sales and orders" style={{ padding: 44, gap: 20 }}>
      <Column id="data-deck--charts--header" style={{ gap: 6 }}>
        <Text id="data-deck--charts--title" role="title" style={{ fontSize: 28, letterSpacing: -0.6, maxLines: 1 }}>
          Online orders now make up a fifth of sales
        </Text>
        <Text
          id="data-deck--charts--description"
          role="body"
          style={{ fontSize: 14, color: token("colors.mutedForeground"), maxLines: 1 }}
        >
          Weekly sales and monthly online orders, July to October.
        </Text>
      </Column>

      <Row id="data-deck--charts--grid" style={{ flexGrow: 1, gap: 16 }}>
        <Card id="data-deck--charts--sales-card" style={{ flexGrow: 1.2, flexBasis: 0 }}>
          <CardHeader id="data-deck--charts--sales-header">
            <CardTitle id="data-deck--charts--sales-title">Weekly sales by channel</CardTitle>
            <CardDescription id="data-deck--charts--sales-description">
              Thousands of dollars, last six weeks
            </CardDescription>
          </CardHeader>
          <CardContent id="data-deck--charts--sales-content">
            <Chart
              id="data-deck--charts--area-compile-time"
              kind="area"
              stacked
              categories={["W1", "W2", "W3", "W4", "W5", "W6"]}
              series={[
                { name: "In store", values: [212, 220, 205, 231, 226, 240] },
                { name: "Online", values: [38, 41, 47, 52, 55, 61] },
              ]}
              showLegend
              legendPos="b"
              style={{ flexGrow: 1 }}
            />
          </CardContent>
          <CardFooter id="data-deck--charts--sales-footer">
            <Badge id="data-deck--charts--sales-trend" variant="secondary">
              Online +61%
            </Badge>
            <Text
              id="data-deck--charts--sales-note"
              role="caption"
              style={{ fontSize: 12, color: token("colors.mutedForeground"), maxLines: 1 }}
            >
              since W1, while in-store sales held steady
            </Text>
          </CardFooter>
        </Card>

        <Card id="data-deck--charts--orders-card" style={{ flexGrow: 1, flexBasis: 0 }}>
          <CardHeader id="data-deck--charts--orders-header">
            <CardTitle id="data-deck--charts--orders-title">Online orders by fulfilment</CardTitle>
            <CardDescription id="data-deck--charts--orders-description">Orders per month</CardDescription>
          </CardHeader>
          <CardContent id="data-deck--charts--orders-content">
            <Chart
              id="data-deck--charts--stacked-throughput"
              kind="bar"
              stacked
              categories={["Jul", "Aug", "Sep", "Oct"]}
              series={[
                { name: "Pickup", values: [420, 460, 510, 560] },
                { name: "Delivery", values: [180, 220, 260, 310] },
                { name: "Locker", values: [40, 60, 95, 120] },
              ]}
              showLegend
              legendPos="b"
              style={{ flexGrow: 1 }}
            />
          </CardContent>
          <CardFooter id="data-deck--charts--orders-footer">
            <Badge id="data-deck--charts--orders-trend" variant="secondary">
              Lockers ×3
            </Badge>
            <Text
              id="data-deck--charts--orders-note"
              role="caption"
              style={{ fontSize: 12, color: token("colors.mutedForeground"), maxLines: 1 }}
            >
              the fastest-growing option
            </Text>
          </CardFooter>
        </Card>
      </Row>
    </Slide>
  </Deck>
) as RawElement;
