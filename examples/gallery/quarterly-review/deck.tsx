/** @jsxImportSource @pptx-ui/core */
import type { RawElement } from "@pptx-ui/core";
import { Chart, Deck, Image, Slide, Table, Text } from "@pptx-ui/core/jsx";

export interface Review {
  company: string;
  period: string;
  accent: string;
  logo?: string;
  regions: { region: string; prior: number; current: number }[];
}

export const sample: Review = {
  company: "Juniper Supply",
  period: "Q3 2026",
  accent: "#176859",
  regions: [
    { region: "Pacific", prior: 420, current: 510 },
    { region: "Mountain", prior: 280, current: 315 },
    { region: "Atlantic", prior: 390, current: 375 },
  ],
};

export function buildReview(input: Review, compatibility: "portable" | "native" = "portable"): RawElement {
  const { company, period, regions } = input;
  if (!regions.length) throw new Error("Add at least one region.");
  const accent = input.accent.replace(/^#/u, "");
  const total = regions.reduce((sum, r) => sum + r.current, 0);
  const prior = regions.reduce((sum, r) => sum + r.prior, 0);
  const ranked = [...regions].sort((a, b) => b.current - b.prior - (a.current - a.prior));
  const top = ranked[0]!;
  const low = ranked[ranked.length - 1]!;
  const money = (value: number) => new Intl.NumberFormat("en-US", { maximumFractionDigits: 2 }).format(value);
  const change = (value: number) => (value > 0 ? "+" : "") + money(value);
  const page = { padding: 48, gap: 16 };
  const cover = "132D29";
  const chartRows = [...regions].sort((a, b) => b.current - a.current).slice(0, 5);
  return (
    <Deck id="quarterly-review" title={company + " quarterly review"} company={company} compatibility={compatibility}>
      <Slide id="overview" title="Quarterly revenue" background={cover} style={{ ...page, justifyContent: "center" }}>
        {input.logo && (
          <Image
            id="company-logo"
            alt={company + " logo"}
            src={input.logo}
            fit="contain"
            style={{ width: 100, height: 48 }}
          />
        )}
        <Text id="period" role="label" style={{ color: "C8E4C8", fontSize: 15 }}>
          {period} · QUARTERLY REVIEW
        </Text>
        <Text id="company" role="title" style={{ color: "FFFFFF", fontSize: 44 }}>
          {company}
        </Text>
        <Text id="total" role="display" style={{ color: "FFFFFF", fontSize: 60 }}>
          ${money(total)}k
        </Text>
        <Text id="comparison" role="body" style={{ color: "DAE8DE", fontSize: 20 }}>
          Revenue across {regions.length} regions · {change(total - prior)}k versus last quarter
        </Text>
      </Slide>
      <Slide id="distribution" title="Regional comparison" style={page}>
        <Text id="chart-period" role="label" style={{ color: accent }}>
          {period} / SALES
        </Text>
        <Text id="chart-title" role="title">
          Revenue by region
        </Text>
        <Text id="chart-unit" role="body">
          {regions.length > 5 ? "Five largest regions by current revenue" : "All regions"} · USD thousands
        </Text>
        <Chart
          id="regional-chart"
          kind="bar"
          categories={chartRows.map((r) => r.region)}
          showLegend
          legendPos="b"
          series={[
            { name: "Previous quarter", values: chartRows.map((r) => r.prior), color: "A6ABA6" },
            { name: "Current quarter", values: chartRows.map((r) => r.current), color: accent },
          ]}
          style={{ height: 265 }}
        />
      </Slide>
      {Array.from({ length: Math.ceil(regions.length / 7) }, (_, index) => (
        <Slide id={`detail-${index + 1}`} title="Regional ledger" style={page}>
          <Text id={`ledger-label-${index}`} role="label" style={{ color: accent }}>
            {period} / FINANCE
          </Text>
          <Text id={`ledger-title-${index}`} role="title">
            Regional ledger · {index + 1}
          </Text>
          <Table
            id={`ledger-${index}`}
            header
            fontSize={15}
            columns={[
              { header: "Region", width: 4 },
              { header: "Prior ($k)", width: 2, align: "right" },
              { header: "Current ($k)", width: 2, align: "right" },
              { header: "Change ($k)", width: 2, align: "right" },
            ]}
            rows={regions
              .slice(index * 7, index * 7 + 7)
              .map((r) => [r.region, money(r.prior), money(r.current), change(r.current - r.prior)])}
          />
        </Slide>
      ))}
      <Slide
        id="discussion"
        title="Discussion"
        style={{ ...page, justifyContent: "center" }}
        reveals={[["largest-change"], ["next-action"]]}
      >
        <Text id="discussion-label" role="label" style={{ color: accent }}>
          ACCOUNT REVIEW / DISCUSSION
        </Text>
        <Text id="discussion-title" role="title">
          Where should we focus next quarter?
        </Text>
        <Text id="largest-change" role="body" style={{ fontSize: 24 }}>
          Largest change: {top.region} ({change(top.current - top.prior)}k).
        </Text>
        <Text id="next-action" role="body" style={{ fontSize: 24 }}>
          Review {low.region} with the account owner and agree on one action.
        </Text>
      </Slide>
    </Deck>
  ) as RawElement;
}

export const deck = buildReview(sample);
