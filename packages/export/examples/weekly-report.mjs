import { Deck, Slide, Table, Text, renderToPptx } from "@pptx-ui/export";

// In an application, load the selected week's counts from your report database.
const reports = new Map([
  [
    "2026-W46",
    {
      ending: "15 November",
      branches: [
        ["Hill", 320],
        ["Market", 180],
      ],
    },
  ],
  [
    "2026-W47",
    {
      ending: "22 November",
      branches: [
        ["Hill", 360],
        ["Market", 250],
      ],
    },
  ],
]);

export function weeklyDeck({ ending, branches }) {
  const total = branches.reduce((sum, [, visits]) => sum + visits, 0);
  return Deck({
    id: "library",
    title: "Weekly library visits",
    layout: "wide",
    children: Slide({
      id: "attendance",
      style: { padding: 48, gap: 20 },
      children: [
        Text({ id: "date", role: "body", children: `Library visits · Week ending ${ending}` }),
        Text({ id: "total", role: "title", children: `${total} visits across ${branches.length} branches` }),
        Table({
          id: "branch-counts",
          header: true,
          fontSize: 20,
          style: { height: 160 },
          columns: [{ header: "Branch" }, { header: "Visits", align: "right" }],
          rows: branches.map(([name, visits]) => [name, String(visits)]),
        }),
      ],
    }),
  });
}

export async function GET(request) {
  const week = new URL(request.url).searchParams.get("week");
  const report = reports.get(week);
  if (!report) return new Response("Unknown report week", { status: 404 });

  const { bytes, mediaType } = await renderToPptx(weeklyDeck(report));
  return new Response(bytes, {
    headers: {
      "Content-Type": mediaType,
      "Content-Disposition": `attachment; filename="library-${week}.pptx"`,
    },
  });
}
