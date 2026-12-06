// GROUP + CONNECTOR + richer charts: differential layout fixtures (static vs yoga)
// plus real .pptx emission verified at the XML level. Run via `npm test`.
// into a real .pptx; verifies slide XML contains connector line shapes and new
// chart parts. Run: node tests/smoke-group-connector-pptx.mjs
import { mkdtemp, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { execFileSync } from "node:child_process";
import assert from "node:assert/strict";
import { compile } from "@pptx-ui/core";
import { Box, Chart, Connector, Deck, Group, Slide, Text } from "@pptx-ui/core/jsx";
import { StaticLayoutEngine, YogaLayoutEngine } from "pptx-ui/layout";
import { renderPresentation } from "pptx-ui/node";
import { HeuristicTextMeasurer } from "pptx-ui/text";

const deck = Deck({
  id: "smoke-deck",
  layout: { width: 640, height: 360 },
  children: [
    Slide({
      style: { padding: 0 },
      children: [
        Group({
          id: "grp",
          style: { width: 200, height: 120, padding: 10, gap: 8, flexDirection: "column" },
          children: [
            Text({ id: "g-title", style: { width: 180, height: 24 }, children: "Inside group" }),
            Box({ id: "g-box", style: { width: 60, height: 30 } }),
          ],
        }),
        Box({ id: "target-a", style: { position: "absolute", left: 400, top: 40, width: 80, height: 50 } }),
        Box({ id: "target-b", style: { position: "absolute", left: 500, top: 220, width: 80, height: 50 } }),
        Connector({
          id: "conn-straight",
          from: { node: "target-a" },
          to: { node: "target-b" },
          color: "#FF0000",
          width: 2,
          endArrow: "triangle",
          label: "flows",
        }),
        Connector({
          id: "conn-elbow",
          from: { node: "grp" },
          to: { node: "target-a" },
          routing: "elbow",
          dash: "dot",
          beginArrow: "oval",
        }),
        // Endpoint exists on slide 2 but not this slide => layout-time CONN002 skip.
        Connector({ id: "conn-bad", from: { node: "c-line" }, to: { node: "target-b" } }),
      ],
    }),
    Slide({
      id: "s2",
      style: { padding: 0 },
      children: [
        Chart({
          id: "c-area",
          kind: "area",
          stacked: true,
          categories: ["Q1", "Q2"],
          series: [
            { name: "A", values: [1, 2] },
            { name: "B", values: [3, 4] },
          ],
        }),
        Chart({ id: "c-doughnut", kind: "doughnut", categories: ["x", "y"], series: [{ name: "D", values: [5, 6] }] }),
        Chart({
          id: "c-scatter",
          kind: "scatter",
          categories: ["p1", "p2", "p3"],
          xs: [1, 2, 3],
          series: [{ name: "S1", values: [2, 4, 6] }],
        }),
        Chart({
          id: "c-bar",
          kind: "bar",
          stacked: true,
          categories: ["a", "b"],
          series: [{ name: "B1", values: [7, 8] }],
        }),
        Chart({ id: "c-line", kind: "line", categories: ["m", "n"], series: [{ name: "L", values: [9, 1] }] }),
      ],
    }),
  ],
});

const measurer = new HeuristicTextMeasurer();
const outDir = await mkdtemp(join(tmpdir(), "pptx-smoke-"));

for (const engine of [new StaticLayoutEngine(), await YogaLayoutEngine.create()]) {
  const result = compile(deck, { layoutEngine: engine, textMeasurer: measurer });

  // Layout-level checks
  const s1 = result.deck.slides[0];
  const byId = (nodes, id) => {
    for (const node of nodes) {
      if (node.id === id) return node;
      const hit = byId(node.children, id);
      if (hit) return hit;
    }
    return undefined;
  };
  const grp = byId(s1.nodes, "grp");
  assert.ok(grp, `${engine.name}: group laid out`);
  assert.equal(grp.type, "group");
  assert.ok(grp.children.length >= 2, `${engine.name}: group children nested`);
  const straight = byId(s1.nodes, "conn-straight");
  assert.ok(
    straight.connector.x1 !== undefined && straight.connector.x2 !== undefined,
    `${engine.name}: straight resolved`,
  );
  const elbow = byId(s1.nodes, "conn-elbow");
  assert.ok((elbow.connector.waypoints?.length ?? 0) >= 1, `${engine.name}: elbow has bend waypoints`);
  assert.equal(elbow.connector.path?.[0]?.op, "move", `${engine.name}: elbow has a drawable path`);
  assert.ok(
    elbow.connector.path.some((command) => command.op === "quad"),
    `${engine.name}: elbow bends are rounded`,
  );
  const bad = byId(s1.nodes, "conn-bad");
  assert.equal(bad.connector.unresolved, true, `${engine.name}: unknown endpoint marked unresolved`);
  assert.ok(
    result.diagnostics.some((d) => d.code === "CONN002" && d.nodeId === bad.id),
    `${engine.name}: CONN002 emitted`,
  );

  // Determinism: same engine twice => identical JSON
  const again = compile(deck, { layoutEngine: engine, textMeasurer: measurer });
  assert.equal(JSON.stringify(result.deck), JSON.stringify(again.deck), `${engine.name}: deterministic`);

  // Render to real .pptx and inspect the XML parts
  const pptxPath = join(outDir, `${engine.name}.pptx`);
  await renderPresentation(deck, { outputPath: pptxPath, layout: engine, text: measurer });
  const zip = execFileSync("unzip", ["-Z1", pptxPath]).toString().split("\n");
  const chartParts = zip.filter((name) => /ppt\/charts\/chart\d+\.xml/.test(name));
  assert.ok(chartParts.length >= 5, `${engine.name}: expected >=5 chart parts, got ${chartParts.length}`);
  let allXml = "";
  for (const part of chartParts) {
    allXml += await execFileSync("unzip", ["-p", pptxPath, part.trim()]).toString();
  }
  assert.ok(allXml.includes("<c:areaChart>"), `${engine.name}: area chart XML`);
  assert.ok(allXml.includes("<c:doughnutChart>"), `${engine.name}: doughnut chart XML`);
  assert.ok(allXml.includes("<c:scatterChart>"), `${engine.name}: scatter chart XML`);
  assert.ok(allXml.includes('val="stacked"'), `${engine.name}: stacked grouping present`);
  assert.ok(allXml.includes("<c:xVal>") && allXml.includes("<c:yVal>"), `${engine.name}: scatter XY pairs`);

  const slide1Xml = await execFileSync("unzip", ["-p", pptxPath, "ppt/slides/slide1.xml"]).toString();
  assert.ok(slide1Xml.includes('prst="line"'), `${engine.name}: connector line shape emitted`);
  assert.ok(
    /name="conn-elbow"[^]*?<a:custGeom>[^]*?<a:quadBezTo>/u.test(slide1Xml),
    `${engine.name}: elbow is one custom-geometry shape with rounded bends`,
  );
  assert.ok(
    slide1Xml.includes('<a:tailEnd type="arrow" w="lg" len="med"/>'),
    `${engine.name}: the default head is a large open chevron, one step shorter than wide`,
  );
  assert.ok(slide1Xml.includes("flows"), `${engine.name}: connector label present`);
  assert.ok(!slide1Xml.includes("conn-bad"), `${engine.name}: unresolved connector skipped silently`);

  console.log(`${engine.name}: OK (${chartParts.length} chart parts, connectors + labels verified in XML)`);
}

await rm(outDir, { recursive: true, force: true });
console.log("SMOKE PASS");
