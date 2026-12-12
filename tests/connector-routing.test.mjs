import assert from "node:assert/strict";
import test from "node:test";
import {
  arrowHeadDimensions,
  arrowHeadShape,
  arrowHeadSize,
  arrowHeadSteps,
  connectorDashArray,
  connectorHead,
  connectorHeadTrim,
  facingSide,
  routeConnector,
  toDeckSpec,
  trimConnectorPath,
} from "@pptx-ui/core";
import { isStudioCompileRequest } from "pptx-ui/studio-protocol";
import { compilePresentation } from "pptx-ui";
import { Flowchart } from "pptx-ui/components";
import { Box, Connector, Deck, Slide } from "@pptx-ui/core/jsx";

const left = { x: 0, y: 100, width: 100, height: 60 };
const right = { x: 300, y: 100, width: 100, height: 60 };
const below = { x: 300, y: 300, width: 100, height: 60 };

test("center endpoints attach on the side that faces the other node", () => {
  assert.equal(facingSide(left, right), "right");
  assert.equal(facingSide(right, left), "left");
  assert.equal(facingSide({ x: 300, y: 0, width: 100, height: 60 }, below), "bottom");
});

test("each end stays `gap` points clear of its node", () => {
  const route = routeConnector({
    from: left,
    to: right,
    fromPoint: "center",
    toPoint: "center",
    routing: "straight",
    fromGap: 6,
    toGap: 10,
    radius: 8,
  });
  assert.deepEqual(route.start, { x: 106, y: 130 });
  assert.deepEqual(route.end, { x: 290, y: 130 });
});

test("elbow routes round their bends and stay orthogonal", () => {
  const route = routeConnector({
    from: left,
    to: below,
    fromPoint: "right",
    toPoint: "left",
    routing: "elbow",
    fromGap: 4,
    toGap: 4,
    radius: 8,
  });
  assert.equal(route.path[0].op, "move");
  assert.equal(route.path.filter((command) => command.op === "quad").length, 2, "two rounded corners");
  assert.equal(route.waypoints.length, 2);
  for (const point of route.waypoints) assert.ok(point.x === route.waypoints[0].x, "Z route bends on one vertical");
  const square = routeConnector({
    from: left,
    to: below,
    fromPoint: "right",
    toPoint: "left",
    routing: "elbow",
    fromGap: 4,
    toGap: 4,
    radius: 0,
  });
  assert.equal(square.path.filter((command) => command.op === "quad").length, 0, "radius 0 keeps square corners");
});

test("backward elbow routes step out of both sides instead of cutting through nodes", () => {
  const route = routeConnector({
    from: right,
    to: left,
    fromPoint: "right",
    toPoint: "left",
    routing: "elbow",
    fromGap: 0,
    toGap: 0,
    radius: 0,
  });
  assert.ok(
    route.waypoints.some((point) => point.x > right.x + right.width),
    "leaves the source's right side first",
  );
  assert.ok(
    route.waypoints.some((point) => point.x < left.x),
    "enters the target from its left side",
  );
});

test("curved routes leave and enter perpendicular to the sides", () => {
  const route = routeConnector({
    from: left,
    to: below,
    fromPoint: "right",
    toPoint: "top",
    routing: "curved",
    fromGap: 0,
    toGap: 0,
    radius: 0,
  });
  const curve = route.path[1];
  assert.equal(curve.op, "cubic");
  assert.equal(curve.c1y, route.start.y, "first control point is horizontal from the start");
  assert.equal(curve.c2x, route.end.x, "second control point is vertical above the end");
});

test("arrowheads follow PowerPoint's size steps with a 2pt base", () => {
  assert.equal(arrowHeadSize("sm", 1), 4);
  assert.equal(arrowHeadSize("md", 1), 6);
  assert.equal(arrowHeadSize("lg", 1.5), 10);
  assert.equal(arrowHeadSize("lg", 3), 15);
  const head = arrowHeadShape("triangle", { x: 100, y: 0 }, { x: 0, y: 0 }, 10);
  assert.deepEqual(head.points[0], { x: 100, y: 0 }, "the tip sits on the endpoint");
  assert.equal(arrowHeadShape("arrow", { x: 100, y: 0 }, { x: 0, y: 0 }, 10).closed, false, "open arrows are stroked");
  assert.equal(arrowHeadShape("none", { x: 0, y: 0 }, { x: 1, y: 0 }, 10), undefined);
  assert.deepEqual(
    arrowHeadSteps("arrow", "lg"),
    { width: "lg", length: "md" },
    "an open chevron is one step shorter than it is wide",
  );
  assert.deepEqual(arrowHeadSteps("triangle", "lg"), { width: "lg", length: "lg" });
  assert.deepEqual(arrowHeadDimensions("arrow", "lg", 2), { width: 10, length: 6 });
});

test("heads are drawn with round joins that land exactly on the endpoint", () => {
  const path = [
    { op: "move", x: 0, y: 0 },
    { op: "line", x: 100, y: 0 },
  ];
  const triangle = connectorHead("triangle", path, "end", "lg", 2);
  assert.equal(triangle.strokeWidth, 2);
  assert.deepEqual(
    triangle.points[0],
    { x: 99, y: 0 },
    "the tip is inset by half the stroke, so its rounded outline reaches x = 100",
  );
  const oval = connectorHead("oval", path, "begin", "lg", 2);
  assert.equal(oval.circle.cx, 0, "an oval is centred on the line end, as in PowerPoint");
  assert.equal(oval.circle.r + oval.strokeWidth / 2, 5, "its outer radius is half the head width");
  // The stroke stops inside a filled head and meets an open chevron at its tip.
  assert.equal(connectorHeadTrim("triangle", "lg", 2), 5);
  assert.equal(connectorHeadTrim("arrow", "lg", 2), 1);
  assert.equal(connectorHeadTrim("oval", "lg", 2), 0);
  const trimmed = trimConnectorPath(path, 0, 5);
  assert.deepEqual(trimmed.at(-1), { op: "line", x: 95, y: 0 });
  assert.deepEqual(path.at(-1), { op: "line", x: 100, y: 0 }, "trimming does not mutate the routed path");
  assert.deepEqual(connectorDashArray("dash", 2), [8, 8], "round caps add one width, so dashes show 5:3");
  assert.deepEqual(connectorDashArray("solid", 2), []);
});

test("Connector defaults: arrow at the end, large head, 4pt gap, rounded elbows", async () => {
  const deck = Deck({
    id: "arrows",
    children: Slide({
      id: "arrows-slide",
      style: { padding: 40, flexDirection: "row", gap: 120 },
      children: [
        Box({ id: "a", style: { width: 120, height: 60 } }),
        Box({ id: "b", style: { width: 120, height: 60 } }),
        Connector({ id: "a-to-b", from: { node: "a" }, to: { node: "b" } }),
      ],
    }),
  });
  const { deck: layout } = await compilePresentation(deck);
  const connector = layout.slides[0].nodes.find((node) => node.id === "a-to-b").connector;
  assert.equal(connector.endArrow, "arrow", "an open chevron, like Figma's default line end");
  assert.equal(connector.beginArrow, "none");
  assert.equal(connector.arrowSize, "lg");
  assert.equal(connector.width, 2);
  assert.equal(connector.radius, 10);
  const a = layout.slides[0].nodes.find((node) => node.id === "a").frame;
  assert.equal(connector.x1, a.x + a.width + 4, "starts 4pt clear of the source");
});

test("Studio protocol accepts the new connector options and rejects bad ones", () => {
  const request = (props) => {
    const spec = toDeckSpec(
      Deck({
        id: "protocol-arrows",
        children: Slide({
          id: "protocol-arrows-slide",
          children: [
            Box({ id: "x", style: { width: 40, height: 40 } }),
            Box({ id: "y", style: { width: 40, height: 40 } }),
            Connector({ id: "x-to-y", from: { node: "x" }, to: { node: "y", gap: 2 }, ...props }),
          ],
        }),
      }),
    );
    return { schemaVersion: 1, document: spec, target: "wide", sourceRevision: spec.provenance.revision, strict: true };
  };
  assert.equal(
    isStudioCompileRequest(request({ routing: "curved", endArrow: "stealth", arrowSize: "sm", gap: 6, radius: 0 })),
    true,
  );
  assert.equal(isStudioCompileRequest(request({ arrowSize: "xl" })), false);
  assert.equal(isStudioCompileRequest(request({ gap: -1 })), false);
});

test("Flowchart fans a branching decision out so its edges never share a stub", async () => {
  const deck = Deck({
    id: "fan",
    children: Slide({
      id: "fan-slide",
      children: Flowchart({
        id: "flow",
        width: 860,
        height: 300,
        nodes: [
          { id: "apply", label: "Apply" },
          { id: "check", label: "Eligible?", shape: "decision" },
          { id: "call", label: "Follow-up call" },
          { id: "score", label: "Panel scoring" },
          { id: "board", label: "Board" },
        ],
        edges: [
          { from: "apply", to: "check" },
          { from: "check", to: "call", label: "unclear", dashed: true },
          { from: "check", to: "score", label: "yes" },
          { from: "score", to: "board" },
        ],
      }),
    }),
  });
  const { deck: layout, diagnostics } = await compilePresentation(deck);
  assert.equal(diagnostics.filter((d) => d.severity === "error").length, 0);
  const edge = (n) => findNode(layout.slides[0].nodes, `flow--edge-${n}`).connector;
  const unclear = edge(2);
  const yes = edge(3);
  const starts = [`${unclear.x1},${unclear.y1}`, `${yes.x1},${yes.y1}`];
  assert.notEqual(starts[0], starts[1], "the two branches leave the decision from different points");
  assert.notEqual(unclear.fromPoint, yes.fromPoint, "only the main (solid) branch keeps the forward face");
  assert.equal(yes.fromPoint, "center", "the solid branch keeps the automatic forward side");
});

function findNode(nodes, id) {
  for (const node of nodes) {
    if (node.id === id) return node;
    const found = findNode(node.children ?? [], id);
    if (found) return found;
  }
  return undefined;
}

test("connectors sharing a side of a node get their own ports instead of one shared stub", async () => {
  const box = (id, left, top) => Box({ id, style: { position: "absolute", left, top, width: 120, height: 60 } });
  const deck = Deck({
    id: "ports",
    children: Slide({
      id: "ports-slide",
      style: { padding: 0 },
      children: [
        box("hub", 40, 200),
        box("up", 400, 60),
        box("level", 400, 200),
        box("down", 400, 340),
        Connector({
          id: "to-up",
          from: { node: "hub", point: "right" },
          to: { node: "up", point: "left" },
          routing: "elbow",
          dash: "dash",
        }),
        Connector({
          id: "to-level",
          from: { node: "hub", point: "right" },
          to: { node: "level", point: "left" },
          routing: "elbow",
        }),
        Connector({
          id: "to-down",
          from: { node: "hub", point: "right" },
          to: { node: "down", point: "left" },
          routing: "curved",
        }),
        Connector({ id: "straight-a", from: { node: "hub" }, to: { node: "up" } }),
      ],
    }),
  });
  const { deck: layout } = await compilePresentation(deck);
  const c = (id) => findNode(layout.slides[0].nodes, id).connector;
  assert.equal(c("to-level").y1, 230, "the connector most in line keeps the middle of the side");
  assert.equal(c("to-up").y1, 216, "a target above steps its port up");
  assert.equal(c("to-down").y1, 244, "a target below steps its port down");
  assert.equal(c("to-level").path.length, 2, "the in-line connector stays a straight run, with no jog");
  assert.equal(c("straight-a").y1 !== undefined, true, "straight centre connectors are left alone");
});
