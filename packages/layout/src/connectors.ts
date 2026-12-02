import {
  connectorSide,
  routeConnector,
  type ConnectorSide,
  type ConnectorPathCommand,
  type Frame,
  type LayoutNode,
  type LayoutSlide,
} from "@pptx-ui/core";

/**
 * Snap resolved connector geometry to a 0.001pt grid so every engine emits
 * identical output despite floating-point differences in frame math.
 */
type LayoutConnector = NonNullable<LayoutNode["connector"]>;

function snap(value: number): number {
  return Math.round(value * 1000) / 1000;
}

function snapCommand(command: ConnectorPathCommand): ConnectorPathCommand {
  switch (command.op) {
    case "move":
    case "line":
      return { op: command.op, x: snap(command.x), y: snap(command.y) };
    case "quad":
      return { op: "quad", cx: snap(command.cx), cy: snap(command.cy), x: snap(command.x), y: snap(command.y) };
    case "cubic":
      return {
        op: "cubic",
        c1x: snap(command.c1x),
        c1y: snap(command.c1y),
        c2x: snap(command.c2x),
        c2y: snap(command.c2y),
        x: snap(command.x),
        y: snap(command.y),
      };
  }
}

function collectFrames(nodes: readonly LayoutNode[], frames: Map<string, Frame>): void {
  for (const node of nodes) {
    frames.set(node.id, node.frame);
    collectFrames(node.children, frames);
  }
}

function collectConnectors(nodes: readonly LayoutNode[], into: LayoutConnector[]): void {
  for (const node of nodes) {
    if (node.connector && node.connector.x1 === undefined) into.push(node.connector);
    collectConnectors(node.children, into);
  }
}

/** Space between neighbouring connectors that share one side of a node. */
const PORT_SPACING = 14;

/**
 * Several connectors on the same side of a node would otherwise leave from
 * one point and run on top of each other for their first stub, which is
 * especially ugly when one is dashed. The connector whose other end lies
 * closest to the side's middle keeps it; the others step outward toward their
 * own targets, so the fan never crosses itself.
 */
function portOffsets(
  connectors: readonly LayoutConnector[],
  frames: ReadonlyMap<string, Frame>,
): Map<LayoutConnector, { from: number; to: number }> {
  interface Port {
    connector: LayoutConnector;
    end: "from" | "to";
    delta: number;
    side: ConnectorSide;
    frame: Frame;
  }
  const groups = new Map<string, Port[]>();
  for (const connector of connectors) {
    const from = frames.get(connector.fromNodeId);
    const to = frames.get(connector.toNodeId);
    if (!from || !to) continue;
    for (const [end, frame, other, point, nodeId] of [
      ["from", from, to, connector.fromPoint, connector.fromNodeId],
      ["to", to, from, connector.toPoint, connector.toNodeId],
    ] as const) {
      const side = connectorSide(frame, other, point, connector.routing);
      if (side === undefined) continue;
      const vertical = side === "left" || side === "right";
      const delta = vertical
        ? other.y + other.height / 2 - (frame.y + frame.height / 2)
        : other.x + other.width / 2 - (frame.x + frame.width / 2);
      const key = `${nodeId}|${side}`;
      groups.set(key, [...(groups.get(key) ?? []), { connector, end, delta, side, frame }]);
    }
  }
  const offsets = new Map<LayoutConnector, { from: number; to: number }>();
  for (const ports of groups.values()) {
    if (ports.length < 2) continue;
    const length =
      ports[0]!.side === "left" || ports[0]!.side === "right" ? ports[0]!.frame.height : ports[0]!.frame.width;
    const spacing = Math.min(PORT_SPACING, (length * 0.8) / ports.length);
    const ordered = [...ports].sort((a, b) => Math.abs(a.delta) - Math.abs(b.delta));
    let below = 0;
    let above = 0;
    ordered.forEach((port, index) => {
      const offset = index === 0 ? 0 : port.delta < 0 ? -spacing * ++above : spacing * ++below;
      const entry = offsets.get(port.connector) ?? { from: 0, to: 0 };
      entry[port.end] = offset;
      offsets.set(port.connector, entry);
    });
  }
  return offsets;
}

function resolveConnector(
  connector: LayoutConnector,
  frames: ReadonlyMap<string, Frame>,
  offset: { from: number; to: number } | undefined,
): void {
  const from = frames.get(connector.fromNodeId);
  const to = frames.get(connector.toNodeId);
  if (from === undefined || to === undefined) {
    // Unresolvable endpoint: mark and skip geometry; CONN002 surfaces downstream.
    connector.unresolved = true;
    return;
  }
  const route = routeConnector({
    from,
    to,
    fromPoint: connector.fromPoint,
    toPoint: connector.toPoint,
    routing: connector.routing,
    fromGap: connector.fromGap ?? 0,
    toGap: connector.toGap ?? 0,
    radius: connector.radius ?? 0,
    fromOffset: offset?.from ?? 0,
    toOffset: offset?.to ?? 0,
  });
  connector.x1 = snap(route.start.x);
  connector.y1 = snap(route.start.y);
  connector.x2 = snap(route.end.x);
  connector.y2 = snap(route.end.y);
  if (route.waypoints.length > 0)
    connector.waypoints = route.waypoints.map((point) => ({ x: snap(point.x), y: snap(point.y) }));
  connector.path = route.path.map(snapCommand);
  if (connector.label) connector.labelPoint = { x: snap(route.midpoint.x), y: snap(route.midpoint.y) };
}

/**
 * Resolve unresolved connector endpoint references into slide-absolute geometry.
 * Call after every frame on the slide has been computed. Endpoint ids are looked
 * up across the FULL slide tree (any nesting depth). Unresolvable endpoints set
 * `unresolved` on the payload and skip geometry — never a throw.
 *
 * Routing lives in core's `routeConnector`, shared with renderers: every
 * connector gets a drawable `path`, elbow routes keep their corner
 * `waypoints`, and labelled connectors get a `labelPoint` halfway along.
 * Connectors that share a side of a node get spread-out ports first.
 */
export function resolveSlideConnectors(slide: LayoutSlide): void {
  const frames = new Map<string, Frame>();
  collectFrames(slide.nodes, frames);
  const connectors: LayoutConnector[] = [];
  collectConnectors(slide.nodes, connectors);
  const offsets = portOffsets(connectors, frames);
  for (const connector of connectors) resolveConnector(connector, frames, offsets.get(connector));
}
