/** @jsxImportSource @pptx-ui/core */
import { graphlib, layout as dagreLayout } from "@dagrejs/dagre";
import { token, type BaseStyle, type ColorValue, type ConnectorRouting, type RawElement } from "@pptx-ui/core";
import { Box, Connector, Shape, Text } from "@pptx-ui/core/jsx";

export type FlowchartTone = "neutral" | "primary" | "accent" | "info" | "warning" | "danger";

export interface FlowchartNode {
  /** Stable segment, unique within the chart. The node's id is `<chart id>--<id>`. */
  id: string;
  label: string;
  /** One short line under the label. */
  detail?: string;
  tone?: FlowchartTone;
  /** `box` (default), `pill` for start and end points, `decision` for a diamond. */
  shape?: "box" | "pill" | "decision";
}

export interface FlowchartEdge {
  from: string;
  to: string;
  label?: string;
  /** Draw a dashed line, for optional or exceptional paths. */
  dashed?: boolean;
  /** Overrides the chart's `routing` for this edge. */
  routing?: ConnectorRouting;
}

export interface FlowchartProps {
  id: string;
  nodes: readonly FlowchartNode[];
  edges: readonly FlowchartEdge[];
  /** Flow left to right (default) or top to bottom. */
  direction?: "right" | "down";
  /** Width of the area the chart may use. Defaults to a wide slide's content width. */
  width?: number;
  /** Height of the area the chart may use. */
  height?: number;
  /** Node size before any fitting. Defaults to 150 × 54, or 150 × 70 when a node has a detail line. */
  nodeWidth?: number;
  nodeHeight?: number;
  /** Space between nodes in the same rank. */
  gap?: number;
  /** Space between ranks. Widened automatically to fit edge labels. */
  rankGap?: number;
  /** How edges are drawn: `elbow` (default, rounded right angles), `curved` or `straight`. */
  routing?: ConnectorRouting;
  style?: BaseStyle;
}

const SEGMENT = /^[A-Za-z0-9][A-Za-z0-9_-]*$/u;

function toneColors(tone: FlowchartTone): { stroke: ColorValue; ink: ColorValue; fill: ColorValue } {
  switch (tone) {
    case "primary":
      return { stroke: token("colors.primary"), ink: token("colors.primaryInk"), fill: token("colors.card") };
    case "accent":
      return { stroke: token("colors.accent"), ink: token("colors.accentInk"), fill: token("colors.card") };
    case "info":
      return { stroke: token("colors.info"), ink: token("colors.infoInk"), fill: token("colors.card") };
    case "warning":
      return { stroke: token("colors.warning"), ink: token("colors.warningInk"), fill: token("colors.card") };
    case "danger":
      return { stroke: token("colors.destructive"), ink: token("colors.destructiveInk"), fill: token("colors.card") };
    case "neutral":
    default:
      return { stroke: token("colors.border"), ink: token("colors.foreground"), fill: token("colors.card") };
  }
}

/**
 * A process diagram laid out automatically. Nodes become native shapes with
 * editable text; edges become connectors attached to them. The graph is laid
 * out with dagre, then scaled down (never up) to fit `width` × `height`.
 */
export function Flowchart({
  id,
  nodes,
  edges,
  direction = "right",
  width = 872,
  height = 340,
  nodeWidth = 150,
  nodeHeight,
  gap = 28,
  rankGap = 64,
  routing = "elbow",
  style,
}: FlowchartProps): RawElement {
  const known = new Set<string>();
  for (const node of nodes) {
    if (!SEGMENT.test(node.id))
      throw new Error(
        `Flowchart ${id}: node id must use letters, numbers, "_" or "-"; received ${JSON.stringify(node.id)}.`,
      );
    if (known.has(node.id)) throw new Error(`Flowchart ${id}: duplicate node id ${JSON.stringify(node.id)}.`);
    known.add(node.id);
  }
  for (const edge of edges) {
    for (const end of [edge.from, edge.to]) {
      if (!known.has(end))
        throw new Error(
          `Flowchart ${id}: edge ${edge.from} → ${edge.to} names an unknown node ${JSON.stringify(end)}.`,
        );
    }
  }

  const horizontal = direction === "right";
  const baseHeight = nodeHeight ?? (nodes.some((node) => node.detail) ? 70 : 54);

  const graph = new graphlib.Graph();
  graph.setGraph({ rankdir: horizontal ? "LR" : "TB", nodesep: gap, ranksep: rankGap, marginx: 0, marginy: 0 });
  graph.setDefaultEdgeLabel(() => ({}));
  for (const node of nodes) {
    const decision = node.shape === "decision";
    graph.setNode(node.id, {
      width: decision ? nodeWidth * 1.05 : nodeWidth,
      height: decision ? baseHeight * 1.35 : baseHeight,
    });
  }
  // Labelled edges reserve room for their pill (plus the arrowhead) in the
  // rank they cross, so only those gaps widen.
  for (const edge of edges) {
    graph.setEdge(
      edge.from,
      edge.to,
      edge.label ? { width: edge.label.length * 5.6 + 16 + 24, height: 18 + 12, labelpos: "c" } : {},
    );
  }
  dagreLayout(graph);

  const box = graph.graph();
  const graphWidth = Math.max(1, box.width ?? 1);
  const graphHeight = Math.max(1, box.height ?? 1);
  const scale = Math.min(1, width / graphWidth, height / graphHeight);
  const offsetX = (width - graphWidth * scale) / 2;
  const offsetY = (height - graphHeight * scale) / 2;
  const frame = (nodeId: string) => {
    const laid = graph.node(nodeId);
    const w = laid.width * scale;
    const h = laid.height * scale;
    return {
      left: offsetX + laid.x * scale - w / 2,
      top: offsetY + laid.y * scale - h / 2,
      width: w,
      height: h,
      cx: laid.x,
      cy: laid.y,
    };
  };
  // Text shrinks with the chart but never below the lint floor for its role.
  const labelSize = Math.max(11, Math.round(14 * scale));
  const detailSize = Math.max(9, Math.round(11 * scale));

  const shapes = nodes.map((node) => {
    const f = frame(node.id);
    const colors = toneColors(node.tone ?? "neutral");
    const nodeId = `${id}--${node.id}`;
    const position = { position: "absolute" as const, left: f.left, top: f.top, width: f.width, height: f.height };
    const text = (
      <Box
        style={{
          width: "100%",
          height: "100%",
          padding: [6, 12],
          gap: 3,
          justifyContent: "center",
          alignItems: "center",
        }}
      >
        <Text
          id={`${nodeId}--label`}
          role="body"
          style={{
            width: "100%",
            color: colors.ink,
            fontSize: labelSize,
            fontWeight: 700,
            minFontSize: 11,
            textAlign: "center",
            maxLines: 2,
            overflow: "shrink",
            lineHeight: 1.15,
          }}
        >
          {node.label}
        </Text>
        {node.detail ? (
          <Text
            id={`${nodeId}--detail`}
            role="caption"
            style={{
              width: "100%",
              fontSize: detailSize,
              minFontSize: 8,
              textAlign: "center",
              maxLines: 2,
              overflow: "shrink",
            }}
          >
            {node.detail}
          </Text>
        ) : null}
      </Box>
    );
    if (node.shape === "decision") {
      return (
        <Box id={nodeId} style={{ ...position, allowOverlap: true }}>
          <Shape
            id={`${nodeId}--shape`}
            kind="diamond"
            fill={colors.fill}
            stroke={colors.stroke}
            strokeWidth={1.25}
            style={{ position: "absolute", left: 0, top: 0, width: f.width, height: f.height }}
          />
          <Box
            style={{
              position: "absolute",
              left: f.width * 0.14,
              top: f.height * 0.2,
              width: f.width * 0.72,
              height: f.height * 0.6,
            }}
          >
            {text}
          </Box>
        </Box>
      );
    }
    return (
      <Box
        id={nodeId}
        style={{
          ...position,
          backgroundColor: colors.fill,
          borderColor: colors.stroke,
          borderWidth: node.tone && node.tone !== "neutral" ? 1.5 : 1,
          borderRadius: node.shape === "pill" ? token("radii.full") : token("radii.md"),
          shadow: token("shadows.sm"),
        }}
      >
        {text}
      </Box>
    );
  });

  // Endpoints use automatic sides: each edge leaves the face of its node that
  // looks at the other node. When one node branches, though, its edges would
  // share that face and run on top of each other for the first stub. So the
  // main branch keeps the forward face and the rest fan out the way a
  // hand-drawn flowchart does: a target above (or, flowing down, to the left)
  // leaves from the top (left) vertex, one below (right) from the bottom (right).
  const outgoing = new Map<string, FlowchartEdge[]>();
  for (const edge of edges) outgoing.set(edge.from, [...(outgoing.get(edge.from) ?? []), edge]);
  const fanSides = new Map<
    FlowchartEdge,
    { from: "top" | "bottom" | "left" | "right"; to: "top" | "bottom" | "left" | "right" }
  >();
  for (const [source, branches] of outgoing) {
    if (branches.length < 2) continue;
    const origin = graph.node(source);
    // The branch nearest the flow axis is the main path: it keeps the forward
    // face (a solid edge wins a tie over a dashed one). The others fan out.
    const offAxis = (edge: FlowchartEdge) => {
      const target = graph.node(edge.to);
      return Math.abs(horizontal ? target.y - origin.y : target.x - origin.x);
    };
    const main = [...branches].sort(
      (a, b) => offAxis(a) - offAxis(b) || Number(a.dashed ?? false) - Number(b.dashed ?? false),
    )[0];
    for (const edge of branches) {
      if (edge === main) continue;
      const target = graph.node(edge.to);
      const along = horizontal ? target.x - origin.x : target.y - origin.y;
      const across = horizontal ? target.y - origin.y : target.x - origin.x;
      if (along <= 0 || Math.abs(across) < 1) continue;
      const side = horizontal ? (across < 0 ? "top" : "bottom") : across < 0 ? "left" : "right";
      // A clean L needs the target's centre well clear of the vertex it
      // leaves from; otherwise the branch bridges over into the target's
      // near edge instead of jogging just before it.
      const reach = Math.abs(across) - (horizontal ? origin.height : origin.width) / 2;
      const to = reach * scale >= 24 ? (horizontal ? "left" : "top") : side;
      fanSides.set(edge, { from: side, to });
    }
  }
  const links = edges.map((edge, index) => {
    const fan = fanSides.get(edge);
    return (
      <Connector
        id={`${id}--edge-${index + 1}`}
        from={{ node: `${id}--${edge.from}`, ...(fan ? { point: fan.from } : {}) }}
        to={{ node: `${id}--${edge.to}`, ...(fan ? { point: fan.to } : {}) }}
        routing={edge.routing ?? routing}
        {...(edge.dashed ? { dash: "dash" as const } : {})}
        {...(edge.label ? { label: edge.label } : {})}
      />
    );
  });

  return (
    <Box
      id={id}
      style={{
        width,
        height,
        flexShrink: 0,
        position: "relative",
        allowOverlap: true,
        readingOrder: "source",
        ...style,
      }}
    >
      {shapes}
      {links}
    </Box>
  ) as RawElement;
}
