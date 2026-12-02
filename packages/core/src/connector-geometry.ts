import type { ConnectorArrow, ConnectorArrowSize, ConnectorPoint, ConnectorRouting, Frame } from "./types.js";

/**
 * Pure connector geometry shared by layout (routing) and every renderer
 * (arrowheads), so PPTX, HTML and PNG draw the same lines. All values are in
 * points, slide-absolute.
 */

export interface PathPoint {
  readonly x: number;
  readonly y: number;
}

/** One drawing command of a routed connector path. The first command is always `move`. */
export type ConnectorPathCommand =
  | { readonly op: "move"; readonly x: number; readonly y: number }
  | { readonly op: "line"; readonly x: number; readonly y: number }
  | { readonly op: "quad"; readonly cx: number; readonly cy: number; readonly x: number; readonly y: number }
  | {
      readonly op: "cubic";
      readonly c1x: number;
      readonly c1y: number;
      readonly c2x: number;
      readonly c2y: number;
      readonly x: number;
      readonly y: number;
    };

export type ConnectorSide = Exclude<ConnectorPoint, "center">;

export interface ConnectorRouteInput {
  readonly from: Frame;
  readonly to: Frame;
  readonly fromPoint: ConnectorPoint;
  readonly toPoint: ConnectorPoint;
  readonly routing: ConnectorRouting;
  readonly fromGap: number;
  readonly toGap: number;
  readonly radius: number;
  /**
   * Slide the start or end along its side, in points (+x on top and bottom,
   * +y on left and right). Used to spread several connectors that share a side
   * so they never run on top of each other. Ignored for a straight `center` end.
   */
  readonly fromOffset?: number;
  readonly toOffset?: number;
}

export interface ConnectorRoute {
  readonly start: PathPoint;
  readonly end: PathPoint;
  /** Corner points of an elbow route, before rounding. Empty for straight and curved routes. */
  readonly waypoints: readonly PathPoint[];
  readonly path: readonly ConnectorPathCommand[];
  /** Halfway along the drawn path. */
  readonly midpoint: PathPoint;
}

const SIDE_DIRECTION: Record<ConnectorSide, PathPoint> = {
  top: { x: 0, y: -1 },
  bottom: { x: 0, y: 1 },
  left: { x: -1, y: 0 },
  right: { x: 1, y: 0 },
};

/** Distance an elbow route travels straight out of a side before it may turn. */
const STUB = 16;
const EPSILON = 0.01;

function center(frame: Frame): PathPoint {
  return { x: frame.x + frame.width / 2, y: frame.y + frame.height / 2 };
}

function sidePoint(frame: Frame, side: ConnectorSide): PathPoint {
  const c = center(frame);
  switch (side) {
    case "top":
      return { x: c.x, y: frame.y };
    case "bottom":
      return { x: c.x, y: frame.y + frame.height };
    case "left":
      return { x: frame.x, y: c.y };
    case "right":
      return { x: frame.x + frame.width, y: c.y };
  }
}

/**
 * The side of `from` that faces `to`: compare the clear space between the two
 * frames along each axis and leave along the axis with more room.
 */
export function facingSide(from: Frame, to: Frame): ConnectorSide {
  const a = center(from);
  const b = center(to);
  const dx = b.x - a.x;
  const dy = b.y - a.y;
  const clearX = Math.abs(dx) - (from.width + to.width) / 2;
  const clearY = Math.abs(dy) - (from.height + to.height) / 2;
  if (clearX >= clearY) return dx >= 0 ? "right" : "left";
  return dy >= 0 ? "bottom" : "top";
}

/** Where the ray from the frame's center toward `toward` leaves the frame. */
function boundaryToward(frame: Frame, toward: PathPoint): { point: PathPoint; direction: PathPoint } {
  const c = center(frame);
  const dx = toward.x - c.x;
  const dy = toward.y - c.y;
  const length = Math.hypot(dx, dy);
  if (length < EPSILON) return { point: c, direction: { x: 1, y: 0 } };
  const ux = dx / length;
  const uy = dy / length;
  const tx = Math.abs(ux) < EPSILON ? Number.POSITIVE_INFINITY : frame.width / 2 / Math.abs(ux);
  const ty = Math.abs(uy) < EPSILON ? Number.POSITIVE_INFINITY : frame.height / 2 / Math.abs(uy);
  const t = Math.min(tx, ty);
  return { point: { x: c.x + ux * t, y: c.y + uy * t }, direction: { x: ux, y: uy } };
}

function add(point: PathPoint, direction: PathPoint, distance: number): PathPoint {
  return { x: point.x + direction.x * distance, y: point.y + direction.y * distance };
}

function same(a: PathPoint, b: PathPoint): boolean {
  return Math.abs(a.x - b.x) < EPSILON && Math.abs(a.y - b.y) < EPSILON;
}

/** Drop repeated points and points in the middle of a straight run. */
function simplify(points: readonly PathPoint[]): PathPoint[] {
  const unique: PathPoint[] = [];
  for (const point of points) if (unique.length === 0 || !same(unique[unique.length - 1]!, point)) unique.push(point);
  const result: PathPoint[] = [];
  for (const point of unique) {
    while (result.length >= 2) {
      const a = result[result.length - 2]!;
      const b = result[result.length - 1]!;
      const collinear =
        (Math.abs(a.x - b.x) < EPSILON && Math.abs(b.x - point.x) < EPSILON) ||
        (Math.abs(a.y - b.y) < EPSILON && Math.abs(b.y - point.y) < EPSILON);
      if (!collinear) break;
      result.pop();
    }
    result.push(point);
  }
  return result;
}

/**
 * A line along one axis that runs between two frames when they do not
 * overlap on it, or past both of them when they do.
 */
function corridor(aStart: number, aSize: number, bStart: number, bSize: number): number {
  const aEnd = aStart + aSize;
  const bEnd = bStart + bSize;
  if (aEnd <= bStart) return (aEnd + bStart) / 2;
  if (bEnd <= aStart) return (bEnd + aStart) / 2;
  return Math.max(aEnd, bEnd) + STUB;
}

/**
 * Orthogonal route from `start` leaving along `out` to `end` arriving against
 * `into` (the direction pointing out of the target side).
 */
function elbowPoints(
  start: PathPoint,
  out: PathPoint,
  end: PathPoint,
  into: PathPoint,
  fromFrame: Frame,
  toFrame: Frame,
): PathPoint[] {
  const horizontalOut = out.y === 0;
  const horizontalIn = into.y === 0;
  const dx = end.x - start.x;
  const dy = end.y - start.y;
  // Facing sides along one axis with room between them: a Z through the middle.
  if (horizontalOut && horizontalIn && into.x === -out.x && dx * out.x > 2 * EPSILON) {
    const midX = start.x + dx / 2;
    return [start, { x: midX, y: start.y }, { x: midX, y: end.y }, end];
  }
  if (!horizontalOut && !horizontalIn && into.y === -out.y && dy * out.y > 2 * EPSILON) {
    const midY = start.y + dy / 2;
    return [start, { x: start.x, y: midY }, { x: end.x, y: midY }, end];
  }
  // Perpendicular sides where one bend reaches the target from outside: an L.
  if (horizontalOut !== horizontalIn) {
    const corner = horizontalOut ? { x: end.x, y: start.y } : { x: start.x, y: end.y };
    const leavesForward = (corner.x - start.x) * out.x + (corner.y - start.y) * out.y > 0;
    const arrivesFromOutside = (corner.x - end.x) * into.x + (corner.y - end.y) * into.y > 0;
    if (leavesForward && arrivesFromOutside) return [start, corner, end];
  }
  // Everything else: step out of both sides, then connect the stubs.
  const a = add(start, out, STUB);
  const b = add(end, into, STUB);
  if (horizontalOut === horizontalIn) {
    if (horizontalOut) {
      // Same-side or backward: go around beyond the farther stub, then across.
      const x = out.x === into.x ? (out.x > 0 ? Math.max(a.x, b.x) : Math.min(a.x, b.x)) : undefined;
      if (x !== undefined) return [start, { x, y: start.y }, { x, y: end.y }, end];
      const midY = corridor(fromFrame.y, fromFrame.height, toFrame.y, toFrame.height);
      return [start, a, { x: a.x, y: midY }, { x: b.x, y: midY }, b, end];
    }
    const y = out.y === into.y ? (out.y > 0 ? Math.max(a.y, b.y) : Math.min(a.y, b.y)) : undefined;
    if (y !== undefined) return [start, { x: start.x, y }, { x: end.x, y }, end];
    const midX = corridor(fromFrame.x, fromFrame.width, toFrame.x, toFrame.width);
    return [start, a, { x: midX, y: a.y }, { x: midX, y: b.y }, b, end];
  }
  const corner = horizontalOut ? { x: a.x, y: b.y } : { x: b.x, y: a.y };
  return [start, a, corner, b, end];
}

/** Rounded polyline: each corner becomes a quadratic curve of at most `radius`. */
function roundedPath(points: readonly PathPoint[], radius: number): ConnectorPathCommand[] {
  const first = points[0]!;
  const commands: ConnectorPathCommand[] = [{ op: "move", x: first.x, y: first.y }];
  for (let index = 1; index < points.length - 1; index += 1) {
    const previous = points[index - 1]!;
    const corner = points[index]!;
    const next = points[index + 1]!;
    const inLength = Math.hypot(corner.x - previous.x, corner.y - previous.y);
    const outLength = Math.hypot(next.x - corner.x, next.y - corner.y);
    const r = Math.min(radius, inLength / 2, outLength / 2);
    if (r < 0.5) {
      commands.push({ op: "line", x: corner.x, y: corner.y });
      continue;
    }
    const before = {
      x: corner.x - ((corner.x - previous.x) / inLength) * r,
      y: corner.y - ((corner.y - previous.y) / inLength) * r,
    };
    const after = {
      x: corner.x + ((next.x - corner.x) / outLength) * r,
      y: corner.y + ((next.y - corner.y) / outLength) * r,
    };
    commands.push({ op: "line", x: before.x, y: before.y });
    commands.push({ op: "quad", cx: corner.x, cy: corner.y, x: after.x, y: after.y });
  }
  const last = points[points.length - 1]!;
  commands.push({ op: "line", x: last.x, y: last.y });
  return commands;
}

/** Flatten a path into a polyline (curves sampled) for measuring. */
export function flattenConnectorPath(path: readonly ConnectorPathCommand[], steps = 12): PathPoint[] {
  const points: PathPoint[] = [];
  let current: PathPoint = { x: 0, y: 0 };
  for (const command of path) {
    if (command.op === "move" || command.op === "line") {
      current = { x: command.x, y: command.y };
      points.push(current);
    } else if (command.op === "quad") {
      const from = current;
      for (let step = 1; step <= steps; step += 1) {
        const t = step / steps;
        const u = 1 - t;
        points.push({
          x: u * u * from.x + 2 * u * t * command.cx + t * t * command.x,
          y: u * u * from.y + 2 * u * t * command.cy + t * t * command.y,
        });
      }
      current = { x: command.x, y: command.y };
    } else {
      const from = current;
      for (let step = 1; step <= steps; step += 1) {
        const t = step / steps;
        const u = 1 - t;
        points.push({
          x: u * u * u * from.x + 3 * u * u * t * command.c1x + 3 * u * t * t * command.c2x + t * t * t * command.x,
          y: u * u * u * from.y + 3 * u * u * t * command.c1y + 3 * u * t * t * command.c2y + t * t * t * command.y,
        });
      }
      current = { x: command.x, y: command.y };
    }
  }
  return points;
}

function polylineMidpoint(points: readonly PathPoint[]): PathPoint {
  const lengths = points
    .slice(1)
    .map((point, index) => Math.hypot(point.x - points[index]!.x, point.y - points[index]!.y));
  let remaining = lengths.reduce((sum, value) => sum + value, 0) / 2;
  for (let index = 0; index < lengths.length; index += 1) {
    const length = lengths[index]!;
    if (remaining <= length && length > 0) {
      const from = points[index]!;
      const to = points[index + 1]!;
      const t = remaining / length;
      return { x: from.x + (to.x - from.x) * t, y: from.y + (to.y - from.y) * t };
    }
    remaining -= length;
  }
  return points[0]!;
}

/**
 * Labels on an elbow read best on its longest straight run, not on a short
 * jog at a fork. Ties go to the later run, nearer the target.
 */
function longestRunMidpoint(points: readonly PathPoint[]): PathPoint {
  let best = 0;
  let bestLength = -1;
  for (let index = 0; index < points.length - 1; index += 1) {
    const length = Math.hypot(points[index + 1]!.x - points[index]!.x, points[index + 1]!.y - points[index]!.y);
    if (length >= bestLength - 1) {
      best = index;
      bestLength = Math.max(length, bestLength);
    }
  }
  const a = points[best]!;
  const b = points[best + 1]!;
  return { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 };
}

function resolveEnd(
  frame: Frame,
  other: Frame,
  point: ConnectorPoint,
  routing: ConnectorRouting,
  gap: number,
  offset = 0,
): { point: PathPoint; direction: PathPoint } {
  const side = connectorSide(frame, other, point, routing);
  if (side === undefined) {
    const ray = boundaryToward(frame, center(other));
    return { point: add(ray.point, ray.direction, gap), direction: ray.direction };
  }
  const direction = SIDE_DIRECTION[side];
  const base = add(sidePoint(frame, side), direction, gap);
  const vertical = side === "left" || side === "right";
  const limit = (vertical ? frame.height : frame.width) / 2;
  const slide = Math.max(-limit, Math.min(limit, offset));
  return { point: vertical ? { x: base.x, y: base.y + slide } : { x: base.x + slide, y: base.y }, direction };
}

/**
 * The side a connector end attaches to, or `undefined` for a straight
 * `center` end, which leaves wherever the line crosses the node's edge.
 */
export function connectorSide(
  frame: Frame,
  other: Frame,
  point: ConnectorPoint,
  routing: ConnectorRouting,
): ConnectorSide | undefined {
  if (point === "center" && routing === "straight") return undefined;
  return point === "center" ? facingSide(frame, other) : point;
}

/**
 * Route a connector between two frames. `center` endpoints attach where the
 * line meets the node's edge (straight) or on the side facing the other node
 * (elbow, curved). Each end stays `gap` points clear of its node.
 */
export function routeConnector(input: ConnectorRouteInput): ConnectorRoute {
  const from = resolveEnd(input.from, input.to, input.fromPoint, input.routing, input.fromGap, input.fromOffset);
  const to = resolveEnd(input.to, input.from, input.toPoint, input.routing, input.toGap, input.toOffset);
  const start = from.point;
  const end = to.point;
  if (input.routing === "elbow") {
    const points = simplify(elbowPoints(start, from.direction, end, to.direction, input.from, input.to));
    const path = roundedPath(points, Math.max(0, input.radius));
    return { start, end, waypoints: points.slice(1, -1), path, midpoint: longestRunMidpoint(points) };
  }
  if (input.routing === "curved") {
    // Each handle reaches along its side's direction in proportion to how far
    // the other end lies that way, so the curve never overshoots and sags.
    const distance = Math.hypot(end.x - start.x, end.y - start.y);
    const handle = (along: number) => Math.max(20, along > 0 ? along * 0.6 : distance * 0.3);
    const c1 = add(
      start,
      from.direction,
      handle((end.x - start.x) * from.direction.x + (end.y - start.y) * from.direction.y),
    );
    const c2 = add(end, to.direction, handle((start.x - end.x) * to.direction.x + (start.y - end.y) * to.direction.y));
    const path: ConnectorPathCommand[] = [
      { op: "move", x: start.x, y: start.y },
      { op: "cubic", c1x: c1.x, c1y: c1.y, c2x: c2.x, c2y: c2.y, x: end.x, y: end.y },
    ];
    return { start, end, waypoints: [], path, midpoint: polylineMidpoint(flattenConnectorPath(path)) };
  }
  const path: ConnectorPathCommand[] = [
    { op: "move", x: start.x, y: start.y },
    { op: "line", x: end.x, y: end.y },
  ];
  return { start, end, waypoints: [], path, midpoint: { x: (start.x + end.x) / 2, y: (start.y + end.y) / 2 } };
}

/** Arrowhead length and width in points: PowerPoint scales line ends from the line width, never below a 2pt base. */
export function arrowHeadSize(size: ConnectorArrowSize, lineWidth: number): number {
  return SIZE_FACTOR[size] * Math.max(lineWidth, 2);
}

const SIZE_FACTOR: Record<ConnectorArrowSize, number> = { sm: 2, md: 3, lg: 5 };

/**
 * PowerPoint's width and length steps for a line end. An open `arrow` is one
 * step shorter than it is wide, which gives the airy ~40° chevron Figma uses
 * instead of a long, narrow dart. Every other head is as long as it is wide.
 */
export function arrowHeadSteps(
  kind: ConnectorArrow,
  size: ConnectorArrowSize,
): { width: ConnectorArrowSize; length: ConnectorArrowSize } {
  if (kind === "arrow") return { width: size, length: size === "lg" ? "md" : "sm" };
  return { width: size, length: size };
}

/** Arrowhead width (across the line) and length (along it) in points. */
export function arrowHeadDimensions(
  kind: ConnectorArrow,
  size: ConnectorArrowSize,
  lineWidth: number,
): { width: number; length: number } {
  const steps = arrowHeadSteps(kind, size);
  const base = Math.max(lineWidth, 2);
  return { width: SIZE_FACTOR[steps.width] * base, length: SIZE_FACTOR[steps.length] * base };
}

export interface ArrowHeadShape {
  /** Closed outline to fill, or an open polyline to stroke (`arrow`). */
  readonly points: readonly PathPoint[];
  readonly closed: boolean;
  /** `oval` heads are circles; `points` is empty. */
  readonly circle?: { readonly cx: number; readonly cy: number; readonly r: number };
}

/**
 * Outline of an arrowhead whose tip sits on `tip`, pointing along the
 * direction from `from` to `tip`. `size` is the width across the line and
 * `depth` the length along it (see `arrowHeadDimensions`). Matches
 * PowerPoint's line-end shapes.
 */
export function arrowHeadShape(
  kind: ConnectorArrow,
  tip: PathPoint,
  from: PathPoint,
  size: number,
  depth = size,
): ArrowHeadShape | undefined {
  if (kind === "none") return undefined;
  const length = Math.hypot(tip.x - from.x, tip.y - from.y);
  const ux = length < EPSILON ? 1 : (tip.x - from.x) / length;
  const uy = length < EPSILON ? 0 : (tip.y - from.y) / length;
  const nx = -uy;
  const ny = ux;
  const at = (back: number, side: number): PathPoint => ({
    x: tip.x - ux * back + nx * side,
    y: tip.y - uy * back + ny * side,
  });
  const half = size / 2;
  switch (kind) {
    case "triangle":
      return { points: [tip, at(depth, half), at(depth, -half)], closed: true };
    case "stealth":
      return { points: [tip, at(depth, half), at(depth * 0.7, 0), at(depth, -half)], closed: true };
    case "arrow":
      return { points: [at(depth, half), tip, at(depth, -half)], closed: false };
    case "diamond":
      return { points: [tip, at(depth / 2, half), at(depth, 0), at(depth / 2, -half)], closed: true };
    case "oval":
      return { points: [], closed: true, circle: { cx: tip.x, cy: tip.y, r: half } };
  }
}

/** The point a path's first or last segment heads from, for orienting an arrowhead. */
export function pathEndTangent(
  path: readonly ConnectorPathCommand[],
  end: "begin" | "end",
): { tip: PathPoint; from: PathPoint } {
  const flat = flattenConnectorPath(path, 24);
  if (end === "begin") return { tip: flat[0]!, from: flat.find((point) => !same(point, flat[0]!)) ?? flat[0]! };
  const tip = flat[flat.length - 1]!;
  for (let index = flat.length - 2; index >= 0; index -= 1)
    if (!same(flat[index]!, tip)) return { tip, from: flat[index]! };
  return { tip, from: tip };
}

/** A head ready to draw: stroke it `strokeWidth` wide with round joins and caps, and fill it when `closed`. */
export interface ConnectorHead extends ArrowHeadShape {
  strokeWidth: number;
}

/**
 * The drawable arrowhead at one end of a routed path, sized from the line
 * width the way Figma sizes its line ends. The outline is inset by half the
 * stroke so that, drawn with round joins, the softened tip lands exactly on
 * the endpoint instead of poking past it.
 */
export function connectorHead(
  kind: ConnectorArrow,
  path: readonly ConnectorPathCommand[],
  which: "begin" | "end",
  arrowSize: ConnectorArrowSize,
  lineWidth: number,
): ConnectorHead | undefined {
  if (kind === "none") return undefined;
  const { tip, from } = pathEndTangent(path, which);
  const { width, length } = arrowHeadDimensions(kind, arrowSize, lineWidth);
  const inset = lineWidth / 2;
  if (kind === "oval") {
    return {
      points: [],
      closed: true,
      circle: { cx: tip.x, cy: tip.y, r: Math.max(width / 2 - inset, lineWidth / 2) },
      strokeWidth: lineWidth,
    };
  }
  const distance = Math.hypot(tip.x - from.x, tip.y - from.y);
  const ux = distance < EPSILON ? 1 : (tip.x - from.x) / distance;
  const uy = distance < EPSILON ? 0 : (tip.y - from.y) / distance;
  const insetTip = { x: tip.x - ux * inset, y: tip.y - uy * inset };
  const shape = arrowHeadShape(
    kind,
    insetTip,
    from,
    Math.max(width - lineWidth, lineWidth),
    Math.max(length - lineWidth, lineWidth),
  );
  return shape ? { ...shape, strokeWidth: lineWidth } : undefined;
}

/**
 * How far to pull the line back from its endpoint so it ends inside a filled
 * head (no round cap poking through the tip) or meets an open chevron's tip.
 */
export function connectorHeadTrim(kind: ConnectorArrow, arrowSize: ConnectorArrowSize, lineWidth: number): number {
  if (kind === "oval") return 0;
  if (kind === "none" || kind === "arrow") return lineWidth / 2;
  return arrowHeadDimensions(kind, arrowSize, lineWidth).length / 2;
}

/**
 * Shortens a routed path at either end. A curve's control points stay put:
 * the trimmed stretch is always under an arrowhead, so only the visible
 * endpoint matters.
 */
export function trimConnectorPath(
  path: readonly ConnectorPathCommand[],
  beginTrim: number,
  endTrim: number,
): ConnectorPathCommand[] {
  const result = path.map((command) => ({ ...command }));
  if (result.length < 2) return result;
  if (endTrim > 0) {
    const { tip, from } = pathEndTangent(result, "end");
    const moved = pullBack(tip, from, endTrim);
    const last = result[result.length - 1]!;
    if (last.op !== "move") Object.assign(last, moved);
  }
  if (beginTrim > 0) {
    const { tip, from } = pathEndTangent(result, "begin");
    const moved = pullBack(tip, from, beginTrim);
    Object.assign(result[0]!, moved);
  }
  return result;
}

function pullBack(tip: PathPoint, from: PathPoint, amount: number): PathPoint {
  const distance = Math.hypot(tip.x - from.x, tip.y - from.y);
  if (distance < EPSILON) return tip;
  const step = Math.min(amount, distance * 0.9);
  return { x: tip.x - ((tip.x - from.x) / distance) * step, y: tip.y - ((tip.y - from.y) / distance) * step };
}

/**
 * Dash pattern for a stroke drawn with round caps, in points. Round caps add
 * half a line width to each end of every dash, so the pattern subtracts it
 * back: `dash` shows dashes five widths long with three-width gaps, `dot`
 * shows round dots one and a half widths apart. Matches the PowerPoint
 * `custDash` the PPTX renderer writes.
 */
export function connectorDashArray(dash: "solid" | "dash" | "dot" | undefined, lineWidth: number): number[] {
  if (dash === "dash") return [lineWidth * 4, lineWidth * 4];
  if (dash === "dot") return [0.001, lineWidth * 2.5];
  return [];
}
