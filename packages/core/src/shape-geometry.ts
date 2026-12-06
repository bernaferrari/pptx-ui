import type { Frame, ShapeKind } from "./types.js";

const polygonVertices = {
  triangle: [
    [0.5, 0],
    [1, 1],
    [0, 1],
  ],
  diamond: [
    [0.5, 0],
    [1, 0.5],
    [0.5, 1],
    [0, 0.5],
  ],
  hexagon: [
    [0.25, 0],
    [0.75, 0],
    [1, 0.5],
    [0.75, 1],
    [0.25, 1],
    [0, 0.5],
  ],
  chevron: [
    [0, 0],
    [0.75, 0],
    [1, 0.5],
    [0.75, 1],
    [0, 1],
    [0.25, 0.5],
  ],
} as const;

export function shapePolygon(kind: ShapeKind, width: number, height: number) {
  if (!Object.hasOwn(polygonVertices, kind)) return undefined;
  return polygonVertices[kind as keyof typeof polygonVertices].map(([x, y]) => ({ x: x * width, y: y * height }));
}

/** The quarter ellipse from the top right to the bottom left. */
export function shapeArc({ x, y, width, height }: Frame, strokeWidth: number) {
  const inset = Math.max(0, Math.min(strokeWidth / 2, width / 2, height / 2));
  const left = x + inset;
  const top = y + inset;
  const right = x + width - inset;
  const bottom = y + height - inset;
  const kappa = (4 * (Math.SQRT2 - 1)) / 3;
  return [
    { op: "move", x: right, y: top },
    {
      op: "cubic",
      c1x: right - (right - left) * kappa,
      c1y: top,
      c2x: left,
      c2y: bottom - (bottom - top) * kappa,
      x: left,
      y: bottom,
    },
  ] as const;
}
