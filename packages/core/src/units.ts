import type { Dimension, EdgeValue, ResolvedEdges } from "./types.js";

export const PT_PER_INCH = 72;

export function inches(value: number): number {
  return value * PT_PER_INCH;
}

export function points(value: number): number {
  return value;
}

export function percent(value: number): `${number}%` {
  return `${value}%`;
}

export function resolveDimension(value: Dimension | undefined, parent: number): number | undefined {
  if (value === undefined || value === "auto") return undefined;
  if (typeof value === "number") return value;
  const numeric = Number.parseFloat(value);
  return Number.isFinite(numeric) ? (numeric / 100) * parent : undefined;
}

export function resolveEdges(value: EdgeValue | undefined): ResolvedEdges {
  if (value === undefined) return { top: 0, right: 0, bottom: 0, left: 0 };
  if (typeof value === "number") {
    return { top: value, right: value, bottom: value, left: value };
  }
  if (value.length === 2) {
    return { top: value[0], right: value[1], bottom: value[0], left: value[1] };
  }
  return { top: value[0], right: value[1], bottom: value[2], left: value[3] };
}

export function toInches(pointsValue: number): number {
  return pointsValue / PT_PER_INCH;
}
