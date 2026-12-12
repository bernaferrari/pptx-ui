/** @jsxImportSource @pptx-ui/core */
import {
  AuthoringError,
  type BoxProps,
  type EdgeValue,
  type RawChild,
  type RawElement,
  type TextProps,
} from "@pptx-ui/core";
import { Box, Row, Text } from "@pptx-ui/core/jsx";

interface RegionProps extends BoxProps {
  children?: RawChild;
}

type Ratio = `${number}:${number}`;

function invalid(element: string, props: Pick<BoxProps, "id" | "source">, message: string): never {
  throw new AuthoringError(message, {
    element,
    ...(props.id === undefined ? {} : { id: props.id }),
    ...(props.source === undefined ? {} : { source: props.source }),
  });
}

function weights(value: Ratio, element: string, props: RegionProps): [number, number] {
  const match = typeof value === "string" && /^(\d+(?:\.\d+)?):(\d+(?:\.\d+)?)$/u.exec(value);
  if (match) {
    const a = Number(match[1]);
    const b = Number(match[2]);
    // Flex grow factors must sum to at least one, even for ratios like 0.1:0.2.
    const largest = Math.max(a, b);
    if (Number.isFinite(largest) && Math.min(a, b) / largest > 0) return [a / largest, b / largest];
  }
  return invalid(element, props, 'Expected a ratio with two positive numbers, such as "40:60".');
}

function distance(value: number): boolean {
  return Number.isFinite(value) && value >= 0;
}

export interface SplitProps extends RegionProps {
  /** Relative column widths after subtracting the gap. Defaults to "1:1". */
  ratio?: Ratio;
  /** Horizontal space between columns, in points. Defaults to 24. */
  gap?: number;
}

/** Place two elements in proportional columns. Pass a Column for a side with several items. */
export function Split({ ratio = "1:1", gap = 24, children, style, ...props }: SplitProps): RawElement {
  const [left, right] = weights(ratio, "Split", props);
  if (!distance(gap)) invalid("Split", props, "The gap must be a non-negative number of points.");
  // The core factory flattens nested arrays and discards empty conditional children.
  const items = Box({ children }).children;
  if (items.length !== 2 || items.some((item) => typeof item !== "object" || item === null)) {
    invalid("Split", props, "Split needs exactly two child elements. Wrap each side in a Column if needed.");
  }
  function pane(side: "left" | "right", grow: number, child: RawChild) {
    return Box({
      ...(props.id === undefined ? {} : { id: `${props.id}--${side}` }),
      style: { flexGrow: grow, flexBasis: 0, minWidth: 0 },
      children: child,
    });
  }
  return Row({
    ...props,
    style: { gap, ...style },
    children: [pane("left", left, items[0]), pane("right", right, items[1])],
  });
}

export interface CenterProps extends RegionProps {}

/** Center a group on both axes. With no explicit size it grows into the available space. */
export function Center({ style, ...props }: CenterProps): RawElement {
  const grow = style?.width === undefined && style?.height === undefined ? 1 : 0;
  return Box({ ...props, style: { flexGrow: grow, justifyContent: "center", alignItems: "center", ...style } });
}

export interface SpacerProps extends BoxProps {
  /** A fixed gap in points along the parent’s main axis. Omit to take the remaining space. */
  size?: number;
  children?: never;
}

export function Spacer({ size, children, style, ...props }: SpacerProps): RawElement {
  if (Box({ children }).children.length) invalid("Spacer", props, "Spacer cannot have children.");
  if (size !== undefined && !distance(size))
    invalid("Spacer", props, "The size must be a non-negative number of points.");
  return Box({
    ...props,
    style: { flexBasis: size ?? 0, flexGrow: size === undefined ? 1 : 0, flexShrink: 0, ...style },
  });
}

export interface InsetProps extends RegionProps {
  /** Points on every side, [vertical, horizontal] or [top, right, bottom, left]. Defaults to 24. */
  padding?: EdgeValue;
}

export function Inset({ padding = 24, style, ...props }: InsetProps): RawElement {
  if (Array.isArray(padding) ? ![2, 4].includes(padding.length) || !padding.every(distance) : !distance(padding)) {
    invalid("Inset", props, "Padding needs one, two or four non-negative point values.");
  }
  return Box({ ...props, style: { padding, ...style } });
}

export interface ClusterProps extends RegionProps {
  /** Space between neighboring items in points. Defaults to 12. */
  gap?: number;
}

/** Place related items in a single row, vertically centered. */
export function Cluster({ gap = 12, style, ...props }: ClusterProps): RawElement {
  if (!distance(gap)) invalid("Cluster", props, "The gap must be a non-negative number of points.");
  return Row({ ...props, style: { gap, alignItems: "center", ...style } });
}

export interface AspectRatioProps extends RegionProps {
  /** Fixed outer frame width in points. */
  width: number;
  /** Width divided by height, or a pair such as "4:3". Defaults to "16:9". */
  ratio?: Ratio | number;
}

/** Compute a frame in points before layout. Set a child's width and height to "100%" to fill it. */
export function AspectRatio({ width, ratio = "16:9", style, ...props }: AspectRatioProps): RawElement {
  const [w, h] = typeof ratio === "number" ? [ratio, 1] : weights(ratio, "AspectRatio", props);
  const frameWidth = style?.width ?? width;
  if (
    !Number.isFinite(width) ||
    width <= 0 ||
    typeof frameWidth !== "number" ||
    !Number.isFinite(frameWidth) ||
    frameWidth <= 0
  ) {
    invalid("AspectRatio", props, "A fixed positive width in points is required.");
  }
  const height = (frameWidth * h) / w;
  if (!Number.isFinite(height) || height <= 0) invalid("AspectRatio", props, "The ratio must be positive and finite.");
  if (style?.height !== undefined && style.height !== height)
    invalid("AspectRatio", props, "Set width and ratio instead of a conflicting height.");
  return Box({ ...props, style: { width: frameWidth, height, flexShrink: 0, ...style } });
}

interface RoleProps extends Omit<TextProps, "role"> {
  children?: RawChild;
}

export interface EyebrowProps extends RoleProps {}
export interface HeadingProps extends RoleProps {}
export interface ParagraphProps extends RoleProps {}

function roleText(element: string, role: "label" | "heading" | "body", props: RoleProps): RawElement {
  if ("role" in props && props.role !== role) invalid(element, props, `Use Text for a role other than "${role}".`);
  return Text({ ...props, role });
}

/** A short label above a title, styled by the theme's label role. */
export function Eyebrow(props: EyebrowProps): RawElement {
  return roleText("Eyebrow", "label", props);
}

/** A section heading, styled by the theme's heading role. */
export function Heading(props: HeadingProps): RawElement {
  return roleText("Heading", "heading", props);
}

/** Editable body text, including inline emphasis and links. */
export function Paragraph(props: ParagraphProps): RawElement {
  return roleText("Paragraph", "body", props);
}
