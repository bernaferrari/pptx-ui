/** @jsxImportSource @pptx-ui/core */
import { token, type BaseStyle, type ColorValue, type RawChild, type RawElement, type TextStyle } from "@pptx-ui/core";
import { Box, Column, Row, Shape, Text } from "@pptx-ui/core/jsx";
import { assertContentBudget } from "./budget.js";

function part(id: string | undefined, suffix?: string): { id?: string } {
  return id === undefined ? {} : { id: suffix ? `${id}--${suffix}` : id };
}

function requiredText(field: string, value: unknown): asserts value is string {
  if (typeof value !== "string" || !value.trim()) throw new Error(`${field} needs non-empty text.`);
}

// Core inline elements carry children directly, React elements in props.
function inlineText(node: RawChild): string {
  if (typeof node === "number" || typeof node === "string") return String(node);
  if (Array.isArray(node)) return node.map(inlineText).join("");
  if (typeof node !== "object" || node === null) return "";
  const element = node as RawElement;
  return inlineText(element.children ?? (element.props?.children as RawChild));
}

type Segment = readonly [number, number, number, number];

// Editable strokes defined on a 24-point grid. The same geometry works in
// both render targets without an icon font, image or viewer-specific glyph.
const strokes = {
  "arrow-up-right": [
    [5, 19, 19, 5],
    [6, 5, 19, 5],
    [19, 5, 19, 18],
  ],
  "arrow-down-right": [
    [5, 5, 19, 19],
    [6, 19, 19, 19],
    [19, 6, 19, 19],
  ],
  "arrow-right": [
    [3, 12, 21, 12],
    [13, 4, 21, 12],
    [13, 20, 21, 12],
  ],
  check: [
    [3, 12, 9, 18],
    [9, 18, 21, 5],
  ],
  plus: [
    [4, 12, 20, 12],
    [12, 4, 12, 20],
  ],
  minus: [[4, 12, 20, 12]],
  x: [
    [5, 5, 19, 19],
    [5, 19, 19, 5],
  ],
  info: [
    [12, 11, 12, 17],
    [10, 11, 12, 11],
  ],
  alert: [[12, 7, 12, 13]],
  "bar-chart": [
    [5, 13, 5, 20],
    [12, 8, 12, 20],
    [19, 3, 19, 20],
  ],
} as const satisfies Record<string, readonly Segment[]>;

function stroke(
  id: string | undefined,
  suffix: string,
  [x, y, endX, endY]: Segment,
  thickness: number,
  color: ColorValue,
  scale = 1,
) {
  const width = Math.hypot(endX - x, endY - y) * scale + thickness * 0.6;
  return (
    <Shape
      {...part(id, suffix)}
      kind="rect"
      fill={color}
      style={{
        position: "absolute",
        left: ((x + endX) * scale - width) / 2,
        top: ((y + endY) * scale - thickness) / 2,
        width,
        height: thickness,
        rotate: ((Math.atan2(endY - y, endX - x) * 180) / Math.PI + 360) % 360,
      }}
    />
  );
}

export interface IconProps {
  id?: string;
  /** A built-in symbol made of native shapes. Pair it with a visible label. */
  name: keyof typeof strokes;
  /** Width and height in points. Defaults to 24. */
  size?: number;
  color?: ColorValue;
}

export function Icon({ id, name, size = 24, color = token("colors.primaryInk") }: IconProps): RawElement {
  if (!Object.hasOwn(strokes, name)) throw new Error(`Unsupported Icon name: ${String(name)}.`);
  if (!Number.isFinite(size) || size <= 0) throw new Error("Icon size must be positive and finite.");
  const unit = size / 24;
  return (
    <Box {...part(id)} style={{ width: size, height: size, flexShrink: 0, allowOverlap: true }}>
      {name === "info" || name === "alert"
        ? [
            <Shape
              {...part(id, "ring")}
              kind="ellipse"
              stroke={color}
              strokeWidth={2 * unit}
              style={{ position: "absolute", left: 2 * unit, top: 2 * unit, width: 20 * unit, height: 20 * unit }}
            />,
            <Shape
              {...part(id, "dot")}
              kind="ellipse"
              fill={color}
              style={{
                position: "absolute",
                left: 10.5 * unit,
                top: (name === "info" ? 5.5 : 15.5) * unit,
                width: 3 * unit,
                height: 3 * unit,
              }}
            />,
          ]
        : null}
      {strokes[name].map((s, i) =>
        stroke(id, `stroke-${i + 1}`, s, (name === "bar-chart" ? 4 : 2.3) * unit, color, unit),
      )}
    </Box>
  ) as RawElement;
}

export interface KpiProps {
  id?: string;
  label: string;
  value: string | number;
  /** Percentage change, e.g. 23.5 for +23.5%. */
  delta?: number;
  /** Two to 32 finite values, oldest first. Scaled to their own range. */
  trend?: readonly number[];
  style?: BaseStyle;
}

function sparkline(id: string | undefined, trend: readonly number[]) {
  const high = Math.max(...trend),
    low = Math.min(...trend);
  // Normalize first to avoid overflowing the range of opposite-sign extremes.
  const scale = Math.max(Math.abs(high), Math.abs(low)) || 1;
  const span = high / scale - low / scale;
  const points = trend.map((v, i) => ({
    x: 4 + (124 * i) / (trend.length - 1),
    y: span === 0 ? 18 : 4 + 28 * ((high / scale - v / scale) / span),
  }));
  const color = token("colors.primaryInk");
  return (
    <Box {...part(id, "trend")} style={{ width: 132, height: 36, allowOverlap: true, flexShrink: 0 }}>
      {points.slice(1).map((p, i) => {
        const prev = points[i]!;
        return stroke(id, `segment-${i + 1}`, [prev.x, prev.y, p.x, p.y], 2.5, color);
      })}
      <Shape
        {...part(id, "latest")}
        kind="ellipse"
        fill={color}
        style={{ position: "absolute", left: 124, top: points.at(-1)!.y - 4, width: 8, height: 8 }}
      />
    </Box>
  );
}

export function Kpi({ id, label, value, delta, trend, style }: KpiProps): RawElement {
  requiredText("Kpi label", label);
  if (typeof value !== "number") requiredText("Kpi value", value);
  else if (!Number.isFinite(value)) throw new Error("Kpi value must be finite.");
  if (delta !== undefined && !Number.isFinite(delta)) throw new Error("Kpi delta must be finite.");
  if (trend !== undefined && (!Array.isArray(trend) || !Array.from(trend).every(Number.isFinite)))
    throw new Error("Kpi trend needs finite numbers.");
  assertContentBudget(
    "Kpi",
    { title: label, description: String(value), ...(trend ? { itemCount: trend.length } : {}) },
    {
      title: { maxCharacters: 64, maxLines: 1 },
      description: { maxCharacters: 32, maxLines: 1 },
      items: { min: 2, max: 32 },
    },
  );
  return (
    <Column {...part(id)} style={{ gap: 6, ...style }}>
      <Text
        {...part(id, "label")}
        role="label"
        style={{ fontSize: 14, minFontSize: 12, letterSpacing: 0.3, maxLines: 1 }}
      >
        {label}
      </Text>
      <Text {...part(id, "value")} role="display" style={{ fontSize: 40, minFontSize: 28, maxLines: 1 }}>
        {value}
      </Text>
      {delta !== undefined || trend ? (
        <Row {...part(id, "change")} style={{ gap: 14, alignItems: "center" }}>
          {delta !== undefined ? (
            <Text
              {...part(id, "delta")}
              role="heading"
              style={{ fontSize: 18, minFontSize: 15, maxLines: 1, color: token("colors.primaryInk") }}
            >{`${delta > 0 ? "+" : ""}${delta}%`}</Text>
          ) : null}
          {trend ? sparkline(id, trend) : null}
        </Row>
      ) : null}
    </Column>
  ) as RawElement;
}

export interface ProgressBarProps {
  id?: string;
  label?: string;
  /** Completed amount, between zero and max inclusive. */
  value: number;
  /** Total amount. Defaults to 100. */
  max?: number;
  color?: ColorValue;
  style?: BaseStyle;
}

export function ProgressBar({
  id,
  label,
  value,
  max = 100,
  color = token("colors.primary"),
  style,
}: ProgressBarProps): RawElement {
  if (!Number.isFinite(max) || max <= 0) throw new Error("ProgressBar max must be positive and finite.");
  if (!Number.isFinite(value) || value < 0 || value > max)
    throw new Error("ProgressBar value must be between zero and max.");
  if (label !== undefined) {
    requiredText("ProgressBar label", label);
    assertContentBudget("ProgressBar", { title: label }, { title: { maxCharacters: 80, maxLines: 1 } });
  }
  const percent = (value / max) * 100;
  const display =
    percent > 0 && percent < 0.1
      ? "<0.1%"
      : percent > 99.9 && percent < 100
        ? ">99.9%"
        : `${Number(percent.toFixed(1))}%`;
  return (
    <Column {...part(id)} style={{ gap: 8, ...style }}>
      <Row
        {...part(id, "summary")}
        style={{ gap: 10, alignItems: "center", justifyContent: label ? "space-between" : "end" }}
      >
        {label ? (
          <Text {...part(id, "label")} role="body" style={{ fontSize: 16, maxLines: 1 }}>
            {label}
          </Text>
        ) : null}
        <Text
          {...part(id, "value")}
          role="heading"
          style={{ fontSize: 17, minFontSize: 14, maxLines: 1, flexShrink: 0 }}
        >
          {display}
        </Text>
      </Row>
      <Row {...part(id, "track")} style={{ height: 10, backgroundColor: token("colors.muted") }}>
        {value > 0 ? (
          <Shape {...part(id, "fill")} kind="rect" fill={color} style={{ width: `${percent}%`, height: 10 }} />
        ) : null}
      </Row>
    </Column>
  ) as RawElement;
}

const tones = {
  info: ["info", token("colors.infoInk")],
  success: ["check", token("colors.successInk")],
  warning: ["alert", token("colors.warningInk")],
  danger: ["x", token("colors.destructiveInk")],
} as const;

export interface CalloutProps {
  id?: string;
  title?: string;
  tone?: keyof typeof tones;
  /** Body text, including inline emphasis and links. */
  children?: RawChild;
  style?: BaseStyle;
}

export function Callout({ id, title, tone = "info", children, style }: CalloutProps): RawElement {
  if (!Object.hasOwn(tones, tone)) throw new Error(`Unsupported Callout tone: ${String(tone)}.`);
  if (title !== undefined) requiredText("Callout title", title);
  const description = inlineText(children);
  requiredText("Callout body", description);
  assertContentBudget(
    "Callout",
    { title: title ?? "", description },
    { title: { maxCharacters: 72, maxLines: 1 }, description: { maxCharacters: 320, maxLines: 5 } },
  );
  const [name, color] = tones[tone];
  return (
    <Row
      {...part(id)}
      style={{
        padding: 18,
        gap: 12,
        backgroundColor: token("colors.card"),
        borderWidth: 1,
        borderColor: token("colors.border"),
        borderRadius: token("radii.md"),
        alignItems: "start",
        ...style,
      }}
    >
      <Icon {...part(id, "icon")} name={name} color={color} size={24} />
      <Column {...part(id, "copy")} style={{ flexGrow: 1, flexBasis: 0, gap: 5 }}>
        {title ? (
          <Text {...part(id, "title")} role="heading" style={{ fontSize: 18, color, maxLines: 1 }}>
            {title}
          </Text>
        ) : null}
        <Text
          {...part(id, "body")}
          role="body"
          style={{ fontSize: 16, color: token("colors.cardForeground"), maxLines: 5 }}
        >
          {children}
        </Text>
      </Column>
    </Row>
  ) as RawElement;
}

export interface FootnoteProps {
  id?: string;
  /** An editable source note or qualification, including inline links. */
  children?: RawChild;
  style?: TextStyle;
}

export function Footnote({ id, children, style }: FootnoteProps): RawElement {
  const description = inlineText(children);
  requiredText("Footnote", description);
  assertContentBudget("Footnote", { description }, { description: { maxCharacters: 240, maxLines: 3 } });
  return (
    <Text {...part(id)} role="caption" style={{ fontSize: 12, lineHeight: 1.35, maxLines: 3, ...style }}>
      {children}
    </Text>
  ) as RawElement;
}
