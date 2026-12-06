/** @jsxImportSource @pptx-ui/core */
import {
  token,
  type BaseStyle,
  type ColorValue,
  type RawChild,
  type RawElement,
  type TextRoleName,
  type TextStyle,
  type ThemeOverride,
} from "@pptx-ui/core";
import { Box, Column, Row, Shape, Text } from "@pptx-ui/core/jsx";

function partId(id: string | undefined, part: string): { id?: string } {
  return id === undefined ? {} : { id: `${id}--${part}` };
}

export interface SurfaceProps {
  id?: string;
  children?: RawChild | RawChild[];
  style?: BaseStyle;
  tone?: "default" | "muted" | "primary" | "accent" | "dark";
}

const darkSurfaceTheme: ThemeOverride = {
  colors: { card: "102033", cardForeground: "F6F9FC", border: "2A4055" },
};
const invertedHeaderTheme: ThemeOverride = {
  colors: { foreground: "FFFFFF", mutedForeground: "B4C4D3", primaryInk: "6EE7CF" },
};
const codeTheme: ThemeOverride = {
  colors: { card: "0D1B2A", cardForeground: "DDE9F3", border: "24364A" },
};

const surfaceTone: Record<NonNullable<SurfaceProps["tone"]>, Pick<BaseStyle, "backgroundColor" | "borderColor">> = {
  default: { backgroundColor: token("colors.card"), borderColor: token("colors.border") },
  muted: { backgroundColor: token("colors.muted"), borderColor: token("colors.border") },
  primary: { backgroundColor: token("colors.primary"), borderColor: token("colors.primary") },
  accent: { backgroundColor: token("colors.accent"), borderColor: token("colors.accent") },
  dark: { backgroundColor: token("colors.card"), borderColor: token("colors.border") },
};

export function Surface({ id, children, style, tone = "default" }: SurfaceProps): RawElement {
  return (
    <Box
      {...(id === undefined ? {} : { id })}
      {...(tone === "dark" ? { theme: darkSurfaceTheme } : {})}
      style={{
        ...surfaceTone[tone],
        borderWidth: 1,
        borderRadius: token("radii.lg"),
        padding: 18,
        ...style,
      }}
    >
      {children}
    </Box>
  ) as RawElement;
}

export interface PillProps {
  id?: string;
  children?: RawChild | RawChild[];
  tone?: "primary" | "accent" | "neutral" | "success" | "warning" | "danger";
  style?: BaseStyle;
  textStyle?: TextStyle;
}

const pillTone: Record<NonNullable<PillProps["tone"]>, { background: ColorValue; foreground: ColorValue }> = {
  primary: { background: token("colors.primary"), foreground: token("colors.primaryForeground") },
  accent: { background: token("colors.accent"), foreground: token("colors.accentForeground") },
  neutral: { background: token("colors.muted"), foreground: token("colors.mutedForeground") },
  success: { background: token("colors.success"), foreground: token("colors.successForeground") },
  warning: { background: token("colors.warning"), foreground: token("colors.warningForeground") },
  danger: { background: token("colors.destructive"), foreground: token("colors.destructiveForeground") },
};

export function Pill({ id, children, tone = "neutral", style, textStyle }: PillProps): RawElement {
  const colors = pillTone[tone];
  return (
    <Box
      {...(id === undefined ? {} : { id })}
      style={{
        height: 26,
        flexShrink: 0,
        padding: [6, 11],
        borderRadius: token("radii.full"),
        backgroundColor: colors.background,
        alignItems: "center",
        justifyContent: "center",
        ...style,
      }}
    >
      <Text
        {...partId(id, "label")}
        role="label"
        style={{
          width: "100%",
          height: "100%",
          color: colors.foreground,
          textAlign: "center",
          verticalAlign: "middle",
          fontSize: 10,
          minFontSize: 9,
          letterSpacing: 0.3,
          maxLines: 1,
          overflow: "shrink",
          ...textStyle,
        }}
      >
        {children}
      </Text>
    </Box>
  ) as RawElement;
}

export interface MarkProps {
  id?: string;
  size?: number;
  tone?: "primary" | "accent" | "light";
}

export function Mark({ id, size = 34, tone = "primary" }: MarkProps): RawElement {
  const fill = tone === "primary" ? token("colors.primary") : tone === "accent" ? token("colors.accent") : "FFFFFF";
  const inner = tone === "light" ? token("colors.primary") : token("colors.primaryForeground");
  return (
    <Box
      {...(id === undefined ? {} : { id })}
      style={{ width: size, height: size, position: "relative", allowOverlap: true, flexShrink: 0 }}
    >
      <Shape
        kind="roundRect"
        fill={fill}
        style={{ position: "absolute", left: 0, top: 0, width: size, height: size, borderRadius: size * 0.28 }}
      />
      <Shape
        kind="roundRect"
        fill={inner}
        style={{
          position: "absolute",
          left: size * 0.24,
          top: size * 0.24,
          width: size * 0.52,
          height: size * 0.52,
          borderRadius: size * 0.13,
        }}
      />
      <Shape
        kind="roundRect"
        fill={fill}
        style={{
          position: "absolute",
          left: size * 0.39,
          top: size * 0.39,
          width: size * 0.22,
          height: size * 0.22,
          borderRadius: size * 0.06,
        }}
      />
    </Box>
  ) as RawElement;
}

export interface SlideHeaderProps {
  /** Stable region id. Editable leaves use the documented `<id>--*` suffixes. */
  id: string;
  eyebrow?: string;
  title: string;
  description?: string;
  page?: string;
  /** Tighter spacing for dense slides. */
  compact?: boolean;
  /** Light text for dark slide backgrounds. */
  invert?: boolean;
}

/** Eyebrow, title and optional description. Each line sizes to its text. */
export function SlideHeader({
  id,
  eyebrow,
  title,
  description,
  page,
  compact = false,
  invert = false,
}: SlideHeaderProps): RawElement {
  const foreground = token("colors.foreground");
  const muted = token("colors.mutedForeground");
  return (
    <Column
      id={id}
      {...(invert ? { theme: invertedHeaderTheme } : {})}
      style={{ flexShrink: 0, gap: compact ? 6 : 10 }}
    >
      {eyebrow || page ? (
        <Row style={{ alignItems: "center", justifyContent: "space-between", gap: 16 }}>
          {eyebrow ? (
            <Text
              id={`${id}--eyebrow`}
              role="label"
              style={{ flexGrow: 1, color: token("colors.primaryInk"), letterSpacing: 1.4 }}
            >
              {eyebrow}
            </Text>
          ) : null}
          {page ? (
            <Text id={`${id}--page`} role="caption" style={{ width: 64, textAlign: "right", color: muted }}>
              {page}
            </Text>
          ) : null}
        </Row>
      ) : null}
      <Text
        id={`${id}--title`}
        role="title"
        style={{ color: foreground, maxLines: 2, minFontSize: 24, overflow: "shrink", textWrap: "balance" }}
      >
        {title}
      </Text>
      {description ? (
        <Text
          id={`${id}--description`}
          role="body"
          style={{
            maxWidth: 760,
            color: muted,
            fontSize: 15,
            minFontSize: 13,
            lineHeight: 1.4,
            maxLines: 2,
            overflow: "shrink",
          }}
        >
          {description}
        </Text>
      ) : null}
    </Column>
  ) as RawElement;
}

export interface SlideFooterProps {
  /** Stable region id. Text leaves use `<id>--left` and `<id>--right`. */
  id: string;
  left?: string;
  right?: string;
  invert?: boolean;
}

export function SlideFooter({ id, left, right, invert = false }: SlideFooterProps): RawElement {
  const color = invert ? "8297AA" : token("colors.mutedForeground");
  return (
    <Row
      id={id}
      style={{ height: 18, flexShrink: 0, alignItems: "end", justifyContent: left ? "space-between" : "end" }}
    >
      {left ? (
        <Text
          id={`${id}--left`}
          role="caption"
          style={{ color, fontSize: 10, minFontSize: 9, height: 14, maxLines: 1, overflow: "shrink" }}
        >
          {left}
        </Text>
      ) : null}
      {right ? (
        <Text
          id={`${id}--right`}
          role="caption"
          style={{
            color,
            fontSize: 10,
            minFontSize: 9,
            height: 14,
            textAlign: "right",
            width: 420,
            maxLines: 1,
            overflow: "shrink",
          }}
        >
          {right}
        </Text>
      ) : null}
    </Row>
  ) as RawElement;
}

type EmphasisTone = "primary" | "accent" | "info" | "warning" | "danger";

function emphasisTone(tone: EmphasisTone): { surface: ColorValue; foreground: ColorValue; ink: ColorValue } {
  switch (tone) {
    case "accent":
      return {
        surface: token("colors.accent"),
        foreground: token("colors.accentForeground"),
        ink: token("colors.accentInk"),
      };
    case "info":
      return {
        surface: token("colors.info"),
        foreground: token("colors.infoForeground"),
        ink: token("colors.infoInk"),
      };
    case "warning":
      return {
        surface: token("colors.warning"),
        foreground: token("colors.warningForeground"),
        ink: token("colors.warningInk"),
      };
    case "danger":
      return {
        surface: token("colors.destructive"),
        foreground: token("colors.destructiveForeground"),
        ink: token("colors.destructiveInk"),
      };
    case "primary":
    default:
      return {
        surface: token("colors.primary"),
        foreground: token("colors.primaryForeground"),
        ink: token("colors.primaryInk"),
      };
  }
}

export interface MetricCardProps {
  /** Stable content-owned id. Editable leaves use the documented `<id>--*` suffixes. */
  id: string;
  value: string;
  label: string;
  detail?: string;
  tone?: Exclude<EmphasisTone, "danger">;
}

/** A large figure with its label. The detail line sits at the foot of the card. */
export function MetricCard({ id, value, label, detail, tone = "primary" }: MetricCardProps): RawElement {
  const colors = emphasisTone(tone);
  return (
    <Surface
      id={id}
      style={{ flexGrow: 1, flexBasis: 0, padding: [22, 22, 20, 22], gap: 6, shadow: token("shadows.sm") }}
    >
      <Shape
        id={`${id}--accent`}
        kind="roundRect"
        fill={colors.surface}
        style={{ width: 24, height: 4, borderRadius: token("radii.full"), margin: [0, 0, 14, 0] }}
      />
      <Text
        id={`${id}--value`}
        role="display"
        style={{
          height: 62,
          color: token("colors.cardForeground"),
          fontSize: 54,
          minFontSize: 30,
          maxLines: 1,
          letterSpacing: -1.5,
          verticalAlign: "bottom",
        }}
      >
        {value}
      </Text>
      {/* The label takes the spare height, so every card's detail sits on the same baseline. */}
      <Text
        id={`${id}--label`}
        role="heading"
        style={{ flexGrow: 1, fontSize: 16, minFontSize: 13, maxLines: 2, lineHeight: 1.25, textWrap: "balance" }}
      >
        {label}
      </Text>
      {detail ? (
        <Text
          id={`${id}--detail`}
          role="body"
          style={{
            height: 60,
            color: token("colors.mutedForeground"),
            fontSize: 14,
            minFontSize: 12,
            lineHeight: 1.4,
            maxLines: 3,
            overflow: "shrink",
          }}
        >
          {detail}
        </Text>
      ) : null}
    </Surface>
  ) as RawElement;
}

export interface StepCardProps {
  id?: string;
  number: number;
  title: string;
  description: string;
  output?: string;
  tone?: EmphasisTone;
}

/** One numbered stage of a process. */
export function StepCard({ id, number, title, description, output, tone = "primary" }: StepCardProps): RawElement {
  const colors = emphasisTone(tone);
  return (
    <Surface {...(id === undefined ? {} : { id })} style={{ flexGrow: 1, flexBasis: 0, padding: 20, gap: 12 }}>
      <Box
        style={{
          width: 30,
          height: 30,
          borderRadius: token("radii.full"),
          backgroundColor: colors.surface,
          alignItems: "center",
          justifyContent: "center",
          flexShrink: 0,
        }}
      >
        <Text
          {...partId(id, "number")}
          role="label"
          style={{
            width: 30,
            height: 30,
            color: colors.foreground,
            textAlign: "center",
            verticalAlign: "middle",
            fontSize: 12,
            letterSpacing: 0,
          }}
        >
          {String(number)}
        </Text>
      </Box>
      <Text {...partId(id, "title")} role="heading" style={{ fontSize: 18, minFontSize: 15, maxLines: 2 }}>
        {title}
      </Text>
      <Text
        {...partId(id, "description")}
        role="body"
        style={{
          color: token("colors.mutedForeground"),
          fontSize: 13,
          minFontSize: 12,
          lineHeight: 1.4,
          maxLines: 5,
          overflow: "shrink",
        }}
      >
        {description}
      </Text>
      {output ? <Box style={{ flexGrow: 1, minHeight: 8 }} /> : null}
      {output ? (
        <Box
          style={{ backgroundColor: token("colors.muted"), borderRadius: token("radii.md"), padding: [9, 12], gap: 3 }}
        >
          <Text {...partId(id, "output-label")} role="label" style={{ color: colors.ink, fontSize: 9, minFontSize: 8 }}>
            Output
          </Text>
          <Text
            {...partId(id, "output")}
            role="body"
            style={{ fontSize: 12, minFontSize: 11, fontWeight: 600, maxLines: 2, overflow: "shrink" }}
          >
            {output}
          </Text>
        </Box>
      ) : null}
    </Surface>
  ) as RawElement;
}

export interface FeatureRowProps {
  id?: string;
  mark: string;
  title: string;
  detail: string;
  tone?: Exclude<EmphasisTone, "info">;
}

export function FeatureRow({ id, mark, title, detail, tone = "primary" }: FeatureRowProps): RawElement {
  const colors = emphasisTone(tone);
  return (
    <Row {...(id === undefined ? {} : { id })} style={{ height: 60, gap: 12, alignItems: "center" }}>
      <Box
        style={{
          width: 34,
          height: 34,
          borderRadius: token("radii.md"),
          backgroundColor: colors.surface,
          alignItems: "center",
          justifyContent: "center",
          flexShrink: 0,
        }}
      >
        <Text
          {...partId(id, "mark")}
          role="heading"
          style={{
            width: 24,
            height: 24,
            color: colors.foreground,
            textAlign: "center",
            verticalAlign: "middle",
            fontSize: 15,
          }}
        >
          {mark}
        </Text>
      </Box>
      <Column style={{ flexGrow: 1, height: 52, gap: 3 }}>
        <Text {...partId(id, "title")} role="heading" style={{ height: 22, fontSize: 15, maxLines: 1 }}>
          {title}
        </Text>
        <Text
          {...partId(id, "detail")}
          role="body"
          style={{
            height: 28,
            fontSize: 12,
            minFontSize: 11,
            lineHeight: 1.3,
            color: token("colors.mutedForeground"),
            maxLines: 2,
            overflow: "shrink",
          }}
        >
          {detail}
        </Text>
      </Column>
    </Row>
  ) as RawElement;
}

export interface CodeBlockProps {
  id?: string;
  children?: RawChild | RawChild[];
  style?: BaseStyle;
}

export function CodeBlock({ id, children, style }: CodeBlockProps): RawElement {
  return (
    <Box
      {...(id === undefined ? {} : { id })}
      theme={codeTheme}
      style={{
        backgroundColor: token("colors.card"),
        borderColor: token("colors.border"),
        borderWidth: 1,
        borderRadius: token("radii.lg"),
        padding: 18,
        ...style,
      }}
    >
      <Text
        {...partId(id, "code")}
        role="mono"
        style={{
          width: "100%",
          height: "100%",
          color: token("colors.cardForeground"),
          fontSize: 12,
          minFontSize: 8,
          lineHeight: 1.4,
          overflow: "shrink",
        }}
      >
        {children}
      </Text>
    </Box>
  ) as RawElement;
}

export interface TextBlockProps {
  id?: string;
  role?: TextRoleName;
  children?: RawChild | RawChild[];
  style?: TextStyle;
}

export function TextBlock({ id, role = "body", children, style }: TextBlockProps): RawElement {
  return (
    <Text {...(id === undefined ? {} : { id })} role={role} {...(style === undefined ? {} : { style })}>
      {children}
    </Text>
  ) as RawElement;
}
