/** @jsxImportSource @pptx-ui/jsx */
import { token, type BaseStyle, type ColorValue, type RawChild, type RawElement, type TextRole, type TextStyle } from "@pptx-ui/core";
import { Box, Column, Row, Shape, Text } from "@pptx-ui/jsx";

export interface SurfaceProps {
  id?: string;
  children?: RawChild | RawChild[];
  style?: BaseStyle;
  tone?: "default" | "muted" | "primary" | "accent" | "dark";
}

const surfaceTone: Record<NonNullable<SurfaceProps["tone"]>, Pick<BaseStyle, "backgroundColor" | "borderColor">> = {
  default: { backgroundColor: token("colors.card"), borderColor: token("colors.border") },
  muted: { backgroundColor: token("colors.muted"), borderColor: token("colors.border") },
  primary: { backgroundColor: token("colors.primary"), borderColor: token("colors.primary") },
  accent: { backgroundColor: token("colors.accent"), borderColor: token("colors.accent") },
  dark: { backgroundColor: "102033", borderColor: "2A4055" },
};

export function Surface({ id, children, style, tone = "default" }: SurfaceProps): RawElement {
  return (
    <Box
      {...(id === undefined ? {} : { id })}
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
        padding: [6, 11],
        borderRadius: token("radii.full"),
        backgroundColor: colors.background,
        alignItems: "center",
        justifyContent: "center",
        ...style,
      }}
    >
      <Text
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
    <Box {...(id === undefined ? {} : { id })} style={{ width: size, height: size, position: "relative", allowOverlap: true, flexShrink: 0 }}>
      <Shape kind="roundRect" fill={fill} style={{ position: "absolute", left: 0, top: 0, width: size, height: size, borderRadius: size * 0.28 }} />
      <Shape kind="roundRect" fill={inner} style={{ position: "absolute", left: size * 0.24, top: size * 0.24, width: size * 0.52, height: size * 0.52, borderRadius: size * 0.13 }} />
      <Shape kind="roundRect" fill={fill} style={{ position: "absolute", left: size * 0.39, top: size * 0.39, width: size * 0.22, height: size * 0.22, borderRadius: size * 0.06 }} />
    </Box>
  ) as RawElement;
}

export interface SlideHeaderProps {
  /** Stable region id. Editable leaves use the documented `<id>--*` suffixes. */
  id: string;
  eyebrow: string;
  title: string;
  description?: string;
  page?: string;
  compact?: boolean;
  invert?: boolean;
}

export function SlideHeader({ id, eyebrow, title, description, page, compact = false, invert = false }: SlideHeaderProps): RawElement {
  const foreground: ColorValue = invert ? "FFFFFF" : token("colors.foreground");
  const muted: ColorValue = invert ? "AFC1D2" : token("colors.mutedForeground");
  return (
    <Column id={id} style={{ height: compact ? (description ? 96 : 68) : description ? 110 : 84, gap: compact ? 6 : 8, flexShrink: 0 }}>
      <Row style={{ height: 18, alignItems: "center", justifyContent: "space-between" }}>
        <Text id={`${id}--eyebrow`} role="label" style={{ color: invert ? "6EE7CF" : token("colors.primaryInk"), height: 16, letterSpacing: 1.1, maxLines: 1 }}>
          {eyebrow}
        </Text>
        {page ? <Text id={`${id}--page`} role="caption" style={{ width: 56, height: 16, color: muted, textAlign: "right" }}>{page}</Text> : null}
      </Row>
      <Text id={`${id}--title`} role="title" style={{ height: compact ? 40 : 46, color: foreground, maxLines: 2, minFontSize: 24, overflow: "shrink" }}>
        {title}
      </Text>
      {description ? (
        <Text id={`${id}--description`} role="body" style={{ height: compact ? 26 : 30, color: muted, fontSize: 14, minFontSize: 13, lineHeight: 1.3, maxLines: 2, overflow: "shrink" }}>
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

export function SlideFooter({ id, left = "PPTX UI", right, invert = false }: SlideFooterProps): RawElement {
  const color = invert ? "8297AA" : token("colors.mutedForeground");
  return (
    <Row id={id} style={{ height: 18, flexShrink: 0, alignItems: "end", justifyContent: "space-between" }}>
      <Text id={`${id}--left`} role="caption" style={{ color, fontSize: 10, minFontSize: 9, height: 14, maxLines: 1, overflow: "shrink" }}>{left}</Text>
      {right ? <Text id={`${id}--right`} role="caption" style={{ color, fontSize: 10, minFontSize: 9, height: 14, textAlign: "right", width: 420, maxLines: 1, overflow: "shrink" }}>{right}</Text> : null}
    </Row>
  ) as RawElement;
}

type EmphasisTone = "primary" | "accent" | "info" | "warning" | "danger";

function emphasisTone(tone: EmphasisTone): { surface: ColorValue; foreground: ColorValue; ink: ColorValue } {
  switch (tone) {
    case "accent":
      return { surface: token("colors.accent"), foreground: token("colors.accentForeground"), ink: token("colors.accentInk") };
    case "info":
      return { surface: token("colors.info"), foreground: token("colors.infoForeground"), ink: token("colors.infoInk") };
    case "warning":
      return { surface: token("colors.warning"), foreground: token("colors.warningForeground"), ink: token("colors.warningInk") };
    case "danger":
      return { surface: token("colors.destructive"), foreground: token("colors.destructiveForeground"), ink: token("colors.destructiveInk") };
    case "primary":
    default:
      return { surface: token("colors.primary"), foreground: token("colors.primaryForeground"), ink: token("colors.primaryInk") };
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

export function MetricCard({ id, value, label, detail, tone = "primary" }: MetricCardProps): RawElement {
  const colors = emphasisTone(tone);
  return (
    <Surface id={id} style={{ flexGrow: 1, flexBasis: 0, height: "100%", padding: 22, gap: 10, shadow: token("shadows.sm") }}>
      <Shape id={`${id}--accent`} kind="roundRect" fill={colors.surface} style={{ width: 36, height: 5, borderRadius: token("radii.full") }} />
      <Text id={`${id}--value`} role="display" style={{ height: 56, color: colors.ink, fontSize: 40, minFontSize: 30, maxLines: 1 }}>{value}</Text>
      <Text id={`${id}--label`} role="heading" style={{ height: 46, maxLines: 2, minFontSize: 16, lineHeight: 1.2 }}>{label}</Text>
      {detail ? <Text id={`${id}--detail`} role="body" style={{ height: 54, color: token("colors.mutedForeground"), fontSize: 13, minFontSize: 12, lineHeight: 1.3, maxLines: 3, overflow: "shrink" }}>{detail}</Text> : null}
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

export function StepCard({ id, number, title, description, output, tone = "primary" }: StepCardProps): RawElement {
  const colors = emphasisTone(tone);
  return (
    <Surface {...(id === undefined ? {} : { id })} style={{ flexGrow: 1, flexBasis: 0, height: "100%", padding: 16, gap: 10 }}>
      <Row style={{ height: 30, alignItems: "center", gap: 9, allowOverlap: true }}>
        <Shape kind="ellipse" fill={colors.surface} style={{ width: 28, height: 28, flexShrink: 0 }} />
        <Text role="label" style={{ position: "absolute", left: 9, top: 6, width: 10, height: 14, color: colors.foreground, textAlign: "center", zIndex: 2 }}>{String(number)}</Text>
        <Text role="heading" style={{ height: 28, flexGrow: 1, minFontSize: 15, maxLines: 2 }}>{title}</Text>
      </Row>
      <Text role="body" style={{ flexGrow: 1, minHeight: 58, color: token("colors.mutedForeground"), fontSize: 13, minFontSize: 12, lineHeight: 1.35, maxLines: 5, overflow: "shrink" }}>
        {description}
      </Text>
      {output ? (
        <Box style={{ minHeight: 46, backgroundColor: token("colors.muted"), borderRadius: token("radii.md"), padding: [8, 10] }}>
          <Text role="caption" style={{ height: 14, color: colors.ink, fontWeight: 700, fontSize: 9, minFontSize: 8, maxLines: 1, overflow: "shrink", textTransform: "uppercase", letterSpacing: 0.7 }}>Output</Text>
          <Text role="body" style={{ height: 20, fontSize: 12, minFontSize: 11, fontWeight: 600, maxLines: 2, overflow: "shrink" }}>{output}</Text>
        </Box>
      ) : null}
    </Surface>
  ) as RawElement;
}

export interface FeatureRowProps {
  mark: string;
  title: string;
  detail: string;
  tone?: Exclude<EmphasisTone, "info">;
}

export function FeatureRow({ mark, title, detail, tone = "primary" }: FeatureRowProps): RawElement {
  const colors = emphasisTone(tone);
  return (
    <Row style={{ height: 60, gap: 12, alignItems: "center" }}>
      <Box style={{ width: 34, height: 34, borderRadius: token("radii.md"), backgroundColor: colors.surface, alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
        <Text role="heading" style={{ width: 24, height: 24, color: colors.foreground, textAlign: "center", verticalAlign: "middle", fontSize: 15 }}>{mark}</Text>
      </Box>
      <Column style={{ flexGrow: 1, height: 52, gap: 3 }}>
        <Text role="heading" style={{ height: 22, fontSize: 15, maxLines: 1 }}>{title}</Text>
        <Text role="body" style={{ height: 28, fontSize: 12, minFontSize: 11, lineHeight: 1.3, color: token("colors.mutedForeground"), maxLines: 2, overflow: "shrink" }}>{detail}</Text>
      </Column>
    </Row>
  ) as RawElement;
}

export function CodeBlock({ children, style }: { children?: RawChild | RawChild[]; style?: BaseStyle }): RawElement {
  return (
    <Box style={{ backgroundColor: "0D1B2A", borderColor: "24364A", borderWidth: 1, borderRadius: token("radii.lg"), padding: 18, ...style }}>
      <Text role="mono" style={{ width: "100%", height: "100%", color: "DDE9F3", fontSize: 12, minFontSize: 8, lineHeight: 1.4, overflow: "shrink" }}>
        {children}
      </Text>
    </Box>
  ) as RawElement;
}

export function TextBlock({ role = "body", children, style }: { role?: TextRole; children?: RawChild | RawChild[]; style?: TextStyle }): RawElement {
  return <Text role={role} {...(style === undefined ? {} : { style })}>{children}</Text> as RawElement;
}
