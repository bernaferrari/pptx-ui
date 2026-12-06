/** @jsxImportSource @pptx-ui/core */
import {
  token,
  type BaseStyle,
  type ColorValue,
  type RawChild,
  type RawElement,
  type TextStyle,
  type ThemeOverride,
} from "@pptx-ui/core";
import { Box, Column, Row, Shape, Text } from "@pptx-ui/core/jsx";

/**
 * Composable slide parts modelled on shadcn/ui: small pieces that read
 * semantic theme tokens, take a `variant` instead of literal colors, and
 * compose freely. Every part takes an optional `id`; give one to anything an
 * edit or patch must find by name.
 *
 *   <Card id="revenue">
 *     <CardHeader id="revenue--header">
 *       <CardTitle id="revenue--title">Revenue</CardTitle>
 *       <CardDescription id="revenue--description">Q3, all stores</CardDescription>
 *     </CardHeader>
 *     <CardContent id="revenue--content">…</CardContent>
 *     <CardFooter id="revenue--footer"><Badge id="revenue--trend" variant="success">+11%</Badge></CardFooter>
 *   </Card>
 */

type Children = RawChild | RawChild[];

function withId(id: string | undefined): { id?: string } {
  return id === undefined ? {} : { id };
}

export interface CardProps {
  id?: string;
  children?: Children;
  /** `default` is a bordered card; `muted` sits on a tinted fill; `ghost` has no chrome; `inverted` is a dark card. */
  variant?: "default" | "muted" | "ghost" | "inverted";
  style?: BaseStyle;
}

const invertedCardTheme: ThemeOverride = {
  colors: {
    card: "102033",
    cardForeground: "F5F8FB",
    foreground: "F5F8FB",
    mutedForeground: "D1DDE7",
    border: "385066",
  },
};

const cardVariants: Record<NonNullable<CardProps["variant"]>, BaseStyle> = {
  default: {
    backgroundColor: token("colors.card"),
    borderColor: token("colors.border"),
    borderWidth: 1,
    shadow: token("shadows.sm"),
  },
  muted: { backgroundColor: token("colors.muted"), borderColor: token("colors.muted"), borderWidth: 1 },
  ghost: {},
  inverted: { backgroundColor: token("colors.card"), borderColor: token("colors.border"), borderWidth: 1 },
};

/** A bordered surface that stacks its header, content and footer. */
export function Card({ id, children, variant = "default", style }: CardProps): RawElement {
  return (
    <Column
      {...withId(id)}
      {...(variant === "inverted" ? { theme: invertedCardTheme } : {})}
      style={{ ...cardVariants[variant], borderRadius: token("radii.lg"), padding: 22, gap: 16, ...style }}
    >
      {children}
    </Column>
  ) as RawElement;
}

export interface CardPartProps {
  id?: string;
  children?: Children;
  style?: BaseStyle;
}

export function CardHeader({ id, children, style }: CardPartProps): RawElement {
  return (
    <Column {...withId(id)} style={{ gap: 4, flexShrink: 0, ...style }}>
      {children}
    </Column>
  ) as RawElement;
}

/** Fills the space between header and footer, so footers line up across a row of cards. */
export function CardContent({ id, children, style }: CardPartProps): RawElement {
  return (
    <Column {...withId(id)} style={{ flexGrow: 1, gap: 12, ...style }}>
      {children}
    </Column>
  ) as RawElement;
}

export function CardFooter({ id, children, style }: CardPartProps): RawElement {
  return (
    <Row {...withId(id)} style={{ gap: 8, alignItems: "center", flexShrink: 0, ...style }}>
      {children}
    </Row>
  ) as RawElement;
}

export interface CardTextProps {
  id?: string;
  children?: Children;
  style?: TextStyle;
}

export function CardTitle({ id, children, style }: CardTextProps): RawElement {
  return (
    <Text
      {...withId(id)}
      role="heading"
      style={{
        color: token("colors.cardForeground"),
        fontSize: 18,
        minFontSize: 14,
        lineHeight: 1.2,
        maxLines: 2,
        overflow: "shrink",
        ...style,
      }}
    >
      {children}
    </Text>
  ) as RawElement;
}

export function CardDescription({ id, children, style }: CardTextProps): RawElement {
  return (
    <Text
      {...withId(id)}
      role="body"
      style={{
        color: token("colors.mutedForeground"),
        fontSize: 13,
        minFontSize: 11,
        lineHeight: 1.4,
        maxLines: 3,
        overflow: "shrink",
        ...style,
      }}
    >
      {children}
    </Text>
  ) as RawElement;
}

export interface BadgeProps {
  id?: string;
  children: string | number | readonly (string | number)[];
  /** `default` is solid primary; `secondary` is a quiet tint; `outline` is a hairline border; the rest carry status. */
  variant?: "default" | "secondary" | "outline" | "success" | "warning" | "destructive";
  style?: BaseStyle;
}

const badgeVariants: Record<
  NonNullable<BadgeProps["variant"]>,
  { fill: ColorValue; border: ColorValue; ink: ColorValue }
> = {
  default: { fill: token("colors.primary"), border: token("colors.primary"), ink: token("colors.primaryForeground") },
  secondary: { fill: token("colors.muted"), border: token("colors.muted"), ink: token("colors.foreground") },
  outline: { fill: token("colors.card"), border: token("colors.border"), ink: token("colors.foreground") },
  success: { fill: token("colors.success"), border: token("colors.success"), ink: token("colors.successForeground") },
  warning: { fill: token("colors.warning"), border: token("colors.warning"), ink: token("colors.warningForeground") },
  destructive: {
    fill: token("colors.destructive"),
    border: token("colors.destructive"),
    ink: token("colors.destructiveForeground"),
  },
};

/**
 * A short status label sized to its text. Keep it to a word or two; the
 * width is estimated from the character count so it exports as one native
 * rounded rectangle with centered text.
 */
export function Badge({ id, children, variant = "secondary", style }: BadgeProps): RawElement {
  const colors = badgeVariants[variant];
  // JSX hands text children over as an array; size from the joined string.
  const text = Array.isArray(children) ? children.join("") : String(children ?? "");
  const width = Math.round(text.length * 6.2 + 22);
  return (
    <Box
      {...withId(id)}
      style={{
        width,
        height: 22,
        flexShrink: 0,
        backgroundColor: colors.fill,
        borderColor: colors.border,
        borderWidth: 1,
        borderRadius: token("radii.full"),
        ...style,
      }}
    >
      <Text
        {...withId(id === undefined ? undefined : `${id}--label`)}
        role="label"
        style={{
          width: "100%",
          height: "100%",
          color: colors.ink,
          fontSize: 10.5,
          minFontSize: 9,
          fontWeight: 600,
          letterSpacing: 0.1,
          textAlign: "center",
          verticalAlign: "middle",
          maxLines: 1,
          overflow: "shrink",
        }}
      >
        {text}
      </Text>
    </Box>
  ) as RawElement;
}

export interface SeparatorProps {
  id?: string;
  orientation?: "horizontal" | "vertical";
  /** Defaults to the theme border color. */
  color?: ColorValue;
  /** Defaults to 1 pt. */
  thickness?: number;
  style?: BaseStyle;
}

/** A rule in the theme's border color, full width (or height) unless sized. */
export function Separator({
  id,
  orientation = "horizontal",
  color = token("colors.border"),
  thickness = 1,
  style,
}: SeparatorProps): RawElement {
  const size =
    orientation === "horizontal"
      ? { height: thickness, alignSelf: "stretch" as const }
      : { width: thickness, alignSelf: "stretch" as const };
  return (
    <Shape {...withId(id)} kind="rect" fill={color} style={{ flexShrink: 0, ...size, ...style }} />
  ) as RawElement;
}
