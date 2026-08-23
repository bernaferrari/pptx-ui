import { token, type Dimension } from "@pptx-ui/core";
import type { TailwindPreset, TailwindThemeConfig } from "./types.js";

const spacingSteps = [
  0, 0.5, 1, 1.5, 2, 2.5, 3, 3.5, 4, 5, 6, 7, 8, 9, 10, 11, 12,
  14, 16, 20, 24, 28, 32, 36, 40, 44, 48, 52, 56, 60, 64, 72, 80, 96,
] as const;

const spacing = Object.fromEntries(
  spacingSteps.map((step) => [String(step), step * 4]),
) as Record<string, number>;

const sizing: Record<string, Dimension> = {
  auto: "auto",
  full: "100%",
  "1/2": "50%",
  "1/3": `${100 / 3}%`,
  "2/3": `${200 / 3}%`,
  "1/4": "25%",
  "2/4": "50%",
  "3/4": "75%",
  "1/5": "20%",
  "2/5": "40%",
  "3/5": "60%",
  "4/5": "80%",
  "1/6": `${100 / 6}%`,
  "2/6": `${200 / 6}%`,
  "3/6": "50%",
  "4/6": `${400 / 6}%`,
  "5/6": `${500 / 6}%`,
};

export const pointBasedTheme: TailwindThemeConfig = {
  colors: {
    background: token("colors.background"),
    foreground: token("colors.foreground"),
    card: token("colors.card"),
    "card-foreground": token("colors.cardForeground"),
    primary: token("colors.primary"),
    "primary-foreground": token("colors.primaryForeground"),
    "primary-ink": token("colors.primaryInk"),
    secondary: token("colors.secondary"),
    "secondary-foreground": token("colors.secondaryForeground"),
    muted: token("colors.muted"),
    "muted-foreground": token("colors.mutedForeground"),
    accent: token("colors.accent"),
    "accent-foreground": token("colors.accentForeground"),
    "accent-ink": token("colors.accentInk"),
    destructive: token("colors.destructive"),
    "destructive-foreground": token("colors.destructiveForeground"),
    "destructive-ink": token("colors.destructiveInk"),
    border: token("colors.border"),
    ring: token("colors.ring"),
    success: token("colors.success"),
    "success-foreground": token("colors.successForeground"),
    "success-ink": token("colors.successInk"),
    warning: token("colors.warning"),
    "warning-foreground": token("colors.warningForeground"),
    "warning-ink": token("colors.warningInk"),
    info: token("colors.info"),
    "info-foreground": token("colors.infoForeground"),
    "info-ink": token("colors.infoInk"),
    white: "FFFFFF",
    black: "000000",
  },
  spacing,
  sizing,
  fontFamily: {
    sans: token("fonts.sans"),
    serif: token("fonts.serif"),
    mono: token("fonts.mono"),
    display: token("fonts.display"),
  },
  fontSize: {
    xs: [10, { lineHeight: 1.2 }],
    sm: [12, { lineHeight: 1.25 }],
    base: [14, { lineHeight: 1.32 }],
    lg: [16, { lineHeight: 1.3 }],
    xl: [18, { lineHeight: 1.25 }],
    "2xl": [22, { lineHeight: 1.2 }],
    "3xl": [28, { lineHeight: 1.15 }],
    "4xl": [34, { lineHeight: 1.1 }],
    "5xl": [42, { lineHeight: 1.04, letterSpacing: -0.6 }],
    "6xl": [52, { lineHeight: 1, letterSpacing: -0.9 }],
    "7xl": [64, { lineHeight: 0.98, letterSpacing: -1.2 }],
    "8xl": [76, { lineHeight: 0.96, letterSpacing: -1.5 }],
    "9xl": [92, { lineHeight: 0.94, letterSpacing: -1.8 }],
  },
  fontWeight: {
    light: 300,
    normal: 400,
    medium: 500,
    semibold: 600,
    bold: 700,
    extrabold: 800,
    black: 900,
  },
  lineHeight: {
    none: 1,
    tight: 1.08,
    snug: 1.18,
    normal: 1.32,
    relaxed: 1.5,
    loose: 1.75,
  },
  letterSpacing: {
    tighter: -0.8,
    tight: -0.4,
    normal: 0,
    wide: 0.4,
    wider: 0.8,
    widest: 1.4,
  },
  borderRadius: {
    none: token("radii.none"),
    sm: token("radii.sm"),
    DEFAULT: token("radii.md"),
    md: token("radii.md"),
    lg: token("radii.lg"),
    xl: token("radii.xl"),
    "2xl": 28,
    "3xl": 36,
    full: token("radii.full"),
  },
  boxShadow: {
    none: token("shadows.none"),
    sm: token("shadows.sm"),
    DEFAULT: token("shadows.md"),
    md: token("shadows.md"),
    lg: token("shadows.lg"),
  },
  opacity: Object.fromEntries(
    [0, 5, 10, 15, 20, 25, 30, 40, 50, 60, 70, 75, 80, 90, 95, 100]
      .map((value) => [String(value), value / 100]),
  ),
  zIndex: { 0: 0, 10: 10, 20: 20, 30: 30, 40: 40, 50: 50 },
  rotate: { 0: 0, 1: 1, 2: 2, 3: 3, 6: 6, 12: 12, 45: 45, 90: 90, 180: 180 },
};

/**
 * Tailwind-like scales translated directly to presentation points. `p-4` is
 * 16pt, matching PPTX UI's canonical 4pt spacing rhythm rather than browser rem.
 */
export const pointBasedPreset: TailwindPreset = {
  name: "pptx-ui-point-based",
  theme: pointBasedTheme,
  aliases: {
    "surface-card": "bg-card border border-border rounded-lg shadow-sm",
    "surface-muted": "bg-muted border border-border rounded-lg",
    "type-title": "font-display text-4xl font-bold tracking-tight text-foreground",
    "type-body": "font-sans text-base font-normal leading-normal text-foreground",
    "type-caption": "font-sans text-xs leading-normal text-muted-foreground",
  },
};
