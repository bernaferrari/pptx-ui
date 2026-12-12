import type {
  CompatibilityProfile,
  DeepPartial,
  SemanticColors,
  Shadow,
  SlideSize,
  Theme,
  ThemeOverride,
} from "./types.js";
import { SLIDE_SIZES } from "./types.js";
import { token } from "./tokens.js";

const colors: SemanticColors = {
  background: "F7F8FA",
  foreground: "152536",
  card: "FFFFFF",
  cardForeground: "152536",
  primary: "176B68",
  primaryForeground: "FFFFFF",
  primaryInk: "176B68",
  secondary: "E8F3F1",
  secondaryForeground: "145C59",
  muted: "EEF1F4",
  mutedForeground: "626F7C",
  accent: "E9E7FF",
  accentForeground: "5145A6",
  accentInk: "5145A6",
  destructive: "B73A4A",
  destructiveForeground: "FFFFFF",
  destructiveInk: "B73A4A",
  border: "D9E0E5",
  ring: "59AAA6",
  success: "1E7A50",
  successForeground: "FFFFFF",
  successInk: "1E7A50",
  warning: "A95600",
  warningForeground: "FFFFFF",
  warningInk: "A95600",
  info: "3158C9",
  infoForeground: "FFFFFF",
  infoInk: "3158C9",
  chart1: "176B68",
  chart2: "4C7DEB",
  chart3: "7B5CE1",
  chart4: "E99024",
  chart5: "D94B5B",
};

const softShadow: Shadow = {
  color: "0B1B2A",
  opacity: 0.12,
  blur: 10,
  angle: 45,
  distance: 2,
};

export const defaultTheme: Theme = {
  name: "PPTX UI Default",
  colors,
  fonts: {
    sans: "Liberation Sans",
    serif: "Liberation Serif",
    mono: "Liberation Mono",
    display: "Liberation Sans",
  },
  typography: {
    display: {
      fontFamily: token("fonts.display"),
      fontSize: 42,
      lineHeight: 1.04,
      fontWeight: 700,
      letterSpacing: -0.7,
      color: token("colors.foreground"),
      maxLines: 2,
      minFontSize: 34,
      overflow: "shrink",
    },
    title: {
      fontFamily: token("fonts.display"),
      fontSize: 30,
      lineHeight: 1.1,
      fontWeight: 700,
      letterSpacing: -0.25,
      color: token("colors.foreground"),
      maxLines: 2,
      minFontSize: 25,
      overflow: "shrink",
    },
    heading: {
      fontFamily: token("fonts.sans"),
      fontSize: 20,
      lineHeight: 1.15,
      fontWeight: 700,
      color: token("colors.foreground"),
      maxLines: 3,
      minFontSize: 17,
      overflow: "shrink",
    },
    body: {
      fontFamily: token("fonts.sans"),
      fontSize: 16,
      lineHeight: 1.32,
      fontWeight: 400,
      color: token("colors.foreground"),
      minFontSize: 13,
      overflow: "error",
    },
    caption: {
      fontFamily: token("fonts.sans"),
      fontSize: 11,
      lineHeight: 1.22,
      fontWeight: 400,
      color: token("colors.mutedForeground"),
      minFontSize: 10,
      overflow: "error",
    },
    label: {
      fontFamily: token("fonts.sans"),
      fontSize: 10,
      lineHeight: 1.1,
      fontWeight: 700,
      letterSpacing: 0.8,
      color: token("colors.mutedForeground"),
      maxLines: 1,
      minFontSize: 9,
      overflow: "shrink",
    },
    mono: {
      fontFamily: token("fonts.mono"),
      fontSize: 13,
      lineHeight: 1.35,
      fontWeight: 400,
      color: token("colors.foreground"),
      minFontSize: 11,
      overflow: "error",
    },
  },
  spacing: {
    0: 0,
    1: 4,
    2: 8,
    3: 12,
    4: 16,
    5: 20,
    6: 24,
    8: 32,
    10: 40,
    12: 48,
    16: 64,
    20: 80,
  },
  radii: {
    none: 0,
    sm: 4,
    md: 8,
    lg: 14,
    xl: 22,
    full: 999,
  },
  shadows: {
    none: { color: "000000", opacity: 0, blur: 0, angle: 0, distance: 0 },
    sm: { ...softShadow, opacity: 0.08, blur: 5, distance: 1 },
    md: softShadow,
    lg: { ...softShadow, opacity: 0.16, blur: 18, distance: 4 },
  },
  slide: {
    size: "wide",
    padding: 42,
    gap: 24,
    background: token("colors.background"),
  },
  textMetrics: {
    horizontalSafety: 1.035,
    verticalSafety: 1.055,
    defaultOverflow: "error",
    defaultMinFontSize: 12,
  },
  components: {},
};

function isPlainObject(value: unknown): value is Record<string, unknown> {
  if (typeof value !== "object" || value === null) return false;
  const prototype = Object.getPrototypeOf(value);
  return prototype === Object.prototype || prototype === null;
}

function mergeValue<T>(base: T, override: DeepPartial<T> | undefined): T {
  if (override === undefined) return base;
  if (Array.isArray(base) || Array.isArray(override)) return override as T;
  if (isPlainObject(base) && isPlainObject(override)) {
    const output: Record<string, unknown> = { ...base };
    for (const [key, value] of Object.entries(override)) {
      const existing = output[key];
      output[key] = isPlainObject(existing) && isPlainObject(value) ? mergeValue(existing, value) : value;
    }
    return output as T;
  }
  return override as T;
}

export function defineTheme(override: ThemeOverride & Pick<Theme, "name">): Theme {
  return mergeValue(defaultTheme, override);
}

export function extendTheme(base: Theme, override?: ThemeOverride): Theme {
  return mergeValue(base, override);
}

/**
 * Applies `textMetrics.targets[profile]` to a theme and removes the target
 * table, so nested scopes inherit the resolved safety factors and a more
 * specific theme override still wins.
 */
export function resolveThemeForProfile(theme: Theme, profile: CompatibilityProfile): Theme {
  const { targets, ...metrics } = theme.textMetrics;
  if (targets === undefined) return theme;
  const factors = targets[profile] ?? {};
  for (const [key, value] of Object.entries(factors)) {
    if (value !== undefined && !(typeof value === "number" && Number.isFinite(value) && value > 0)) {
      throw new Error(`textMetrics.targets.${profile}.${key} must be a finite positive number.`);
    }
  }
  return {
    ...theme,
    textMetrics: {
      ...metrics,
      ...(factors.horizontalSafety === undefined ? {} : { horizontalSafety: factors.horizontalSafety }),
      ...(factors.verticalSafety === undefined ? {} : { verticalSafety: factors.verticalSafety }),
    },
  };
}

export function resolveSlideSize(value: Theme["slide"]["size"] | undefined): SlideSize {
  if (value === undefined) return { ...SLIDE_SIZES.wide };
  if (typeof value === "string") {
    if (!Object.hasOwn(SLIDE_SIZES, value)) throw new Error(`Unknown slide size: ${value}.`);
    return { ...SLIDE_SIZES[value] };
  }
  if (![value.width, value.height].every((dimension) => Number.isFinite(dimension) && dimension > 0)) {
    throw new Error("Slide dimensions must be finite positive numbers.");
  }
  return { width: value.width, height: value.height };
}
