import {
  bestContrastingForeground,
  colorContrastRatio,
  defineTheme,
  ensureColorContrast,
  extendTheme,
  mixHexColor,
  mostMutedReadableColor,
  normalizeHexColor,
  relativeLuminance,
  type SemanticColors,
  type Theme,
} from "@pptx-ui/core";

export const mixColor = mixHexColor;

export function readableForeground(background: string): "FFFFFF" | "111827" {
  return bestContrastingForeground(background) as "FFFFFF" | "111827";
}

export interface BrandThemeOptions {
  name?: string;
  primary: string;
  accent?: string;
  background?: string;
  foreground?: string;
  mode?: "auto" | "light" | "dark";
  /** Explicit semantic overrides are applied after accessible defaults are derived. */
  colors?: Partial<SemanticColors>;
  fontFamily?: string;
  displayFontFamily?: string;
  monoFontFamily?: string;
  slidePadding?: number;
}

function resolveMode(options: BrandThemeOptions, background: string): "light" | "dark" {
  if (options.mode === "light" || options.mode === "dark") return options.mode;
  return relativeLuminance(background) < 0.28 ? "dark" : "light";
}

function readableInk(color: string, surfaces: readonly string[]): string {
  return ensureColorContrast(color, surfaces, { minimum: 4.5, dark: "000000", light: "FFFFFF" });
}

/**
 * Creates a complete semantic presentation theme from a small brand contract.
 *
 * Surface pairs (`primary` + `primaryForeground`) preserve the supplied brand
 * color. Presentation-specific `*Ink` tokens are derived for using the same hue
 * as text or fine strokes on neutral surfaces. This keeps components flexible
 * without requiring every brand color to perform two incompatible jobs.
 */
export function createBrandTheme(options: BrandThemeOptions): Theme {
  const primary = normalizeHexColor(options.primary);
  const accent = normalizeHexColor(options.accent ?? mixHexColor(primary, "6C5CE7", 0.56));
  const background = normalizeHexColor(
    options.background ?? (options.mode === "dark" ? "081423" : "F7F8FA"),
  );
  const mode = resolveMode(options, background);
  const rawForeground = normalizeHexColor(
    options.foreground ?? (mode === "dark" ? "F3F7FA" : "142231"),
  );

  const card = mode === "dark"
    ? mixHexColor(background, rawForeground, 0.07)
    : mixHexColor(background, "FFFFFF", 0.78);
  const muted = mode === "dark"
    ? mixHexColor(background, rawForeground, 0.12)
    : mixHexColor(rawForeground, background, 0.92);
  const border = mode === "dark"
    ? mixHexColor(background, rawForeground, 0.2)
    : mixHexColor(rawForeground, background, 0.82);
  const neutralSurfaces = [background, card, muted] as const;
  const foreground = ensureColorContrast(rawForeground, [background, card], { minimum: 7 });
  const mutedForeground = mostMutedReadableColor(foreground, background, neutralSurfaces, { minimum: 4.5 });

  const successBase = mode === "dark" ? "50C98D" : "2B9C69";
  const warningBase = mode === "dark" ? "F1B45C" : "E99024";
  const infoBase = mode === "dark" ? "74A0FF" : "3F6DE0";
  const destructiveBase = mode === "dark" ? "F0808D" : "D94B5B";

  const successInk = readableInk(successBase, neutralSurfaces);
  const warningInk = readableInk(warningBase, neutralSurfaces);
  const infoInk = readableInk(infoBase, neutralSurfaces);
  const destructiveInk = readableInk(destructiveBase, neutralSurfaces);
  const primaryInk = readableInk(primary, neutralSurfaces);
  const accentInk = readableInk(accent, neutralSurfaces);

  const secondary = mode === "dark"
    ? mixHexColor(primary, background, 0.78)
    : mixHexColor(primary, background, 0.9);
  const derived: SemanticColors = {
    background,
    foreground,
    card,
    cardForeground: ensureColorContrast(foreground, [card], { minimum: 7 }),
    primary,
    primaryForeground: bestContrastingForeground(primary),
    primaryInk,
    secondary,
    secondaryForeground: ensureColorContrast(primaryInk, [secondary], { minimum: 4.5 }),
    muted,
    mutedForeground,
    accent,
    accentForeground: bestContrastingForeground(accent),
    accentInk,
    destructive: destructiveInk,
    destructiveForeground: bestContrastingForeground(destructiveInk),
    destructiveInk,
    border,
    ring: mode === "dark" ? mixHexColor(primary, foreground, 0.24) : mixHexColor(primary, background, 0.25),
    success: successInk,
    successForeground: bestContrastingForeground(successInk),
    successInk,
    warning: warningInk,
    warningForeground: bestContrastingForeground(warningInk),
    warningInk,
    info: infoInk,
    infoForeground: bestContrastingForeground(infoInk),
    infoInk,
    chart1: primary,
    chart2: accent,
    chart3: mode === "dark" ? "74A0FF" : "4C7DEB",
    chart4: mode === "dark" ? "F1B45C" : "E99024",
    chart5: mode === "dark" ? "F0808D" : "D94B5B",
  };

  const colors: SemanticColors = { ...derived };
  for (const [name, value] of Object.entries(options.colors ?? {})) {
    if (value !== undefined) colors[name] = normalizeHexColor(value);
  }
  const sans = options.fontFamily ?? "Liberation Sans";
  const display = options.displayFontFamily ?? sans;
  const mono = options.monoFontFamily ?? "Liberation Mono";

  return defineTheme({
    name: options.name ?? "PPTX UI Brand",
    colors,
    fonts: { sans, display, mono },
    slide: {
      padding: options.slidePadding ?? 42,
    },
  });
}

export function themeContrastSummary(theme: Theme): Record<string, number> {
  return {
    foregroundOnBackground: colorContrastRatio(theme.colors.foreground, theme.colors.background),
    mutedOnBackground: colorContrastRatio(theme.colors.mutedForeground, theme.colors.background),
    mutedOnCard: colorContrastRatio(theme.colors.mutedForeground, theme.colors.card),
    primaryPair: colorContrastRatio(theme.colors.primaryForeground, theme.colors.primary),
    accentPair: colorContrastRatio(theme.colors.accentForeground, theme.colors.accent),
  };
}

export const researchTheme = createBrandTheme({
  name: "Research Teal",
  primary: "176B68",
  accent: "6657D9",
  background: "F6F8FA",
  foreground: "142638",
  fontFamily: "Liberation Sans",
  slidePadding: 40,
});

export const midnightTheme = createBrandTheme({
  name: "Midnight",
  primary: "57D6BE",
  accent: "8A7CF6",
  background: "081423",
  foreground: "F3F7FA",
  mode: "dark",
  fontFamily: "Liberation Sans",
  slidePadding: 42,
});

/**
 * A neutral theme after shadcn/ui's zinc palette: white surfaces, hairline
 * zinc borders, near-black primary, small radii and barely-there shadows.
 * Color comes from the chart palette and status inks, not from chrome.
 */
export const zincTheme = extendTheme(createBrandTheme({
  name: "Zinc",
  primary: "18181B",
  accent: "2A9D90",
  background: "FFFFFF",
  foreground: "09090B",
  mode: "light",
  fontFamily: "Liberation Sans",
  slidePadding: 44,
  colors: {
    card: "FFFFFF",
    cardForeground: "09090B",
    muted: "F4F4F5",
    mutedForeground: "71717A",
    secondary: "F4F4F5",
    secondaryForeground: "18181B",
    border: "E4E4E7",
    ring: "A1A1AA",
    primaryForeground: "FAFAFA",
    chart1: "E76E50",
    chart2: "2A9D90",
    chart3: "274754",
    chart4: "E8C468",
    chart5: "F4A462",
  },
}), {
  radii: { sm: 4, md: 6, lg: 10, xl: 14 },
  shadows: {
    sm: { color: "09090B", opacity: 0.05, blur: 3, angle: 90, distance: 1 },
    md: { color: "09090B", opacity: 0.08, blur: 8, angle: 90, distance: 2 },
    lg: { color: "09090B", opacity: 0.1, blur: 16, angle: 90, distance: 4 },
  },
});
