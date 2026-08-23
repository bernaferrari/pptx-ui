/**
 * Small, dependency-free color utilities used by themes and diagnostics.
 *
 * PPTX UI keeps color values as six-digit sRGB hex strings because that is the
 * most portable representation across PowerPoint, Google Slides, HTML and the
 * current renderer adapters. Theme generation may move to OKLCH later without
 * changing the semantic token contract.
 */

export type Rgb = readonly [red: number, green: number, blue: number];

export function normalizeHexColor(value: string): string {
  const normalized = value.trim().replace(/^#/, "").toUpperCase();
  if (/^[0-9A-F]{3}$/u.test(normalized)) {
    return normalized
      .split("")
      .map((part) => part + part)
      .join("");
  }
  if (!/^[0-9A-F]{6}$/u.test(normalized)) {
    throw new Error(`Invalid six-digit sRGB color: ${value}`);
  }
  return normalized;
}

export function hexToRgb(value: string): Rgb {
  const hex = normalizeHexColor(value);
  return [
    Number.parseInt(hex.slice(0, 2), 16),
    Number.parseInt(hex.slice(2, 4), 16),
    Number.parseInt(hex.slice(4, 6), 16),
  ];
}

export function rgbToHex([red, green, blue]: Rgb): string {
  return [red, green, blue]
    .map((channel) => Math.max(0, Math.min(255, Math.round(channel))).toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase();
}

/** Mixes in sRGB space. The theme API intentionally hides the interpolation model. */
export function mixHexColor(from: string, to: string, amount: number): string {
  const a = hexToRgb(from);
  const b = hexToRgb(to);
  const t = Math.max(0, Math.min(1, amount));
  return rgbToHex([
    a[0] + (b[0] - a[0]) * t,
    a[1] + (b[1] - a[1]) * t,
    a[2] + (b[2] - a[2]) * t,
  ]);
}


/** Alpha-composites an sRGB foreground over an opaque sRGB background. */
export function compositeHexColor(foreground: string, background: string, opacity: number): string {
  return mixHexColor(background, foreground, Math.max(0, Math.min(1, opacity)));
}

export function relativeLuminance(value: string): number {
  const linearize = (channel: number): number => {
    const normalized = channel / 255;
    return normalized <= 0.04045
      ? normalized / 12.92
      : ((normalized + 0.055) / 1.055) ** 2.4;
  };
  const rgb = hexToRgb(value);
  const red = linearize(rgb[0]);
  const green = linearize(rgb[1]);
  const blue = linearize(rgb[2]);
  return 0.2126 * red + 0.7152 * green + 0.0722 * blue;
}

export function colorContrastRatio(foreground: string, background: string): number {
  const a = relativeLuminance(foreground);
  const b = relativeLuminance(background);
  return (Math.max(a, b) + 0.05) / (Math.min(a, b) + 0.05);
}

export function minimumContrastRatio(color: string, backgrounds: readonly string[]): number {
  if (backgrounds.length === 0) return Number.POSITIVE_INFINITY;
  return Math.min(...backgrounds.map((background) => colorContrastRatio(color, background)));
}

export interface ContrastOptions {
  readonly minimum?: number;
  readonly dark?: string;
  readonly light?: string;
}

/** Chooses the more readable of a light and dark foreground for a surface. */
export function bestContrastingForeground(
  background: string,
  options: Omit<ContrastOptions, "minimum"> = {},
): string {
  const dark = normalizeHexColor(options.dark ?? "111827");
  const light = normalizeHexColor(options.light ?? "FFFFFF");
  return colorContrastRatio(light, background) >= colorContrastRatio(dark, background) ? light : dark;
}

/**
 * Moves a color only as far as necessary toward a light or dark endpoint to
 * satisfy the requested contrast against every supplied surface.
 */
export function ensureColorContrast(
  color: string,
  backgrounds: readonly string[],
  options: ContrastOptions = {},
): string {
  const minimum = options.minimum ?? 4.5;
  const source = normalizeHexColor(color);
  const surfaces = backgrounds.map(normalizeHexColor);
  if (minimumContrastRatio(source, surfaces) + 1e-6 >= minimum) return source;

  const dark = normalizeHexColor(options.dark ?? "111827");
  const light = normalizeHexColor(options.light ?? "FFFFFF");
  const target = minimumContrastRatio(dark, surfaces) >= minimumContrastRatio(light, surfaces) ? dark : light;
  if (minimumContrastRatio(target, surfaces) + 1e-6 < minimum) return target;

  let lower = 0;
  let upper = 1;
  for (let iteration = 0; iteration < 28; iteration += 1) {
    const midpoint = (lower + upper) / 2;
    const candidate = mixHexColor(source, target, midpoint);
    if (minimumContrastRatio(candidate, surfaces) + 1e-6 >= minimum) upper = midpoint;
    else lower = midpoint;
  }
  return mixHexColor(source, target, upper);
}

/**
 * Returns the least-prominent blend toward a surface that still meets the
 * requested contrast on all relevant backgrounds. Useful for muted copy.
 */
export function mostMutedReadableColor(
  foreground: string,
  toward: string,
  backgrounds: readonly string[],
  options: ContrastOptions = {},
): string {
  const minimum = options.minimum ?? 4.5;
  const surfaces = backgrounds.map(normalizeHexColor);
  const safeForeground = ensureColorContrast(foreground, surfaces, options);
  const target = normalizeHexColor(toward);

  let lower = 0;
  let upper = 1;
  for (let iteration = 0; iteration < 28; iteration += 1) {
    const midpoint = (lower + upper) / 2;
    const candidate = mixHexColor(safeForeground, target, midpoint);
    if (minimumContrastRatio(candidate, surfaces) + 1e-6 >= minimum) lower = midpoint;
    else upper = midpoint;
  }
  return mixHexColor(safeForeground, target, lower);
}
