import { convert, utils } from "@asamuzakjp/css-color";
import { parse } from "postcss";
import type { Dimension, Shadow } from "@pptx-ui/core";
import type { TailwindFontSizeValue, TailwindPreset, TailwindThemeConfig } from "@pptx-ui/core/tailwind";

export interface TailwindThemeImportOptions {
  /** Preset name, shown in Tailwind diagnostics. */
  name?: string;
  /** CSS root font size in pixels, for `rem` lengths. Defaults to 16. */
  rootFontSize?: number;
  /**
   * Points per CSS pixel. The default 0.75 is the physical conversion, so a
   * 1280px-wide page maps onto a 960pt (13.33in) slide.
   */
  pointsPerPixel?: number;
  /**
   * Font size, in CSS pixels, used to turn `em` letter spacing into points.
   * Tracking is relative in CSS and absolute in PowerPoint. Defaults to 16.
   */
  trackingFontSize?: number;
}

export interface TailwindThemeDiagnostic {
  severity: "warning" | "info";
  variable: string;
  message: string;
}

export interface TailwindThemeImportResult {
  /** Pass to `<Tailwind config={{ presets: [preset] }}>`. */
  preset: TailwindPreset;
  /** Every variable that was skipped or converted approximately. */
  diagnostics: TailwindThemeDiagnostic[];
}

// Spacing steps generated from `--spacing`, matching the point-based preset's keys.
const SPACING_STEPS = [
  0, 0.5, 1, 1.5, 2, 2.5, 3, 3.5, 4, 5, 6, 7, 8, 9, 10, 11, 12, 14, 16, 20, 24, 28, 32, 36, 40, 44, 48, 52, 56, 60, 64,
  72, 80, 96,
];

// Namespaces that only make sense in a responsive, animated browser page.
const CANVAS_IRRELEVANT = [
  "breakpoint",
  "animate",
  "ease",
  "blur",
  "perspective",
  "aspect",
  "inset-shadow",
  "drop-shadow",
  "text-shadow",
  "default",
];

const KEY = /^(?:DEFAULT|[a-z0-9][a-z0-9.-]*)$/u;

function themeVariables(css: string): { theme: Map<string, string>; all: Record<string, string> } {
  const theme = new Map<string, string>();
  const all: Record<string, string> = Object.create(null);
  parse(css).walkDecls(/^--/u, (decl) => {
    const parent = decl.parent;
    if (!parent) return;
    const inTheme =
      parent.type === "atrule" &&
      parent.name === "theme" &&
      parent.params.split(/\s+/u).every((flag) => ["", "inline", "static", "default", "reference"].includes(flag));
    const inRoot = parent.type === "rule" && parent.selectors.includes(":root");
    if (inTheme) theme.set(decl.prop, decl.value.trim());
    if (inTheme || inRoot) all[decl.prop] = decl.value.trim();
  });
  return { theme, all };
}

/**
 * Read a Tailwind CSS v4 stylesheet's `@theme` variables and return a preset
 * for `<Tailwind>`. Colors, fonts, the type scale, weights, leading, tracking,
 * radii, shadows, `--spacing` and `--container-*` sizes become utilities; the
 * presentation-safe utility allowlist still decides what each utility can set.
 * Breakpoints, animation and other browser-only namespaces are reported, not
 * imported. Runs once, before compilation.
 */
export function importTailwindTheme(css: string, options: TailwindThemeImportOptions = {}): TailwindThemeImportResult {
  const rootFontSize = options.rootFontSize ?? 16;
  const pointsPerPixel = options.pointsPerPixel ?? 0.75;
  const trackingFontSize = options.trackingFontSize ?? 16;
  for (const [label, value] of [
    ["rootFontSize", rootFontSize],
    ["pointsPerPixel", pointsPerPixel],
    ["trackingFontSize", trackingFontSize],
  ] as const) {
    if (!Number.isFinite(value) || value <= 0) throw new Error(`${label} must be a finite positive number.`);
  }
  const { theme: vars, all } = themeVariables(css);
  if (vars.size === 0) throw new Error("No @theme variables found. Supply a Tailwind CSS v4 @theme block.");
  const diagnostics: TailwindThemeDiagnostic[] = [];
  const dimension = { rem: rootFontSize, em: rootFontSize };
  const skip = (variable: string, message: string) => diagnostics.push({ severity: "warning", variable, message });

  function resolved(name: string, value: string): string {
    let result: string;
    try {
      result = utils.cssVar(value, { customProperty: all, dimension });
    } catch (cause) {
      throw new Error(`Cannot resolve ${name} (${value}). Check its variable references for a cycle.`, { cause });
    }
    if (!result || result.includes("var(")) throw new Error(`Cannot resolve ${name} (${value}).`);
    return utils.cssCalc(result.trim(), { dimension }).trim();
  }

  /** A CSS length in points, or undefined when the value is not a static length. */
  function points(value: string): number | undefined {
    const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(px|rem|pt)?$/u.exec(value);
    if (!match || (!match[2] && Number(match[1]) !== 0)) return undefined;
    const numeric = Number(match[1]);
    if (match[2] === "pt") return numeric;
    return (match[2] === "rem" ? numeric * rootFontSize : numeric) * pointsPerPixel;
  }

  function color(name: string, value: string): string | undefined {
    if (/^(?:transparent|currentcolor|inherit|initial|unset|revert)$/iu.test(value)) return undefined;
    const hex = convert.colorToHex(value, { alpha: true });
    if (!hex) return undefined;
    const body = hex.slice(1).toUpperCase();
    if (body.length === 8 && !body.endsWith("FF")) {
      skip(name, "Translucent theme colors are not imported. Use an opaque color with a /alpha modifier.");
      return undefined;
    }
    return body.slice(0, 6);
  }

  function shadow(name: string, value: string): Shadow | undefined {
    const layers = value.split(/,(?![^(]*\))/u).map((layer) => layer.trim());
    if (layers.length > 1)
      diagnostics.push({ severity: "info", variable: name, message: "Imported the first of several shadow layers." });
    const layer = layers[0] ?? "";
    if (/\binset\b/u.test(layer)) return void skip(name, "Inset shadows have no native outer-shadow equivalent.");
    const colorMatch = /(#[0-9a-f]{3,8}|(?:rgba?|hsla?|oklch|oklab|lab|lch|color)\([^)]*\))/iu.exec(layer);
    const lengths = layer
      .replace(colorMatch?.[0] ?? "", " ")
      .trim()
      .split(/\s+/u)
      .filter(Boolean)
      .map(points);
    if (lengths.length < 2 || lengths.length > 4 || lengths.some((length) => length === undefined))
      return void skip(name, `Unsupported shadow: ${value}.`);
    const [x = 0, y = 0, blur = 0, spread = 0] = lengths as number[];
    if (spread !== 0)
      diagnostics.push({
        severity: "info",
        variable: name,
        message: "Shadow spread is not supported and was dropped.",
      });
    const hex = convert.colorToHex(colorMatch?.[0] ?? "#000", { alpha: true });
    if (!hex) return void skip(name, `Unsupported shadow color: ${value}.`);
    const alpha = hex.length === 9 ? parseInt(hex.slice(7), 16) / 255 : 1;
    const angle = Math.round(((Math.atan2(y, x) * 180) / Math.PI + 360) % 360);
    return {
      color: hex.slice(1, 7).toUpperCase(),
      opacity: Math.round(alpha * 1000) / 1000,
      blur,
      angle: x === 0 && y === 0 ? 90 : angle,
      distance: Math.hypot(x, y),
    };
  }

  const colors: Record<string, string> = Object.create(null);
  const fontFamily: Record<string, string> = Object.create(null);
  const fontSize: Record<string, TailwindFontSizeValue> = Object.create(null);
  const fontWeight: Record<string, number> = Object.create(null);
  const lineHeight: Record<string, number> = Object.create(null);
  const letterSpacing: Record<string, number> = Object.create(null);
  const borderRadius: Record<string, number> = Object.create(null);
  const boxShadow: Record<string, Shadow> = Object.create(null);
  const sizing: Record<string, Dimension> = Object.create(null);
  const spacing: Record<string, number> = Object.create(null);

  for (const [name, raw] of vars) {
    const irrelevant = CANVAS_IRRELEVANT.find((prefix) => name === `--${prefix}` || name.startsWith(`--${prefix}-`));
    if (irrelevant) {
      skip(name, `--${irrelevant}-* has no meaning on a fixed presentation canvas.`);
      continue;
    }
    if (name.endsWith("-*")) {
      skip(name, "Namespace resets are ignored; the presentation preset's semantic utilities stay available.");
      continue;
    }
    if (/^--text-[^-]+(?:-[^-]+)*--/u.test(name)) continue; // read with its size below
    const value = resolved(name, raw);
    const [, namespace = "", key = ""] =
      /^--(color|font-weight|font|text|leading|tracking|radius|shadow|container|spacing)-(.+)$/u.exec(name) ??
      (name === "--spacing"
        ? [name, "spacing", ""]
        : name === "--radius" || name === "--shadow"
          ? [name, name.slice(2), "DEFAULT"]
          : []);
    if (namespace === "spacing" && key === "") {
      const step = points(value);
      if (step === undefined) {
        skip(name, `--spacing must be a static length, not ${value}.`);
        continue;
      }
      for (const multiple of SPACING_STEPS) spacing[String(multiple)] ??= Math.round(multiple * step * 1000) / 1000;
      continue;
    }
    if (!namespace) {
      skip(name, "Not a Tailwind theme namespace that PPTX UI imports.");
      continue;
    }
    if (!KEY.test(key)) {
      skip(name, `Unsupported utility key "${key}".`);
      continue;
    }
    switch (namespace) {
      case "color": {
        const hex = color(name, value);
        if (hex) colors[key] = hex;
        else if (!diagnostics.some((diagnostic) => diagnostic.variable === name))
          skip(name, `Cannot resolve ${value} as a static color.`);
        break;
      }
      case "font": {
        const family = concreteFamily(value);
        if (family) {
          fontFamily[key] = family;
          diagnostics.push({
            severity: "info",
            variable: name,
            message: `Using "${family}", the first named font in the stack.`,
          });
        } else skip(name, `${value} names only generic or system fonts; the preset font stays.`);
        break;
      }
      case "font-weight": {
        const weight = Number(value);
        if ([300, 400, 500, 600, 700, 800, 900].includes(weight)) fontWeight[key] = weight;
        else skip(name, `PPTX text supports weights 300 to 900 in steps of 100, not ${value}.`);
        break;
      }
      case "text": {
        const size = points(value);
        if (size === undefined) {
          skip(name, `Font sizes must be static lengths, not ${value}.`);
          break;
        }
        const extras: { lineHeight?: number; letterSpacing?: number } = {};
        const leading = vars.get(`${name}--line-height`);
        if (leading !== undefined) {
          const ratio = lineHeightRatio(resolved(`${name}--line-height`, leading), size);
          if (ratio === undefined) skip(`${name}--line-height`, `Unsupported line height ${leading}.`);
          else extras.lineHeight = ratio;
        }
        const tracking = vars.get(`${name}--letter-spacing`);
        if (tracking !== undefined) {
          const spacingPoints = trackingPoints(resolved(`${name}--letter-spacing`, tracking), size);
          if (spacingPoints === undefined) skip(`${name}--letter-spacing`, `Unsupported letter spacing ${tracking}.`);
          else extras.letterSpacing = spacingPoints;
        }
        if (vars.has(`${name}--font-weight`)) skip(`${name}--font-weight`, "Set the weight with a font-* utility.");
        fontSize[key] = Object.keys(extras).length > 0 ? [round(size), extras] : round(size);
        break;
      }
      case "leading": {
        const ratio = lineHeightRatio(value, undefined);
        if (ratio === undefined) skip(name, `Leading must be a unitless ratio, not ${value}.`);
        else lineHeight[key] = ratio;
        break;
      }
      case "tracking": {
        const reference = trackingFontSize * pointsPerPixel;
        const spacingPoints = trackingPoints(value, reference);
        if (spacingPoints === undefined) skip(name, `Unsupported letter spacing ${value}.`);
        else {
          letterSpacing[key] = spacingPoints;
          if (value.endsWith("em"))
            diagnostics.push({
              severity: "info",
              variable: name,
              message: `Converted em tracking to points at ${trackingFontSize}px text.`,
            });
        }
        break;
      }
      case "radius": {
        const radius = value === "calc(infinity * 1px)" ? 999 : points(value);
        if (radius === undefined) skip(name, `Radii must be static lengths, not ${value}.`);
        else borderRadius[key] = round(Math.max(0, radius));
        break;
      }
      case "shadow": {
        const result = shadow(name, value);
        if (result) boxShadow[key] = result;
        break;
      }
      case "container": {
        const width = points(value);
        if (width === undefined) skip(name, `Container sizes must be static lengths, not ${value}.`);
        else sizing[key] = round(width);
        break;
      }
      case "spacing": {
        const step = points(value);
        if (step === undefined) skip(name, `Spacing must be a static length, not ${value}.`);
        else spacing[key] = round(step);
        break;
      }
    }
  }

  function lineHeightRatio(value: string, size: number | undefined): number | undefined {
    const ratio = Number(value);
    if (Number.isFinite(ratio) && ratio > 0) return round(ratio);
    const length = points(value);
    return size !== undefined && length !== undefined && length > 0 ? round(length / size) : undefined;
  }

  function trackingPoints(value: string, size: number): number | undefined {
    const em = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))em$/u.exec(value);
    if (em) return round(Number(em[1]) * size);
    const length = points(value);
    return length === undefined ? undefined : round(length);
  }

  const theme = Object.fromEntries(
    Object.entries({
      colors,
      fontFamily,
      fontSize,
      fontWeight,
      lineHeight,
      letterSpacing,
      borderRadius,
      boxShadow,
      sizing,
      spacing,
    }).filter(([, record]) => Object.keys(record).length > 0),
  ) as TailwindThemeConfig;
  return { preset: { name: options.name ?? "tailwind-theme", theme }, diagnostics };
}

// System aliases and generic families resolve in a browser, not in a presentation viewer.
const GENERIC_FAMILY =
  /^(?:-apple-system|blinkmacsystemfont|system-ui|ui-[a-z-]+|serif|sans-serif|monospace|cursive|fantasy|math|emoji|fangsong|.*\bemoji\b.*|segoe ui symbol)$/iu;

function concreteFamily(stack: string): string | undefined {
  const families = stack.match(/"[^"]*"|'[^']*'|[^,]+/gu) ?? [];
  return families
    .map((family) =>
      family
        .trim()
        .replace(/^["']|["']$/gu, "")
        .trim(),
    )
    .find((family) => family !== "" && !GENERIC_FAMILY.test(family));
}

function round(value: number): number {
  return Math.round(value * 1000) / 1000;
}
