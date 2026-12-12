import {
  token,
  type ColorValue,
  type Dimension,
  type EdgeValue,
  type FontValue,
  type RadiusValue,
  type TextStyle,
} from "../index.js";
import { pointBasedPreset } from "./preset.js";
import type {
  CompiledUtilities,
  ResolvedTailwindConfig,
  ResolvedTailwindTheme,
  TailwindConfig,
  TailwindDiagnostic,
  TailwindFontSizeValue,
  TailwindPreset,
  TailwindThemeConfig,
  UtilityCompileContext,
} from "./types.js";

const EMPTY_THEME: ResolvedTailwindTheme = {
  colors: {},
  spacing: {},
  sizing: {},
  fontFamily: {},
  fontSize: {},
  fontWeight: {},
  lineHeight: {},
  letterSpacing: {},
  borderRadius: {},
  boxShadow: {},
  opacity: {},
  zIndex: {},
  rotate: {},
};

function mergeRecord<T>(
  base: Readonly<Record<string, T>>,
  override?: Readonly<Record<string, T>>,
): Readonly<Record<string, T>> {
  return override ? { ...base, ...override } : base;
}

function mergeTheme(base: ResolvedTailwindTheme, override?: TailwindThemeConfig): ResolvedTailwindTheme {
  if (!override) return base;
  return {
    colors: mergeRecord(base.colors, override.colors),
    spacing: mergeRecord(base.spacing, override.spacing),
    sizing: mergeRecord(base.sizing, override.sizing),
    fontFamily: mergeRecord(base.fontFamily, override.fontFamily),
    fontSize: mergeRecord(base.fontSize, override.fontSize),
    fontWeight: mergeRecord(base.fontWeight, override.fontWeight),
    lineHeight: mergeRecord(base.lineHeight, override.lineHeight),
    letterSpacing: mergeRecord(base.letterSpacing, override.letterSpacing),
    borderRadius: mergeRecord(base.borderRadius, override.borderRadius),
    boxShadow: mergeRecord(base.boxShadow, override.boxShadow),
    opacity: mergeRecord(base.opacity, override.opacity),
    zIndex: mergeRecord(base.zIndex, override.zIndex),
    rotate: mergeRecord(base.rotate, override.rotate),
  };
}

function applyPreset(
  state: {
    theme: ResolvedTailwindTheme;
    aliases: Record<string, string>;
    utilities: Record<string, Readonly<TextStyle>>;
  },
  preset: TailwindPreset,
): void {
  state.theme = mergeTheme(state.theme, preset.theme);
  if (preset.aliases) Object.assign(state.aliases, preset.aliases);
  if (preset.utilities) Object.assign(state.utilities, preset.utilities);
}

export function resolveTailwindConfig(config: TailwindConfig = {}): ResolvedTailwindConfig {
  const state = {
    theme: EMPTY_THEME,
    aliases: {} as Record<string, string>,
    utilities: {} as Record<string, Readonly<TextStyle>>,
  };
  if (config.includeDefaultPreset !== false) applyPreset(state, pointBasedPreset);
  for (const preset of config.presets ?? []) applyPreset(state, preset);
  state.theme = mergeTheme(state.theme, config.theme);
  state.theme = mergeTheme(state.theme, config.theme?.extend);
  if (config.aliases) Object.assign(state.aliases, config.aliases);
  if (config.utilities) Object.assign(state.utilities, config.utilities);
  return {
    resolved: true,
    ...(config.deckTheme === undefined ? {} : { deckTheme: config.deckTheme }),
    theme: state.theme,
    aliases: state.aliases,
    utilities: state.utilities,
    unsupported: config.unsupported ?? "error",
    ...(config.onDiagnostic === undefined ? {} : { onDiagnostic: config.onDiagnostic }),
  };
}

/** Splits a utility list without breaking arbitrary values such as `w-[20 pt]`. */
export function splitClassNames(className: string): string[] {
  const output: string[] = [];
  let current = "";
  let bracketDepth = 0;
  let escaped = false;
  for (const character of className.trim()) {
    if (escaped) {
      current += character;
      escaped = false;
      continue;
    }
    if (character === "\\") {
      current += character;
      escaped = true;
      continue;
    }
    if (character === "[") bracketDepth += 1;
    if (character === "]") bracketDepth = Math.max(0, bracketDepth - 1);
    if (/\s/u.test(character) && bracketDepth === 0) {
      if (current) output.push(current);
      current = "";
    } else {
      current += character;
    }
  }
  if (current) output.push(current);
  return output;
}

function variantSeparatorIndex(value: string): number {
  let bracketDepth = 0;
  for (let index = 0; index < value.length; index += 1) {
    const character = value[index];
    if (character === "[") bracketDepth += 1;
    else if (character === "]") bracketDepth = Math.max(0, bracketDepth - 1);
    else if (character === ":" && bracketDepth === 0) return index;
  }
  return -1;
}

function normalizeArbitrary(value: string): string | undefined {
  if (!value.startsWith("[") || !value.endsWith("]")) return undefined;
  return value.slice(1, -1).replaceAll("_", " ").trim();
}

function parseTokenRef(value: string): ReturnType<typeof token> | undefined {
  const match = /^token\((colors|fonts|radii|shadows)\.([A-Za-z0-9_.-]+)\)$/u.exec(value);
  return match ? token(`${match[1]}.${match[2]}`) : undefined;
}

function parseDimension(value: string): Dimension | undefined {
  const arbitrary = normalizeArbitrary(value);
  const input = arbitrary ?? value;
  if (input === "auto") return "auto";
  const percent = /^(-?\d+(?:\.\d+)?)%$/u.exec(input);
  if (percent) return `${Number(percent[1])}%`;
  const match = /^(-?\d+(?:\.\d+)?)(pt|px|in|cm|mm)?$/u.exec(input);
  if (!match) return undefined;
  const numeric = Number(match[1]);
  const unit = match[2] ?? "pt";
  if (unit === "pt") return numeric;
  if (unit === "px") return numeric * 0.75;
  if (unit === "in") return numeric * 72;
  if (unit === "cm") return numeric * (72 / 2.54);
  return numeric * (72 / 25.4);
}

function negateDimension(value: Dimension): Dimension {
  if (typeof value === "number") return -value;
  if (value === "auto") return value;
  const numeric = Number(value.slice(0, -1));
  return `${-numeric}%`;
}

function parseNumber(value: string): number | undefined {
  const arbitrary = normalizeArbitrary(value);
  const input = arbitrary ?? value;
  if (!/^-?(?:\d+(?:\.\d+)?|\.\d+)(?:deg)?$/u.test(input)) return undefined;
  const parsed = Number(input.replace(/deg$/u, ""));
  return Number.isFinite(parsed) ? parsed : undefined;
}

function parseColor(value: string): ColorValue | undefined {
  const arbitrary = normalizeArbitrary(value);
  if (arbitrary === undefined || (/^-?\d/u.test(arbitrary) && !/^[0-9a-f]{6}$/iu.test(arbitrary))) return undefined;
  const input = arbitrary;
  const tokenRef = parseTokenRef(input);
  if (tokenRef?.path.startsWith("colors.")) return tokenRef as ColorValue;
  const hex = input.replace(/^#/, "");
  if (/^[0-9A-Fa-f]{3}$/u.test(hex) || /^[0-9A-Fa-f]{6}$/u.test(hex)) return hex.toUpperCase();
  return undefined;
}

function parseFont(value: string): FontValue | undefined {
  const arbitrary = normalizeArbitrary(value);
  if (arbitrary === undefined) return undefined;
  const tokenRef = parseTokenRef(arbitrary);
  if (tokenRef?.path.startsWith("fonts.")) return tokenRef as FontValue;
  const family = arbitrary.replace(/^['"]|['"]$/gu, "").trim();
  return family.length > 0 ? family : undefined;
}

function parseRadius(value: string): RadiusValue | undefined {
  const arbitrary = normalizeArbitrary(value);
  if (arbitrary === undefined) return undefined;
  const tokenRef = parseTokenRef(arbitrary);
  if (tokenRef?.path.startsWith("radii.")) return tokenRef as RadiusValue;
  const dimension = parseDimension(value);
  return typeof dimension === "number" ? dimension : undefined;
}

function asFontWeight(value: number): TextStyle["fontWeight"] | undefined {
  return [300, 400, 500, 600, 700, 800, 900].includes(value) ? (value as TextStyle["fontWeight"]) : undefined;
}

function edges(value: EdgeValue | undefined): [number, number, number, number] {
  if (value === undefined) return [0, 0, 0, 0];
  if (typeof value === "number") return [value, value, value, value];
  if (value.length === 2) return [value[0], value[1], value[0], value[1]];
  return [...value];
}

function setEdges(
  style: TextStyle,
  property: "padding" | "margin",
  sides: readonly (0 | 1 | 2 | 3)[],
  value: number,
): void {
  const current = edges(style[property]);
  for (const side of sides) current[side] = value;
  style[property] = current;
}

function own<T>(entries: Readonly<Record<string, T>>, key: string): T | undefined {
  return Object.hasOwn(entries, key) ? entries[key] : undefined;
}

function namedDimension(theme: ResolvedTailwindTheme, key: string): Dimension | undefined {
  if (key === "px") return 0.75;
  return own(theme.sizing, key) ?? own(theme.spacing, key) ?? parseDimension(key);
}

function namedSpacing(theme: ResolvedTailwindTheme, key: string): number | undefined {
  const direct = own(theme.spacing, key);
  if (direct !== undefined) return direct;
  const parsed = parseDimension(key);
  return typeof parsed === "number" ? parsed : undefined;
}

function namedColor(theme: ResolvedTailwindTheme, key: string): ColorValue | undefined {
  return own(theme.colors, key) ?? parseColor(key);
}

function parseAlpha(theme: ResolvedTailwindTheme, key: string): number | undefined {
  const configured = own(theme.opacity, key);
  if (configured !== undefined) return configured;
  const numeric = parseNumber(key);
  if (numeric === undefined) return undefined;
  const alpha = normalizeArbitrary(key) === undefined || numeric > 1 ? numeric / 100 : numeric;
  return alpha >= 0 && alpha <= 1 ? alpha : undefined;
}

/** `primary/50` → the color plus its own alpha, kept separate from whole-node opacity. */
function namedColorWithAlpha(
  theme: ResolvedTailwindTheme,
  key: string,
): { color: ColorValue; alpha?: number } | undefined {
  const slash = /^(.+)\/([^/]+)$/u.exec(key);
  if (slash) {
    const color = namedColor(theme, slash[1] ?? "");
    const alpha = parseAlpha(theme, slash[2] ?? "");
    return color === undefined || alpha === undefined ? undefined : { color, alpha };
  }
  const color = namedColor(theme, key);
  return color === undefined ? undefined : { color };
}

function namedRadius(theme: ResolvedTailwindTheme, key: string): RadiusValue | undefined {
  return own(theme.borderRadius, key) ?? parseRadius(key);
}

function fontSizeParts(value: TailwindFontSizeValue): {
  fontSize: number;
  lineHeight?: number;
  letterSpacing?: number;
} {
  if (typeof value === "number") return { fontSize: value };
  return {
    fontSize: value[0],
    ...(value[1].lineHeight === undefined ? {} : { lineHeight: value[1].lineHeight }),
    ...(value[1].letterSpacing === undefined ? {} : { letterSpacing: value[1].letterSpacing }),
  };
}

function isTextTarget(context: UtilityCompileContext): boolean {
  return (
    context.nodeType === undefined ||
    context.nodeType === "text" ||
    context.nodeType === "list" ||
    context.nodeType === "span"
  );
}

/** What an inline run may set; everything else belongs to the enclosing Text or List. */
const SPAN_STYLE_KEYS: ReadonlySet<string> = new Set([
  "color",
  "colorOpacity",
  "fontWeight",
  "italic",
  "underline",
  "strike",
  "fontFamily",
]);

function diagnostic(
  list: TailwindDiagnostic[],
  config: ResolvedTailwindConfig,
  context: UtilityCompileContext,
  className: string,
  code: TailwindDiagnostic["code"],
  message: string,
): void {
  const item: TailwindDiagnostic = {
    severity: "error",
    code,
    className,
    message,
    ...(context.nodeType === undefined ? {} : { nodeType: context.nodeType }),
    ...(context.path === undefined ? {} : { path: context.path }),
  };
  list.push(item);
  config.onDiagnostic?.(item);
}

function expandAlias(
  tokenName: string,
  config: ResolvedTailwindConfig,
  context: UtilityCompileContext,
  diagnostics: TailwindDiagnostic[],
  stack: readonly string[] = [],
): string[] {
  const alias = own(config.aliases, tokenName);
  if (!alias) return [tokenName];
  if (stack.includes(tokenName)) {
    diagnostic(
      diagnostics,
      config,
      context,
      tokenName,
      "alias-cycle",
      `Utility alias cycle: ${[...stack, tokenName].join(" → ")}.`,
    );
    return [];
  }
  return splitClassNames(alias).flatMap((entry) =>
    expandAlias(entry, config, context, diagnostics, [...stack, tokenName]),
  );
}

function applyTextOnly(
  rawClass: string,
  config: ResolvedTailwindConfig,
  context: UtilityCompileContext,
  diagnostics: TailwindDiagnostic[],
  apply: () => void,
): boolean {
  if (!isTextTarget(context)) {
    diagnostic(
      diagnostics,
      config,
      context,
      rawClass,
      "invalid-target",
      `${rawClass} is a text utility. Apply it to <Text>, not <${context.nodeType}>.`,
    );
    return true;
  }
  apply();
  return true;
}

function applyUtility(
  rawClass: string,
  style: TextStyle,
  props: Record<string, unknown>,
  config: ResolvedTailwindConfig,
  context: UtilityCompileContext,
  diagnostics: TailwindDiagnostic[],
): boolean {
  if (variantSeparatorIndex(rawClass) >= 0) {
    diagnostic(
      diagnostics,
      config,
      context,
      rawClass,
      "unsupported-variant",
      `Variants such as responsive, state and dark-mode prefixes are not presentation-safe. Use semantic components, ThemeProvider or a compile-time layout choice instead of ${rawClass}.`,
    );
    return true;
  }
  if (rawClass.startsWith("!")) {
    diagnostic(
      diagnostics,
      config,
      context,
      rawClass,
      "unsupported-variant",
      "The Tailwind !important modifier is not supported; explicit style props already win over className utilities.",
    );
    return true;
  }

  const custom = own(config.utilities, rawClass);
  if (custom) {
    Object.assign(style, custom);
    return true;
  }

  let negative = false;
  let className = rawClass;
  if (className.startsWith("-")) {
    negative = true;
    className = className.slice(1);
    if (!/^(?:m[xytrbl]?|inset(?:-[xy])?|top|right|bottom|left|rotate|tracking|z)-/u.test(className)) {
      diagnostic(diagnostics, config, context, rawClass, "invalid-value", "This utility cannot be negative.");
      return true;
    }
  }

  const exact: Record<string, () => void> = {
    flex: () => {},
    "flex-row": () => {
      style.flexDirection = "row";
    },
    "flex-col": () => {
      style.flexDirection = "column";
    },
    "flex-1": () => {
      style.flexGrow = 1;
      style.flexShrink = 1;
      style.flexBasis = 0;
    },
    "flex-auto": () => {
      style.flexGrow = 1;
      style.flexShrink = 1;
      style.flexBasis = "auto";
    },
    "flex-initial": () => {
      style.flexGrow = 0;
      style.flexShrink = 1;
      style.flexBasis = "auto";
    },
    "flex-none": () => {
      style.flexGrow = 0;
      style.flexShrink = 0;
      style.flexBasis = "auto";
    },
    grow: () => {
      style.flexGrow = 1;
    },
    "grow-0": () => {
      style.flexGrow = 0;
    },
    shrink: () => {
      style.flexShrink = 1;
    },
    "shrink-0": () => {
      style.flexShrink = 0;
    },
    relative: () => {
      style.position = "relative";
    },
    absolute: () => {
      style.position = "absolute";
    },
    "justify-start": () => {
      style.justifyContent = "start";
    },
    "justify-center": () => {
      style.justifyContent = "center";
    },
    "justify-end": () => {
      style.justifyContent = "end";
    },
    "justify-between": () => {
      style.justifyContent = "space-between";
    },
    "justify-around": () => {
      style.justifyContent = "space-around";
    },
    "justify-evenly": () => {
      style.justifyContent = "space-evenly";
    },
    "items-start": () => {
      style.alignItems = "start";
    },
    "items-center": () => {
      style.alignItems = "center";
    },
    "items-end": () => {
      style.alignItems = "end";
    },
    "items-stretch": () => {
      style.alignItems = "stretch";
    },
    "self-auto": () => {
      style.alignSelf = "auto";
    },
    "self-start": () => {
      style.alignSelf = "start";
    },
    "self-center": () => {
      style.alignSelf = "center";
    },
    "self-end": () => {
      style.alignSelf = "end";
    },
    "self-stretch": () => {
      style.alignSelf = "stretch";
    },
    "text-balance": () => {
      style.textWrap = "balance";
    },
    "text-wrap": () => {
      style.textWrap = "wrap";
    },
    "text-left": () => {
      style.textAlign = "left";
    },
    "text-center": () => {
      style.textAlign = "center";
    },
    "text-right": () => {
      style.textAlign = "right";
    },
    "text-justify": () => {
      style.textAlign = "justify";
    },
    underline: () => {
      (style as Record<string, unknown>).underline = true;
    },
    "no-underline": () => {
      (style as Record<string, unknown>).underline = false;
    },
    "line-through": () => {
      (style as Record<string, unknown>).strike = true;
    },
    italic: () => {
      style.italic = true;
    },
    "not-italic": () => {
      style.italic = false;
    },
    uppercase: () => {
      style.textTransform = "uppercase";
    },
    lowercase: () => {
      style.textTransform = "lowercase";
    },
    "normal-case": () => {
      style.textTransform = "none";
    },
    "align-top": () => {
      style.verticalAlign = "top";
    },
    "align-middle": () => {
      style.verticalAlign = "middle";
    },
    "align-bottom": () => {
      style.verticalAlign = "bottom";
    },
    truncate: () => {
      style.maxLines = 1;
      style.overflow = "truncate";
    },
    "whitespace-nowrap": () => {
      style.maxLines = 1;
    },
    "pptx-overflow-error": () => {
      style.overflow = "error";
    },
    "pptx-overflow-shrink": () => {
      style.overflow = "shrink";
    },
    "pptx-overflow-truncate": () => {
      style.overflow = "truncate";
    },
    "pptx-overflow-clip": () => {
      style.overflow = "clip";
    },
    "allow-overlap": () => {
      style.allowOverlap = true;
    },
    "allow-outside": () => {
      style.allowOutside = true;
    },
    border: () => {
      style.borderWidth = 1;
    },
    "border-0": () => {
      style.borderWidth = 0;
    },
    rounded: () => {
      style.borderRadius = config.theme.borderRadius.DEFAULT ?? 8;
    },
    shadow: () => {
      style.shadow = config.theme.boxShadow.DEFAULT ?? token("shadows.md");
    },
    "shadow-none": () => {
      delete style.shadow;
    },
    "bg-transparent": () => {
      if (context.nodeType === "slide") delete props.background;
      else delete style.backgroundColor;
    },
    "object-contain": () => {
      props.fit = "contain";
    },
    "object-cover": () => {
      props.fit = "cover";
    },
    "object-fill": () => {
      props.fit = "fill";
    },
  };
  const exactHandler = own(exact, className);
  if (exactHandler) {
    const textOnly =
      /^(text-|font-|leading-|tracking-|italic$|not-italic$|uppercase$|lowercase$|normal-case$|align-|truncate$|whitespace-|pptx-overflow-)/u.test(
        className,
      );
    if (textOnly) return applyTextOnly(rawClass, config, context, diagnostics, exactHandler);
    if (className.startsWith("object-") && context.nodeType !== undefined && context.nodeType !== "image") {
      diagnostic(diagnostics, config, context, rawClass, "invalid-target", `${rawClass} is only valid on <Image>.`);
      return true;
    }
    exactHandler();
    return true;
  }

  const spacingMatch = /^(p|px|py|pt|pr|pb|pl|m|mx|my|mt|mr|mb|ml)-(.+)$/u.exec(className);
  if (spacingMatch) {
    const prefix = spacingMatch[1];
    const key = spacingMatch[2] ?? "";
    const value = namedSpacing(config.theme, key);
    if (value === undefined) return false;
    if ((negative || value < 0) && prefix?.startsWith("p")) {
      diagnostic(diagnostics, config, context, rawClass, "invalid-value", "Padding cannot be negative.");
      return true;
    }
    const signed = negative ? -value : value;
    const property = prefix?.startsWith("p") ? "padding" : "margin";
    const sidesByPrefix: Record<string, readonly (0 | 1 | 2 | 3)[]> = {
      p: [0, 1, 2, 3],
      px: [1, 3],
      py: [0, 2],
      pt: [0],
      pr: [1],
      pb: [2],
      pl: [3],
      m: [0, 1, 2, 3],
      mx: [1, 3],
      my: [0, 2],
      mt: [0],
      mr: [1],
      mb: [2],
      ml: [3],
    };
    if (prefix) setEdges(style, property, sidesByPrefix[prefix] ?? [], signed);
    return true;
  }

  const gapMatch = /^(gap|gap-x|gap-y)-(.+)$/u.exec(className);
  if (gapMatch) {
    if (negative) {
      diagnostic(diagnostics, config, context, rawClass, "invalid-value", "Gap cannot be negative.");
      return true;
    }
    const value = namedSpacing(config.theme, gapMatch[2] ?? "");
    if (value === undefined) return false;
    if (value < 0) return false;
    if (gapMatch[1] === "gap-x") style.columnGap = value;
    else if (gapMatch[1] === "gap-y") style.rowGap = value;
    else style.gap = value;
    return true;
  }

  const sizeMatch = /^(w|h|min-w|max-w|min-h|max-h|basis)-(.+)$/u.exec(className);
  if (sizeMatch) {
    const value = namedDimension(config.theme, sizeMatch[2] ?? "");
    if (value === undefined) return false;
    if (negative || String(value).startsWith("-")) {
      diagnostic(diagnostics, config, context, rawClass, "invalid-value", `${sizeMatch[1]} cannot be negative.`);
      return true;
    }
    const propertyByPrefix = {
      w: "width",
      h: "height",
      "min-w": "minWidth",
      "max-w": "maxWidth",
      "min-h": "minHeight",
      "max-h": "maxHeight",
      basis: "flexBasis",
    } as const;
    const property = propertyByPrefix[sizeMatch[1] as keyof typeof propertyByPrefix];
    style[property] = value;
    return true;
  }

  const positionMatch = /^(inset|inset-x|inset-y|top|right|bottom|left)-(.+)$/u.exec(className);
  if (positionMatch) {
    const value = namedDimension(config.theme, positionMatch[2] ?? "");
    if (value === undefined) return false;
    const signed: Dimension = negative ? negateDimension(value) : value;
    const prefix = positionMatch[1];
    if (prefix === "inset" || prefix === "inset-y" || prefix === "top") style.top = signed;
    if (prefix === "inset" || prefix === "inset-x" || prefix === "right") style.right = signed;
    if (prefix === "inset" || prefix === "inset-y" || prefix === "bottom") style.bottom = signed;
    if (prefix === "inset" || prefix === "inset-x" || prefix === "left") style.left = signed;
    return true;
  }

  const backgroundMatch = /^bg-(.+)$/u.exec(className);
  if (backgroundMatch) {
    const paint = namedColorWithAlpha(config.theme, backgroundMatch[1] ?? "");
    if (paint === undefined) return false;
    if (context.nodeType === "slide") {
      if (paint.alpha !== undefined) {
        diagnostic(
          diagnostics,
          config,
          context,
          rawClass,
          "invalid-target",
          "A slide background takes no alpha modifier. Put a translucent surface inside the slide instead.",
        );
        return true;
      }
      props.background = paint.color;
    } else {
      style.backgroundColor = paint.color;
      if (paint.alpha === undefined) delete style.backgroundOpacity;
      else style.backgroundOpacity = paint.alpha;
    }
    return true;
  }

  const textMatch = /^text-(.+)$/u.exec(className);
  if (textMatch) {
    return applyTextOnly(rawClass, config, context, diagnostics, () => {
      const key = textMatch[1] ?? "";
      const size = own(config.theme.fontSize, key);
      if (size !== undefined) {
        Object.assign(style, fontSizeParts(size));
        return;
      }
      const arbitrary = normalizeArbitrary(key);
      if (arbitrary !== undefined) {
        const color = parseColor(key);
        if (color !== undefined) {
          style.color = color;
          return;
        }
        const dimension = parseDimension(key);
        if (typeof dimension === "number") {
          if (dimension <= 0) {
            diagnostic(diagnostics, config, context, rawClass, "invalid-value", "Font size must be positive.");
            return;
          }
          style.fontSize = dimension;
          return;
        }
      }
      const paint = namedColorWithAlpha(config.theme, key);
      if (paint !== undefined) {
        style.color = paint.color;
        if (paint.alpha === undefined) delete style.colorOpacity;
        else style.colorOpacity = paint.alpha;
      } else
        diagnostic(diagnostics, config, context, rawClass, "unknown-utility", `Unknown text size or color: ${key}.`);
    });
  }

  const fontMatch = /^font-(.+)$/u.exec(className);
  if (fontMatch) {
    return applyTextOnly(rawClass, config, context, diagnostics, () => {
      const key = fontMatch[1] ?? "";
      const weight = own(config.theme.fontWeight, key) ?? parseNumber(key);
      if (weight !== undefined) {
        const valid = asFontWeight(weight);
        if (valid === undefined)
          diagnostic(
            diagnostics,
            config,
            context,
            rawClass,
            "invalid-value",
            `Font weight ${weight} is not supported by the PPTX text model.`,
          );
        else style.fontWeight = valid;
        return;
      }
      const family = own(config.theme.fontFamily, key) ?? parseFont(key);
      if (family !== undefined) style.fontFamily = family;
      else
        diagnostic(diagnostics, config, context, rawClass, "unknown-utility", `Unknown font family or weight: ${key}.`);
    });
  }

  const leadingMatch = /^leading-(.+)$/u.exec(className);
  if (leadingMatch) {
    return applyTextOnly(rawClass, config, context, diagnostics, () => {
      const key = leadingMatch[1] ?? "";
      const value = own(config.theme.lineHeight, key) ?? parseNumber(key);
      if (value === undefined || value <= 0)
        diagnostic(diagnostics, config, context, rawClass, "invalid-value", `Invalid line height: ${key}.`);
      else style.lineHeight = value;
    });
  }

  const trackingMatch = /^tracking-(.+)$/u.exec(className);
  if (trackingMatch) {
    return applyTextOnly(rawClass, config, context, diagnostics, () => {
      const key = trackingMatch[1] ?? "";
      const value = own(config.theme.letterSpacing, key) ?? parseDimension(key);
      if (typeof value !== "number")
        diagnostic(diagnostics, config, context, rawClass, "invalid-value", `Invalid letter spacing: ${key}.`);
      else style.letterSpacing = negative ? -value : value;
    });
  }

  const maxLinesMatch = /^(?:line-clamp|max-lines)-(\d+)$/u.exec(className);
  if (maxLinesMatch) {
    return applyTextOnly(rawClass, config, context, diagnostics, () => {
      const value = Number(maxLinesMatch[1]);
      if (value < 1)
        diagnostic(diagnostics, config, context, rawClass, "invalid-value", "Maximum lines must be at least 1.");
      else {
        style.maxLines = value;
        if (className.startsWith("line-clamp-")) style.overflow = "truncate";
      }
    });
  }

  const borderMatch = /^border-(.+)$/u.exec(className);
  if (borderMatch) {
    const key = borderMatch[1] ?? "";
    const paint = namedColorWithAlpha(config.theme, key);
    if (paint !== undefined) {
      style.borderColor = paint.color;
      if (paint.alpha === undefined) delete style.borderOpacity;
      else style.borderOpacity = paint.alpha;
      return true;
    }
    const width = key === "px" ? 0.75 : parseDimension(key);
    if (typeof width === "number" && width >= 0) {
      style.borderWidth = width;
      return true;
    }
    return false;
  }

  const roundedMatch = /^rounded-(.+)$/u.exec(className);
  if (roundedMatch) {
    const value = namedRadius(config.theme, roundedMatch[1] ?? "");
    if (value === undefined || (typeof value === "number" && value < 0)) return false;
    style.borderRadius = value;
    return true;
  }

  const shadowMatch = /^shadow-(.+)$/u.exec(className);
  if (shadowMatch) {
    const value = own(config.theme.boxShadow, shadowMatch[1] ?? "");
    if (value === undefined) return false;
    style.shadow = value;
    return true;
  }

  const opacityMatch = /^opacity-(.+)$/u.exec(className);
  if (opacityMatch) {
    const key = opacityMatch[1] ?? "";
    const configured = own(config.theme.opacity, key);
    const numeric = parseNumber(key);
    const opacity =
      configured ??
      (numeric === undefined
        ? undefined
        : normalizeArbitrary(key) === undefined || numeric > 1
          ? numeric / 100
          : numeric);
    if (opacity === undefined || opacity < 0 || opacity > 1) return false;
    style.opacity = opacity;
    return true;
  }

  const zMatch = /^z-(.+)$/u.exec(className);
  if (zMatch) {
    const value = own(config.theme.zIndex, zMatch[1] ?? "") ?? parseNumber(zMatch[1] ?? "");
    if (value === undefined) return false;
    style.zIndex = negative ? -value : value;
    return true;
  }

  const rotateMatch = /^rotate-(.+)$/u.exec(className);
  if (rotateMatch) {
    const value = own(config.theme.rotate, rotateMatch[1] ?? "") ?? parseNumber(rotateMatch[1] ?? "");
    if (value === undefined) return false;
    style.rotate = negative ? -value : value;
    return true;
  }

  const fillMatch = /^fill-(.+)$/u.exec(className);
  if (fillMatch) {
    const paint = namedColorWithAlpha(config.theme, fillMatch[1] ?? "");
    if (paint === undefined) return false;
    if (context.nodeType === "slide" && paint.alpha !== undefined) {
      diagnostic(
        diagnostics,
        config,
        context,
        rawClass,
        "invalid-target",
        "A slide background takes no alpha modifier. Put a translucent surface inside the slide instead.",
      );
      return true;
    }
    if (context.nodeType === "shape") props.fill = paint.color;
    else if (context.nodeType === "slide") props.background = paint.color;
    else style.backgroundColor = paint.color;
    if (context.nodeType !== "slide") {
      if (paint.alpha === undefined) delete style.backgroundOpacity;
      else style.backgroundOpacity = paint.alpha;
    }
    return true;
  }

  const strokeMatch = /^stroke-(.+)$/u.exec(className);
  if (strokeMatch) {
    if (negative) return false;
    const key = strokeMatch[1] ?? "";
    const paint = namedColorWithAlpha(config.theme, key);
    const color = paint?.color;
    if (paint?.alpha !== undefined && context.nodeType !== "shape") {
      diagnostic(
        diagnostics,
        config,
        context,
        rawClass,
        "invalid-target",
        `${rawClass}: a stroke alpha is only supported on <Shape>. Use opacity on a <Line>.`,
      );
      return true;
    }
    const parsedWidth = parseNumber(key);
    const width = parsedWidth !== undefined && parsedWidth >= 0 ? parsedWidth : undefined;
    if (context.nodeType === "line") {
      if (color !== undefined) props.color = color;
      else if (width !== undefined) props.width = width;
      else return false;
      return true;
    }
    if (context.nodeType === "shape") {
      if (color !== undefined) {
        props.stroke = color;
        if (paint?.alpha === undefined) delete style.borderOpacity;
        else style.borderOpacity = paint.alpha;
      } else if (width !== undefined) props.strokeWidth = width;
      else return false;
      return true;
    }
    diagnostic(
      diagnostics,
      config,
      context,
      rawClass,
      "invalid-target",
      `${rawClass} is only valid on <Shape> or <Line>.`,
    );
    return true;
  }

  return false;
}

export class TailwindCompilationError extends Error {
  readonly diagnostics: readonly TailwindDiagnostic[];

  constructor(diagnostics: readonly TailwindDiagnostic[]) {
    const details = diagnostics
      .map((item) => `${item.path ? `${item.path}: ` : ""}${item.className} — ${item.message}`)
      .join("\n");
    super(`Unable to compile presentation utility classes:\n${details}`);
    this.name = "TailwindCompilationError";
    this.diagnostics = diagnostics;
  }
}

/**
 * Compiles the presentation-safe Tailwind subset left-to-right. Later utilities
 * override earlier utilities; an explicit JSX style prop is merged afterwards.
 */
export function compileClassName(
  className: string,
  configInput: TailwindConfig | ResolvedTailwindConfig = {},
  context: UtilityCompileContext = {},
): CompiledUtilities {
  const config =
    "resolved" in configInput && configInput.resolved === true
      ? (configInput as ResolvedTailwindConfig)
      : resolveTailwindConfig(configInput as TailwindConfig);
  const style: TextStyle = {};
  const props: Record<string, unknown> = {};
  const diagnostics: TailwindDiagnostic[] = [];

  const expanded = splitClassNames(className).flatMap((entry) => expandAlias(entry, config, context, diagnostics));
  for (const utility of expanded) {
    const before = new Set([...Object.keys(style), ...Object.keys(props)]);
    const handled = applyUtility(utility, style, props, config, context, diagnostics);
    const record = style as Record<string, unknown>;
    if (handled && (context.nodeType === "span" || record.underline !== undefined || record.strike !== undefined)) {
      const added = [...Object.keys(style), ...Object.keys(props)].filter((key) => !before.has(key));
      const misplaced =
        context.nodeType === "span"
          ? added.filter((key) => !SPAN_STYLE_KEYS.has(key))
          : added.filter((key) => key === "underline" || key === "strike");
      if (misplaced.length > 0) {
        for (const key of misplaced) {
          delete record[key];
          delete props[key];
        }
        diagnostic(
          diagnostics,
          config,
          context,
          utility,
          "invalid-target",
          context.nodeType === "span"
            ? `${utility} cannot style an inline run. A <Span> takes color, weight, italic, underline, line-through and font family; put size and spacing on the enclosing <Text> or <List>.`
            : `${utility} styles an inline run. Wrap the words in <Span className="${utility}">.`,
        );
      }
    }
    if (!handled) {
      diagnostic(
        diagnostics,
        config,
        context,
        utility,
        "unknown-utility",
        `Unknown or unsupported presentation utility: ${utility}. Use a supported static utility, an arbitrary point value, or an explicit style prop.`,
      );
    }
  }

  if (config.unsupported === "error" && diagnostics.some((item) => item.severity === "error")) {
    throw new TailwindCompilationError(diagnostics);
  }
  return { style, props, diagnostics };
}

/** Programmatic shorthand for source-owned component recipes. */
export function tw(className: string, config: TailwindConfig = {}): TextStyle {
  return compileClassName(className, config).style;
}

/**
 * Compiles a utility list without throwing so agents and migration tools can
 * inspect the resulting styles and diagnostics before committing a patch.
 */
export function inspectClassName(
  className: string,
  config: TailwindConfig = {},
  context: UtilityCompileContext = {},
): CompiledUtilities {
  return compileClassName(className, { ...config, unsupported: "ignore" }, context);
}
