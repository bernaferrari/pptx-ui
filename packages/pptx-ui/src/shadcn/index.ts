// oxlint-disable-next-line typescript/triple-slash-reference -- keeps the `?raw` module declaration in the emitted types
/// <reference path="../../css-raw.d.ts" preserve="true" />
import { convert, utils } from "@asamuzakjp/css-color";
import { parse, type Declaration } from "postcss";
import { compositeHexColor, defaultTheme, ensureColorContrast, type ThemeOverride } from "@pptx-ui/core";

export interface ShadcnThemeOptions {
  mode?: "light" | "dark";
  /** Explicit opaque backdrop for CSS colors with alpha. */
  compositeOn?: "background" | "card" | `#${string}`;
  /** CSS root font size in pixels for rem radii. */
  rootFontSize?: number;
}

export interface ShadcnThemeResult {
  /** Pass to `<Deck theme={theme}>`. Every shadcn color, including custom aliases, becomes a theme color. */
  theme: ThemeOverride;
  /** Translucent colors that were composited onto an opaque backdrop. */
  diagnostics: { variable: string; message: string }[];
}

const standardColors = new Set([
  ...Object.keys(defaultTheme.colors).map((key) => key.replace(/([A-Z]|\d+)/gu, "-$1").toLowerCase()),
  "popover",
  "popover-foreground",
  "input",
  "sidebar",
  "sidebar-background",
  "sidebar-foreground",
  "sidebar-primary",
  "sidebar-primary-foreground",
  "sidebar-accent",
  "sidebar-accent-foreground",
  "sidebar-border",
  "sidebar-ring",
]);

function paletteVariables(css: string, mode: "light" | "dark"): Map<string, string> {
  const base = new Map<string, Declaration>();
  const dark = new Map<string, Declaration>();
  const theme = new Map<string, Declaration>();
  parse(css).walkDecls(/^--/u, (decl) => {
    const parent = decl.parent;
    if (!parent) return;
    // Layout styles, nested components, media queries and imported files are outside the palette.
    let darkMedia = false;
    let ancestor = parent.parent;
    while (ancestor && ancestor.type !== "root") {
      if (ancestor.type !== "atrule") return;
      if (ancestor.name === "media" && /^\(\s*prefers-color-scheme\s*:\s*dark\s*\)$/u.test(ancestor.params))
        darkMedia = true;
      else if (ancestor.name !== "layer") return;
      ancestor = ancestor.parent;
    }
    const selectors = parent.type === "rule" ? parent.selectors : [];
    const scopes = [];
    if (parent.type === "atrule" && parent.name === "theme" && ["", "inline", "static"].includes(parent.params))
      scopes.push(theme);
    if (selectors.includes(":root")) scopes.push(darkMedia ? dark : base);
    if (
      selectors.some((selector) =>
        /^(?:(?:html|:root)?\.dark|(?:html|:root)?\[data-theme\s*=\s*["']?dark["']?\])$/u.test(selector),
      )
    ) {
      scopes.push(dark);
    }
    for (const scope of scopes) {
      if (!scope.get(decl.prop)?.important || decl.important) scope.set(decl.prop, decl);
    }
  });
  if (mode === "dark" && !dark.size)
    throw new Error("Requested a dark shadcn theme, but the stylesheet has no dark palette.");
  const vars = new Map([...theme, ...base]);
  if (mode === "dark") {
    for (const [name, decl] of dark) {
      if (!base.get(name)?.important || decl.important) vars.set(name, decl);
    }
  }
  return new Map([...vars].map(([name, decl]) => [name, decl.value]));
}

function colorHex(variable: string, value: string): string {
  const legacyHsl = /^[+-]?[\d.]+(?:deg)?\s+[\d.]+%\s+[\d.]+%(?:\s*\/\s*[\d.]+%?)?$/u;
  if (/^transparent$/iu.test(value)) return "00000000";
  const css = legacyHsl.test(value) ? `hsl(${value})` : value;
  // These keywords depend on a browser or its platform palette.
  const hex = /^(?:currentcolor|inherit|initial|unset|revert)$/iu.test(css)
    ? null
    : convert.colorToHex(css, { alpha: true });
  if (!hex) throw new Error(`Cannot resolve ${variable} as a static CSS color: ${value}`);
  return hex.slice(1).toUpperCase();
}

/**
 * Read a shadcn/ui stylesheet (`:root`, optional `.dark`, Tailwind v4 `@theme`
 * aliases) and return a deck theme. Runs once, before compilation.
 */
export function importShadcnTheme(css: string, options: ShadcnThemeOptions = {}): ShadcnThemeResult {
  const mode = options.mode ?? "light";
  const rootFontSize = options.rootFontSize ?? 16;
  if (mode !== "light" && mode !== "dark") throw new Error("Choose light or dark for the shadcn theme.");
  if (!Number.isFinite(rootFontSize) || rootFontSize <= 0)
    throw new Error("rootFontSize must be a positive CSS pixel length.");
  const vars = paletteVariables(css, mode);
  const customProperty = Object.fromEntries(vars);
  const dimension = { rem: rootFontSize };
  const diagnostics: ShadcnThemeResult["diagnostics"] = [];
  const colors: Record<string, string> = Object.create(null);
  const radii: Record<string, number> = Object.create(null);

  function resolved(name: string): string {
    const value = vars.get(name);
    if (value === undefined) throw new Error(`Missing shadcn theme variable ${name}.`);
    let result: string;
    try {
      result = utils.cssVar(value, { customProperty, dimension });
    } catch (cause) {
      throw new Error(`Cannot resolve ${name} (${value}). Check its variable references for a cycle.`, { cause });
    }
    if (!result || result.includes("var("))
      throw new Error(`Cannot resolve ${name} (${value}). Supply its referenced CSS variables.`);
    return result.trim();
  }

  function radius(name: string): number {
    const value = utils.cssCalc(resolved(name), { dimension });
    if (name === "--radius-full" && value === "50%") return defaultTheme.radii.full ?? 999;
    const match = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(px|pt|rem)?$/u.exec(value);
    if (!match || (!match[2] && Number(match[1]) !== 0))
      throw new Error(`Unsupported radius ${name}: ${value}. Use a static rem, px or pt length.`);
    const numeric = Number(match[1]);
    const points = match[2] === "rem" ? numeric * rootFontSize * 0.75 : match[2] === "px" ? numeric * 0.75 : numeric;
    return Math.max(0, points);
  }

  function opaque(name: string): string {
    const value = resolved(name);
    const foreground = vars.has("--color-foreground") ? "--color-foreground" : "--foreground";
    if (/^currentcolor$/iu.test(value)) {
      diagnostics.push({ variable: name, message: "Resolved currentColor from the theme foreground." });
      const ink = vars.has(foreground) && foreground !== name ? resolved(foreground) : "";
      return ink && !/^currentcolor$/iu.test(ink)
        ? colorHex(foreground, ink).slice(0, 6)
        : defaultTheme.colors.foreground;
    }
    const hex = colorHex(name, value);
    if (hex.length === 6 || hex.endsWith("FF")) return hex.slice(0, 6);
    const backdrop = options.compositeOn ?? "background";
    const baseName = vars.has(`--color-${backdrop}`) ? `--color-${backdrop}` : `--${backdrop}`;
    const fallback = backdrop === "card" ? defaultTheme.colors.card : defaultTheme.colors.background;
    const base = backdrop.startsWith("#")
      ? colorHex("compositeOn", backdrop)
      : vars.has(baseName) && baseName !== name
        ? colorHex(baseName, resolved(baseName))
        : fallback;
    if (base.length !== 6 && !base.endsWith("FF")) throw new Error(`compositeOn (${backdrop}) must be opaque.`);
    diagnostics.push({ variable: name, message: `Composited translucent color on ${backdrop}.` });
    return compositeHexColor(hex.slice(0, 6), base.slice(0, 6), parseInt(hex.slice(6), 16) / 255);
  }

  // A Tailwind v4 alias defines the utility's value. Legacy shadcn files expose the base name directly.
  const colorNames = new Set(
    [...vars.keys()].flatMap((key) =>
      key.startsWith("--color-") ? [key.slice(8)] : standardColors.has(key.slice(2)) ? [key.slice(2)] : [],
    ),
  );
  for (const name of colorNames) {
    if (!/^[a-z][a-z0-9-]*$/u.test(name)) throw new Error(`Unsupported shadcn color name: ${name}`);
    const key = name.replace(/-([a-z0-9])/gu, (_, part: string) => part.toUpperCase());
    if (key in Object.prototype || Object.hasOwn(colors, key)) throw new Error(`Ambiguous shadcn color name: ${name}`);
    const variable = vars.has(`--color-${name}`) ? `--color-${name}` : `--${name}`;
    colors[key] = opaque(variable);
  }
  if (!colorNames.size)
    throw new Error("No shadcn colors found. Supply :root color variables or an @theme color namespace.");
  for (const family of ["primary", "accent", "destructive", "success", "warning", "info"]) {
    const color = colors[family];
    if (color && colors[`${family}Ink`] === undefined) {
      colors[`${family}Ink`] = ensureColorContrast(color, [colors.background ?? defaultTheme.colors.background]);
    }
  }
  if (vars.has("--radius")) radii.lg = radius("--radius");
  for (const name of vars.keys()) {
    if (!name.startsWith("--radius-")) continue;
    const size = name.slice(9);
    if (!/^[a-z0-9-]+$/u.test(size) || size in Object.prototype)
      throw new Error(`Unsupported shadcn radius name: ${name}`);
    radii[size] = radius(name);
  }
  const fonts: Record<string, string> = {};
  for (const family of ["sans", "mono"]) {
    const variable = `--font-${family}`;
    if (!vars.has(variable)) continue;
    const match = /^(?:"([^"]+)"|'([^']+)'|([^,]+))/u.exec(resolved(variable));
    const name = (match?.[1] ?? match?.[2] ?? match?.[3])?.trim();
    if (name) fonts[family] = name;
  }
  const theme = { name: `shadcn (${mode})`, colors, radii, ...(Object.keys(fonts).length > 0 ? { fonts } : {}) };
  return { theme, diagnostics };
}

export {
  importTailwindTheme,
  type TailwindThemeDiagnostic,
  type TailwindThemeImportOptions,
  type TailwindThemeImportResult,
} from "./tailwind-theme.js";
