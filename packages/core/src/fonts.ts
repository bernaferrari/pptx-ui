import type { CompatibilityProfile, TextMeasurer } from "./types.js";

/** A viewer the font registry can reason about. */
export type FontViewer = "powerpoint" | "google-slides" | "keynote" | "libreoffice";

export const FONT_VIEWERS: readonly FontViewer[] = ["powerpoint", "google-slides", "keynote", "libreoffice"];

/** One font file used for local text measurement. Paths resolve against the process working directory. */
export interface FontFile {
  path: string;
  weight?: 300 | 400 | 500 | 600 | 700 | 800 | 900;
  italic?: boolean;
}

/**
 * Declares a font the deck uses: where to measure it from, which family to
 * measure with when it is not installed, and which viewers are known to have it.
 */
export interface FontRegistration {
  family: string;
  /** Font files registered with the text measurer before layout. */
  files?: readonly FontFile[];
  /**
   * The family to measure with when `family` is not installed on the build
   * machine. A declared fallback is reported as information, not a warning.
   */
  fallback?: string;
  /**
   * Viewers where this family is known to be installed, licensed or
   * distributed with the deck. Overrides the built-in viewer table.
   */
  availableIn?: readonly FontViewer[];
}

/** The registry entry carried into layout IR. File paths stay out of portable artifacts. */
export interface ResolvedFontRegistration {
  family: string;
  fallback?: string;
  availableIn?: readonly FontViewer[];
  hasFiles: boolean;
}

/**
 * Families metric-compatible with a font every Office viewer ships. Layout
 * measures the open family; PPTX export writes the viewer family so the file
 * never names a font PowerPoint or Google Slides lacks.
 */
export const METRIC_COMPATIBLE_FONTS: Readonly<Record<string, string>> = {
  "Liberation Sans": "Arial",
  "Liberation Serif": "Times New Roman",
  "Liberation Mono": "Courier New",
  Arimo: "Arial",
  Tinos: "Times New Roman",
  Cousine: "Courier New",
  Carlito: "Calibri",
  Caladea: "Cambria",
};

/** The family a PPTX file should name for a measured family. */
export function exportFontFamily(family: string): string {
  return Object.hasOwn(METRIC_COMPATIBLE_FONTS, family) ? (METRIC_COMPATIBLE_FONTS[family] ?? family) : family;
}

const COMMON_WEB_SAFE = ["Arial", "Courier New", "Georgia", "Times New Roman", "Trebuchet MS", "Verdana"];

/**
 * A conservative table of families each viewer ships without extra installs.
 * It is curated, not exhaustive: declare `availableIn` on a registration for
 * anything else you know is present (for example a corporate font, or any
 * Google Fonts family in Google Slides).
 */
export const VIEWER_FONTS: Readonly<Record<FontViewer, ReadonlySet<string>>> = {
  powerpoint: new Set([
    ...COMMON_WEB_SAFE,
    "Aptos",
    "Aptos Display",
    "Aptos Mono",
    "Calibri",
    "Calibri Light",
    "Cambria",
    "Candara",
    "Century Gothic",
    "Consolas",
    "Constantia",
    "Corbel",
    "Franklin Gothic Medium",
    "Garamond",
    "Gill Sans MT",
    "Segoe UI",
    "Tahoma",
  ]),
  "google-slides": new Set([
    ...COMMON_WEB_SAFE,
    "Arimo",
    "Calibri",
    "Cambria",
    "Caladea",
    "Carlito",
    "Comfortaa",
    "Cousine",
    "Inter",
    "Lato",
    "Lora",
    "Merriweather",
    "Montserrat",
    "Noto Sans",
    "Noto Serif",
    "Open Sans",
    "Oswald",
    "Playfair Display",
    "Poppins",
    "Raleway",
    "Roboto",
    "Roboto Mono",
    "Source Code Pro",
    "Tinos",
  ]),
  keynote: new Set([
    ...COMMON_WEB_SAFE,
    "Avenir",
    "Avenir Next",
    "Futura",
    "Gill Sans",
    "Helvetica",
    "Helvetica Neue",
    "Menlo",
    "Optima",
    "SF Mono",
  ]),
  libreoffice: new Set([
    "Liberation Sans",
    "Liberation Serif",
    "Liberation Mono",
    "Carlito",
    "Caladea",
    "DejaVu Sans",
    "DejaVu Serif",
    "DejaVu Sans Mono",
  ]),
};

/** The viewers a compatibility profile promises to serve. */
export function profileViewers(profile: CompatibilityProfile): readonly FontViewer[] {
  switch (profile) {
    case "native":
    case "powerpoint-safe":
      return ["powerpoint"];
    case "google-slides-safe":
      return ["google-slides"];
    case "portable":
      return ["powerpoint", "google-slides", "keynote"];
  }
}

/** Whether `family`, as written into the PPTX file, renders natively in `viewer`. */
export function fontAvailableIn(
  family: string,
  viewer: FontViewer,
  registrations: readonly ResolvedFontRegistration[] = [],
): boolean {
  const registration = registrations.find((entry) => entry.family === family);
  if (registration?.availableIn) return registration.availableIn.includes(viewer);
  const written = exportFontFamily(family);
  return VIEWER_FONTS[viewer].has(written) || VIEWER_FONTS[viewer].has(family);
}

export function resolveFontRegistrations(fonts: readonly FontRegistration[] | undefined): ResolvedFontRegistration[] {
  if (fonts === undefined) return [];
  if (!Array.isArray(fonts)) throw new TypeError("<Deck fonts> must be an array of font registrations.");
  const seen = new Set<string>();
  return fonts.map((font, index) => {
    if (typeof font?.family !== "string" || font.family.trim() === "") {
      throw new TypeError(`<Deck fonts>[${index}] needs a non-empty family.`);
    }
    if (seen.has(font.family)) throw new TypeError(`<Deck fonts> registers "${font.family}" twice.`);
    seen.add(font.family);
    for (const viewer of font.availableIn ?? []) {
      if (!FONT_VIEWERS.includes(viewer)) {
        throw new TypeError(
          `<Deck fonts> "${font.family}" lists unknown viewer "${String(viewer)}". Use one of ${FONT_VIEWERS.join(", ")}.`,
        );
      }
    }
    for (const file of font.files ?? []) {
      if (typeof file?.path !== "string" || file.path === "") {
        throw new TypeError(`<Deck fonts> "${font.family}" has a file without a path.`);
      }
    }
    return {
      family: font.family,
      ...(font.fallback === undefined ? {} : { fallback: font.fallback }),
      ...(font.availableIn === undefined ? {} : { availableIn: [...font.availableIn] }),
      hasFiles: (font.files?.length ?? 0) > 0,
    };
  });
}

/**
 * Apply the deck registry to a measurer: load registered files, then measure
 * with the declared fallback whenever a registered family is not installed.
 * The result keeps the requested family so lint can report the substitution.
 */
export function withFontRegistry(measurer: TextMeasurer, fonts: readonly FontRegistration[] | undefined): TextMeasurer {
  if (!fonts?.length) return measurer;
  const withFiles = fonts.filter((font) => (font.files?.length ?? 0) > 0);
  if (withFiles.length > 0) measurer.registerFonts?.(withFiles);
  const fallbacks = new Map(
    fonts.filter((font) => font.fallback !== undefined).map((font) => [font.family, font.fallback as string]),
  );
  if (fallbacks.size === 0) return measurer;
  return {
    name: measurer.name,
    measure(request) {
      const measured = measurer.measure(request);
      const fallback = fallbacks.get(request.style.fontFamily);
      if (!measured.fontMissing || fallback === undefined) return measured;
      const replacement = measurer.measure({ ...request, style: { ...request.style, fontFamily: fallback } });
      return {
        ...replacement,
        fontFamilyUsed: replacement.fontFamilyUsed ?? fallback,
        fontSubstituted: true,
        fontMissing: false,
      };
    },
    ...(measurer.registerFonts === undefined
      ? {}
      : { registerFonts: (entries: readonly FontRegistration[]) => measurer.registerFonts?.(entries) }),
  };
}
