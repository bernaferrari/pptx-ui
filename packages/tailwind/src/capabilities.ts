export const TAILWIND_CAPABILITIES_SCHEMA_VERSION = 1 as const;

/**
 * Machine-readable authoring contract for coding agents, registry tooling and
 * documentation generators. It describes the supported families and policies;
 * `inspectClassName` remains the source of truth for a concrete utility list.
 */
export const tailwindCapabilities = Object.freeze({
  schemaVersion: TAILWIND_CAPABILITIES_SCHEMA_VERSION,
  format: "pptx-ui-tailwind-capabilities/v0.1",
  staticOnly: true,
  canonicalUnit: "pt",
  cssPixelToPoint: 0.75,
  defaultSpacingStep: 4,
  defaultUnsupportedMode: "error",
  precedence: Object.freeze([
    "default preset",
    "project presets",
    "theme",
    "theme.extend",
    "aliases and custom utilities",
    "className left-to-right",
    "explicit style and primitive props",
  ]),
  arbitraryUnits: Object.freeze(["pt", "px", "in", "cm", "mm", "%"]),
  supportedUtilityFamilies: Object.freeze([
    "flex direction, growth, shrink and basis",
    "alignment and justification",
    "relative and absolute positioning",
    "padding, margin and gaps",
    "width, height and min/max sizing",
    "semantic and arbitrary colors",
    "font family, size, weight, line height and tracking",
    "text alignment, transform, maximum lines and overflow policy",
    "borders, radii, shadows, opacity, rotation and z-index",
    "image object fitting",
    "native shape fill and shape/line stroke",
    "presentation overlap and out-of-slide policy",
  ]),
  unsupportedVariantFamilies: Object.freeze([
    "responsive breakpoints",
    "hover, focus and interaction states",
    "dark-mode and color-scheme variants",
    "pseudo-elements and selector variants",
    "important modifier",
  ]),
  unsupportedCssFamilies: Object.freeze([
    "arbitrary CSS declarations",
    "CSS Grid semantics",
    "filters and backdrop filters",
    "blend modes",
    "browser cascade and selectors",
    "runtime media queries",
  ]),
  targetRules: Object.freeze({
    text: "Typography utilities require <Text>.",
    image: "object-* utilities require <Image>.",
    shape: "fill-* and stroke-* patch native shape paint.",
    line: "stroke-* patches native line color or width.",
    slide: "bg-* patches the native slide background; layout utilities patch the slide root.",
  }),
});
