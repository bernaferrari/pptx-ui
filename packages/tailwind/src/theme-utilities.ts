import { token, type ColorValue, type RadiusValue, type ThemeOverride } from "@pptx-ui/core";
import type { TailwindConfig } from "./types.js";

const kebab = (key: string) => key.replace(/([A-Z]|\d+)/gu, "-$1").toLowerCase();

/**
 * Expose every color and radius in a deck theme as utilities, so a custom
 * theme color such as `event` gets `bg-event`, `text-event` and `fill-event`,
 * and a radius `xl` gets `rounded-xl`. The config also sets that theme on the
 * wrapped Deck. Works with any theme: one you wrote, `createBrandTheme` or a
 * theme read from a stylesheet.
 */
export function themeUtilities(theme: ThemeOverride): TailwindConfig {
  const colors: Record<string, ColorValue> = Object.create(null);
  for (const key of Object.keys(theme.colors ?? {})) colors[kebab(key)] = token(`colors.${key}`);
  const borderRadius: Record<string, RadiusValue> = Object.create(null);
  for (const key of Object.keys(theme.radii ?? {})) borderRadius[key] = token(`radii.${key}`);
  return { deckTheme: theme, theme: { extend: { colors, borderRadius } } };
}
