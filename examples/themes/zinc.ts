import { createBrandTheme, extendTheme } from "pptx-ui/components";

/**
 * A neutral theme after shadcn/ui's zinc palette: white surfaces, hairline
 * zinc borders, near-black primary, small radii and barely-there shadows.
 * Color comes from the chart palette and status inks, not from chrome.
 *
 * This file is yours. Change any value; every component reads these tokens.
 */
export const zincTheme = extendTheme(
  createBrandTheme({
    name: "Zinc",
    primary: "#18181B",
    accent: "#2A9D90",
    background: "#FFFFFF",
    foreground: "#09090B",
    mode: "light",
    fontFamily: "Liberation Sans",
    slidePadding: 44,
    colors: {
      card: "#FFFFFF",
      cardForeground: "#09090B",
      muted: "#F4F4F5",
      mutedForeground: "#71717A",
      secondary: "#F4F4F5",
      secondaryForeground: "#18181B",
      border: "#E4E4E7",
      ring: "#A1A1AA",
      primaryForeground: "#FAFAFA",
      chart1: "#E76E50",
      chart2: "#2A9D90",
      chart3: "#274754",
      chart4: "#E8C468",
      chart5: "#F4A462",
    },
  }),
  {
    radii: { sm: 4, md: 6, lg: 10, xl: 14 },
    shadows: {
      sm: { color: "#09090B", opacity: 0.05, blur: 3, angle: 90, distance: 1 },
      md: { color: "#09090B", opacity: 0.08, blur: 8, angle: 90, distance: 2 },
      lg: { color: "#09090B", opacity: 0.1, blur: 16, angle: 90, distance: 4 },
    },
  },
);
