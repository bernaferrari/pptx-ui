import { createBrandTheme } from "pptx-ui/components";

// The same inks drive the artwork, the chart series and the type specimens.
export const ink = "#19172A";
export const paper = "#FAF6EB";
export const iris = "#6046D8";
export const lilac = "#C5B7FF";
export const coral = "#FF6846";
export const gold = "#FFD067";
export const researchTheme = createBrandTheme({
  name: "Afterglow",
  primary: iris,
  accent: coral,
  background: paper,
  foreground: ink,
  fontFamily: "Arial",
  slidePadding: 48,
});
