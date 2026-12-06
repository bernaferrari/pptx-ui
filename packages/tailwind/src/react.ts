import { Fragment, createElement, type ReactElement, type ReactNode } from "react";
import { PPTX_UI_TREE_TRANSFORM } from "@pptx-ui/core";
import { applyTailwindTransform } from "./transform.js";
import type { TailwindConfig } from "./types.js";

/** Expand presentation utilities after React has evaluated the child components. */
export function Tailwind({ children }: { config?: TailwindConfig; children?: ReactNode }): ReactElement {
  return createElement(Fragment, null, children);
}

Object.defineProperty(Tailwind, PPTX_UI_TREE_TRANSFORM, { value: applyTailwindTransform });
export { themeUtilities } from "./theme-utilities.js";
