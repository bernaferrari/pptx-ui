import type { ReactElement, ReactNode } from "react";
import { Tailwind as transform } from "./transform.js";
import type { TailwindConfig } from "./types.js";

/** React JSX types for the same semantic transform used by the independent JSX runtime. */
export const Tailwind = transform as unknown as (props: {
  config?: TailwindConfig;
  children?: ReactNode;
}) => ReactElement;
export { themeUtilities } from "./theme-utilities.js";
