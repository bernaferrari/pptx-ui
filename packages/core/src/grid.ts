import type { BaseStyle } from "./types.js";

/**
 * Flex style for one row of a `Grid`, shared by the semantic and React
 * components so both lay out alike. With a set or stretched height, rows share
 * it equally (basis 0). Without one, a zero basis would size every row, and so
 * the grid, to nothing; rows then take their content height instead.
 */
export function gridRowStyle(gridStyle: BaseStyle | undefined, columnGap: number): BaseStyle {
  const height = gridStyle?.height;
  const definiteHeight =
    (height !== undefined && height !== "auto") || (gridStyle?.flexGrow ?? 0) > 0 || gridStyle?.alignSelf === "stretch";
  return definiteHeight
    ? { flexGrow: 1, flexBasis: 0, minWidth: 0, minHeight: 0, columnGap }
    : { flexGrow: 1, minWidth: 0, columnGap };
}
