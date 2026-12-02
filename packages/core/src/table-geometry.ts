import type { TableColumn } from "./types.js";

/**
 * Column widths in points for a table frame, shared by every renderer and by
 * lint so the preview, the image and the PowerPoint grid always agree.
 *
 * Declared widths are points. Columns without a width share whatever room the
 * declared ones leave. The result is then scaled to fill the frame exactly,
 * so a table never ends short of (or past) its box.
 */
export function tableColumnWidths(columns: readonly TableColumn[], columnCount: number, frameWidth: number): number[] {
  const count = Math.max(columnCount, columns.length);
  if (count === 0) return [];
  const declared = Array.from({ length: count }, (_, index) => columns[index]?.width);
  const fixed = declared.reduce<number>((sum, value) => sum + (typeof value === "number" ? value : 0), 0);
  const flexible = declared.filter((value) => typeof value !== "number").length;
  const flexWidth = flexible > 0 ? Math.max(0, frameWidth - fixed) / flexible : 0;
  const raw = declared.map((value) => (typeof value === "number" ? value : flexWidth));
  const total = raw.reduce((sum, value) => sum + value, 0);
  return total > 0 ? raw.map((value) => (value / total) * frameWidth) : raw.map(() => frameWidth / count);
}
