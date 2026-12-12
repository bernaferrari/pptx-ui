/** @jsxImportSource @pptx-ui/core */
import { token, type RawElement } from "@pptx-ui/core";
import { Box, Column, Row, Shape, Text } from "@pptx-ui/core/jsx";
import { assertContentBudget } from "./budget.js";

interface Datum {
  /** Use a stable segment when the series may be reordered. */
  id?: string;
  label: string;
  value: number;
}

export interface FunnelProps {
  id: string;
  /** Two to eight non-increasing counts. The first must be positive. */
  stages: readonly Datum[];
  width?: number;
  height?: number;
}

export interface WaterfallChartProps {
  id: string;
  /** Opening balance. The closing balance is computed automatically. */
  start: number;
  /** One to eight signed changes in application order. */
  changes: readonly Datum[];
  startLabel?: string;
  endLabel?: string;
  width?: number;
  height?: number;
}

function series(name: string, id: string, items: readonly Datum[], min: number) {
  if (!id?.trim()) throw new Error(`${name} requires an id.`);
  if (!Array.isArray(items)) throw new Error(`${name} requires a series.`);
  assertContentBudget(name, { itemCount: items.length }, { items: { min, max: 8 } });
  const keys = new Set<string>();
  return Array.from(items, (item: Datum, index) => {
    if (!item || !Number.isFinite(item.value)) throw new Error(`${name} needs finite values.`);
    const key = item.id ?? String(index + 1);
    if (!/^[A-Za-z0-9][A-Za-z0-9_-]*$/u.test(key) || keys.has(key))
      throw new Error(`${name} needs unique, valid item ids. Received "${key}".`);
    keys.add(key);
    checkLabel(name, item.label);
    return { ...item, key };
  });
}

function checkLabel(name: string, label: string) {
  if (typeof label !== "string" || !label.trim()) throw new Error(`${name} needs a label for each item.`);
  assertContentBudget(name, { title: label }, { title: { maxCharacters: 36, maxLines: 1 } });
}

function dimensions(name: string, width: number, height: number, minWidth: number, minHeight: number) {
  if (!Number.isFinite(width) || !Number.isFinite(height) || width < minWidth || height < minHeight)
    throw new Error(`${name} requires at least ${minWidth} × ${minHeight} points for these labels.`);
}

const text = {
  fontSize: 16,
  minFontSize: 12,
  lineHeight: 1.12,
  maxLines: 1,
  overflow: "shrink",
  verticalAlign: "middle",
} as const;
const amount = { ...text, fontWeight: 700, letterSpacing: 0, color: token("colors.foreground") } as const;

/** Centered bars share the first stage's scale. Zero counts retain a label and no fill. */
export function Funnel({ id, stages, width = 720, height = 280 }: FunnelProps): RawElement {
  const rows = series("Funnel", id, stages, 2);
  dimensions("Funnel", width, height, 360, rows.length * 32);
  const first = rows[0]!.value;
  if (first <= 0) throw new Error("Funnel needs a positive first stage.");
  const rowHeight = height / rows.length;
  const plotWidth = width * 0.55;
  return (
    <Column id={id} style={{ width, height, flexShrink: 0 }}>
      {rows.map(({ key, label, value }, i) => {
        if (value < 0 || (i > 0 && value > rows[i - 1]!.value))
          throw new Error("Funnel stages must be non-negative and non-increasing.");
        const prefix = `${id}--stage-${key}`;
        return (
          <Row id={prefix} style={{ width, height: rowHeight, alignItems: "center" }}>
            <Text id={`${prefix}--label`} role="body" style={{ ...text, width: width * 0.28, height: rowHeight }}>
              {label}
            </Text>
            <Row
              id={`${prefix}--plot`}
              style={{ width: plotWidth, height: rowHeight, alignItems: "center", justifyContent: "center" }}
            >
              {value > 0 ? (
                <Shape
                  id={`${prefix}--bar`}
                  kind="rect"
                  fill={token("colors.primary")}
                  style={{ width: plotWidth * (value / first), height: rowHeight - 6 }}
                />
              ) : null}
            </Row>
            <Text
              id={`${prefix}--value`}
              role="label"
              style={{ ...amount, width: width * 0.17, height: rowHeight, textAlign: "right" }}
            >
              {value}
            </Text>
          </Row>
        );
      })}
    </Column>
  ) as RawElement;
}

const absolute = { position: "absolute" } as const;

/** Floating change bars join consecutive balances. Signs remain visible without color. */
export function WaterfallChart({
  id,
  start,
  changes,
  startLabel = "Start",
  endLabel = "End",
  width = 720,
  height = 280,
}: WaterfallChartProps): RawElement {
  const items = series("WaterfallChart", id, changes, 1);
  if (!Number.isFinite(start)) throw new Error("WaterfallChart start must be finite.");
  checkLabel("WaterfallChart", startLabel);
  checkLabel("WaterfallChart", endLabel);
  dimensions("WaterfallChart", width, height, 72 * (items.length + 2), 144);
  let balance = start;
  const bars = [{ key: "start", label: startLabel, value: start, from: 0, to: start, total: true }];
  for (const { key, label, value } of items) {
    const from = balance;
    balance += value;
    bars.push({ key: `change-${key}`, label, value, from, to: balance, total: false });
  }
  bars.push({ key: "end", label: endLabel, value: balance, from: 0, to: balance, total: true });
  const values = bars.map((bar) => bar.to);
  const high = Math.max(0, ...values),
    low = Math.min(0, ...values);
  const span = high - low || 1;
  if (!Number.isFinite(span)) throw new Error("WaterfallChart balance range must be finite.");
  const y = (value: number) => 28 + ((high - value) / span) * (height - 92);
  const pitch = width / bars.length;
  const barWidth = pitch * 0.62;
  return (
    <Box id={id} style={{ width, height, flexShrink: 0, allowOverlap: true, readingOrder: "source" }}>
      <Shape
        id={`${id}--baseline`}
        kind="rect"
        fill={token("colors.border")}
        style={{ ...absolute, left: 0, top: y(0) - 0.5, width, height: 1 }}
      />
      {bars.map(({ key, label, value, from, to, total }, index) => {
        const prefix = `${id}--${key}`;
        const left = index * pitch;
        const x = left + (pitch - barWidth) / 2;
        const top = y(Math.max(from, to)),
          bottom = y(Math.min(from, to));
        const fill = total
          ? token("colors.primary")
          : value < 0
            ? token("colors.destructive")
            : token("colors.success");
        // Suppress binary floating-point noise only on the computed total.
        const display = key === "end" && !Number.isInteger(value) ? Number(value.toPrecision(15)) : value;
        return [
          index < bars.length - 1 ? (
            <Shape
              id={`${prefix}--bridge`}
              kind="rect"
              fill={token("colors.mutedForeground")}
              style={{ ...absolute, left: x + barWidth, top: y(to) - 0.5, width: pitch - barWidth, height: 1 }}
            />
          ) : null,
          bottom > top ? (
            <Shape
              id={`${prefix}--bar`}
              kind="rect"
              fill={fill}
              style={{ ...absolute, left: x, top, width: barWidth, height: bottom - top }}
            />
          ) : null,
          <Text
            id={`${prefix}--value`}
            role="label"
            style={{
              ...absolute,
              ...amount,
              left,
              top: value < 0 ? bottom + 2 : top - 26,
              width: pitch,
              height: 24,
              textAlign: "center",
            }}
          >{`${!total && value > 0 ? "+" : ""}${display}`}</Text>,
          <Text
            id={`${prefix}--label`}
            role="body"
            style={{
              ...absolute,
              ...text,
              left: left + 2,
              top: height - 36,
              height: 36,
              width: pitch - 4,
              textAlign: "center",
              fontSize: 14,
              maxLines: 2,
            }}
          >
            {label}
          </Text>,
        ];
      })}
    </Box>
  ) as RawElement;
}
