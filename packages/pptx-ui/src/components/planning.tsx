/** @jsxImportSource @pptx-ui/core */
import { token, type BaseStyle, type RawElement } from "@pptx-ui/core";
import { Box, Column, List, ListItem, Row, Shape, Table, Text } from "@pptx-ui/core/jsx";
import { assertContentBudget } from "./budget.js";

interface PlanningBlock {
  /** Stable ID for the block and prefix for its editable parts. */
  id: string;
  style?: BaseStyle;
}

function count(name: string, items: readonly unknown[], min: number, max: number) {
  assertContentBudget(name, { itemCount: items.length }, { items: { min, max } });
}

function text(name: string, value: string, maxCharacters: number) {
  if (!value.trim()) throw new Error(`${name} must not be blank.`);
  assertContentBudget(name, { title: value }, { title: { maxCharacters, maxLines: 1 } });
}

function distinct(name: string, values: readonly string[], selected?: string) {
  if (values.length !== new Set(values).size) throw new Error(`${name} must be unique.`);
  if (selected !== undefined && !values.includes(selected)) throw new Error(`${name} does not contain "${selected}".`);
}

function ids(name: string, entries: readonly { id: string }[], current?: string) {
  for (const entry of entries) {
    if (typeof entry.id !== "string" || !/^[A-Za-z0-9][A-Za-z0-9_-]*$/u.test(entry.id))
      throw new Error(`${name} requires stable item IDs. Received "${entry.id}".`);
  }
  distinct(
    `${name} item IDs`,
    entries.map((entry) => entry.id),
    current,
  );
}

const equal = { flexBasis: 0, flexGrow: 1, minWidth: 0 } as const;
const muted = token("colors.mutedForeground");
const primary = token("colors.primary");

export interface TimelineProps extends PlanningBlock {
  /** Two to five milestones, rendered from top to bottom in the supplied order. */
  items: readonly { id: string; date: string; title: string; description?: string }[];
  /** ID of the milestone to emphasize. */
  current?: string;
}

/** A dated sequence with a continuous spine and one editable title per milestone. */
export function Timeline({ id, items, current, style }: TimelineProps): RawElement {
  count("Timeline", items, 2, 5);
  ids("Timeline", items, current);
  return (
    <Column id={id} style={{ ...style }}>
      {items.map(({ id: key, date, title, description }, index) => {
        const part = `${id}--milestone-${key}`;
        const active = key === current;
        text("Timeline date", date, 16);
        text("Timeline title", title, 48);
        if (description !== undefined) text("Timeline description", description, 76);
        const height = description === undefined ? 56 : 74;
        const diameter = active ? 18 : 12;
        const arm = (height - diameter) / 2;
        return (
          <Row id={part} style={{ gap: 20, height, alignItems: "center" }}>
            <Text
              id={part + "--date"}
              role="label"
              style={{
                width: 160,
                fontSize: 15,
                letterSpacing: 0,
                textAlign: "right",
                color: active ? token("colors.primaryInk") : muted,
                maxLines: 1,
              }}
            >
              {date}
            </Text>
            <Column id={part + "--marker"} style={{ width: 20, height, alignItems: "center" }}>
              {index === 0 ? (
                <Box id={part + "--space-above"} style={{ height: arm }} />
              ) : (
                <Shape
                  id={part + "--above"}
                  kind="rect"
                  fill={token("colors.border")}
                  style={{ width: 2, height: arm }}
                />
              )}
              <Shape
                id={part + "--dot"}
                kind="ellipse"
                fill={active || current === undefined ? primary : muted}
                style={{ width: diameter, height: diameter }}
              />
              {index < items.length - 1 ? (
                <Shape
                  id={part + "--below"}
                  kind="rect"
                  fill={token("colors.border")}
                  style={{ width: 2, height: arm }}
                />
              ) : null}
            </Column>
            <Column id={part + "--copy"} style={{ ...equal, gap: 3 }}>
              <Text
                id={part + "--title"}
                role="heading"
                style={{
                  fontSize: 21,
                  maxLines: 1,
                  color: active ? token("colors.primaryInk") : token("colors.foreground"),
                }}
              >
                {title}
              </Text>
              {description !== undefined ? (
                <Text id={part + "--description"} role="body" style={{ fontSize: 16, color: muted, maxLines: 2 }}>
                  {description}
                </Text>
              ) : null}
            </Column>
          </Row>
        );
      })}
    </Column>
  ) as RawElement;
}

export interface RoadmapProps extends PlanningBlock {
  /** Two to four phases, each with one to four short work items. */
  phases: readonly { id: string; title: string; items: readonly string[] }[];
  /** ID of the active phase. */
  current?: string;
}

/** Equal-width phase columns with native bullet paragraphs. */
export function Roadmap({ id, phases, current, style }: RoadmapProps): RawElement {
  count("Roadmap", phases, 2, 4);
  ids("Roadmap", phases, current);
  return (
    <Row id={id} style={{ gap: 22, readingOrder: "source", ...style }}>
      {phases.map(({ id: key, title, items }, index) => {
        const part = `${id}--phase-${key}`;
        text("Roadmap title", title, 24);
        count("Roadmap " + key, items, 1, 4);
        const active = key === current;
        return (
          <Column id={part} style={{ ...equal, gap: 16 }}>
            <Shape
              id={part + "--rule"}
              kind="rect"
              fill={active || current === undefined ? primary : token("colors.border")}
              style={{ height: 5, width: "100%" }}
            />
            <Text
              id={part + "--number"}
              role="label"
              style={{ fontSize: 14, letterSpacing: 1.4, color: active ? token("colors.primaryInk") : muted }}
            >{`0${index + 1}`}</Text>
            <Text
              id={part + "--title"}
              role="heading"
              style={{
                fontSize: 25,
                letterSpacing: -0.5,
                maxLines: 2,
                color: active ? token("colors.primaryInk") : token("colors.foreground"),
              }}
            >
              {title}
            </Text>
            <List id={part + "--items"} style={{ fontSize: 17, lineHeight: 1.25, paragraphGap: 10, listIndent: 18 }}>
              {items.map((item, i) => {
                text("Roadmap item", item, 42);
                return <ListItem id={part + "--item-" + (i + 1)}>{item}</ListItem>;
              })}
            </List>
          </Column>
        );
      })}
    </Row>
  ) as RawElement;
}

export interface ComparisonTableProps extends PlanningBlock {
  /** Two to four unique option names, in display order. */
  columns: readonly string[];
  /** One to seven criteria with one value per option. */
  rows: readonly { label: string; values: readonly string[] }[];
  /** Heading over the criteria. Defaults to "Feature". */
  rowHeader?: string;
  /** Option name whose values should stand out. */
  highlight?: string;
}

/** One native table. The first column holds criteria, followed by one column per option. */
export function ComparisonTable({
  id,
  columns,
  rows,
  rowHeader = "Feature",
  highlight,
  style,
}: ComparisonTableProps): RawElement {
  count("ComparisonTable columns", columns, 2, 4);
  count("ComparisonTable rows", rows, 1, 7);
  text("ComparisonTable row header", rowHeader, 24);
  distinct("ComparisonTable columns", columns, highlight);
  for (const name of columns) text("ComparisonTable column", name, 24);
  const data = rows.map(({ label, values }) => {
    text("ComparisonTable label", label, 28);
    if (values.length !== columns.length)
      throw new Error(`ComparisonTable "${label}" needs ${columns.length} values. Received ${values.length}.`);
    return [
      { text: label, bold: true },
      ...values.map((value, index) => {
        text("ComparisonTable value", value, 32);
        return columns[index] === highlight
          ? { text: value, fill: token("colors.secondary"), color: token("colors.secondaryForeground"), bold: true }
          : value;
      }),
    ];
  });
  return (
    <Table
      id={id}
      header
      headerColor={token("colors.primaryInk")}
      borderColor={token("colors.border")}
      fontSize={16}
      columns={[{ header: rowHeader }, ...columns.map((header) => ({ header, align: "center" as const }))]}
      rows={data}
      style={{ ...style }}
    />
  ) as RawElement;
}

export interface GanttProps extends PlanningBlock {
  /** Two to twelve unique labels in chronological order. */
  periods: readonly string[];
  /** Up to seven tasks. Start and end are inclusive labels from periods. */
  tasks: readonly { id: string; label: string; start: string; end: string }[];
}

/** A task bar spans the same flex units as its period headings, even inside a narrower region. */
export function Gantt({ id, periods, tasks, style }: GanttProps): RawElement {
  count("Gantt periods", periods, 2, 12);
  count("Gantt tasks", tasks, 1, 7);
  distinct("Gantt periods", periods);
  ids("Gantt", tasks);
  const labelWidth = 188;
  return (
    <Column id={id} style={{ gap: 12, ...style }}>
      <Row id={id + "--periods"} style={{ height: 24, margin: [0, 0, 0, labelWidth] }}>
        {periods.map((period, index) => {
          text("Gantt period", period, 12);
          return (
            <Text
              id={`${id}--period-${index + 1}`}
              role="label"
              style={{ ...equal, fontSize: 14, letterSpacing: 0, textAlign: "center", color: muted, maxLines: 1 }}
            >
              {period}
            </Text>
          );
        })}
      </Row>
      {tasks.map(({ id: key, label, start, end }) => {
        text("Gantt label", label, 24);
        const first = periods.indexOf(start);
        const last = periods.indexOf(end);
        if (first < 0 || last < 0 || last < first)
          throw new Error(`Gantt task "${key}" requires a valid period range. Received "${start}" through "${end}".`);
        const part = `${id}--task-${key}`;
        const after = periods.length - last - 1;
        return (
          <Row id={part} style={{ height: 36, alignItems: "center" }}>
            <Text
              id={part + "--label"}
              role="body"
              style={{ width: labelWidth, fontSize: 16, fontWeight: 600, maxLines: 1 }}
            >
              {label}
            </Text>
            <Row id={part + "--track"} style={{ ...equal, height: 24, backgroundColor: token("colors.muted") }}>
              {first > 0 ? <Box id={part + "--before"} style={{ flexBasis: 0, flexGrow: first }} /> : null}
              <Shape
                id={part + "--bar"}
                kind="rect"
                fill={primary}
                style={{ flexBasis: 0, flexGrow: last - first + 1, height: 24 }}
              />
              {after > 0 ? <Box id={part + "--after"} style={{ flexBasis: 0, flexGrow: after }} /> : null}
            </Row>
          </Row>
        );
      })}
    </Column>
  ) as RawElement;
}
