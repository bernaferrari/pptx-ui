import {
  AuthoringError,
  gridRowStyle,
  token,
  type BaseStyle,
  type BoxProps,
  type ConnectorProps,
  type DeckProps,
  type ChartProps,
  type GroupProps,
  type ImageProps,
  type ItemProps,
  type LineProps,
  type ListProps,
  type NotesProps,
  type RawChild,
  type RawElement,
  type ShapeProps,
  type SlideProps,
  type SpanProps,
  type SpanStyle,
  type TableProps,
  type TextProps,
  type ThemeScopeProps,
} from "../index.js";
import { createElement } from "./runtime.js";

type WithChildren<Props> = Props & { children?: RawChild | RawChild[] };
const PPTX_UI_PRIMITIVE_COMPONENT = Symbol.for("pptx-ui.primitive-component");

function primitive<Props extends object>(type: RawElement["type"]) {
  const component = (props: WithChildren<Props>): RawElement => createElement(type, props) as RawElement;
  Object.defineProperty(component, PPTX_UI_PRIMITIVE_COMPONENT, { value: true });
  return component;
}

export const Deck = primitive<DeckProps>("deck");
export const Slide = primitive<SlideProps>("slide");
export const ThemeProvider = primitive<ThemeScopeProps>("theme");
export const Box = primitive<BoxProps>("box");
export const Text = primitive<TextProps>("text");
export const Shape = primitive<ShapeProps>("shape");
export const Line = primitive<LineProps>("line");
export const Image = primitive<ImageProps>("image");
export const Notes = primitive<NotesProps>("notes");
export const Table = primitive<TableProps>("table");
export const Chart = primitive<ChartProps>("chart");
export const Group = primitive<GroupProps>("group");
export const Connector = primitive<ConnectorProps>("connector");
/** An inline run inside `<Text>` or `<ListItem>`. */
export const Span = primitive<SpanProps>("span");
/** A native bulleted (or `ordered`) list in one editable text box. */
export const List = primitive<ListProps>("list");
/** One paragraph of a `<List>`. */
export const ListItem = primitive<ItemProps>("item");

type InlineProps = Omit<SpanProps, "href"> & { children?: RawChild | RawChild[] };

/** Bold run. */
export function Strong({ style, ...props }: InlineProps): RawElement {
  return Span({ ...props, style: { fontWeight: 700, ...style } as SpanStyle });
}

/** Italic run. */
export function Em({ style, ...props }: InlineProps): RawElement {
  return Span({ ...props, style: { italic: true, ...style } as SpanStyle });
}

/** A native hyperlink run, underlined in the theme's primary ink unless styled otherwise. */
export function Link({ style, ...props }: InlineProps & { href: string }): RawElement {
  return Span({ ...props, style: { underline: true, color: token("colors.primaryInk"), ...style } as SpanStyle });
}

export function Row(props: WithChildren<BoxProps>): RawElement {
  return Box({
    ...props,
    style: { flexDirection: "row", ...props.style },
  });
}

export function Column(props: WithChildren<BoxProps>): RawElement {
  return Box({
    ...props,
    style: { flexDirection: "column", ...props.style },
  });
}

export function Stack(props: WithChildren<BoxProps>): RawElement {
  return Box({
    ...props,
    style: { position: "relative", allowOverlap: true, ...props.style },
  });
}

export interface GridProps extends BoxProps {
  /** Number of equal-width presentation columns. */
  columns: number;
  /** Optional fixed row count. Extra cells are rejected. */
  rows?: number;
  columnGap?: number;
  rowGap?: number;
  cellStyle?: BaseStyle;
}

function flattenGridChildren(value: RawChild | RawChild[] | undefined): RawChild[] {
  const result: RawChild[] = [];
  function visit(child: RawChild | readonly RawChild[]): void {
    if (Array.isArray(child)) {
      for (const nested of child) visit(nested);
    } else if (child !== null && child !== undefined && child !== false && child !== true) {
      result.push(child);
    }
  }
  if (value !== undefined) visit(value);
  return result;
}

/**
 * Deterministic equal-column grid built from nested flex rows. Yoga intentionally
 * remains a flexbox engine; presentation grids are a semantic component rather
 * than an attempt to emulate the entire CSS Grid specification.
 */
export function Grid({
  columns,
  rows,
  columnGap = 12,
  rowGap = 12,
  cellStyle,
  children,
  ...props
}: GridProps & { children?: RawChild | RawChild[] }): RawElement {
  const where = {
    element: "Grid",
    ...(props.id === undefined ? {} : { id: props.id }),
    ...(props.source === undefined ? {} : { source: props.source }),
  };
  if (!Number.isInteger(columns) || columns < 1) {
    throw new AuthoringError("Grid columns must be a positive integer.", where);
  }
  const cells = flattenGridChildren(children);
  const rowCount = rows ?? Math.max(1, Math.ceil(cells.length / columns));
  if (!Number.isInteger(rowCount) || rowCount < 1) {
    throw new AuthoringError("Grid rows must be a positive integer.", where);
  }
  if (cells.length > columns * rowCount) {
    throw new AuthoringError(
      `Grid received ${cells.length} cells but ${columns} × ${rowCount} only allows ${columns * rowCount}.`,
      where,
    );
  }

  const rowElements: RawElement[] = [];
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    const columnElements: RawElement[] = [];
    for (let columnIndex = 0; columnIndex < columns; columnIndex += 1) {
      const child = cells[rowIndex * columns + columnIndex];
      columnElements.push(
        Box({
          style: { flexGrow: 1, flexBasis: 0, minWidth: 0, minHeight: 0, ...cellStyle },
          children: child === undefined ? [] : [child],
        }),
      );
    }
    rowElements.push(
      Row({
        style: gridRowStyle(props.style, columnGap),
        children: columnElements,
      }),
    );
  }

  return Column({
    ...props,
    style: { minWidth: 0, minHeight: 0, rowGap, ...props.style },
    children: rowElements,
  });
}
