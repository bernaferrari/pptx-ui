import { createContext, createElement, isValidElement, useContext } from "react";
import type { Context, ReactElement, ReactNode } from "react";
export type { ReactElement, ReactNode } from "react";
import { gridRowStyle, PPTX_UI_ELEMENT, PPTX_UI_TREE_TRANSFORM, toDeckSpec, token } from "@pptx-ui/core";
import type {
  BoxProps,
  ChartProps,
  ConnectorProps,
  DeckProps,
  DeckSpec,
  GroupProps,
  ImageProps,
  ItemProps,
  LineProps,
  ListProps,
  NotesProps,
  PrimitiveType,
  RawChild,
  RawElement,
  ShapeProps,
  SlideProps,
  SourceInvocation,
  SourceLocation,
  SpanProps,
  SpanStyle,
  TableProps,
  TextProps,
  ThemeOverride,
  ThemeScopeProps,
} from "@pptx-ui/core";
import { createElement as createPptxElement } from "@pptx-ui/core/jsx";
import { reactTreeEvaluator, sanitizeReactSource, unsupportedHtmlElement } from "./evaluator.js";

const HOST = Symbol.for("pptx-ui.react-host");
const REACT_FRAGMENT = Symbol.for("react.fragment");
const REACT_MEMO = Symbol.for("react.memo");
const REACT_FORWARD_REF = Symbol.for("react.forward_ref");

type TreeTransform = (props: Readonly<Record<string, unknown>>, children: readonly RawChild[]) => RawChild;

export interface ReactElementLike {
  type: unknown;
  props: Record<string, unknown> & { children?: unknown };
  key?: string | number | null;
  $$typeof?: unknown;
  _source?: { fileName?: string; lineNumber?: number; columnNumber?: number };
}

export type ReactHostComponent<Props extends object> = ((props: Props & { children?: ReactNode }) => ReactNode) & {
  readonly [HOST]: PrimitiveType;
  readonly displayName: string;
};

function host<Props extends object>(primitive: PrimitiveType, displayName: string): ReactHostComponent<Props> {
  const component = ((props: Props & { children?: ReactNode }) => {
    const { children, ...rest } = props as Record<string, unknown>;
    return createElement(component as never, rest as never, children as ReactNode);
  }) as unknown as ReactHostComponent<Props>;
  Object.defineProperty(component, HOST, { value: primitive, enumerable: false });
  Object.defineProperty(component, "displayName", { value: displayName, enumerable: true });
  return component;
}

export const Deck = host<DeckProps>("deck", "PptxDeck");
export const Slide = host<SlideProps>("slide", "PptxSlide");
const ThemeScope = host<ThemeScopeProps>("theme", "PptxThemeProvider");
export const Box = host<BoxProps>("box", "PptxBox");
export const Group = host<GroupProps>("group", "PptxGroup");
export const Text = host<TextProps>("text", "PptxText");
export const Shape = host<ShapeProps>("shape", "PptxShape");
export const Line = host<LineProps>("line", "PptxLine");
export const Connector = host<ConnectorProps>("connector", "PptxConnector");
export const Image = host<ImageProps>("image", "PptxImage");
export const Notes = host<NotesProps>("notes", "PptxNotes");
export const Table = host<TableProps>("table", "PptxTable");
export const Chart = host<ChartProps>("chart", "PptxChart");
/** An inline run inside `<Text>` or `<ListItem>`: emphasis, color or a link. */
export const Span = host<SpanProps>("span", "PptxSpan");
/** A native bulleted (or `ordered`) list in one editable text box. */
export const List = host<ListProps>("list", "PptxList");
/** One paragraph of a `<List>`. Use `level` to nest. */
export const ListItem = host<ItemProps>("item", "PptxListItem");

type InlineProps = Omit<SpanProps, "href"> & { children?: ReactNode };

/** Bold run: `<Text>Revenue <Strong>grew 23%</Strong></Text>`. */
export function Strong({ style, children, ...props }: InlineProps): ReactElement {
  return createElement(Span, { ...props, style: { fontWeight: 700, ...style } as SpanStyle }, children);
}

/** Italic run. */
export function Em({ style, children, ...props }: InlineProps): ReactElement {
  return createElement(Span, { ...props, style: { italic: true, ...style } as SpanStyle }, children);
}

/** A native hyperlink run, underlined in the theme's primary ink unless styled otherwise. */
export function Link({ style, children, ...props }: InlineProps & { href: string }): ReactElement {
  return createElement(
    Span,
    { ...props, style: { underline: true, color: token("colors.primaryInk"), ...style } as SpanStyle },
    children,
  );
}

export const PresentationThemeContext: Context<ThemeOverride | undefined> = createContext<ThemeOverride | undefined>(
  undefined,
);

export function useTheme(): ThemeOverride | undefined {
  return useContext(PresentationThemeContext);
}

export function ThemeProvider({ value, children }: ThemeScopeProps & { children?: ReactNode }): ReactElement {
  return createElement(PresentationThemeContext.Provider, { value }, createElement(ThemeScope, { value }, children));
}

export function Row(props: BoxProps & { children?: ReactNode }): ReactElement {
  const { children, style, ...rest } = props;
  return createElement(Box, { ...rest, style: { flexDirection: "row", ...style } }, children);
}

export function Column(props: BoxProps & { children?: ReactNode }): ReactElement {
  const { children, style, ...rest } = props;
  return createElement(Box, { ...rest, style: { flexDirection: "column", ...style } }, children);
}

export function Stack(props: BoxProps & { children?: ReactNode }): ReactElement {
  const { children, style, ...rest } = props;
  return createElement(Box, { ...rest, style: { position: "relative", allowOverlap: true, ...style } }, children);
}

const semanticHosts: Readonly<Record<PrimitiveType, ReactHostComponent<object>>> = {
  deck: Deck as ReactHostComponent<object>,
  slide: Slide as ReactHostComponent<object>,
  theme: ThemeScope as ReactHostComponent<object>,
  box: Box as ReactHostComponent<object>,
  group: Group as ReactHostComponent<object>,
  text: Text as ReactHostComponent<object>,
  shape: Shape as ReactHostComponent<object>,
  line: Line as ReactHostComponent<object>,
  connector: Connector as ReactHostComponent<object>,
  image: Image as ReactHostComponent<object>,
  notes: Notes as ReactHostComponent<object>,
  table: Table as ReactHostComponent<object>,
  chart: Chart as ReactHostComponent<object>,
  span: Span as ReactHostComponent<object>,
  list: List as ReactHostComponent<object>,
  item: ListItem as ReactHostComponent<object>,
};

/**
 * Adapts a semantic JSX subtree into real React host elements. This is the
 * interoperability seam used by source-owned components that are implemented
 * once against the semantic runtime and exposed through a React entry point.
 */
export function semanticToReactNode(value: unknown): ReactNode {
  if (Array.isArray(value)) return value.map((child) => semanticToReactNode(child));
  if (
    value === null ||
    value === undefined ||
    typeof value === "boolean" ||
    typeof value === "string" ||
    typeof value === "number"
  )
    return value as ReactNode;
  if (isValidElement(value)) return value;
  if (!isPptxElement(value)) {
    throw new Error(
      "semanticToReactNode expected a PPTX UI semantic element, React element, primitive child, or array.",
    );
  }
  const component = semanticHosts[value.type];
  const children = value.children.map((child) => semanticToReactNode(child));
  const source = value.source;
  const props = {
    ...value.props,
    ...(source === undefined ? {} : { source }),
    ...(value.key === undefined ? {} : { key: value.key }),
  };
  return createElement(component, props, ...children);
}

export interface GridProps extends BoxProps {
  columns: number;
  rows?: number;
  columnGap?: number;
  rowGap?: number;
  cellStyle?: BoxProps["style"];
}

function flattenGridChildren(value: ReactNode): ReactNode[] {
  const result: ReactNode[] = [];
  function visit(child: ReactNode): void {
    if (Array.isArray(child)) {
      for (const nested of child) visit(nested);
    } else if (child !== null && child !== undefined && child !== false && child !== true) {
      result.push(child);
    }
  }
  visit(value);
  return result;
}

export function Grid({
  columns,
  rows,
  columnGap = 12,
  rowGap = 12,
  cellStyle,
  children,
  ...props
}: GridProps & { children?: ReactNode }): ReactElement {
  if (!Number.isInteger(columns) || columns < 1) throw new Error("Grid columns must be a positive integer.");
  const cells = flattenGridChildren(children);
  const rowCount = rows ?? Math.max(1, Math.ceil(cells.length / columns));
  if (cells.length > columns * rowCount) {
    throw new Error(
      `Grid received ${cells.length} cells but ${columns} × ${rowCount} only allows ${columns * rowCount}.`,
    );
  }
  const rowElements: ReactElement[] = [];
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    const columnElements: ReactElement[] = [];
    for (let columnIndex = 0; columnIndex < columns; columnIndex += 1) {
      const child = cells[rowIndex * columns + columnIndex];
      columnElements.push(
        createElement(
          Box,
          { style: { flexGrow: 1, flexBasis: 0, minWidth: 0, minHeight: 0, ...cellStyle } },
          child ?? null,
        ),
      );
    }
    rowElements.push(createElement(Row, { style: gridRowStyle(props.style, columnGap) }, ...columnElements));
  }
  return createElement(
    Column,
    { ...props, style: { minWidth: 0, minHeight: 0, rowGap, ...props.style } },
    ...rowElements,
  );
}

function isElementLike(value: unknown): value is ReactElementLike {
  return typeof value === "object" && value !== null && "type" in value && "props" in value;
}

function isPptxElement(value: unknown): value is RawElement {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    (value as RawElement).$$typeof === PPTX_UI_ELEMENT
  );
}

function childrenArray(value: unknown): unknown[] {
  if (Array.isArray(value)) return value;
  return value === undefined ? [] : [value];
}

function primitiveOf(type: unknown): PrimitiveType | undefined {
  if (typeof type !== "function") return undefined;
  return (type as Partial<ReactHostComponent<Record<string, unknown>>>)[HOST];
}

function unwrapReactType(type: unknown): unknown {
  if (typeof type !== "object" || type === null) return type;
  const candidate = type as { $$typeof?: unknown; type?: unknown; render?: unknown; _context?: unknown };
  if (candidate.$$typeof === REACT_MEMO) return candidate.type;
  if (candidate.$$typeof === REACT_FORWARD_REF) return candidate.render;
  return type;
}

function treeTransformOf(type: unknown): TreeTransform | undefined {
  if ((typeof type !== "function" && typeof type !== "object") || type === null) return undefined;
  const candidate = type as { [PPTX_UI_TREE_TRANSFORM]?: unknown };
  return typeof candidate[PPTX_UI_TREE_TRANSFORM] === "function"
    ? (candidate[PPTX_UI_TREE_TRANSFORM] as TreeTransform)
    : undefined;
}

function reactSource(value: ReactElementLike): SourceLocation | undefined {
  const explicit = value.props.source;
  if (typeof explicit === "object" && explicit !== null && !Array.isArray(explicit)) {
    return sanitizeReactSource(explicit as SourceLocation);
  }
  const source = value._source;
  if (!source) return undefined;
  return sanitizeReactSource({
    ...(source.fileName === undefined ? {} : { file: source.fileName }),
    ...(source.lineNumber === undefined ? {} : { line: source.lineNumber }),
    ...(source.columnNumber === undefined ? {} : { column: source.columnNumber }),
  });
}

function stampInvocation(value: RawChild, invocation: SourceInvocation | undefined): RawChild {
  if (!invocation || value === null || value === undefined || typeof value !== "object") return value;
  if (Array.isArray(value)) return value.map((child) => stampInvocation(child, invocation));
  if (!isPptxElement(value)) return value;
  return Object.freeze({
    ...value,
    children: Object.freeze(value.children.map((child) => stampInvocation(child, invocation))),
    invocation,
  });
}

function convert(value: unknown, stack: string[]): RawChild {
  if (Array.isArray(value)) return value.map((item) => convert(item, stack));
  if (value === null || value === undefined || typeof value === "boolean") return value as null | undefined | boolean;
  if (typeof value === "string" || typeof value === "number") return value;
  if (isPptxElement(value)) return value;
  if (!isElementLike(value)) {
    throw new Error(
      `Unsupported React child at ${stack.join(" > ") || "root"}. Expected a React element, string, number, array, or null.`,
    );
  }

  let type = unwrapReactType(value.type);
  if (type === REACT_FRAGMENT) {
    return childrenArray(value.props.children).map((child) => convert(child, [...stack, "Fragment"]));
  }

  const treeTransform = treeTransformOf(type);
  if (treeTransform) {
    const { children, ...props } = value.props;
    const convertedChildren = childrenArray(children).map((child) => convert(child, [...stack, "TreeTransform"]));
    return treeTransform(props, convertedChildren);
  }

  const primitive = primitiveOf(type);
  if (primitive) {
    const { children, ...props } = value.props;
    const convertedChildren = childrenArray(children).map((child) => convert(child, [...stack, primitive]));
    const key = value.key === null || value.key === undefined ? undefined : String(value.key);
    return createPptxElement(
      primitive,
      key === undefined
        ? { ...props, ...(reactSource(value) === undefined ? {} : { source: reactSource(value) }) }
        : { ...props, key, ...(reactSource(value) === undefined ? {} : { source: reactSource(value) }) },
      ...convertedChildren,
    ) as RawElement;
  }

  if (typeof type === "function") {
    const name =
      (type as { displayName?: string; name?: string }).displayName ??
      (type as { name?: string }).name ??
      "AnonymousComponent";
    try {
      const rendered = (type as (props: Record<string, unknown>) => unknown)(value.props);
      const converted = convert(rendered, [...stack, name]);
      const source = reactSource(value);
      return stampInvocation(converted, source === undefined ? undefined : { component: name, source });
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(
        `Unable to evaluate React component ${name}. Use renderReactTree with a real React element so hooks and context can run. ${message}`,
        { cause: error },
      );
    }
  }

  if (typeof type === "string") {
    throw unsupportedHtmlElement(type);
  }
  throw new Error(`Unsupported React element type at ${stack.join(" > ") || "root"}.`);
}

function coerceReactElement(value: unknown): ReactElement {
  if (isValidElement(value)) return value;
  if (!isElementLike(value)) {
    throw new Error("renderReactTree expected a React element or element-like tree.");
  }
  const { children, ...props } = value.props;
  const key = value.key === null || value.key === undefined ? undefined : String(value.key);
  return createElement(
    value.type as never,
    key === undefined ? props : { ...props, key },
    ...((children === undefined ? [] : childrenArray(children)) as never[]),
  );
}

function finalize(converted: RawChild): RawElement {
  if (Array.isArray(converted)) {
    if (converted.length !== 1 || !isPptxElement(converted[0])) {
      throw new Error("A React presentation must resolve to exactly one <Deck> root.");
    }
    return converted[0];
  }
  if (!isPptxElement(converted)) throw new Error("A React presentation must resolve to a <Deck> element.");
  return converted;
}

/**
 * Converts a React element tree into the semantic PPTX UI tree.
 *
 * Real React elements are evaluated synchronously through React's public
 * `react-dom/server` static renderer, so supported hooks and context run
 * without touching React private internals. Plain element-like objects use
 * the lightweight expander and cannot run hooks.
 */
export function renderReactTree(element: unknown): RawElement {
  if (isPptxElement(element)) return element;
  if (isValidElement(element)) return finalize(reactTreeEvaluator.evaluate(coerceReactElement(element)));
  return finalize(convert(element, []));
}

/** Evaluates a React tree and emits the JSON-safe DeckSpec document. */
export function renderReactDeck(element: unknown): DeckSpec {
  return toDeckSpec(renderReactTree(element), { source: "react" });
}

/**
 * Like `renderReactTree`, but also evaluates async components
 * (`async function Chart() { const rows = await load(); ... }`), `React.lazy`
 * and components that suspend by throwing a promise. Independent async
 * components load in parallel. `<Suspense>` renders its children; the
 * fallback never reaches the deck because evaluation waits for all data.
 */
export async function renderReactTreeAsync(element: unknown): Promise<RawElement> {
  if (isPptxElement(element)) return element;
  if (isValidElement(element)) return finalize(await reactTreeEvaluator.evaluateAsync(coerceReactElement(element)));
  return finalize(convert(element, []));
}

/** Async counterpart of `renderReactDeck`; see `renderReactTreeAsync`. */
export async function renderReactDeckAsync(element: unknown): Promise<DeckSpec> {
  return toDeckSpec(await renderReactTreeAsync(element), { source: "react" });
}

export { Tailwind, themeUtilities } from "./tailwind.js";
export type { TailwindConfig } from "@pptx-ui/core/tailwind";
