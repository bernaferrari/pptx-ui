import {
  PPTX_UI_ELEMENT,
  type BaseStyle,
  type BoxProps,
  type ChartProps,
  type DeckProps,
  type ImageProps,
  type LineProps,
  type NormalizedDeck,
  type NormalizedNode,
  type NormalizedSlide,
  type RawChild,
  type RawElement,
  type ShapeProps,
  type SlideProps,
  type SourceLocation,
  type TableCell,
  type TableCellObject,
  type TableProps,
  type TextProps,
  type TextRole,
  type TextStyle,
  type Theme,
  type ThemeOverride,
} from "./types.js";
import { defaultTheme, extendTheme, resolveSlideSize } from "./theme.js";
import { resolveStringToken } from "./tokens.js";
import { computeDeckRevision } from "./operations.js";
import { AuthoringError, pascalType } from "./diagnostics.js";

function located(element: RawElement, type = element.type) {
  return {
    element: pascalType(type),
    ...(typeof (element.props as { id?: unknown }).id === "string"
      ? { id: (element.props as { id: string }).id }
      : {}),
    ...(element.source === undefined ? {} : { source: element.source }),
  };
}

function assertElement(value: RawChild, expected?: string, source?: SourceLocation): asserts value is RawElement {
  const candidate = value as unknown as RawElement;
  if (typeof value !== "object" || value === null || Array.isArray(value) || candidate.$$typeof !== PPTX_UI_ELEMENT) {
    throw new AuthoringError(
      `Expected ${expected ?? "a PPTX UI element"}.`,
      source === undefined ? {} : { source },
    );
  }
}


function assertClassNameResolved(type: string, props: { className?: string; id?: string }, source?: SourceLocation): void {
  if (typeof props.className === "string" && props.className.trim().length > 0) {
    throw new AuthoringError(
      `<${type}> received className="${props.className}" but no utility-style adapter resolved it. `
      + `Wrap the deck in <Tailwind> from @pptx-ui/tailwind or remove className.`,
      {
        element: type,
        ...(props.id === undefined ? {} : { id: props.id }),
        ...(source === undefined ? {} : { source }),
      },
    );
  }
}

function sourceOf(element: RawElement): { source?: SourceLocation } {
  return element.source === undefined ? {} : { source: element.source };
}

function flattenChildren(children: readonly RawChild[]): RawChild[] {
  const output: RawChild[] = [];
  for (const child of children) {
    if (Array.isArray(child)) {
      output.push(...flattenChildren(child as readonly RawChild[]));
    } else if (child !== null && child !== undefined && child !== false) {
      output.push(child);
    }
  }
  return output;
}

function collectText(children: readonly RawChild[], context?: { element?: string; id?: string; source?: SourceLocation }): string {
  return flattenChildren(children)
    .map((child) => {
      if (typeof child === "string" || typeof child === "number") return String(child);
      if (typeof child === "boolean" || child === null || child === undefined) return "";
      throw new AuthoringError("Text elements may only contain strings or numbers.", context);
    })
    .join("");
}

function createIdFactory(): (prefix: string, explicit?: string) => string {
  const counters = new Map<string, number>();
  const used = new Set<string>();
  return (prefix, explicit) => {
    if (explicit) {
      if (used.has(explicit)) throw new AuthoringError(`Duplicate element id: ${explicit}`, { id: explicit });
      used.add(explicit);
      return explicit;
    }
    let next = (counters.get(prefix) ?? 0) + 1;
    let id = `${prefix}-${next}`;
    while (used.has(id)) {
      next += 1;
      id = `${prefix}-${next}`;
    }
    counters.set(prefix, next);
    used.add(id);
    return id;
  };
}

function resolveBackground(theme: Theme, value: unknown): string {
  return resolveStringToken(theme, value, theme.colors.background).replace(/^#/, "").toUpperCase();
}

function textStyleFor(theme: Theme, role: TextRole, override?: TextStyle): TextStyle {
  const token = theme.typography[role] ?? theme.typography.body;
  return {
    fontFamily: token.fontFamily,
    fontSize: token.fontSize,
    fontWeight: token.fontWeight,
    lineHeight: token.lineHeight,
    ...(token.color === undefined ? {} : { color: token.color }),
    ...(token.minFontSize === undefined ? {} : { minFontSize: token.minFontSize }),
    ...(token.letterSpacing === undefined ? {} : { letterSpacing: token.letterSpacing }),
    ...(token.maxLines === undefined ? {} : { maxLines: token.maxLines }),
    ...(token.overflow === undefined ? {} : { overflow: token.overflow }),
    ...(override ?? {}),
  };
}

function normalizeNodes(
  children: readonly RawChild[],
  theme: Theme,
  nextId: ReturnType<typeof createIdFactory>,
): NormalizedNode[] {
  const output: NormalizedNode[] = [];
  for (const child of flattenChildren(children)) {
    if (typeof child === "string" || typeof child === "number") {
      if (String(child).trim().length > 0) {
        throw new AuthoringError("Raw text must be wrapped in <Text>.");
      }
      continue;
    }
    if (typeof child === "boolean" || child === null || child === undefined) continue;
    assertElement(child);

    if (child.type === "theme") {
      const scoped = extendTheme(theme, (child.props as { value: ThemeOverride }).value);
      output.push(...normalizeNodes(child.children, scoped, nextId));
      continue;
    }
    if (child.type === "notes" || child.type === "deck" || child.type === "slide") {
      throw new AuthoringError(`<${pascalType(child.type)}> is not valid inside slide content.`, located(child));
    }

    if (child.type === "box") {
      const props = child.props as BoxProps;
      assertClassNameResolved("Box", props, child.source);
      const scoped = extendTheme(theme, props.theme);
      output.push({
        id: nextId("box", props.id),
        type: "box",
        ...(props.role === undefined ? {} : { role: props.role }),
        ...sourceOf(child),
        style: props.style ?? {},
        theme: scoped,
        children: normalizeNodes(child.children, scoped, nextId),
      });
      continue;
    }

    if (child.type === "text") {
      const props = child.props as TextProps;
      assertClassNameResolved("Text", props, child.source);
      const role = props.role ?? "body";
      output.push({
        id: nextId("text", props.id),
        type: "text",
        role,
        ...sourceOf(child),
        style: textStyleFor(theme, role, props.style),
        text: collectText(child.children, located(child)),
        theme,
        children: [],
      });
      continue;
    }

    if (child.type === "shape") {
      const props = child.props as ShapeProps;
      assertClassNameResolved("Shape", props, child.source);
      output.push({
        id: nextId("shape", props.id),
        type: "shape",
        ...sourceOf(child),
        style: props.style ?? {},
        shape: props,
        theme,
        children: [],
      });
      continue;
    }

    if (child.type === "line") {
      const props = child.props as LineProps;
      assertClassNameResolved("Line", props, child.source);
      output.push({
        id: nextId("line", props.id),
        type: "line",
        ...sourceOf(child),
        style: props.style ?? {},
        line: props,
        theme,
        children: [],
      });
      continue;
    }

    if (child.type === "image") {
      const props = child.props as unknown as ImageProps;
      assertClassNameResolved("Image", props, child.source);
      if (typeof props.src !== "string" || props.src.trim().length === 0) {
        throw new AuthoringError("<Image> requires a src.", located(child));
      }
      output.push({
        id: nextId("image", props.id),
        type: "image",
        ...sourceOf(child),
        style: props.style ?? {},
        image: props,
        theme,
        children: [],
      });
      continue;
    }

    if (child.type === "table") {
      const props = child.props as unknown as TableProps;
      assertClassNameResolved("Table", props, child.source);
      validateTable(props, child);
      output.push({
        id: nextId("table", props.id),
        type: "table",
        ...sourceOf(child),
        style: {
          flexGrow: props.style?.flexGrow ?? (props.style?.height === undefined && props.style?.width === undefined ? 1 : 0),
          minHeight: props.style?.minHeight ?? 120,
          ...(props.style ?? {}),
        },
        table: {
          columns: props.columns ?? [],
          rows: normalizeTableRows(props.rows),
          header: props.header ?? Boolean(props.columns?.some((column) => column.header)),
          ...(props.fontSize === undefined ? {} : { fontSize: props.fontSize }),
          ...(props.headerFill === undefined ? {} : { headerFill: props.headerFill }),
          ...(props.headerColor === undefined ? {} : { headerColor: props.headerColor }),
          ...(props.borderColor === undefined ? {} : { borderColor: props.borderColor }),
          ...(props.borderWidth === undefined ? {} : { borderWidth: props.borderWidth }),
        },
        theme,
        children: [],
      });
      continue;
    }

    if (child.type === "chart") {
      const props = child.props as unknown as ChartProps;
      assertClassNameResolved("Chart", props, child.source);
      validateChart(props, child);
      output.push({
        id: nextId("chart", props.id),
        type: "chart",
        ...sourceOf(child),
        style: {
          flexGrow: props.style?.flexGrow ?? (props.style?.height === undefined && props.style?.width === undefined ? 1 : 0),
          minHeight: props.style?.minHeight ?? 160,
          ...(props.style ?? {}),
        },
        chart: {
          kind: props.kind ?? "bar",
          ...(props.title === undefined ? {} : { title: props.title }),
          categories: props.categories,
          series: props.series,
          ...(props.showLegend === undefined ? {} : { showLegend: props.showLegend }),
          ...(props.legendPos === undefined ? {} : { legendPos: props.legendPos }),
        },
        theme,
        children: [],
      });
      continue;
    }

    throw new AuthoringError(`Unsupported element <${pascalType(String(child.type))}>.`, located(child));
  }
  return output;
}

function normalizeTableRows(rows: TableCell[][]): TableCellObject[][] {
  return rows.map((row) => row.map((cell) => (
    typeof cell === "string" ? { text: cell } : cell
  )));
}

function validateTable(props: TableProps, element: RawElement): void {
  const where = located(element, "table");
  if (!Array.isArray(props.rows)) {
    throw new AuthoringError("<Table> requires a rows array.", where);
  }
  const width = props.columns?.length;
  props.rows.forEach((row, index) => {
    if (!Array.isArray(row)) {
      throw new AuthoringError(`<Table> row ${index} must be an array of cells.`, where);
    }
    if (width !== undefined && width > 0 && row.length !== width) {
      throw new AuthoringError(`<Table> row ${index} has ${row.length} cells; expected ${width} columns.`, where);
    }
  });
}

function validateChart(props: ChartProps, element: RawElement): void {
  const where = located(element, "chart");
  const kind = props.kind ?? "bar";
  if (kind !== "bar" && kind !== "line" && kind !== "pie") {
    throw new AuthoringError("<Chart> kind must be bar, line, or pie.", where);
  }
  if (!Array.isArray(props.categories) || props.categories.length === 0) {
    throw new AuthoringError("<Chart> requires a non-empty categories array.", where);
  }
  if (!Array.isArray(props.series) || props.series.length === 0) {
    throw new AuthoringError("<Chart> requires a non-empty series array.", where);
  }
  for (const series of props.series) {
    const count = Array.isArray(series.values) ? series.values.length : 0;
    if (count !== props.categories.length) {
      throw new AuthoringError(
        `<Chart> series "${series.name}" has ${count} values; expected ${props.categories.length} to match categories.`,
        where,
      );
    }
  }
}

export function normalizeDeck(element: RawElement): NormalizedDeck {
  if (element.type !== "deck") throw new AuthoringError("The root element must be <Deck>.", located(element));
  const props = element.props as DeckProps;
  const theme = extendTheme(props.theme && "name" in props.theme ? (props.theme as Theme) : defaultTheme, props.theme);
  const size = props.layout
    ? typeof props.layout === "string"
      ? resolveSlideSize(props.layout)
      : props.layout
    : resolveSlideSize(theme.slide.size);
  const nextId = createIdFactory();
  const slides: NormalizedSlide[] = [];

  for (const child of flattenChildren(element.children)) {
    if (typeof child === "string" || typeof child === "number" || typeof child === "boolean" || child == null) {
      continue;
    }
    assertElement(child, "a <Slide>", element.source);
    if (child.type !== "slide") {
      throw new AuthoringError("<Deck> may only contain <Slide> elements.", located(child));
    }
    const slideProps = child.props as SlideProps;
    assertClassNameResolved("Slide", slideProps, child.source);
    const slideTheme = extendTheme(theme, slideProps.theme);
    const notesNode = child.children.find(
      (candidate) => {
        const elementCandidate = candidate as unknown as RawElement;
        return typeof candidate === "object" && candidate !== null && !Array.isArray(candidate)
          && elementCandidate.$$typeof === PPTX_UI_ELEMENT && elementCandidate.type === "notes";
      },
    ) as RawElement | undefined;
    const contentChildren = child.children.filter((candidate) => candidate !== notesNode);
    slides.push({
      id: nextId("slide", slideProps.id),
      ...(slideProps.title === undefined ? {} : { title: slideProps.title }),
      ...(slideProps.section === undefined ? {} : { section: slideProps.section }),
      background: resolveBackground(slideTheme, slideProps.background ?? slideTheme.slide.background),
      hidden: slideProps.hidden ?? false,
      style: {
        width: size.width,
        height: size.height,
        padding: slideTheme.slide.padding,
        flexDirection: "column",
        ...(slideProps.style ?? {}),
      },
      theme: slideTheme,
      ...sourceOf(child),
      ...(notesNode ? { notes: collectText(notesNode.children, located(notesNode)) } : {}),
      nodes: normalizeNodes(contentChildren, slideTheme, nextId),
    });
  }

  return {
    id: nextId("deck", props.id),
    sourceRevision: computeDeckRevision(element),
    metadata: {
      ...(props.title === undefined ? {} : { title: props.title }),
      ...(props.subject === undefined ? {} : { subject: props.subject }),
      ...(props.author === undefined ? {} : { author: props.author }),
      ...(props.company === undefined ? {} : { company: props.company }),
      language: props.language ?? "en-US",
    },
    theme,
    compatibility: props.compatibility ?? "portable",
    size,
    slides,
  };
}
