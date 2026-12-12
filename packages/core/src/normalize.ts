import { validateReveals } from "./reveals.js";
import {
  CHART_KINDS,
  SHAPE_KINDS,
  PPTX_UI_ELEMENT,
  type BaseStyle,
  type ConnectorArrow,
  type ConnectorArrowSize,
  type BoxProps,
  type ChartProps,
  type ConnectorProps,
  type DeckProps,
  type GroupProps,
  type ImageProps,
  type ItemProps,
  type ListProps,
  type ListStyle,
  type NormalizedParagraph,
  type NormalizedTextRun,
  type SpanProps,
  type SpanStyle,
  type LineProps,
  type MasterSpec,
  type NormalizedDeck,
  type NormalizedNode,
  type NormalizedSlide,
  type RawChild,
  type RawElement,
  type ShapeProps,
  type SlideProps,
  type SourceLocation,
  type TableCellObject,
  type TableColumn,
  type TableProps,
  type TextProps,
  type TextRole,
  type TextRoleName,
  type TextStyle,
  type Theme,
  type ThemeOverride,
} from "./types.js";
import { defaultTheme, extendTheme, resolveSlideSize, resolveThemeForProfile } from "./theme.js";
import { resolveColorToken, token } from "./tokens.js";
import { arrowHeadDimensions } from "./connector-geometry.js";
import { computeDeckRevision } from "./operations.js";
import { resolveFontRegistrations } from "./fonts.js";
import { AuthoringError, pascalType } from "./diagnostics.js";

/**
 * Default clearance between a connector end and its node. An oval is centered
 * on the line end (as PowerPoint draws it), so it gets its radius on top of the
 * usual 4 pt, which leaves it sitting just off the node instead of on the border.
 */
/** Readable from the back of a room; set `fontSize` for a denser table. */
const TABLE_FONT_SIZE = 16;

function connectorEndGap(arrow: ConnectorArrow, size: ConnectorArrowSize, width: number): number {
  return arrow === "oval" ? 4 + arrowHeadDimensions(arrow, size, width).width / 2 : 4;
}

function located(element: RawElement, type = element.type) {
  return {
    element: pascalType(type),
    ...(typeof (element.props as { id?: unknown }).id === "string" ? { id: (element.props as { id: string }).id } : {}),
    ...(element.source === undefined ? {} : { source: element.source }),
  };
}

function assertElement(value: RawChild, expected?: string, source?: SourceLocation): asserts value is RawElement {
  const candidate = value as unknown as RawElement;
  if (typeof value !== "object" || value === null || Array.isArray(value) || candidate.$$typeof !== PPTX_UI_ELEMENT) {
    throw new AuthoringError(`Expected ${expected ?? "a PPTX UI element"}.`, source === undefined ? {} : { source });
  }
}

const FONT_WEIGHTS: ReadonlySet<unknown> = new Set([300, 400, 500, 600, 700, 800, 900]);

function validateSpacing(element: RawElement): void {
  const { style } = element.props as { style?: BaseStyle };
  if (!style) return;
  for (const property of ["borderWidth", "opacity", "rotate", "zIndex"] as const) {
    const value = style[property];
    if (value !== undefined && !Number.isFinite(value)) {
      throw new AuthoringError(`style.${property} must be a finite number.`, located(element));
    }
  }
  for (const property of ["backgroundOpacity", "borderOpacity", "colorOpacity"] as const) {
    const value = (style as TextStyle)[property];
    if (value !== undefined && !(Number.isFinite(value) && value >= 0 && value <= 1)) {
      throw new AuthoringError(`style.${property} must be a number from 0 to 1.`, located(element));
    }
  }
  for (const property of ["margin", "padding"] as const) {
    const value = style[property];
    if (value === undefined || Number.isFinite(value)) continue;
    if (Array.isArray(value) && (value.length === 2 || value.length === 4) && [...value].every(Number.isFinite))
      continue;
    throw new AuthoringError(
      `style.${property} expects a finite point value, [vertical, horizontal], or [top, right, bottom, left].`,
      located(element),
    );
  }
}

function assertClassNameResolved(
  type: string,
  props: { className?: string; id?: string },
  source?: SourceLocation,
): void {
  if (typeof props.className === "string" && props.className.trim().length > 0) {
    throw new AuthoringError(
      `<${type}> received className="${props.className}" but no utility-style adapter resolved it. ` +
        `Wrap the deck in <Tailwind> from "pptx-ui" (or "@pptx-ui/react" / "@pptx-ui/core/tailwind") or remove className.`,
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

function collectText(
  children: readonly RawChild[],
  context?: { element?: string; id?: string; source?: SourceLocation },
): string {
  return flattenChildren(children)
    .map((child) => {
      if (typeof child === "string" || typeof child === "number") return String(child);
      if (typeof child === "boolean" || child === null || child === undefined) return "";
      throw new AuthoringError("Text elements may only contain strings or numbers.", context);
    })
    .join("");
}

const LINK_PROTOCOLS = new Set(["https:", "http:", "mailto:"]);
const MAX_LIST_LEVEL = 4;

function validateHref(href: unknown, element: RawElement): string {
  let protocol: string | undefined;
  if (typeof href === "string") {
    try {
      protocol = new URL(href).protocol;
    } catch {
      protocol = undefined;
    }
  }
  if (protocol === undefined || !LINK_PROTOCOLS.has(protocol)) {
    throw new AuthoringError(
      `Link href must be an absolute https:, http: or mailto: URL; received ${JSON.stringify(href)}.`,
      located(element),
    );
  }
  return href as string;
}

function validateSpanStyle(style: SpanStyle | undefined, element: RawElement): void {
  if (style === undefined) return;
  const allowed = new Set(["color", "colorOpacity", "fontWeight", "italic", "underline", "strike", "fontFamily"]);
  for (const key of Object.keys(style)) {
    if (!allowed.has(key)) {
      throw new AuthoringError(
        `<Span> style cannot set "${key}". A run changes color, weight, italic, underline, strike or font family; size and spacing belong to the enclosing <Text> or <List>.`,
        located(element),
      );
    }
  }
  if (style.fontWeight !== undefined && !FONT_WEIGHTS.has(style.fontWeight)) {
    throw new AuthoringError(
      `Unknown fontWeight ${JSON.stringify(style.fontWeight)}. Use a number from 300 to 900 in steps of 100: 400 for normal, 700 for bold.`,
      located(element),
    );
  }
}

/** True when a text element needs runs: it contains a `<Span>` anywhere. */
function hasInlineElements(children: readonly RawChild[]): boolean {
  return flattenChildren(children).some((child) => typeof child === "object" && child !== null);
}

/**
 * Flatten the inline content of `<Text>` or `<ListItem>` into runs, merging nested
 * span styles outward-in. A newline becomes `"\n"` inside the run text; callers
 * decide whether it starts a paragraph (Text) or a line break (ListItem).
 */
function collectRuns(
  children: readonly RawChild[],
  context: RawElement,
  inherited: { style?: SpanStyle; href?: string } = {},
): NormalizedTextRun[] {
  const runs: NormalizedTextRun[] = [];
  const push = (text: string, style: SpanStyle | undefined, href: string | undefined) => {
    if (text.length === 0) return;
    const previous = runs.at(-1);
    if (previous && previous.href === href && JSON.stringify(previous.style ?? {}) === JSON.stringify(style ?? {})) {
      previous.text += text;
      return;
    }
    runs.push({
      text,
      ...(style === undefined || Object.keys(style).length === 0 ? {} : { style }),
      ...(href === undefined ? {} : { href }),
    });
  };
  for (const child of flattenChildren(children)) {
    if (typeof child === "string" || typeof child === "number") {
      push(String(child), inherited.style, inherited.href);
      continue;
    }
    if (typeof child === "boolean" || child === null || child === undefined) continue;
    assertElement(child, "a string or <Span>", context.source);
    if (child.type !== "span") {
      throw new AuthoringError(
        `<${pascalType(child.type)}> is not valid inside <${pascalType(context.type)}>. Use strings and <Span>, <Strong>, <Em> or <Link>.`,
        located(child),
      );
    }
    const props = child.props as SpanProps;
    assertClassNameResolved("Span", props, child.source);
    validateSpanStyle(props.style, child);
    const href = props.href === undefined ? inherited.href : validateHref(props.href, child);
    const style = { ...inherited.style, ...props.style };
    for (const run of collectRuns(child.children, child, { style, ...(href === undefined ? {} : { href }) })) {
      push(run.text, run.style, run.href);
    }
  }
  return runs;
}

/** Split runs at "\n" into paragraphs (Text semantics). Empty paragraphs keep an empty run. */
function splitParagraphs(runs: readonly NormalizedTextRun[]): NormalizedTextRun[][] {
  const paragraphs: NormalizedTextRun[][] = [[]];
  for (const run of runs) {
    const pieces = run.text.replace(/\r\n?/gu, "\n").split("\n");
    pieces.forEach((piece, index) => {
      if (index > 0) paragraphs.push([]);
      if (piece.length > 0) paragraphs[paragraphs.length - 1]!.push({ ...run, text: piece });
    });
  }
  return paragraphs;
}

function plainText(paragraphs: readonly NormalizedParagraph[]): string {
  return paragraphs.map((paragraph) => paragraph.runs.map((run) => run.text).join("")).join("\n");
}

function listParagraphs(element: RawElement, props: ListProps): NormalizedParagraph[] {
  const start = props.start ?? 1;
  if (!Number.isInteger(start) || start < 0) {
    throw new AuthoringError("List start must be a non-negative integer.", located(element));
  }
  const ordered = props.ordered === true;
  const counters: number[] = [];
  const paragraphs: NormalizedParagraph[] = [];
  for (const child of flattenChildren(element.children)) {
    if (typeof child === "string" || typeof child === "number") {
      if (String(child).trim().length > 0) {
        throw new AuthoringError("Text inside <List> must be wrapped in <ListItem>.", located(element));
      }
      continue;
    }
    if (typeof child === "boolean" || child === null || child === undefined) continue;
    assertElement(child, "<ListItem>", element.source);
    if (child.type !== "item") {
      throw new AuthoringError(
        `<List> accepts only <ListItem> children, not <${pascalType(child.type)}>.`,
        located(child),
      );
    }
    const itemProps = child.props as ItemProps;
    const level = itemProps.level ?? 0;
    if (!Number.isInteger(level) || level < 0 || level > MAX_LIST_LEVEL) {
      throw new AuthoringError(`ListItem level must be an integer from 0 to ${MAX_LIST_LEVEL}.`, located(child));
    }
    // Numbering restarts whenever a deeper level begins, and resumes at shallower ones.
    counters.length = level + 1;
    counters[level] = (counters[level] ?? (level === 0 ? start : 1) - 1) + 1;
    const runs = collectRuns(child.children, child);
    paragraphs.push({
      runs: runs.length > 0 ? runs : [{ text: "" }],
      list: { ordered, level, number: counters[level]!, start: level === 0 ? start : 1 },
    });
  }
  if (paragraphs.length === 0) {
    throw new AuthoringError("<List> needs at least one <ListItem>.", located(element));
  }
  return paragraphs;
}

/**
 * Allocates node ids. Explicit ids are kept and must be unique. Generated ids are
 * scoped to the nearest explicit ancestor (at least the slide), such as
 * `pricing/text-2`, so adding a node elsewhere in the deck does not renumber them.
 */
type IdFactory = (prefix: string, explicit?: string, scope?: string) => string;

function createIdFactory(): IdFactory {
  const counters = new Map<string, number>();
  const used = new Set<string>();
  return (prefix, explicit, scope) => {
    if (explicit) {
      if (used.has(explicit)) throw new AuthoringError(`Duplicate element id: ${explicit}`, { id: explicit });
      used.add(explicit);
      return explicit;
    }
    const base = scope ? `${scope}/${prefix}` : prefix;
    let next = (counters.get(base) ?? 0) + 1;
    let id = `${base}-${next}`;
    while (used.has(id)) {
      next += 1;
      id = `${base}-${next}`;
    }
    counters.set(base, next);
    used.add(id);
    return id;
  };
}

function textStyleFor(theme: Theme, role: TextRoleName, override?: TextStyle): TextStyle {
  const token = Object.hasOwn(defaultTheme.typography, role)
    ? theme.typography[role as TextRole]
    : { ...theme.typography.body, ...theme.typography[role] };
  return {
    fontFamily: token.fontFamily,
    fontSize: token.fontSize,
    fontWeight: token.fontWeight,
    lineHeight: token.lineHeight,
    ...(token.textWrap === undefined ? {} : { textWrap: token.textWrap }),
    ...(token.italic === undefined ? {} : { italic: token.italic }),
    ...(token.textTransform === undefined ? {} : { textTransform: token.textTransform }),
    ...(token.color === undefined ? {} : { color: token.color }),
    ...(token.minFontSize === undefined ? {} : { minFontSize: token.minFontSize }),
    ...(token.letterSpacing === undefined ? {} : { letterSpacing: token.letterSpacing }),
    ...(token.maxLines === undefined ? {} : { maxLines: token.maxLines }),
    ...(token.overflow === undefined ? {} : { overflow: token.overflow }),
    ...override,
  };
}

function normalizeNodes(
  children: readonly RawChild[],
  theme: Theme,
  nextId: IdFactory,
  scope?: string,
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
    validateSpacing(child);

    if (child.type === "theme") {
      const scoped = extendTheme(theme, (child.props as { value: ThemeOverride }).value);
      output.push(...normalizeNodes(child.children, scoped, nextId, scope));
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
        id: nextId("box", props.id, scope),
        type: "box",
        ...(props.role === undefined ? {} : { role: props.role }),
        ...sourceOf(child),
        style: props.style ?? {},
        theme: scoped,
        children: normalizeNodes(child.children, scoped, nextId, props.id ?? scope),
      });
      continue;
    }

    if (child.type === "span" || child.type === "item") {
      throw new AuthoringError(
        child.type === "span"
          ? "<Span> is inline: put it inside <Text> or <ListItem>."
          : "<ListItem> must be a direct child of <List>.",
        located(child),
      );
    }

    if (child.type === "text" || child.type === "list") {
      const isList = child.type === "list";
      const props = child.props as TextProps & ListProps;
      assertClassNameResolved(isList ? "List" : "Text", props, child.source);
      const role = props.role ?? "body";
      if (!Object.hasOwn(theme.typography, role)) {
        throw new AuthoringError(
          `Unknown Text role "${role}". Choose a typography role from this theme: ${Object.keys(theme.typography).join(", ")}.`,
          located(child),
        );
      }
      const style = textStyleFor(theme, role, props.style);
      if (
        props.style?.minFontSize !== undefined &&
        style.fontSize !== undefined &&
        style.fontSize < props.style.minFontSize
      ) {
        throw new AuthoringError("Text fontSize must be at least its explicit minFontSize.", located(child));
      }
      if (style.fontWeight !== undefined && !FONT_WEIGHTS.has(style.fontWeight)) {
        throw new AuthoringError(
          `Unknown fontWeight ${JSON.stringify(style.fontWeight)}. Use a number from 300 to 900 in steps of 100: 400 for normal, 700 for bold.`,
          located(child),
        );
      }
      if (style.textWrap !== undefined && style.textWrap !== "wrap" && style.textWrap !== "balance") {
        throw new AuthoringError(`Unknown textWrap "${style.textWrap}". Choose "wrap" or "balance".`, located(child));
      }
      const listStyle = style as ListStyle;
      for (const key of ["paragraphGap", "listIndent"] as const) {
        const value = listStyle[key];
        if (value !== undefined && !(Number.isFinite(value) && value >= 0)) {
          throw new AuthoringError(`${key} must be a non-negative number of points.`, located(child));
        }
      }
      let paragraphs: NormalizedParagraph[] | undefined;
      if (isList) {
        paragraphs = listParagraphs(child, props);
      } else if (hasInlineElements(child.children) || (listStyle.paragraphGap ?? 0) > 0) {
        paragraphs = splitParagraphs(collectRuns(child.children, child)).map((runs) => ({
          runs: runs.length > 0 ? runs : [{ text: "" }],
        }));
      }
      output.push({
        id: nextId(isList ? "list" : "text", props.id, scope),
        type: "text",
        role,
        ...sourceOf(child),
        style,
        text: paragraphs === undefined ? collectText(child.children, located(child)) : plainText(paragraphs),
        ...(paragraphs === undefined ? {} : { paragraphs }),
        theme,
        children: [],
      });
      continue;
    }

    if (child.type === "shape") {
      const props = child.props as ShapeProps;
      assertClassNameResolved("Shape", props, child.source);
      if (props.strokeWidth !== undefined && !(Number.isFinite(props.strokeWidth) && props.strokeWidth >= 0))
        throw new AuthoringError("Shape strokeWidth must be a finite, non-negative number.", located(child));
      if (props.kind !== undefined && !SHAPE_KINDS.includes(props.kind)) {
        throw new AuthoringError(
          `Unknown Shape kind "${props.kind}". Supported kinds: ${SHAPE_KINDS.join(", ")}.`,
          located(child),
        );
      }
      output.push({
        id: nextId("shape", props.id, scope),
        type: "shape",
        ...sourceOf(child),
        style: props.style ?? {},
        shape: props,
        theme,
        children: [],
      });
      continue;
    }

    if (child.type === "group") {
      const props = child.props as GroupProps;
      assertClassNameResolved("Group", props, child.source);
      const scoped = extendTheme(theme, props.theme);
      output.push({
        id: nextId("group", props.id, scope),
        type: "group",
        ...(props.role === undefined ? {} : { role: props.role }),
        ...sourceOf(child),
        style: props.style ?? {},
        theme: scoped,
        children: normalizeNodes(child.children, scoped, nextId, props.id ?? scope),
      });
      continue;
    }

    if (child.type === "line") {
      const props = child.props as LineProps;
      assertClassNameResolved("Line", props, child.source);
      if (props.width !== undefined && !(Number.isFinite(props.width) && props.width >= 0))
        throw new AuthoringError("Line width must be a finite, non-negative number.", located(child));
      output.push({
        id: nextId("line", props.id, scope),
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
        id: nextId("image", props.id, scope),
        type: "image",
        ...sourceOf(child),
        style: props.style ?? {},
        image: { ...props, alt: typeof props.alt === "string" ? props.alt : "" },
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
        id: nextId("table", props.id, scope),
        type: "table",
        ...sourceOf(child),
        style: tableStyle(props),
        table: {
          columns: normalizeTableColumns(props),
          ...(props.pagination === undefined ? {} : { pagination: props.pagination }),
          rows: normalizeTableRows(props.rows, normalizeTableColumns(props)),
          header: props.header ?? Boolean(props.columns?.some((column) => column.header)),
          fontSize: props.fontSize ?? TABLE_FONT_SIZE,
          ...(props.headerFill === undefined ? {} : { headerFill: props.headerFill }),
          ...(props.headerColor === undefined ? {} : { headerColor: props.headerColor }),
          ...(props.borderColor === undefined ? {} : { borderColor: props.borderColor }),
          ...(props.borderWidth === undefined ? {} : { borderWidth: props.borderWidth }),
          ...(props.borders === undefined ? {} : { borders: props.borders }),
          ...(props.striped === undefined ? {} : { striped: props.striped }),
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
        id: nextId("chart", props.id, scope),
        type: "chart",
        ...sourceOf(child),
        style: {
          flexGrow:
            props.style?.flexGrow ?? (props.style?.height === undefined && props.style?.width === undefined ? 1 : 0),
          minHeight: props.style?.minHeight ?? 160,
          ...props.style,
        },
        chart: {
          kind: props.kind ?? "bar",
          ...(props.title === undefined ? {} : { title: props.title }),
          categories: props.categories,
          series: props.series,
          ...(props.showLegend === undefined ? {} : { showLegend: props.showLegend }),
          ...(props.legendPos === undefined ? {} : { legendPos: props.legendPos }),
          ...(props.stacked === undefined ? {} : { stacked: props.stacked }),
          ...(props.xs === undefined ? {} : { xs: props.xs }),
          ...(typeof props.alt === "string" ? { alt: props.alt } : {}),
        },
        theme,
        children: [],
      });
      continue;
    }

    if (child.type === "connector") {
      const props = child.props as unknown as ConnectorProps;
      assertClassNameResolved("Connector", props, child.source);
      if (!props.from?.node || !props.to?.node) {
        throw new AuthoringError("<Connector> requires from and to node IDs.", located(child));
      }
      if (props.width !== undefined && !(Number.isFinite(props.width) && props.width >= 0))
        throw new AuthoringError("Connector width must be a finite, non-negative number.", located(child));
      const paint = props.style ?? {};
      const unsupported = Object.keys(paint).find(
        (key) => !["opacity", "zIndex", "allowOverlap", "allowOutside", "readingOrder"].includes(key),
      );
      if (unsupported) throw new AuthoringError(`Connector style.${unsupported} is unsupported.`, located(child));
      output.push({
        id: nextId("connector", props.id, scope),
        type: "connector",
        ...sourceOf(child),
        style: paint,
        connector: {
          fromNodeId: props.from.node,
          fromPoint: props.from.point ?? "center",
          toNodeId: props.to.node,
          toPoint: props.to.point ?? "center",
          routing: props.routing ?? "straight",
          color: props.color ?? token("colors.mutedForeground"),
          width: props.width ?? 2,
          ...(props.dash === undefined ? {} : { dash: props.dash }),
          beginArrow: props.beginArrow ?? "none",
          endArrow: props.endArrow ?? "arrow",
          arrowSize: props.arrowSize ?? "lg",
          fromGap: Math.max(
            0,
            props.from.gap ??
              props.gap ??
              connectorEndGap(props.beginArrow ?? "none", props.arrowSize ?? "lg", props.width ?? 2),
          ),
          toGap: Math.max(
            0,
            props.to.gap ??
              props.gap ??
              connectorEndGap(props.endArrow ?? "arrow", props.arrowSize ?? "lg", props.width ?? 2),
          ),
          radius: Math.max(0, props.radius ?? 10),
          ...(props.label === undefined ? {} : { label: props.label }),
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

/**
 * A table sizes to its rows unless the author gives it a height or lets it
 * grow: about 2.5× the font size per row, header included.
 */
function tableStyle(props: TableProps): BaseStyle {
  const style = props.style ?? {};
  if (style.height !== undefined || style.flexGrow !== undefined) return { ...style };
  const fontSize = props.fontSize ?? TABLE_FONT_SIZE;
  const visibleRows = props.pagination ? Math.min(props.rows.length, props.pagination.rowsPerPage) : props.rows.length;
  const header = (props.header ?? Boolean(props.columns?.some((column) => column.header))) ? 1 : 0;
  const rowHeight = Math.max(26, Math.round(fontSize * 2.5));
  return { flexShrink: 0, ...style, height: Math.max(1, visibleRows + header) * rowHeight };
}

const NUMERIC_CELL = /^[\s(]*[+\-\u2212]?[$€£¥]?\s*\d[\d,.\s]*\s*(%|pt|[kKmMbB]|x|×)?[\s)]*$/u;

/**
 * Columns without an `align` right-align when every body cell is a number
 * (`1,412`, `-2%`, `$4.58M`), so figures line up by their last digit the way a
 * well-set table does. An explicit `align` always wins.
 */
function normalizeTableColumns(props: TableProps): TableColumn[] {
  const columns = props.columns ? [...props.columns] : [];
  return columns.map((column, index) => {
    if (column.align !== undefined) return column;
    const cells = props.rows.map((row) => row[index]).filter((cell) => cell !== undefined);
    const numeric =
      cells.length > 0 && cells.every((cell) => NUMERIC_CELL.test(typeof cell === "string" ? cell : cell.text));
    return numeric ? { ...column, align: "right" } : column;
  });
}

function normalizeTableRows(rows: TableProps["rows"], columns: readonly TableColumn[]): TableCellObject[][] {
  return rows.map((row) =>
    row.map((value, index) => {
      const cell = typeof value === "string" ? { text: value } : value;
      const align = cell.align ?? columns?.[index]?.align;
      return align === undefined ? cell : { ...cell, align };
    }),
  );
}

function validateTable(props: TableProps, element: RawElement): void {
  const where = located(element, "table");
  if (!Array.isArray(props.rows)) {
    throw new AuthoringError("<Table> requires a rows array.", where);
  }
  const width = props.columns?.length;
  const hasHeader = props.header !== false && props.columns?.some((column) => column.header);
  if (!hasHeader && !props.rows.some((row) => Array.isArray(row) && row.length > 0)) {
    throw new AuthoringError("<Table> requires at least one body cell or a visible column header.", where);
  }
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
  if (Object.hasOwn(props, "type")) {
    throw new AuthoringError(
      `<Chart> uses the kind prop to select a chart. Supported kinds: ${CHART_KINDS.join(", ")}.`,
      where,
    );
  }
  if (!CHART_KINDS.includes(kind)) {
    throw new AuthoringError(`Unknown Chart kind "${kind}". Supported kinds: ${CHART_KINDS.join(", ")}.`, where);
  }
  if (props.stacked !== undefined && kind !== "bar" && kind !== "area") {
    // There is no diagnostic accumulator during normalization. Failing here
    // keeps an unsupported semantic option from being silently discarded.
    throw new AuthoringError(`CHA001: <Chart> stacked is only supported for bar and area kinds; got ${kind}.`, where);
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
  if (kind === "scatter" && props.xs !== undefined) {
    const count = Array.isArray(props.xs) ? props.xs.length : 0;
    if (count !== props.categories.length) {
      throw new AuthoringError(
        `<Chart> xs has ${count} entries; expected ${props.categories.length} to match categories.`,
        where,
      );
    }
  }
}

export function normalizeDeck(element: RawElement): NormalizedDeck {
  if (element.type !== "deck") throw new AuthoringError("The root element must be <Deck>.", located(element));
  const props = element.props as DeckProps;
  const compatibility = props.compatibility ?? "portable";
  const theme = resolveThemeForProfile(extendTheme(defaultTheme, props.theme), compatibility);
  const size = props.layout
    ? typeof props.layout === "string"
      ? resolveSlideSize(props.layout)
      : props.layout
    : resolveSlideSize(theme.slide.size);
  const masters = resolveMasters(props.masters);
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
    validateSpacing(child);
    const slideProps = child.props as SlideProps;
    assertClassNameResolved("Slide", slideProps, child.source);
    const slideId = nextId("slide", slideProps.id);
    const master = resolveSlideMaster(slideProps.master, masters, child);
    const slideTheme = resolveThemeForProfile(extendTheme(theme, slideProps.theme), compatibility);
    const notesNode = child.children.find((candidate) => {
      const elementCandidate = candidate as unknown as RawElement;
      return (
        typeof candidate === "object" &&
        candidate !== null &&
        !Array.isArray(candidate) &&
        elementCandidate.$$typeof === PPTX_UI_ELEMENT &&
        elementCandidate.type === "notes"
      );
    }) as RawElement | undefined;
    const contentChildren = child.children.filter((candidate) => candidate !== notesNode);
    // Master source is intentionally reusable. Give each slide's expansion a
    // fresh allocator and namespace its ids by slide + master.
    const masterIdFactory = master ? createIdFactory() : undefined;
    const chromeNodes =
      master && masterIdFactory ? normalizeMasterChrome(master, slideId, slideTheme, masterIdFactory) : [];
    const contentNodes = normalizeNodes(contentChildren, slideTheme, nextId, slideId);
    const placeholderNodes =
      master && masterIdFactory && slideProps.placeholderContent
        ? placeholderNodesFor(master, slideId, slideProps.placeholderContent, slideTheme, masterIdFactory)
        : [];
    if (slideProps.reveals !== undefined) validateReveals(slideProps.reveals, contentChildren, slideId);
    slides.push({
      ...(slideProps.reveals?.length ? { reveals: slideProps.reveals } : {}),
      id: slideId,
      ...(slideProps.title === undefined ? {} : { title: slideProps.title }),
      ...(slideProps.section === undefined ? {} : { section: slideProps.section }),
      background: resolveColorToken(
        slideTheme,
        slideProps.background ?? slideTheme.slide.background,
        slideTheme.colors.background,
      ),
      hidden: slideProps.hidden ?? false,
      style: {
        width: size.width,
        height: size.height,
        padding: slideTheme.slide.padding,
        gap: slideTheme.slide.gap ?? 24,
        flexDirection: "column",
        ...slideProps.style,
      },
      theme: slideTheme,
      ...sourceOf(child),
      ...(notesNode ? { notes: collectText(notesNode.children, located(notesNode)) } : {}),
      // Master chrome renders beneath slide content (z-order below).
      nodes: [...chromeNodes, ...contentNodes, ...placeholderNodes],
    });
  }
  const paginatedSlides = slides.flatMap((slide) => {
    const pages = paginateTables(slide, nextId);
    if (slide.reveals?.length && pages.length > 1) throw new Error("Use explicit table pages on slides with reveals.");
    return pages;
  });
  validateConnectorEndpoints(paginatedSlides);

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
    compatibility,
    size,
    ...(props.fonts === undefined ? {} : { fonts: resolveFontRegistrations(props.fonts) }),
    slides: paginatedSlides,
  };
}

function resolveMasters(specs: MasterSpec[] | undefined): Map<string, MasterSpec> {
  const masters = new Map<string, MasterSpec>();
  for (const spec of specs ?? []) {
    if (masters.has(spec.id)) {
      throw new AuthoringError(`Duplicate master id: ${spec.id}.`);
    }
    masters.set(spec.id, spec);
  }
  return masters;
}

function resolveSlideMaster(
  ref: string | undefined,
  masters: Map<string, MasterSpec>,
  element: RawElement,
): MasterSpec | undefined {
  if (ref === undefined) return undefined;
  const master = masters.get(ref);
  if (!master) {
    throw new AuthoringError(`<Slide> references unknown master "${ref}".`, located(element));
  }
  return master;
}

function normalizeMasterChrome(master: MasterSpec, slideId: string, theme: Theme, nextId: IdFactory): NormalizedNode[] {
  return normalizeNodes(
    flattenChildren(master.children),
    theme,
    (prefix, explicit, scope) => `${slideId}:${master.id}:${nextId(prefix, explicit, scope)}`,
  );
}

function placeholderNodesFor(
  master: MasterSpec,
  slideId: string,
  content: Record<string, RawChild>,
  theme: Theme,
  nextId: IdFactory,
): NormalizedNode[] {
  const nodes: NormalizedNode[] = [];
  for (const [placeholderId, children] of Object.entries(content)) {
    const placeholder = master.placeholders?.find((candidate) => candidate.id === placeholderId);
    if (!placeholder) {
      throw new AuthoringError(
        `<Slide> provides content for unknown placeholder "${placeholderId}" on master "${master.id}".`,
        { element: "Slide" },
      );
    }
    nodes.push({
      id: `${slideId}:${master.id}:${placeholder.id}`,
      type: "group",
      ...(placeholder.kind === "title" ? { role: "placeholder-title" } : {}),
      style: {
        position: "absolute",
        top: placeholder.y,
        left: placeholder.x,
        width: placeholder.width,
        height: placeholder.height,
      },
      theme,
      children: normalizeNodes(
        flattenChildren(Array.isArray(children) ? children : [children]),
        theme,
        (prefix, explicit, scope) => `${slideId}:${master.id}:${nextId(prefix, explicit, scope)}`,
      ),
    });
  }
  return nodes;
}

function collectNormalizedIds(nodes: readonly NormalizedNode[], into: Set<string>): void {
  for (const node of nodes) {
    into.add(node.id);
    collectNormalizedIds(node.children, into);
  }
}

function validateConnectorEndpoints(slides: NormalizedSlide[]): void {
  // The layout pass reports endpoints that exist in the deck but are unavailable
  // on this slide, including those moved by table pagination.
  const ids = new Set<string>();
  for (const slide of slides) collectNormalizedIds(slide.nodes, ids);
  const check = (nodes: readonly NormalizedNode[]): void => {
    for (const node of nodes) {
      if (node.connector) {
        for (const endpoint of [node.connector.fromNodeId, node.connector.toNodeId]) {
          if (!ids.has(endpoint)) {
            throw new AuthoringError(`<Connector> references unknown endpoint "${endpoint}".`, {
              element: "Connector",
              id: node.id,
              ...(node.source === undefined ? {} : { source: node.source }),
            });
          }
        }
      }
      check(node.children);
    }
  };
  for (const slide of slides) {
    check(slide.nodes);
  }
}

function paginateTables(slide: NormalizedSlide, nextId: IdFactory): NormalizedSlide[] {
  const pages = [slide];

  function visit(node: NormalizedNode, ancestors: NormalizedNode[]): void {
    if (node.children.length) {
      const path = [...ancestors, node];
      for (const child of node.children) visit(child, path);
    }
    const table = node.table;
    const policy = table?.pagination;
    if (!table || !policy) return;
    const { rowsPerPage } = policy;
    const context = { element: "Table", id: node.id, ...(node.source === undefined ? {} : { source: node.source }) };
    if (!Number.isInteger(rowsPerPage) || rowsPerPage < 1) {
      throw new AuthoringError(`<Table id="${node.id}"> pagination.rowsPerPage must be a positive integer.`, context);
    }
    if (table.rows.length <= rowsPerPage) return;
    if (policy.splitPolicy === "error") {
      throw new AuthoringError(
        `TAB001: <Table id="${node.id}"> has ${table.rows.length} rows; exceeds rowsPerPage ${rowsPerPage}.`,
        context,
      );
    }

    node.table = { ...table, rows: table.rows.slice(0, rowsPerPage) };
    for (let offset = rowsPerPage; offset < table.rows.length; offset += rowsPerPage) {
      const suffix = `-cont-${pages.length}`;
      let pageNode: NormalizedNode = {
        ...node,
        id: nextId("table", node.id + suffix),
        table: {
          ...table,
          header: table.header && policy.continueHeader === true,
          rows: table.rows.slice(offset, offset + rowsPerPage),
        },
      };
      for (const ancestor of [...ancestors].reverse()) {
        pageNode = { ...ancestor, id: nextId(ancestor.type, ancestor.id + suffix), children: [pageNode] };
      }
      pages.push({ ...slide, id: nextId("slide", slide.id + suffix), nodes: [pageNode] });
    }
  }

  for (const node of slide.nodes) visit(node, []);
  return pages;
}
