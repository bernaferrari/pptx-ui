import type { ConnectorPathCommand } from "./connector-geometry.js";
import type { FontRegistration, ResolvedFontRegistration } from "./fonts.js";

export const PPTX_UI_ELEMENT = Symbol.for("pptx-ui.element");
/** Marker used by adapters that transform a fully-expanded semantic subtree. */
export const PPTX_UI_TREE_TRANSFORM = Symbol.for("pptx-ui.tree-transform");

export const PRIMITIVE_TYPES = [
  "deck",
  "slide",
  "theme",
  "box",
  "text",
  "shape",
  "line",
  "image",
  "notes",
  "table",
  "chart",
  "group",
  "connector",
  "span",
  "list",
  "item",
] as const;
export type PrimitiveType = (typeof PRIMITIVE_TYPES)[number];

/**
 * Element types whose string children are their content. A DeckSpec stores that
 * content under `data[id]`; `text`, `span` and `item` may also hold `<Span>` nodes.
 */
export const TEXT_BEARING_TYPES: ReadonlySet<string> = new Set(["text", "notes", "span", "item"]);

const primitiveTypes = new Set<string>(PRIMITIVE_TYPES);
export function isPrimitiveType(value: unknown): value is PrimitiveType {
  return typeof value === "string" && primitiveTypes.has(value);
}

export type RawChild = RawElement | string | number | boolean | null | undefined | readonly RawChild[];

export interface SourceLocation {
  readonly file?: string;
  readonly line?: number;
  readonly column?: number;
  readonly endLine?: number;
  readonly endColumn?: number;
  /** Optional lowercase SHA-256 used when producing a portable source-map sidecar. */
  readonly fileHash?: string;
}

/** Component-call provenance kept separate from a primitive's authored location. */
export interface SourceInvocation {
  readonly component: string;
  readonly source: SourceLocation;
}

/** Authored location used by diagnostics as `file:line`. */
export interface SourceProps {
  source?: SourceLocation;
}

export interface RawElement<P extends object = Record<string, unknown>> {
  readonly $$typeof: typeof PPTX_UI_ELEMENT;
  readonly type: PrimitiveType;
  readonly key?: string;
  readonly props: Readonly<P>;
  readonly children: readonly RawChild[];
  readonly source?: SourceLocation;
  readonly invocation?: SourceInvocation;
}

export type Dimension = number | `${number}%` | "auto";
export type EdgeValue = number | [number, number] | [number, number, number, number];

export type FlexDirection = "row" | "column";
export type JustifyContent = "start" | "center" | "end" | "space-between" | "space-around" | "space-evenly";
export type AlignItems = "start" | "center" | "end" | "stretch";
export type PositionType = "relative" | "absolute";

export interface TokenRef<Path extends string = string> {
  readonly kind: "token";
  readonly path: Path;
}

export type ColorValue = string | TokenRef<`colors.${string}`>;
export type FontValue = string | TokenRef<`fonts.${string}`>;
export type RadiusValue = number | TokenRef<`radii.${string}`>;
export type ShadowValue = Shadow | TokenRef<`shadows.${string}`>;

export interface Shadow {
  color: string;
  opacity: number;
  blur: number;
  angle: number;
  distance: number;
}

export interface BaseStyle {
  width?: Dimension;
  height?: Dimension;
  minWidth?: Dimension;
  maxWidth?: Dimension;
  minHeight?: Dimension;
  maxHeight?: Dimension;
  position?: PositionType;
  top?: Dimension;
  right?: Dimension;
  bottom?: Dimension;
  left?: Dimension;
  flexDirection?: FlexDirection;
  flexGrow?: number;
  flexShrink?: number;
  flexBasis?: Dimension;
  justifyContent?: JustifyContent;
  alignItems?: AlignItems;
  alignSelf?: AlignItems | "auto";
  gap?: number;
  rowGap?: number;
  columnGap?: number;
  padding?: EdgeValue;
  margin?: EdgeValue;
  backgroundColor?: ColorValue;
  borderColor?: ColorValue;
  borderWidth?: number;
  borderRadius?: RadiusValue;
  shadow?: ShadowValue;
  /** Alpha of `backgroundColor` (or a `Shape` fill) only, from 0 to 1. Children stay opaque. */
  backgroundOpacity?: number;
  /** Alpha of `borderColor` (or a `Shape` stroke) only, from 0 to 1. */
  borderOpacity?: number;
  /** Whole-node opacity, applied on top of the per-paint alphas. */
  opacity?: number;
  rotate?: number;
  zIndex?: number;
  allowOverlap?: boolean;
  allowOutside?: boolean;
  /**
   * `source` declares that this region's source order is its intended reading
   * order (for example a flowchart read along its flow), so lint does not
   * compare it with top-to-bottom position. Defaults to `visual`.
   */
  readingOrder?: "visual" | "source";
  debugLabel?: string;
}

export type TextRole = "display" | "title" | "heading" | "body" | "caption" | "label" | "mono";

/** Built-in names autocomplete. Additional names are checked against the scoped theme at compile time. */
export type TextRoleName = TextRole | (string & Record<never, never>);

export type TextOverflow = "error" | "shrink" | "truncate" | "clip";
export type TextWrap = "wrap" | "balance";
export type TextAlign = "left" | "center" | "right" | "justify";
export type VerticalAlign = "top" | "middle" | "bottom";

export interface TextStyle extends BaseStyle {
  /** Balance short paragraphs within their existing line count. Explicit newlines are preserved. */
  textWrap?: TextWrap;
  color?: ColorValue;
  /** Alpha of the text color only, from 0 to 1. */
  colorOpacity?: number;
  fontFamily?: FontValue;
  fontSize?: number;
  minFontSize?: number;
  fontWeight?: 300 | 400 | 500 | 600 | 700 | 800 | 900;
  italic?: boolean;
  lineHeight?: number;
  letterSpacing?: number;
  textAlign?: TextAlign;
  verticalAlign?: VerticalAlign;
  maxLines?: number;
  overflow?: TextOverflow;
  textTransform?: "none" | "uppercase" | "lowercase";
}

/** Content kind a master placeholder reserves space for. */
export type PlaceholderKind = "body" | "title" | "media";

/** Reserved frame inside a {@link MasterSpec} that slides fill via `placeholderContent`. */
export interface PlaceholderSpec {
  id: string;
  kind: PlaceholderKind;
  x: number;
  y: number;
  width: number;
  height: number;
}

/**
 * Reusable slide chrome. Children render beneath every slide that references
 * the master (z-order below slide content) with slide-scoped derived ids
 * `${slideId}:${master.id}:${nodeId}`.
 */
export interface MasterSpec {
  id: string;
  name: string;
  width: number;
  height: number;
  /** Background chrome elements (boxes, shapes, text). */
  children: RawChild[];
  placeholders?: PlaceholderSpec[];
}

export interface DeckProps extends SourceProps {
  id?: string;
  title?: string;
  subject?: string;
  author?: string;
  company?: string;
  language?: string;
  theme?: Theme | ThemeOverride;
  compatibility?: CompatibilityProfile;
  layout?: SlideSizeName | SlideSize;
  /** Reusable slide masters providing background chrome and placeholder frames. */
  masters?: MasterSpec[];
  /** Fonts the deck uses: measurement files, declared fallbacks and viewer availability. */
  fonts?: readonly FontRegistration[];
}

export interface ClassNameProps {
  /** Optional utility-class source consumed by the `<Tailwind>` style adapter (`@pptx-ui/core/tailwind`). */
  className?: string;
}

export interface SlideProps extends ClassNameProps, SourceProps {
  /** On each click reveal the named objects together. */
  reveals?: readonly (readonly string[])[];
  id?: string;
  title?: string;
  section?: string;
  background?: ColorValue;
  style?: BaseStyle;
  theme?: ThemeOverride;
  hidden?: boolean;
  /** Reference to a `DeckProps.masters` entry providing background chrome. */
  master?: string;
  /** Content keyed by placeholder id, rendered inside the master's placeholder frames. */
  placeholderContent?: Record<string, RawChild>;
}

export interface BoxProps extends ClassNameProps, SourceProps {
  id?: string;
  role?: string;
  style?: BaseStyle;
  theme?: ThemeOverride;
}

/**
 * Semantic grouping of children that layout engines treat as a single region.
 * Carries the same flex styling surface as {@link BoxProps} but expresses intent
 * (a named region) rather than visual chrome.
 */
export interface GroupProps extends ClassNameProps, SourceProps {
  id?: string;
  role?: string;
  style?: BaseStyle;
  theme?: ThemeOverride;
}

/** Attachment point of a connector endpoint on the referenced node. */
export type ConnectorPoint = "top" | "bottom" | "left" | "right" | "center";

/** One end of a {@link ConnectorProps}; `node` is resolved by layout engines. */
export interface ConnectorEndpoint {
  /** Explicit id of an existing node anywhere in the deck. */
  node: string;
  /**
   * Where the line attaches. Defaults to `center`, which attaches at the point
   * where the line toward the other end crosses the node's edge.
   */
  point?: ConnectorPoint;
  /** Space in points between this end and the node edge. Overrides the connector's `gap`. */
  gap?: number;
}

/**
 * `straight` draws one segment. `elbow` draws horizontal and vertical segments
 * with rounded bends (see `radius`). `curved` draws one smooth S-curve that
 * leaves and enters each node perpendicular to its side.
 */
export type ConnectorRouting = "straight" | "elbow" | "curved";
/**
 * Arrowhead kinds, all native PowerPoint line ends: `triangle` (filled),
 * `stealth` (filled, notched), `arrow` (open chevron), `diamond`, `oval`.
 */
export type ConnectorArrow = "none" | "triangle" | "stealth" | "arrow" | "diamond" | "oval";
/** Arrowhead size relative to the line width: `sm` 2×, `md` 3×, `lg` 5×. */
export type ConnectorArrowSize = "sm" | "md" | "lg";

/**
 * Semantic connection between two existing nodes. Normalization keeps the
 * endpoint references UNRESOLVED; layout engines own translating them into
 * line geometry once frames are known.
 */
export interface ConnectorProps extends ClassNameProps, SourceProps {
  id?: string;
  style?: Pick<BaseStyle, "opacity" | "zIndex" | "allowOverlap" | "allowOutside">;
  from: ConnectorEndpoint;
  to: ConnectorEndpoint;
  /** Defaults to `straight`. */
  routing?: ConnectorRouting;
  /** Defaults to the theme's muted foreground. */
  color?: ColorValue;
  /** Line width in points. Defaults to 2. Heads scale with it, so a bolder line gets a bolder head. */
  width?: number;
  dash?: "solid" | "dash" | "dot";
  /** Defaults to `none`. */
  beginArrow?: ConnectorArrow;
  /** Defaults to `arrow`, an open chevron. Pass `none` for a plain line. */
  endArrow?: ConnectorArrow;
  /** Defaults to `lg`. */
  arrowSize?: ConnectorArrowSize;
  /** Space in points between each end and its node edge. Defaults to 4. */
  gap?: number;
  /** Corner radius in points for `elbow` bends. Defaults to 10; 0 gives square corners. */
  radius?: number;
  label?: string;
}

export interface ThemeScopeProps extends SourceProps {
  value: ThemeOverride;
}

export interface TextProps extends ClassNameProps, SourceProps {
  id?: string;
  role?: TextRoleName;
  style?: TextStyle;
  alt?: string;
}

export type FontWeight = 300 | 400 | 500 | 600 | 700 | 800 | 900;

/**
 * What an inline run may change. Size and line height belong to the paragraph,
 * so a run never changes the line box and measurement stays exact.
 */
export interface SpanStyle {
  color?: ColorValue;
  /** Alpha of this run's color only, from 0 to 1. */
  colorOpacity?: number;
  fontWeight?: FontWeight;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** For inline code and similar. The run is measured with this family. */
  fontFamily?: FontValue;
}

/** An inline run inside `<Text>` or `<ListItem>`: emphasis, color, or a link. */
export interface SpanProps extends ClassNameProps, SourceProps {
  id?: string;
  style?: SpanStyle;
  /** An `https:`, `http:` or `mailto:` URL. The run exports as a native hyperlink. */
  href?: string;
}

/** Paragraph spacing and list indentation, on top of everything `<Text>` takes. */
export interface ListStyle extends TextStyle {
  /** Space in points between items. Defaults to 40% of the font size. */
  paragraphGap?: number;
  /**
   * Hanging indent in points per level: the marker sits in it and wrapped lines
   * align after it. Defaults to 1.25× the font size, widened to fit numbers.
   */
  listIndent?: number;
}

/** A native PowerPoint bulleted or numbered list in one editable text box. */
export interface ListProps extends ClassNameProps, SourceProps {
  id?: string;
  role?: TextRoleName;
  style?: ListStyle;
  /** Number the items (1., 2., 3.) instead of bulleting them. */
  ordered?: boolean;
  /** First number of an ordered list. Defaults to 1. */
  start?: number;
  alt?: string;
}

/** One list paragraph. A newline inside an item is a line break, not a new item. */
export interface ItemProps extends SourceProps {
  id?: string;
  /** Nesting depth from 0 (top level) to 4. */
  level?: number;
}

export const SHAPE_KINDS = [
  "rect",
  "roundRect",
  "ellipse",
  "triangle",
  "diamond",
  "hexagon",
  "arc",
  "chevron",
] as const;
export type ShapeKind = (typeof SHAPE_KINDS)[number];

export interface ShapeProps extends ClassNameProps, SourceProps {
  id?: string;
  kind?: ShapeKind;
  style?: BaseStyle;
  fill?: ColorValue;
  stroke?: ColorValue;
  strokeWidth?: number;
}

export interface LineProps extends ClassNameProps, SourceProps {
  id?: string;
  style?: BaseStyle;
  color?: ColorValue;
  width?: number;
  dash?: "solid" | "dash" | "dot";
  beginArrow?: ConnectorArrow;
  endArrow?: ConnectorArrow;
  /** Defaults to `md`. */
  arrowSize?: ConnectorArrowSize;
}

export type ImageFit = "contain" | "cover" | "fill";

export interface ImageProps extends ClassNameProps, SourceProps {
  id?: string;
  src: string;
  alt: string;
  /** Purely visual: screen readers skip it and lint does not ask for `alt`. */
  decorative?: boolean;
  fit?: ImageFit;
  style?: BaseStyle;
  exportAs?: "native" | "safe-raster";
  /**
   * Pin for an `https:` source, such as `sha256-<base64 digest>`. The build
   * fails if the downloaded bytes differ, so a remote image cannot change
   * under a committed deck.
   */
  integrity?: string;
}

export interface NotesProps extends SourceProps {
  children?: RawChild;
}

export interface TableColumn {
  header?: string;
  /**
   * Column width in points. Widths that total more than the table's frame are
   * reported as `table/columns-too-wide`. When every column declares a width
   * and they total less, the columns stretch proportionally to fill the frame.
   */
  width?: number;
  /** Applies to the header and data cells. Individual cells may override it. */
  align?: TextAlign;
}

export interface TableCellObject {
  text: string;
  align?: TextAlign;
  bold?: boolean;
  fill?: ColorValue;
  color?: ColorValue;
}

export type TableCell = string | TableCellObject;

/** Which cell edges get a rule: horizontal lines between rows, every edge, or none. */
export type TableBorders = "rows" | "grid" | "none";

export interface TableProps extends ClassNameProps, SourceProps {
  id?: string;
  columns?: readonly TableColumn[];
  rows: readonly (readonly TableCell[])[];
  header?: boolean;
  fontSize?: number;
  /** Header background. Omit for an unfilled header with a heavier rule beneath it. */
  headerFill?: ColorValue;
  headerColor?: ColorValue;
  borderColor?: ColorValue;
  borderWidth?: number;
  /** Cell rules. Default `"rows"`: a line under each row and no vertical lines. */
  borders?: TableBorders;
  /** Shade every other body row with the theme's muted color. */
  striped?: boolean;
  /**
   * Without an explicit `height` or `flexGrow`, the table is as tall as its rows:
   * each row gets about 2.5× the font size.
   */
  style?: BaseStyle;
  /** Row-budget policy applied during normalization when the table exceeds one slide. */
  pagination?: TablePagination;
}

/** Row-budget policy for oversized tables. */
export interface TablePagination {
  /** Maximum data rows per slide. Must be a positive integer. */
  rowsPerPage: number;
  /** `split` paginates continuation rows onto new slides; `error` diagnoses instead. */
  splitPolicy: "split" | "error";
  /** Repeat the header row on every continuation page. Default false. */
  continueHeader?: boolean;
}

export const CHART_KINDS = ["bar", "line", "pie", "area", "doughnut", "scatter"] as const;
export type ChartKind = (typeof CHART_KINDS)[number];
export type ChartLegendPos = "b" | "t" | "l" | "r";

export interface ChartSeries {
  name: string;
  values: number[];
  color?: ColorValue;
}

export interface ChartProps extends ClassNameProps, SourceProps {
  id?: string;
  kind?: ChartKind;
  title?: string;
  categories: string[];
  series: ChartSeries[];
  showLegend?: boolean;
  legendPos?: ChartLegendPos;
  style?: BaseStyle;
  /** Stack series on top of each other. Only valid for `bar` and `area` kinds. */
  stacked?: boolean;
  /**
   * X values for `scatter` charts, one per point per the series' `values`.
   * When absent, zero-based indices are implied.
   */
  xs?: number[];
  /** What the chart shows, for screen readers. Defaults to a summary built from the data. */
  alt?: string;
}

export interface RawPropsMap {
  deck: DeckProps;
  slide: SlideProps;
  theme: ThemeScopeProps;
  box: BoxProps;
  text: TextProps;
  shape: ShapeProps;
  line: LineProps;
  image: ImageProps;
  notes: NotesProps;
  table: TableProps;
  chart: ChartProps;
  group: GroupProps;
  connector: ConnectorProps;
  span: SpanProps;
  list: ListProps;
  item: ItemProps;
}

export type RawTypedElement<K extends PrimitiveType> = RawElement<
  K extends keyof RawPropsMap ? RawPropsMap[K] : Record<string, unknown>
> & { readonly type: K };

export type CompatibilityProfile = "native" | "powerpoint-safe" | "google-slides-safe" | "portable";

/** Width and height multipliers applied to measured text before it is fitted. */
export interface TextSafetyFactors {
  horizontalSafety?: number;
  verticalSafety?: number;
}

export type SlideSizeName = "wide" | "standard" | "widescreen-16:10";

export interface SlideSize {
  width: number;
  height: number;
}

export const SLIDE_SIZES: Record<SlideSizeName, SlideSize> = {
  wide: { width: 960, height: 540 },
  standard: { width: 720, height: 540 },
  "widescreen-16:10": { width: 960, height: 600 },
};

export interface TypographyToken {
  textWrap?: TextWrap;
  fontFamily: FontValue;
  fontSize: number;
  lineHeight: number;
  fontWeight: 300 | 400 | 500 | 600 | 700 | 800 | 900;
  italic?: boolean;
  textTransform?: NonNullable<TextStyle["textTransform"]>;
  letterSpacing?: number;
  color?: ColorValue;
  maxLines?: number;
  minFontSize?: number;
  overflow?: TextOverflow;
}

export interface SemanticColors {
  background: string;
  foreground: string;
  card: string;
  cardForeground: string;
  primary: string;
  primaryForeground: string;
  /** Readable use of the primary hue on neutral presentation surfaces. */
  primaryInk: string;
  secondary: string;
  secondaryForeground: string;
  muted: string;
  mutedForeground: string;
  accent: string;
  accentForeground: string;
  /** Readable use of the accent hue on neutral presentation surfaces. */
  accentInk: string;
  destructive: string;
  destructiveForeground: string;
  destructiveInk: string;
  border: string;
  ring: string;
  success: string;
  successForeground: string;
  successInk: string;
  warning: string;
  warningForeground: string;
  warningInk: string;
  info: string;
  infoForeground: string;
  infoInk: string;
  chart1: string;
  chart2: string;
  chart3: string;
  chart4: string;
  chart5: string;
  [key: string]: string;
}

export interface Theme {
  name: string;
  colors: SemanticColors;
  fonts: {
    sans: string;
    serif: string;
    mono: string;
    display: string;
    [key: string]: string;
  };
  typography: Record<TextRole, TypographyToken> & Record<string, Partial<TypographyToken>>;
  spacing: Record<string, number>;
  radii: Record<string, number>;
  shadows: Record<string, Shadow>;
  slide: {
    size: SlideSizeName | SlideSize;
    padding: number;
    /** Space between a slide's top-level children, in points. Defaults to 24. */
    gap?: number;
    background: ColorValue;
  };
  textMetrics: {
    horizontalSafety: number;
    verticalSafety: number;
    defaultOverflow: TextOverflow;
    defaultMinFontSize: number;
    /**
     * Safety factors for a specific compatibility profile. When a deck's
     * `compatibility` matches a key, its values replace `horizontalSafety` and
     * `verticalSafety` for that deck. Applies to deck and slide themes.
     * Calibrate from measured line-break drift (`pptx-ui drift`).
     */
    targets?: Partial<Record<CompatibilityProfile, TextSafetyFactors>>;
  };
  components: Record<string, unknown>;
}

export type DeepPartial<T> = {
  [K in keyof T]?: T[K] extends object ? DeepPartial<T[K]> : T[K];
};

export type ThemeOverride = DeepPartial<Theme>;

export interface Frame {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface ResolvedEdges {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

/** A run with every value resolved: colors are hex, fonts are family names. */
export interface ComputedTextRun {
  text: string;
  fontFamily: string;
  fontWeight: number;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  color: string;
  /** Run color alpha from 0 to 1 when below 1. */
  colorOpacity?: number;
  href?: string;
}

export interface ComputedListMarker {
  ordered: boolean;
  /** 0-based nesting depth. */
  level: number;
  /** What the preview draws: "•", "–" or "3.". Native output uses PowerPoint's own bullets. */
  marker: string;
  /** Number of this item when `ordered`. */
  number: number;
  /** First number of the list, for the native auto-number. */
  start: number;
}

export interface ComputedParagraph {
  runs: ComputedTextRun[];
  /** Left margin in points where text (and wrapped lines) start. */
  marginLeft: number;
  /** Hanging indent in points: the marker sits in `[marginLeft - indent, marginLeft)`. */
  indent: number;
  list?: ComputedListMarker;
}

/** One laid-out line: its paragraph and the slices of that paragraph's runs. */
export interface ComputedLine {
  paragraph: number;
  /** True when this line starts its paragraph (and so carries the list marker). */
  first: boolean;
  segments: { run: number; text: string }[];
}

export interface ComputedText {
  /**
   * Rich content: inline runs, lists or paragraph spacing. Absent for plain text,
   * which renders from `text` and `lines` alone.
   */
  paragraphs?: ComputedParagraph[];
  /** Run slices for each entry of `lines`, present with `paragraphs`. */
  lineRuns?: ComputedLine[];
  /** Space in points between paragraphs, present with `paragraphs`. */
  paragraphGap?: number;
  /** Preserve authored paragraphs unless layout must lock specific lines. */
  lockLines?: boolean;
  maxLines?: number;
  text: string;
  lines: string[];
  fontFamily: string;
  fontFamilyRequested?: string;
  fontFamilyUsed?: string;
  fontSubstituted?: boolean;
  fontMissing?: boolean;
  fontSize: number;
  fontWeight: number;
  italic: boolean;
  lineHeight: number;
  letterSpacing: number;
  color: string;
  /** Text color alpha from 0 to 1 when below 1. */
  colorOpacity?: number;
  textAlign: TextAlign;
  verticalAlign: VerticalAlign;
  /** Set to `rtl` for Arabic, Hebrew and other right-to-left paragraphs. */
  direction?: "rtl";
  overflowed: boolean;
  truncated: boolean;
  naturalWidth: number;
  naturalHeight: number;
}

export interface ComputedStyle extends Omit<BaseStyle, "backgroundColor" | "borderColor" | "borderRadius" | "shadow"> {
  backgroundColor?: string;
  borderColor?: string;
  borderRadius?: number;
  shadow?: Shadow;
}

export interface LayoutNode {
  id: string;
  type: Exclude<PrimitiveType, "deck" | "slide" | "theme" | "notes">;
  role?: string;
  source?: SourceLocation;
  frame: Frame;
  style: ComputedStyle;
  text?: ComputedText;
  shape?: {
    kind: ShapeKind;
    fill?: string;
    stroke?: string;
    strokeWidth: number;
  };
  line?: {
    color: string;
    width: number;
    dash: "solid" | "dash" | "dot";
    beginArrow: ConnectorArrow;
    endArrow: ConnectorArrow;
    arrowSize: ConnectorArrowSize;
  };
  image?: {
    src: string;
    alt: string;
    decorative?: boolean;
    fit: ImageFit;
    exportAs: "native" | "safe-raster";
    integrity?: string;
  };
  table?: {
    columns: TableColumn[];
    rows: TableCellObject[][];
    header: boolean;
    fontSize?: number;
    headerFill?: string;
    headerColor?: string;
    borderColor?: string;
    borderWidth?: number;
    borders?: TableBorders;
    striped?: boolean;
  };
  chart?: {
    kind: ChartKind;
    ink?: string;
    gridColor?: string;
    title?: string;
    categories: string[];
    series: Array<{ name: string; values: number[]; color?: string }>;
    showLegend?: boolean;
    legendPos?: ChartLegendPos;
    stacked?: boolean;
    xs?: number[];
    alt?: string;
  };
  /** Endpoint references resolved by layout engines into slide-absolute geometry. */
  connector?: {
    fromNodeId: string;
    fromPoint: ConnectorPoint;
    toNodeId: string;
    toPoint: ConnectorPoint;
    routing: ConnectorRouting;
    color?: ColorValue;
    width: number;
    dash?: "solid" | "dash" | "dot";
    beginArrow: ConnectorArrow;
    endArrow: ConnectorArrow;
    arrowSize: ConnectorArrowSize;
    fromGap: number;
    toGap: number;
    radius: number;
    label?: string;
    /** The routed path, slide-absolute, ready to draw; set by layout engines. */
    path?: ConnectorPathCommand[];
    /** Resolved start point (slide-absolute); set by layout engines. */
    x1?: number;
    y1?: number;
    /** Resolved end point (slide-absolute); set by layout engines. */
    x2?: number;
    y2?: number;
    /** Intermediate bend points for elbow routing; set by layout engines. */
    waypoints?: Array<{ x: number; y: number }>;
    /** Where the label is centered: halfway along the routed path. Set by layout engines. */
    labelPoint?: { x: number; y: number };
    /** Set by layout engines when an endpoint could not be resolved on the slide. */
    unresolved?: boolean;
  };
  children: LayoutNode[];
}

export interface LayoutSlide {
  /** On each click reveal the named objects together. */
  reveals?: readonly (readonly string[])[];
  id: string;
  title?: string;
  section?: string;
  background: string;
  size: SlideSize;
  hidden: boolean;
  notes?: string;
  source?: SourceLocation;
  nodes: LayoutNode[];
}

export interface LayoutDeck {
  id: string;
  sourceRevision: string;
  metadata: {
    title?: string;
    subject?: string;
    author?: string;
    company?: string;
    language: string;
  };
  theme: Theme;
  compatibility: CompatibilityProfile;
  size: SlideSize;
  /** Deck font registry, without file paths. */
  fonts?: ResolvedFontRegistration[];
  slides: LayoutSlide[];
}

export interface NormalizedNode {
  id: string;
  type: Exclude<PrimitiveType, "deck" | "slide" | "theme" | "notes">;
  role?: string;
  source?: SourceLocation;
  style: BaseStyle | TextStyle;
  /** Plain text: paragraphs joined by "\n", without list markers. */
  text?: string;
  /** Present for rich text and lists. `text` stays the plain-text equivalent. */
  paragraphs?: NormalizedParagraph[];
  shape?: ShapeProps;
  line?: LineProps;
  image?: ImageProps;
  table?: {
    columns: TableColumn[];
    rows: TableCellObject[][];
    pagination?: TablePagination;
    header: boolean;
    fontSize?: number;
    headerFill?: ColorValue;
    headerColor?: ColorValue;
    borderColor?: ColorValue;
    borderWidth?: number;
    borders?: TableBorders;
    striped?: boolean;
  };
  chart?: {
    kind: ChartKind;
    title?: string;
    categories: string[];
    series: ChartSeries[];
    showLegend?: boolean;
    legendPos?: ChartLegendPos;
    stacked?: boolean;
    xs?: number[];
    alt?: string;
  };
  /** UNRESOLVED endpoint references; layout engines resolve frames to line geometry. */
  connector?: {
    fromNodeId: string;
    fromPoint: ConnectorPoint;
    toNodeId: string;
    toPoint: ConnectorPoint;
    routing: ConnectorRouting;
    color?: ColorValue;
    width: number;
    dash?: "solid" | "dash" | "dot";
    beginArrow: ConnectorArrow;
    endArrow: ConnectorArrow;
    arrowSize: ConnectorArrowSize;
    fromGap: number;
    toGap: number;
    radius: number;
    label?: string;
  };
  theme: Theme;
  children: NormalizedNode[];
}

export interface NormalizedTextRun {
  text: string;
  style?: SpanStyle;
  href?: string;
}

export interface NormalizedParagraph {
  runs: NormalizedTextRun[];
  list?: { ordered: boolean; level: number; number: number; start: number };
}

export interface NormalizedSlide {
  /** On each click reveal the named objects together. */
  reveals?: readonly (readonly string[])[];
  id: string;
  title?: string;
  section?: string;
  background: string;
  hidden: boolean;
  style: BaseStyle;
  theme: Theme;
  notes?: string;
  source?: SourceLocation;
  nodes: NormalizedNode[];
}

export interface NormalizedDeck {
  id: string;
  sourceRevision: string;
  metadata: LayoutDeck["metadata"];
  theme: Theme;
  compatibility: CompatibilityProfile;
  size: SlideSize;
  /** Deck font registry, without file paths. */
  fonts?: ResolvedFontRegistration[];
  slides: NormalizedSlide[];
}

export interface TextMeasureRequest {
  /**
   * Rich content. When present, measurers that support it wrap these runs and
   * return `lineRuns`; `text` is still the plain-text equivalent for those that do not.
   */
  paragraphs?: TextMeasureParagraph[];
  /** Space in points added between paragraphs. */
  paragraphGap?: number;
  text: string;
  textWrap?: TextWrap;
  width?: number;
  height?: number;
  maxLines?: number;
  style: {
    fontFamily: string;
    fontSize: number;
    minFontSize: number;
    fontWeight: number;
    italic: boolean;
    lineHeight: number;
    letterSpacing: number;
    overflow: TextOverflow;
    horizontalSafety: number;
    verticalSafety: number;
  };
}

/** A run as the measurer sees it: only what changes glyph widths. */
export interface TextMeasureRun {
  text: string;
  fontFamily?: string;
  fontWeight?: number;
  italic?: boolean;
}

export interface TextMeasureParagraph {
  runs: TextMeasureRun[];
  /** Left margin in points; the paragraph wraps in `width - indent`. */
  indent?: number;
}

export interface TextMeasureResult {
  /** With `paragraphs`, the run slices of each line, parallel to `lines`. */
  lineRuns?: ComputedLine[];
  lines: string[];
  fontSize: number;
  width: number;
  height: number;
  overflowed: boolean;
  truncated: boolean;
  fontFamilyUsed?: string;
  fontSubstituted?: boolean;
  fontMissing?: boolean;
}

export interface TextMeasurer {
  readonly name: string;
  measure(request: TextMeasureRequest): TextMeasureResult;
  /**
   * Make registered font files available before layout. Measurers that cannot
   * load files (for example the heuristic measurer) omit this method.
   */
  registerFonts?(fonts: readonly FontRegistration[]): void;
}

export interface LayoutEngine {
  readonly name: string;
  layout(deck: NormalizedDeck, textMeasurer: TextMeasurer): LayoutDeck;
}

export interface CompileOptions {
  layoutEngine: LayoutEngine;
  textMeasurer: TextMeasurer;
  strict?: boolean;
  lint?: boolean;
}

export interface CompileResult {
  deck: LayoutDeck;
  diagnostics: Diagnostic[];
  stats: {
    slideCount: number;
    nodeCount: number;
    textNodeCount: number;
    overflowCount: number;
    durationMs: number;
    layoutEngine: string;
    textMeasurer: string;
  };
}

export type DiagnosticSeverity = "error" | "warning" | "info";

export interface Diagnostic {
  code: string;
  severity: DiagnosticSeverity;
  message: string;
  slideId?: string;
  nodeId?: string;
  /** Pascal-case primitive name, e.g. `Text` or `Table`. */
  element?: string;
  frame?: Frame;
  suggestion?: string;
  source?: SourceLocation;
}

export interface RenderArtifact {
  path: string;
  mediaType: string;
  bytes?: number;
}
