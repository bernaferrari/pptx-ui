export const PPTX_UI_ELEMENT = Symbol.for("pptx-ui.element");
/** Marker used by adapters that transform a fully-expanded semantic subtree. */
export const PPTX_UI_TREE_TRANSFORM = Symbol.for("pptx-ui.tree-transform");

export type PrimitiveType =
  | "deck"
  | "slide"
  | "theme"
  | "box"
  | "text"
  | "shape"
  | "line"
  | "image"
  | "notes"
  | "table"
  | "chart";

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
export type JustifyContent =
  | "start"
  | "center"
  | "end"
  | "space-between"
  | "space-around"
  | "space-evenly";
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
  opacity?: number;
  rotate?: number;
  zIndex?: number;
  allowOverlap?: boolean;
  allowOutside?: boolean;
  debugLabel?: string;
}

export type TextRole =
  | "display"
  | "title"
  | "heading"
  | "body"
  | "caption"
  | "label"
  | "mono";

export type TextOverflow = "error" | "shrink" | "truncate" | "clip";
export type TextAlign = "left" | "center" | "right" | "justify";
export type VerticalAlign = "top" | "middle" | "bottom";

export interface TextStyle extends BaseStyle {
  color?: ColorValue;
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
}

export interface ClassNameProps {
  /** Optional utility-class source consumed by a style adapter such as @pptx-ui/tailwind. */
  className?: string;
}

export interface SlideProps extends ClassNameProps, SourceProps {
  id?: string;
  title?: string;
  section?: string;
  background?: ColorValue;
  style?: BaseStyle;
  theme?: ThemeOverride;
  hidden?: boolean;
}

export interface ThemeScopeProps extends SourceProps {
  value: ThemeOverride;
}

export interface BoxProps extends ClassNameProps, SourceProps {
  id?: string;
  role?: string;
  style?: BaseStyle;
  theme?: ThemeOverride;
}

export interface TextProps extends ClassNameProps, SourceProps {
  id?: string;
  role?: TextRole;
  style?: TextStyle;
  alt?: string;
}

export type ShapeKind =
  | "rect"
  | "roundRect"
  | "ellipse"
  | "triangle"
  | "diamond"
  | "hexagon"
  | "arc"
  | "chevron";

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
  beginArrow?: "none" | "triangle" | "oval";
  endArrow?: "none" | "triangle" | "oval";
}

export type ImageFit = "contain" | "cover" | "fill";

export interface ImageProps extends ClassNameProps, SourceProps {
  id?: string;
  src: string;
  alt: string;
  fit?: ImageFit;
  style?: BaseStyle;
  exportAs?: "native" | "safe-raster";
}

export interface NotesProps extends SourceProps {
  children?: RawChild;
}

export interface TableColumn {
  header?: string;
  width?: number;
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

export interface TableProps extends ClassNameProps, SourceProps {
  id?: string;
  columns?: TableColumn[];
  rows: TableCell[][];
  header?: boolean;
  fontSize?: number;
  headerFill?: ColorValue;
  headerColor?: ColorValue;
  borderColor?: ColorValue;
  borderWidth?: number;
  style?: BaseStyle;
}

export type ChartKind = "bar" | "line" | "pie";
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
}

export type RawTypedElement<K extends PrimitiveType> = RawElement<
  K extends keyof RawPropsMap ? RawPropsMap[K] : Record<string, unknown>
> & { readonly type: K };

export type CompatibilityProfile =
  | "native"
  | "powerpoint-safe"
  | "google-slides-safe"
  | "portable";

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
  fontFamily: FontValue;
  fontSize: number;
  lineHeight: number;
  fontWeight: 300 | 400 | 500 | 600 | 700 | 800 | 900;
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
  typography: Record<TextRole, TypographyToken> & Record<string, TypographyToken>;
  spacing: Record<string, number>;
  radii: Record<string, number>;
  shadows: Record<string, Shadow>;
  slide: {
    size: SlideSizeName | SlideSize;
    padding: number;
    background: ColorValue;
  };
  textMetrics: {
    horizontalSafety: number;
    verticalSafety: number;
    defaultOverflow: TextOverflow;
    defaultMinFontSize: number;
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

export interface ComputedText {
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
  textAlign: TextAlign;
  verticalAlign: VerticalAlign;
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
    beginArrow: "none" | "triangle" | "oval";
    endArrow: "none" | "triangle" | "oval";
  };
  image?: {
    src: string;
    alt: string;
    fit: ImageFit;
    exportAs: "native" | "safe-raster";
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
  };
  chart?: {
    kind: ChartKind;
    title?: string;
    categories: string[];
    series: Array<{ name: string; values: number[]; color?: string }>;
    showLegend?: boolean;
    legendPos?: ChartLegendPos;
  };
  children: LayoutNode[];
}

export interface LayoutSlide {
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
  slides: LayoutSlide[];
}

export interface NormalizedNode {
  id: string;
  type: Exclude<PrimitiveType, "deck" | "slide" | "theme" | "notes">;
  role?: string;
  source?: SourceLocation;
  style: BaseStyle | TextStyle;
  text?: string;
  shape?: ShapeProps;
  line?: LineProps;
  image?: ImageProps;
  table?: {
    columns: TableColumn[];
    rows: TableCellObject[][];
    header: boolean;
    fontSize?: number;
    headerFill?: ColorValue;
    headerColor?: ColorValue;
    borderColor?: ColorValue;
    borderWidth?: number;
  };
  chart?: {
    kind: ChartKind;
    title?: string;
    categories: string[];
    series: ChartSeries[];
    showLegend?: boolean;
    legendPos?: ChartLegendPos;
  };
  theme: Theme;
  children: NormalizedNode[];
}

export interface NormalizedSlide {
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
  slides: NormalizedSlide[];
}

export interface TextMeasureRequest {
  text: string;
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

export interface TextMeasureResult {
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
