import {
  resolveDimension,
  resolveEdges,
  type BaseStyle,
  type Frame,
  type LayoutDeck,
  type LayoutEngine,
  type LayoutNode,
  type NormalizedDeck,
  type NormalizedNode,
  type NormalizedSlide,
  type TextMeasurer,
} from "@pptx-ui/core";
import type { Yoga as YogaModule, YogaConfig, YogaNode } from "yoga-layout/load";
import { resolveSlideConnectors } from "./connectors.js";
import { decorateLayoutNode } from "./decorate.js";
import { layoutBorder, resolveTextVisuals, transformText } from "./style.js";

interface YogaRecord {
  node: NormalizedNode;
  yoga: YogaNode;
  children: YogaRecord[];
}

export interface YogaLayoutEngineOptions {
  /** Match browser-like flex defaults. Explicit PPTX UI styles still win. */
  useWebDefaults?: boolean;
  /** Disable Yoga pixel-grid rounding by default because canonical units are points. */
  pointScaleFactor?: number;
}

export class YogaUnavailableError extends Error {
  constructor(cause?: unknown) {
    super("Yoga layout is optional. Install `yoga-layout` (>=3) or use StaticLayoutEngine.", { cause });
    this.name = "YogaUnavailableError";
  }
}

type YogaDimensionProperty = "width" | "height" | "minWidth" | "maxWidth" | "minHeight" | "maxHeight" | "flexBasis";

function setDimension(yogaNode: YogaNode, property: YogaDimensionProperty, value: unknown): void {
  if (typeof value !== "number" && !(typeof value === "string" && value.endsWith("%"))) return;
  const percent = typeof value === "string";
  const amount = percent ? Number.parseFloat(value) : value;
  switch (property) {
    case "width":
      if (percent) yogaNode.setWidthPercent(amount);
      else yogaNode.setWidth(amount);
      break;
    case "height":
      if (percent) yogaNode.setHeightPercent(amount);
      else yogaNode.setHeight(amount);
      break;
    case "minWidth":
      if (percent) yogaNode.setMinWidthPercent(amount);
      else yogaNode.setMinWidth(amount);
      break;
    case "maxWidth":
      if (percent) yogaNode.setMaxWidthPercent(amount);
      else yogaNode.setMaxWidth(amount);
      break;
    case "minHeight":
      if (percent) yogaNode.setMinHeightPercent(amount);
      else yogaNode.setMinHeight(amount);
      break;
    case "maxHeight":
      if (percent) yogaNode.setMaxHeightPercent(amount);
      else yogaNode.setMaxHeight(amount);
      break;
    case "flexBasis":
      if (percent) yogaNode.setFlexBasisPercent(amount);
      else yogaNode.setFlexBasis(amount);
      break;
  }
}

function enumValue(Yoga: YogaModule, ...names: string[]): number {
  for (const name of names) {
    const value = Yoga[name];
    if (typeof value === "number") return value;
  }
  throw new Error(`Yoga binding is missing enum ${names.join(" / ")}.`);
}

let yogaModule: Promise<YogaModule> | undefined;

export class YogaLayoutEngine implements LayoutEngine {
  readonly name = "yoga-flex";
  private constructor(
    private readonly Yoga: YogaModule,
    private readonly options: YogaLayoutEngineOptions,
  ) {}

  static async create(options: YogaLayoutEngineOptions = {}): Promise<YogaLayoutEngine> {
    try {
      yogaModule ??= import("yoga-layout/load").then((module) => module.loadYoga());
      return new YogaLayoutEngine(await yogaModule, options);
    } catch (error) {
      yogaModule = undefined;
      throw new YogaUnavailableError(error);
    }
  }

  layout(deck: NormalizedDeck, textMeasurer: TextMeasurer): LayoutDeck {
    return {
      id: deck.id,
      sourceRevision: deck.sourceRevision,
      metadata: deck.metadata,
      theme: deck.theme,
      compatibility: deck.compatibility,
      ...(deck.fonts === undefined ? {} : { fonts: deck.fonts }),
      size: deck.size,
      slides: deck.slides.map((slide) => this.layoutSlide(slide, deck, textMeasurer)),
    };
  }

  private layoutSlide(
    slide: NormalizedSlide,
    deck: NormalizedDeck,
    textMeasurer: TextMeasurer,
  ): LayoutDeck["slides"][number] {
    const Yoga = this.Yoga;
    const config = Yoga.Config.create();
    const pointScaleFactor = this.options.pointScaleFactor ?? 0;
    config.setPointScaleFactor(pointScaleFactor);
    if (typeof config.setUseWebDefaults === "function") {
      config.setUseWebDefaults(this.options.useWebDefaults ?? true);
    }

    const root = Yoga.Node.create(config);
    try {
      this.applyStyle(root, slide.style, Yoga, deck.size.width, deck.size.height);
      root.setWidth(deck.size.width);
      root.setHeight(deck.size.height);
      const records = slide.nodes.map((node) => this.build(node, root, config, Yoga, textMeasurer));
      root.calculateLayout(deck.size.width, deck.size.height, enumValue(Yoga, "DIRECTION_LTR"));
      const nodes = this.extractChildren(records, { x: 0, y: 0 }, textMeasurer);
      const slideResult: LayoutDeck["slides"][number] = {
        id: slide.id,
        ...(slide.title === undefined ? {} : { title: slide.title }),
        ...(slide.section === undefined ? {} : { section: slide.section }),
        background: slide.background,
        size: deck.size,
        hidden: slide.hidden,
        ...(slide.reveals ? { reveals: slide.reveals } : {}),
        ...(slide.notes === undefined ? {} : { notes: slide.notes }),
        ...(slide.source === undefined ? {} : { source: slide.source }),
        nodes,
      };
      resolveSlideConnectors(slideResult);
      return slideResult;
    } finally {
      root.freeRecursive();
      config.free();
    }
  }

  private build(
    node: NormalizedNode,
    parent: YogaNode,
    config: YogaConfig,
    Yoga: YogaModule,
    textMeasurer: TextMeasurer,
  ): YogaRecord {
    const yogaNode = Yoga.Node.create(config);
    parent.insertChild(yogaNode, parent.getChildCount());
    if (node.type === "connector") {
      // Connectors have no intrinsic box: pin them out of the flex flow at the
      // slide origin so they never perturb sibling layout.
      yogaNode.setPositionType(enumValue(Yoga, "POSITION_TYPE_ABSOLUTE"));
      yogaNode.setPosition(enumValue(Yoga, "EDGE_LEFT"), 0);
      yogaNode.setPosition(enumValue(Yoga, "EDGE_TOP"), 0);
    } else {
      this.applyStyle(yogaNode, node.style, Yoga, Number.POSITIVE_INFINITY, Number.POSITIVE_INFINITY);
    }

    if (node.type === "text") {
      const visuals = resolveTextVisuals(node);
      const text = transformText(node.text ?? "", visuals.textTransform);
      yogaNode.setMeasureFunc((width: number, widthMode: number, height: number, heightMode: number) => {
        const measured = textMeasurer.measure({
          textWrap: visuals.textWrap,
          text,
          ...(widthMode === enumValue(Yoga, "MEASURE_MODE_UNDEFINED") ? {} : { width }),
          ...(heightMode === enumValue(Yoga, "MEASURE_MODE_UNDEFINED") ? {} : { height }),
          ...(visuals.maxLines === undefined ? {} : { maxLines: visuals.maxLines }),
          style: {
            fontFamily: visuals.fontFamily,
            fontSize: visuals.fontSize,
            minFontSize: visuals.minFontSize,
            fontWeight: visuals.fontWeight,
            italic: visuals.italic,
            lineHeight: visuals.lineHeight,
            letterSpacing: visuals.letterSpacing,
            overflow: visuals.overflow,
            horizontalSafety: node.theme.textMetrics.horizontalSafety,
            verticalSafety: node.theme.textMetrics.verticalSafety,
          },
        });
        return { width: measured.width, height: measured.height };
      });
    }

    const children = node.children.map((child) => this.build(child, yogaNode, config, Yoga, textMeasurer));
    return { node, yoga: yogaNode, children };
  }

  private applyStyle(
    yogaNode: YogaNode,
    style: BaseStyle,
    Yoga: YogaModule,
    parentWidth: number,
    parentHeight: number,
  ): void {
    if (typeof yogaNode.setBoxSizing === "function" && typeof Yoga.BOX_SIZING_BORDER_BOX === "number") {
      yogaNode.setBoxSizing(Yoga.BOX_SIZING_BORDER_BOX);
    }
    yogaNode.setFlexDirection(
      style.flexDirection === "row" ? enumValue(Yoga, "FLEX_DIRECTION_ROW") : enumValue(Yoga, "FLEX_DIRECTION_COLUMN"),
    );
    setDimension(yogaNode, "width", style.width);
    setDimension(yogaNode, "height", style.height);
    setDimension(yogaNode, "minWidth", style.minWidth);
    setDimension(yogaNode, "maxWidth", style.maxWidth);
    setDimension(yogaNode, "minHeight", style.minHeight);
    setDimension(yogaNode, "maxHeight", style.maxHeight);
    setDimension(yogaNode, "flexBasis", style.flexBasis);
    if (style.flexGrow !== undefined) yogaNode.setFlexGrow(style.flexGrow);
    yogaNode.setFlexShrink(style.flexShrink ?? 1);

    const justifyMap: Record<NonNullable<BaseStyle["justifyContent"]>, number> = {
      start: enumValue(Yoga, "JUSTIFY_FLEX_START"),
      center: enumValue(Yoga, "JUSTIFY_CENTER"),
      end: enumValue(Yoga, "JUSTIFY_FLEX_END"),
      "space-between": enumValue(Yoga, "JUSTIFY_SPACE_BETWEEN"),
      "space-around": enumValue(Yoga, "JUSTIFY_SPACE_AROUND"),
      "space-evenly": enumValue(Yoga, "JUSTIFY_SPACE_EVENLY"),
    };
    yogaNode.setJustifyContent(justifyMap[style.justifyContent ?? "start"]);
    const alignMap: Record<"start" | "center" | "end" | "stretch" | "auto", number> = {
      start: enumValue(Yoga, "ALIGN_FLEX_START"),
      center: enumValue(Yoga, "ALIGN_CENTER"),
      end: enumValue(Yoga, "ALIGN_FLEX_END"),
      stretch: enumValue(Yoga, "ALIGN_STRETCH"),
      auto: enumValue(Yoga, "ALIGN_AUTO"),
    };
    yogaNode.setAlignItems(alignMap[style.alignItems ?? "stretch"]);
    if (style.alignSelf) yogaNode.setAlignSelf(alignMap[style.alignSelf]);

    const border = layoutBorder(style);
    if (border > 0) yogaNode.setBorder(enumValue(Yoga, "EDGE_ALL"), border);
    const padding = resolveEdges(style.padding);
    yogaNode.setPadding(enumValue(Yoga, "EDGE_TOP"), padding.top);
    yogaNode.setPadding(enumValue(Yoga, "EDGE_RIGHT"), padding.right);
    yogaNode.setPadding(enumValue(Yoga, "EDGE_BOTTOM"), padding.bottom);
    yogaNode.setPadding(enumValue(Yoga, "EDGE_LEFT"), padding.left);
    const margin = resolveEdges(style.margin);
    yogaNode.setMargin(enumValue(Yoga, "EDGE_TOP"), margin.top);
    yogaNode.setMargin(enumValue(Yoga, "EDGE_RIGHT"), margin.right);
    yogaNode.setMargin(enumValue(Yoga, "EDGE_BOTTOM"), margin.bottom);
    yogaNode.setMargin(enumValue(Yoga, "EDGE_LEFT"), margin.left);

    const setGap = yogaNode.setGap?.bind(yogaNode);
    if (setGap) {
      setGap(enumValue(Yoga, "GUTTER_ALL"), style.gap ?? 0);
      if (style.rowGap !== undefined) setGap(enumValue(Yoga, "GUTTER_ROW"), style.rowGap);
      if (style.columnGap !== undefined) setGap(enumValue(Yoga, "GUTTER_COLUMN"), style.columnGap);
    }

    if (style.position === "absolute") {
      yogaNode.setPositionType(enumValue(Yoga, "POSITION_TYPE_ABSOLUTE"));
    }
    const positions = [
      [enumValue(Yoga, "EDGE_TOP"), style.top, parentHeight],
      [enumValue(Yoga, "EDGE_RIGHT"), style.right, parentWidth],
      [enumValue(Yoga, "EDGE_BOTTOM"), style.bottom, parentHeight],
      [enumValue(Yoga, "EDGE_LEFT"), style.left, parentWidth],
    ] as const;
    for (const [edge, value, parent] of positions) {
      if (typeof value === "number") yogaNode.setPosition(edge, value);
      else if (typeof value === "string" && value.endsWith("%"))
        yogaNode.setPositionPercent(edge, Number.parseFloat(value));
      else if (value !== undefined) {
        const resolved = resolveDimension(value, parent);
        if (resolved !== undefined) yogaNode.setPosition(edge, resolved);
      }
    }
  }
  private extractChildren(
    records: readonly YogaRecord[],
    parent: { x: number; y: number },
    textMeasurer: TextMeasurer,
  ): LayoutNode[] {
    // Regular children first (z-ordered); connectors appended last so they render on top.
    const regular = records.filter((record) => record.node.type !== "connector");
    const connectors = records.filter((record) => record.node.type === "connector");
    return [
      ...regular
        .map((record) => this.extract(record, parent, textMeasurer))
        .sort((a, b) => (a.style.zIndex ?? 0) - (b.style.zIndex ?? 0)),
      ...connectors.map((record) => this.extract(record, parent, textMeasurer)),
    ];
  }

  private extract(record: YogaRecord, parent: { x: number; y: number }, textMeasurer: TextMeasurer): LayoutNode {
    const layout = record.yoga.getComputedLayout();
    const frame: Frame = {
      x: parent.x + layout.left,
      y: parent.y + layout.top,
      width: layout.width,
      height: layout.height,
    };
    const node = record.node;
    return decorateLayoutNode(node, frame, this.extractChildren(record.children, frame, textMeasurer), textMeasurer);
  }
}
