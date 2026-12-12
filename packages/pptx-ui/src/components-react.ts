import { semanticToReactNode, type ReactElement, type ReactNode } from "@pptx-ui/react";
import * as components from "./components/index.js";

type ReactChildren<Props> = Omit<Props, "children"> & { children?: ReactNode };

function reactComponent<Props>(name: string, render: (props: Props) => unknown): (props: Props) => ReactElement {
  const component = (props: Props): ReactElement => semanticToReactNode(render(props)) as ReactElement;
  Object.defineProperty(component, "displayName", { value: name });
  return component;
}

export type SurfaceProps = ReactChildren<components.SurfaceProps>;
export type PillProps = ReactChildren<components.PillProps>;
export type CodeBlockProps = ReactChildren<components.CodeBlockProps>;
export type TextBlockProps = ReactChildren<components.TextBlockProps>;
export type CardProps = ReactChildren<components.CardProps>;
export type CardPartProps = ReactChildren<components.CardPartProps>;
export type CardTextProps = ReactChildren<components.CardTextProps>;
export type { BadgeProps, SeparatorProps } from "./components/index.js";

export type {
  FeatureRowProps,
  MarkProps,
  MetricCardProps,
  SlideFooterProps,
  SlideHeaderProps,
  StepCardProps,
} from "./components/index.js";
/** A list entry in a slide pattern: plain text, or rich content such as `<Strong>` runs. */
export type PatternListItem = string | { id?: string; level?: number; content: ReactNode };
export type BulletsSlideProps = Omit<components.BulletsSlideProps, "items"> & { items: readonly PatternListItem[] };
export type TwoColumnSlideProps = Omit<components.TwoColumnSlideProps, "left" | "right"> & {
  left: ReactNode;
  right: ReactNode;
};
export type ImageTextSlideProps = Omit<components.ImageTextSlideProps, "body"> & {
  body?: string | readonly PatternListItem[];
};
export type ComparisonSide = Omit<components.ComparisonSide, "items"> & { items: readonly PatternListItem[] };
export type ComparisonSlideProps = Omit<components.ComparisonSlideProps, "left" | "right"> & {
  left: ComparisonSide;
  right: ComparisonSide;
};
export type {
  AgendaSlideProps,
  QuoteSlideProps,
  SectionSlideProps,
  TitleSlideProps,
  EvidenceGapContributionSlideProps,
  HeroSlideProps,
  MetricGridSlideProps,
  PipelineSlideProps,
} from "./components/index.js";

export const Surface = reactComponent<SurfaceProps>("Surface", (props) =>
  components.Surface(props as components.SurfaceProps),
);
export const Pill = reactComponent<PillProps>("Pill", (props) => components.Pill(props as components.PillProps));
export const Mark = reactComponent<components.MarkProps>("Mark", components.Mark);
export const SlideHeader = reactComponent<components.SlideHeaderProps>("SlideHeader", components.SlideHeader);
export const SlideFooter = reactComponent<components.SlideFooterProps>("SlideFooter", components.SlideFooter);
export const MetricCard = reactComponent<components.MetricCardProps>("MetricCard", components.MetricCard);
export const StepCard = reactComponent<components.StepCardProps>("StepCard", components.StepCard);
export const FeatureRow = reactComponent<components.FeatureRowProps>("FeatureRow", components.FeatureRow);
export const CodeBlock = reactComponent<CodeBlockProps>("CodeBlock", (props) =>
  components.CodeBlock(props as components.CodeBlockProps),
);
export const TextBlock = reactComponent<TextBlockProps>("TextBlock", (props) =>
  components.TextBlock(props as components.TextBlockProps),
);

export const Card = reactComponent<CardProps>("Card", (props) => components.Card(props as components.CardProps));
export const CardHeader = reactComponent<CardPartProps>("CardHeader", (props) =>
  components.CardHeader(props as components.CardPartProps),
);
export const CardContent = reactComponent<CardPartProps>("CardContent", (props) =>
  components.CardContent(props as components.CardPartProps),
);
export const CardFooter = reactComponent<CardPartProps>("CardFooter", (props) =>
  components.CardFooter(props as components.CardPartProps),
);
export const CardTitle = reactComponent<CardTextProps>("CardTitle", (props) =>
  components.CardTitle(props as components.CardTextProps),
);
export const CardDescription = reactComponent<CardTextProps>("CardDescription", (props) =>
  components.CardDescription(props as components.CardTextProps),
);
export const Badge = reactComponent<components.BadgeProps>("Badge", components.Badge);
export const Separator = reactComponent<components.SeparatorProps>("Separator", components.Separator);

export const HeroSlide = reactComponent<components.HeroSlideProps>("HeroSlide", components.HeroSlide);
export const MetricGridSlide = reactComponent<components.MetricGridSlideProps>(
  "MetricGridSlide",
  components.MetricGridSlide,
);
export const PipelineSlide = reactComponent<components.PipelineSlideProps>("PipelineSlide", components.PipelineSlide);
export const EvidenceGapContributionSlide = reactComponent<components.EvidenceGapContributionSlideProps>(
  "EvidenceGapContributionSlide",
  components.EvidenceGapContributionSlide,
);
export const Flowchart = reactComponent<components.FlowchartProps>("Flowchart", components.Flowchart);
export type { FlowchartEdge, FlowchartNode, FlowchartProps, FlowchartTone } from "./components/index.js";
export type { PatternFooter } from "./components/index.js";

export const TitleSlide = reactComponent<components.TitleSlideProps>("TitleSlide", components.TitleSlide);
export const SectionSlide = reactComponent<components.SectionSlideProps>("SectionSlide", components.SectionSlide);
export const AgendaSlide = reactComponent<components.AgendaSlideProps>("AgendaSlide", components.AgendaSlide);
export const BulletsSlide = reactComponent<BulletsSlideProps>("BulletsSlide", (props) =>
  components.BulletsSlide(props as unknown as components.BulletsSlideProps),
);
export const TwoColumnSlide = reactComponent<TwoColumnSlideProps>("TwoColumnSlide", (props) =>
  components.TwoColumnSlide(props as unknown as components.TwoColumnSlideProps),
);
export const ImageTextSlide = reactComponent<ImageTextSlideProps>("ImageTextSlide", (props) =>
  components.ImageTextSlide(props as unknown as components.ImageTextSlideProps),
);
export const ComparisonSlide = reactComponent<ComparisonSlideProps>("ComparisonSlide", (props) =>
  components.ComparisonSlide(props as unknown as components.ComparisonSlideProps),
);
export const QuoteSlide = reactComponent<components.QuoteSlideProps>("QuoteSlide", components.QuoteSlide);
export type SplitProps = ReactChildren<components.SplitProps>;
export const Split = reactComponent<SplitProps>("Split", (props) =>
  components.Split(props as unknown as components.SplitProps),
);
export type CenterProps = ReactChildren<components.CenterProps>;
export const Center = reactComponent<CenterProps>("Center", (props) =>
  components.Center(props as unknown as components.CenterProps),
);
export type InsetProps = ReactChildren<components.InsetProps>;
export const Inset = reactComponent<InsetProps>("Inset", (props) =>
  components.Inset(props as unknown as components.InsetProps),
);
export type ClusterProps = ReactChildren<components.ClusterProps>;
export const Cluster = reactComponent<ClusterProps>("Cluster", (props) =>
  components.Cluster(props as unknown as components.ClusterProps),
);
export type AspectRatioProps = ReactChildren<components.AspectRatioProps>;
export const AspectRatio = reactComponent<AspectRatioProps>("AspectRatio", (props) =>
  components.AspectRatio(props as unknown as components.AspectRatioProps),
);
export type EyebrowProps = ReactChildren<components.EyebrowProps>;
export const Eyebrow = reactComponent<EyebrowProps>("Eyebrow", (props) =>
  components.Eyebrow(props as unknown as components.EyebrowProps),
);
export type HeadingProps = ReactChildren<components.HeadingProps>;
export const Heading = reactComponent<HeadingProps>("Heading", (props) =>
  components.Heading(props as unknown as components.HeadingProps),
);
export type ParagraphProps = ReactChildren<components.ParagraphProps>;
export const Paragraph = reactComponent<ParagraphProps>("Paragraph", (props) =>
  components.Paragraph(props as unknown as components.ParagraphProps),
);
export type { SpacerProps } from "./components/index.js";
export const Spacer = reactComponent<components.SpacerProps>("Spacer", components.Spacer);
export type { KpiProps } from "./components/index.js";
export const Kpi = reactComponent<components.KpiProps>("Kpi", components.Kpi);
export type { ProgressBarProps } from "./components/index.js";
export const ProgressBar = reactComponent<components.ProgressBarProps>("ProgressBar", components.ProgressBar);
export type { IconProps } from "./components/index.js";
export const Icon = reactComponent<components.IconProps>("Icon", components.Icon);
export type CalloutProps = ReactChildren<components.CalloutProps>;
export const Callout = reactComponent<CalloutProps>("Callout", (props) =>
  components.Callout(props as unknown as components.CalloutProps),
);
export type FootnoteProps = ReactChildren<components.FootnoteProps>;
export const Footnote = reactComponent<FootnoteProps>("Footnote", (props) =>
  components.Footnote(props as unknown as components.FootnoteProps),
);
export type { TimelineProps } from "./components/index.js";
export const Timeline = reactComponent<components.TimelineProps>("Timeline", components.Timeline);
export type { RoadmapProps } from "./components/index.js";
export const Roadmap = reactComponent<components.RoadmapProps>("Roadmap", components.Roadmap);
export type { ComparisonTableProps } from "./components/index.js";
export const ComparisonTable = reactComponent<components.ComparisonTableProps>(
  "ComparisonTable",
  components.ComparisonTable,
);
export type { GanttProps } from "./components/index.js";
export const Gantt = reactComponent<components.GanttProps>("Gantt", components.Gantt);
export type { OrgChartProps } from "./components/index.js";
export const OrgChart = reactComponent<components.OrgChartProps>("OrgChart", components.OrgChart);
export type { FunnelProps } from "./components/index.js";
export const Funnel = reactComponent<components.FunnelProps>("Funnel", components.Funnel);
export type { WaterfallChartProps } from "./components/index.js";
export const WaterfallChart = reactComponent<components.WaterfallChartProps>(
  "WaterfallChart",
  components.WaterfallChart,
);
