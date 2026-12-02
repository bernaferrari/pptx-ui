import { semanticToReactNode, type ReactElement, type ReactNode } from "@pptx-ui/react";
import * as blocks from "./blocks.js";
import * as card from "./card.js";
import * as flowchart from "./flowchart.js";
import * as primitives from "./primitives.js";

type ReactChildren<Props> = Omit<Props, "children"> & { children?: ReactNode };

function reactComponent<Props>(name: string, render: (props: Props) => unknown): (props: Props) => ReactElement {
  const component = (props: Props): ReactElement => semanticToReactNode(render(props)) as ReactElement;
  Object.defineProperty(component, "displayName", { value: name });
  return component;
}

export type SurfaceProps = ReactChildren<primitives.SurfaceProps>;
export type PillProps = ReactChildren<primitives.PillProps>;
export type CodeBlockProps = ReactChildren<primitives.CodeBlockProps>;
export type TextBlockProps = ReactChildren<primitives.TextBlockProps>;
export type CardProps = ReactChildren<card.CardProps>;
export type CardPartProps = ReactChildren<card.CardPartProps>;
export type CardTextProps = ReactChildren<card.CardTextProps>;
export type { BadgeProps, SeparatorProps } from "./card.js";

export type {
  FeatureRowProps,
  MarkProps,
  MetricCardProps,
  SlideFooterProps,
  SlideHeaderProps,
  StepCardProps,
} from "./primitives.js";
export type {
  EvidenceGapContributionSlideProps,
  HeroSlideProps,
  MetricGridSlideProps,
  PipelineSlideProps,
} from "./blocks.js";

export const Surface = reactComponent<SurfaceProps>("Surface", (props) =>
  primitives.Surface(props as primitives.SurfaceProps),
);
export const Pill = reactComponent<PillProps>("Pill", (props) => primitives.Pill(props as primitives.PillProps));
export const Mark = reactComponent<primitives.MarkProps>("Mark", primitives.Mark);
export const SlideHeader = reactComponent<primitives.SlideHeaderProps>("SlideHeader", primitives.SlideHeader);
export const SlideFooter = reactComponent<primitives.SlideFooterProps>("SlideFooter", primitives.SlideFooter);
export const MetricCard = reactComponent<primitives.MetricCardProps>("MetricCard", primitives.MetricCard);
export const StepCard = reactComponent<primitives.StepCardProps>("StepCard", primitives.StepCard);
export const FeatureRow = reactComponent<primitives.FeatureRowProps>("FeatureRow", primitives.FeatureRow);
export const CodeBlock = reactComponent<CodeBlockProps>("CodeBlock", (props) =>
  primitives.CodeBlock(props as primitives.CodeBlockProps),
);
export const TextBlock = reactComponent<TextBlockProps>("TextBlock", (props) =>
  primitives.TextBlock(props as primitives.TextBlockProps),
);

export const Card = reactComponent<CardProps>("Card", (props) => card.Card(props as card.CardProps));
export const CardHeader = reactComponent<CardPartProps>("CardHeader", (props) =>
  card.CardHeader(props as card.CardPartProps),
);
export const CardContent = reactComponent<CardPartProps>("CardContent", (props) =>
  card.CardContent(props as card.CardPartProps),
);
export const CardFooter = reactComponent<CardPartProps>("CardFooter", (props) =>
  card.CardFooter(props as card.CardPartProps),
);
export const CardTitle = reactComponent<CardTextProps>("CardTitle", (props) =>
  card.CardTitle(props as card.CardTextProps),
);
export const CardDescription = reactComponent<CardTextProps>("CardDescription", (props) =>
  card.CardDescription(props as card.CardTextProps),
);
export const Badge = reactComponent<card.BadgeProps>("Badge", card.Badge);
export const Separator = reactComponent<card.SeparatorProps>("Separator", card.Separator);

export const HeroSlide = reactComponent<blocks.HeroSlideProps>("HeroSlide", blocks.HeroSlide);
export const MetricGridSlide = reactComponent<blocks.MetricGridSlideProps>("MetricGridSlide", blocks.MetricGridSlide);
export const PipelineSlide = reactComponent<blocks.PipelineSlideProps>("PipelineSlide", blocks.PipelineSlide);
export const EvidenceGapContributionSlide = reactComponent<blocks.EvidenceGapContributionSlideProps>(
  "EvidenceGapContributionSlide",
  blocks.EvidenceGapContributionSlide,
);
export const Flowchart = reactComponent<flowchart.FlowchartProps>("Flowchart", flowchart.Flowchart);
export type { FlowchartEdge, FlowchartNode, FlowchartProps, FlowchartTone } from "./flowchart.js";
export type { PatternFooter } from "./blocks.js";
