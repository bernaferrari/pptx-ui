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
export type {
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
