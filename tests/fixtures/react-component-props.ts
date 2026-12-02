import type { ReactElement } from "@pptx-ui/react";
import {
  CodeBlock, FeatureRow, Pill, Surface, TextBlock,
  type CodeBlockProps, type FeatureRowProps, type PillProps, type SurfaceProps, type TextBlockProps,
} from "@pptx-ui/node";
import type { SurfaceProps as AdapterSurfaceProps } from "@pptx-ui/components/react";

declare const child: ReactElement;
const panel = { id: "panel", children: child } satisfies AdapterSurfaceProps;
const wrapper = (props: SurfaceProps) => Surface(props);
wrapper(panel);
Pill({ children: child } satisfies PillProps);
CodeBlock({ id: "sample", children: "npm run build" } satisfies CodeBlockProps);
TextBlock({ id: "headline", children: "Results" } satisfies TextBlockProps);
FeatureRow({ id: "revenue", mark: "A", title: "Revenue", detail: "Up 12%" } satisfies FeatureRowProps);

import { defineTheme, Text, type TextProps } from "@pptx-ui/node";
import { Deck, Slide, Text as SemanticText, defineTheme as defineExportTheme } from "@pptx-ui/export";

const press = defineTheme({ name: "Press", typography: { quote: { italic: true, fontSize: 28 } } });
const quote = { id: "pull-quote", role: "quote", children: "A good proof." };
Text(quote satisfies TextProps & { children: string });
TextBlock(quote);
Deck({ theme: defineExportTheme(press), children: Slide({ children: SemanticText(quote) }) });
