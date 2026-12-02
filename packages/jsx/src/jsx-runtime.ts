export { Fragment, jsx, jsxs, jsxDEV } from "./runtime.js";

import type {
  BoxProps,
  ChartProps,
  ConnectorProps,
  DeckProps,
  GroupProps,
  ImageProps,
  LineProps,
  NotesProps,
  RawChild,
  RawElement,
  ShapeProps,
  SlideProps,
  TableProps,
  TextProps,
  ThemeScopeProps,
} from "@pptx-ui/core";

type ChildProps = { children?: RawChild | RawChild[] };

export namespace JSX {
  export type Element = RawElement | RawChild[] | RawChild;
  export interface ElementChildrenAttribute {
    children: object;
  }
  export interface IntrinsicElements {
    deck: DeckProps & ChildProps;
    slide: SlideProps & ChildProps;
    theme: ThemeScopeProps & ChildProps;
    box: BoxProps & ChildProps;
    group: GroupProps & ChildProps;
    text: TextProps & ChildProps;
    shape: ShapeProps & ChildProps;
    line: LineProps & ChildProps;
    connector: ConnectorProps & ChildProps;
    image: ImageProps & ChildProps;
    notes: NotesProps & ChildProps;
    table: TableProps & ChildProps;
    chart: ChartProps & ChildProps;
  }
}
