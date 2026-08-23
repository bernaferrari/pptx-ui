export { Fragment, jsx, jsxs, jsxDEV } from "./runtime.js";

import type {
  BoxProps,
  ChartProps,
  DeckProps,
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

declare global {
  namespace JSX {
    type Element = RawElement | RawChild[] | RawChild;
    interface ElementChildrenAttribute {
      children: object;
    }
    interface IntrinsicElements {
      deck: DeckProps & ChildProps;
      slide: SlideProps & ChildProps;
      theme: ThemeScopeProps & ChildProps;
      box: BoxProps & ChildProps;
      text: TextProps & ChildProps;
      shape: ShapeProps & ChildProps;
      line: LineProps & ChildProps;
      image: ImageProps & ChildProps;
      notes: NotesProps & ChildProps;
      table: TableProps & ChildProps;
      chart: ChartProps & ChildProps;
    }
  }
}
