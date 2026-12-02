import { jsxDEV as reactJsxDEV } from "react/jsx-dev-runtime";
import { jsx, jsxs } from "react/jsx-runtime";
import type { SourceLocation } from "@pptx-ui/core";

export { Fragment } from "react/jsx-runtime";
export type { JSX } from "react/jsx-runtime";

// React 19 no longer stores the transform's source argument on the Fiber.
const locations = new WeakMap<object, SourceLocation>();
export const jsxDEV: typeof reactJsxDEV = (type, props, key, isStatic, source, self) => {
  const element =
    typeof reactJsxDEV === "function"
      ? reactJsxDEV(type, props, key, isStatic, source, self)
      : (isStatic ? jsxs : jsx)(type, props, key);
  if (source?.fileName && typeof element.props === "object" && element.props !== null) {
    locations.set(element.props, {
      file: source.fileName,
      ...(source.lineNumber === undefined ? {} : { line: source.lineNumber }),
      ...(source.columnNumber === undefined ? {} : { column: source.columnNumber }),
    });
  }
  return element;
};

export function authoredLocation(props: object): SourceLocation | undefined {
  return locations.get(props);
}
