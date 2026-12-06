import {
  PPTX_UI_ELEMENT,
  type PrimitiveType,
  type RawChild,
  type RawElement,
  type SourceInvocation,
  type SourceLocation,
} from "@pptx-ui/core";

export const Fragment = Symbol.for("pptx-ui.fragment");
const PPTX_UI_PRIMITIVE_COMPONENT = Symbol.for("pptx-ui.primitive-component");

export type FunctionComponent<Props extends object = Record<string, unknown>> = (
  props: Props & { children?: RawChild | RawChild[] },
) => RawChild | RawChild[];

export type ElementType<Props extends object = Record<string, unknown>> =
  | PrimitiveType
  | FunctionComponent<Props>
  | typeof Fragment;

function isPrimitiveComponent<Props extends object>(type: FunctionComponent<Props>): boolean {
  return (type as unknown as { [PPTX_UI_PRIMITIVE_COMPONENT]?: unknown })[PPTX_UI_PRIMITIVE_COMPONENT] === true;
}

function flatten(value: unknown, output: RawChild[]): void {
  if (Array.isArray(value)) {
    for (const child of value) flatten(child, output);
    return;
  }
  if (value === null || value === undefined || value === false || value === true) return;
  output.push(value as RawChild);
}

export function createElement<Props extends object>(
  type: ElementType<Props>,
  props: (Props & { key?: string; children?: unknown }) | null,
  ...explicitChildren: unknown[]
): RawElement | RawChild[] | RawChild {
  const normalizedProps = { ...(props ?? ({} as Props)) } as Props & {
    key?: string;
    children?: unknown;
  };
  const children: RawChild[] = [];
  if (explicitChildren.length > 0) {
    flatten(explicitChildren, children);
  } else if ("children" in normalizedProps) {
    flatten(normalizedProps.children, children);
  }
  const key = normalizedProps.key;
  const authoredSource =
    (
      normalizedProps as {
        source?: { file?: string; line?: number; column?: number };
        __source?: { fileName?: string; lineNumber?: number; columnNumber?: number };
      }
    ).source ??
    sourceFromDev(
      (normalizedProps as { __source?: { fileName?: string; lineNumber?: number; columnNumber?: number } }).__source,
    );
  delete normalizedProps.key;
  delete normalizedProps.children;
  delete (normalizedProps as { source?: unknown }).source;
  delete (normalizedProps as { __source?: unknown }).__source;

  if (type === Fragment) return children;
  if (typeof type === "function") {
    const primitiveComponent = isPrimitiveComponent(type);
    const component =
      (type as FunctionComponent<Props> & { displayName?: string }).displayName ?? type.name ?? "AnonymousComponent";
    const result = type({
      ...normalizedProps,
      ...(primitiveComponent && authoredSource !== undefined ? { source: authoredSource } : {}),
      children,
    });
    if (primitiveComponent) return result;
    return stampInvocation(result, authoredSource === undefined ? undefined : { component, source: authoredSource });
  }

  const element: RawElement = {
    $$typeof: PPTX_UI_ELEMENT,
    type,
    props: Object.freeze(normalizedProps),
    children: Object.freeze(children),
    ...(key ? { key } : {}),
    ...(authoredSource === undefined ? {} : { source: authoredSource }),
  };
  return Object.freeze(element);
}

function sourceFromDev(
  value: { fileName?: string; lineNumber?: number; columnNumber?: number } | undefined,
): SourceLocation | undefined {
  if (!value) return undefined;
  return {
    ...(value.fileName === undefined ? {} : { file: value.fileName }),
    ...(value.lineNumber === undefined ? {} : { line: value.lineNumber }),
    ...(value.columnNumber === undefined ? {} : { column: value.columnNumber }),
  };
}

function stampInvocation(
  value: RawElement | RawChild[] | RawChild,
  invocation?: SourceInvocation,
): RawElement | RawChild[] | RawChild {
  if (!invocation || value === null || value === undefined || typeof value !== "object") {
    return value;
  }
  if (Array.isArray(value)) return value.map((child) => stampInvocation(child, invocation)) as RawChild[];
  const element = value as RawElement;
  if (element.$$typeof !== PPTX_UI_ELEMENT) return value;
  const children = element.children.map((child) => stampInvocation(child, invocation)) as readonly RawChild[];
  return Object.freeze({ ...element, children: Object.freeze(children), invocation: element.invocation ?? invocation });
}

export function jsx<Props extends object>(
  type: ElementType<Props>,
  props: (Props & { key?: string; children?: unknown }) | null,
  key?: string,
): RawElement | RawChild[] | RawChild {
  return createElement(type, key ? ({ ...props, key } as Props & { key: string }) : props);
}

export const jsxs = jsx;

export function jsxDEV<Props extends object>(
  type: ElementType<Props>,
  props: (Props & { key?: string; children?: unknown }) | null,
  key: string | undefined,
  _isStaticChildren?: boolean,
  source?: { fileName?: string; lineNumber?: number; columnNumber?: number },
): RawElement | RawChild[] | RawChild {
  const withSource = source
    ? ({ ...props, __source: source } as unknown as Props & { key?: string; children?: unknown })
    : props;
  return createElement(type, key ? ({ ...withSource, key } as Props & { key: string }) : withSource);
}
