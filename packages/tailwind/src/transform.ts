import {
  defaultTheme,
  extendTheme,
  PPTX_UI_ELEMENT,
  PPTX_UI_TREE_TRANSFORM,
  type DeckProps,
  type RawChild,
  type RawElement,
} from "@pptx-ui/core";
import { compileClassName, resolveTailwindConfig } from "./compiler.js";
import type { ResolvedTailwindConfig, TailwindConfig } from "./types.js";

export interface TailwindProps {
  readonly config?: TailwindConfig;
  readonly children?: RawChild | readonly RawChild[];
}

function isRawElement(value: RawChild): value is RawElement {
  if (typeof value !== "object" || value === null || Array.isArray(value)) return false;
  return (value as RawElement).$$typeof === PPTX_UI_ELEMENT;
}

function flattenChildren(value: RawChild | readonly RawChild[] | undefined): RawChild[] {
  const output: RawChild[] = [];
  function visit(child: RawChild | readonly RawChild[]): void {
    if (Array.isArray(child)) {
      for (const nested of child) visit(nested);
    } else if (child !== null && child !== undefined && child !== false && child !== true) {
      output.push(child);
    }
  }
  if (value !== undefined) visit(value);
  return output;
}

function nodeLabel(element: RawElement, index?: number): string {
  const id = (element.props as { id?: unknown }).id;
  if (typeof id === "string" && id.length > 0) return `${element.type}#${id}`;
  return index === undefined ? element.type : `${element.type}[${index}]`;
}

function transformElement(element: RawElement, config: ResolvedTailwindConfig, path: string): RawElement {
  const currentPath = `${path} > ${nodeLabel(element)}`;
  const children = element.children.map((child, index) => transformChild(child, config, `${currentPath}[${index}]`));
  const props = element.props as Readonly<Record<string, unknown>> & {
    className?: unknown;
    style?: Readonly<Record<string, unknown>>;
  };
  const className = typeof props.className === "string" ? props.className.trim() : "";
  const { className: _className, style: explicitStyle, ...rest } = props;

  let nextProps: Readonly<Record<string, unknown>>;
  if (className) {
    const compiled = compileClassName(className, config, { nodeType: element.type, path: currentPath });
    const authoredStyle = Object.fromEntries(
      Object.entries(explicitStyle ?? {}).filter(([, value]) => value !== undefined),
    );
    const authoredRest = Object.fromEntries(Object.entries(rest).filter(([, value]) => value !== undefined));
    const mergedStyle = { ...compiled.style, ...authoredStyle };
    nextProps = Object.freeze({
      ...compiled.props,
      ...authoredRest,
      ...(Object.keys(mergedStyle).length === 0 ? {} : { style: Object.freeze(mergedStyle) }),
    });
  } else {
    nextProps = Object.freeze({
      ...rest,
      ...(explicitStyle === undefined ? {} : { style: explicitStyle }),
    });
  }

  return Object.freeze({
    $$typeof: PPTX_UI_ELEMENT,
    type: element.type,
    props: nextProps,
    children: Object.freeze(children),
    ...(element.key === undefined ? {} : { key: element.key }),
    ...(element.source === undefined ? {} : { source: element.source }),
    ...(element.invocation === undefined ? {} : { invocation: element.invocation }),
  });
}

function transformChild(child: RawChild, config: ResolvedTailwindConfig, path: string): RawChild {
  if (Array.isArray(child)) return child.map((nested, index) => transformChild(nested, config, `${path}[${index}]`));
  if (!isRawElement(child)) return child;
  return transformElement(child, config, path);
}

export function transformTailwindTree(
  children: RawChild | readonly RawChild[],
  configInput: TailwindConfig = {},
): RawChild {
  const config = resolveTailwindConfig(configInput);
  const transformed = flattenChildren(children).map((child, index) => {
    if (config.deckTheme) {
      if (!isRawElement(child) || child.type !== "deck") {
        throw new Error("A Tailwind config with a deckTheme must wrap the Deck itself.");
      }
      const explicit = (child.props as DeckProps).theme;
      const theme = explicit ? extendTheme(extendTheme(defaultTheme, config.deckTheme), explicit) : config.deckTheme;
      child = { ...child, props: { ...child.props, theme } };
    }
    return transformChild(child, config, `Tailwind[${index}]`);
  });
  return transformed.length === 1 ? (transformed[0] ?? null) : transformed;
}

export function applyTailwindTransform(
  props: Readonly<Record<string, unknown>>,
  children: readonly RawChild[],
): RawChild {
  const config = props.config as TailwindConfig | undefined;
  return transformTailwindTree(children, config);
}

function TailwindImpl({ config, children }: TailwindProps): RawChild {
  return transformTailwindTree(children ?? [], config);
}

Object.defineProperty(TailwindImpl, "displayName", { value: "PptxTailwind", enumerable: true });
Object.defineProperty(TailwindImpl, PPTX_UI_TREE_TRANSFORM, {
  value: applyTailwindTransform,
  enumerable: false,
});

/**
 * Optional React Email-style wrapper. It expands classes after user components
 * have resolved, so className works in both the zero-dependency JSX runtime and
 * the lightweight React adapter.
 */
export const Tailwind = TailwindImpl as typeof TailwindImpl & {
  readonly [PPTX_UI_TREE_TRANSFORM]: (
    props: Readonly<Record<string, unknown>>,
    children: readonly RawChild[],
  ) => RawChild;
};
