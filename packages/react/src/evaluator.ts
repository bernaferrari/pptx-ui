import { Fragment, createElement, isValidElement } from "react";
import type { ReactElement, ReactNode } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { PPTX_UI_ELEMENT, PPTX_UI_TREE_TRANSFORM } from "@pptx-ui/core";
import type { PrimitiveType, RawChild, RawElement, SourceInvocation, SourceLocation } from "@pptx-ui/core";
import { createElement as createPptxElement } from "@pptx-ui/core/jsx";
import { authoredLocation } from "./jsx-dev-runtime.js";
import { sanitizeReactSource } from "./source.js";

export { sanitizeReactSource } from "./source.js";

const HOST = Symbol.for("pptx-ui.react-host");
const REACT_FRAGMENT = Symbol.for("react.fragment");
const REACT_STRICT_MODE = Symbol.for("react.strict_mode");
const REACT_PROFILER = Symbol.for("react.profiler");
const REACT_MEMO = Symbol.for("react.memo");
const REACT_FORWARD_REF = Symbol.for("react.forward_ref");
const REACT_PROVIDER = Symbol.for("react.provider");
const REACT_CONTEXT = Symbol.for("react.context");
const REACT_CONSUMER = Symbol.for("react.consumer");
const REACT_SUSPENSE = Symbol.for("react.suspense");
const REACT_SUSPENSE_LIST = Symbol.for("react.suspense_list");
const REACT_LAZY = Symbol.for("react.lazy");
const REACT_PORTAL = Symbol.for("react.portal");

type TreeTransform = (props: Readonly<Record<string, unknown>>, children: readonly RawChild[]) => RawChild;

interface PrimitiveCollectedNode {
  readonly kind: "primitive";
  readonly primitive: PrimitiveType;
  readonly props: Readonly<Record<string, unknown>>;
  readonly key?: string;
  readonly source?: SourceLocation;
  readonly invocation?: SourceInvocation;
  readonly children: CollectedChild[];
}

interface TransformCollectedNode {
  readonly kind: "transform";
  readonly transform: TreeTransform;
  readonly props: Readonly<Record<string, unknown>>;
  readonly children: CollectedChild[];
}

interface RawCollectedNode {
  readonly kind: "raw";
  readonly element: RawElement;
}

interface TextCollectedNode {
  readonly kind: "text";
  readonly text: string;
}

type CollectedContainerNode = PrimitiveCollectedNode | TransformCollectedNode;
type CollectedChild = CollectedContainerNode | RawCollectedNode | TextCollectedNode;
interface CollectedParent {
  readonly children: CollectedChild[];
}

type Settled = { readonly value: unknown } | { readonly error: unknown };

interface PendingWork {
  /** Set for an async component: its settled value is cached under this key. */
  readonly key?: string;
  readonly promise: PromiseLike<unknown>;
}

/**
 * Shared across the passes of one async evaluation. A pass that meets an async
 * component or an unloaded `React.lazy` records the promise and renders nothing
 * there; the evaluator awaits every pending promise and renders again.
 */
interface AsyncState {
  readonly settled: Map<string, Settled>;
  pending: PendingWork[];
}

class EvaluationSession {
  constructor(readonly async?: AsyncState) {}

  readonly root: CollectedParent = { children: [] };
  private readonly stack: CollectedParent[] = [this.root];
  readonly renderedComponents = new WeakSet<object>();

  enter(node: CollectedContainerNode): void {
    const parent = this.stack[this.stack.length - 1];
    if (!parent) throw new Error("React presentation evaluation stack is empty.");
    parent.children.push(node);
    this.stack.push(node);
  }

  exit(): void {
    if (this.stack.length <= 1) throw new Error("React presentation evaluation stack underflow.");
    this.stack.pop();
  }

  text(text: string): void {
    const parent = this.stack[this.stack.length - 1];
    if (!parent) throw new Error("React presentation evaluation stack is empty.");
    parent.children.push({ kind: "text", text });
  }

  raw(element: RawElement): void {
    const parent = this.stack[this.stack.length - 1];
    if (!parent) throw new Error("React presentation evaluation stack is empty.");
    parent.children.push({ kind: "raw", element });
  }
}

export interface ReactTreeEvaluator {
  evaluate(element: ReactElement): RawElement;
  evaluateAsync(element: ReactElement): Promise<RawElement>;
}

/** Each pass settles one level of nested async components. */
const MAX_ASYNC_PASSES = 64;

function asyncHint(what: string): Error {
  return new Error(
    `${what} Use an async entry point such as toPptx(), renderPresentation() or renderReactTreeAsync().`,
  );
}

function isPptxElement(value: unknown): value is RawElement {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    (value as RawElement).$$typeof === PPTX_UI_ELEMENT
  );
}

function isThenable(value: unknown): value is PromiseLike<unknown> {
  return (
    (typeof value === "object" || typeof value === "function") &&
    value !== null &&
    typeof (value as { then?: unknown }).then === "function"
  );
}

function isIterable(value: unknown): value is Iterable<unknown> {
  return (
    typeof value === "object" &&
    value !== null &&
    typeof (value as { [Symbol.iterator]?: unknown })[Symbol.iterator] === "function"
  );
}

function unwrapComponent(type: unknown): { readonly type: unknown; readonly isForwardRef: boolean } {
  let current = type;
  let isForwardRef = false;
  while (typeof current === "object" && current !== null) {
    const candidate = current as { $$typeof?: unknown; type?: unknown; render?: unknown };
    if (candidate.$$typeof === REACT_MEMO) {
      current = candidate.type;
      continue;
    }
    if (candidate.$$typeof === REACT_FORWARD_REF) {
      current = candidate.render;
      isForwardRef = true;
      continue;
    }
    break;
  }
  return { type: current, isForwardRef };
}

function primitiveOf(type: unknown): PrimitiveType | undefined {
  if (typeof type !== "function") return undefined;
  return (type as { readonly [HOST]?: PrimitiveType })[HOST];
}

function treeTransformOf(type: unknown): TreeTransform | undefined {
  if ((typeof type !== "function" && typeof type !== "object") || type === null) return undefined;
  const candidate = type as { [PPTX_UI_TREE_TRANSFORM]?: unknown };
  return typeof candidate[PPTX_UI_TREE_TRANSFORM] === "function"
    ? (candidate[PPTX_UI_TREE_TRANSFORM] as TreeTransform)
    : undefined;
}

function isContextProvider(type: unknown): boolean {
  if (typeof type !== "object" || type === null) return false;
  const candidate = type as { $$typeof?: unknown; _context?: unknown };
  // React 18: Context.Provider uses react.provider.
  // React 19: Context and Context.Provider use react.context (without _context).
  return candidate.$$typeof === REACT_PROVIDER || (candidate.$$typeof === REACT_CONTEXT && !("_context" in candidate));
}

function isContextConsumer(type: unknown): boolean {
  if (typeof type !== "object" || type === null) return false;
  const candidate = type as { $$typeof?: unknown; _context?: unknown };
  // React 19: Context.Consumer uses react.consumer.
  // React 18: Context.Consumer uses react.context with a _context back-pointer.
  return candidate.$$typeof === REACT_CONSUMER || (candidate.$$typeof === REACT_CONTEXT && "_context" in candidate);
}

function isClassComponent(type: unknown): boolean {
  return (
    typeof type === "function" &&
    Boolean((type as { prototype?: { isReactComponent?: unknown } }).prototype?.isReactComponent)
  );
}

function isSuspense(type: unknown): boolean {
  return type === REACT_SUSPENSE || type === REACT_SUSPENSE_LIST;
}

interface LazyType {
  readonly $$typeof: symbol;
  readonly _payload: unknown;
  readonly _init: (payload: unknown) => unknown;
}

function isLazy(type: unknown): type is LazyType {
  return typeof type === "object" && type !== null && (type as { $$typeof?: unknown }).$$typeof === REACT_LAZY;
}

function componentName(type: unknown): string {
  if ((typeof type !== "function" && typeof type !== "object") || type === null) {
    return "AnonymousComponent";
  }
  const candidate = type as { displayName?: string; name?: string };
  return candidate.displayName ?? candidate.name ?? "AnonymousComponent";
}

function propsRecord(value: unknown): Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value) ? (value as Record<string, unknown>) : {};
}

function semanticProps(value: Record<string, unknown>): Readonly<Record<string, unknown>> {
  const { children: _children, source: _source, ...props } = value;
  return Object.freeze(props);
}

function sourceOfProps(props: Record<string, unknown>): SourceLocation | undefined {
  const explicit = props.source;
  if (typeof explicit === "object" && explicit !== null && !Array.isArray(explicit)) {
    return sanitizeReactSource(explicit as SourceLocation);
  }
  return sanitizeReactSource(authoredLocation(props));
}

export function unsupportedHtmlElement(type: string): Error {
  const inline: Record<string, string> = {
    b: "<Strong>",
    strong: "<Strong>",
    i: "<Em>",
    em: "<Em>",
    a: '<Link href="…">',
    u: "<Span style={{ underline: true }}>",
    s: "<Span style={{ strike: true }}>",
    span: "<Span>",
    ul: "<List>",
    ol: "<List ordered>",
    li: "<ListItem>",
  };
  const suggestion =
    type === "br"
      ? 'Insert a newline string {"\\n"} inside Text.'
      : inline[type] !== undefined
        ? `Use ${inline[type]} from pptx-ui instead.`
        : "Use Box, Text, Shape, Line, or Image.";
  return new Error(`HTML element <${type}> is not part of the presentation primitive set. ${suggestion}`);
}

function EnterNode({
  session,
  node,
}: {
  readonly session: EvaluationSession;
  readonly node: CollectedContainerNode;
}): null {
  session.enter(node);
  return null;
}

function ExitNode({ session }: { readonly session: EvaluationSession }): null {
  session.exit();
  return null;
}

function EmitText({ session, text }: { readonly session: EvaluationSession; readonly text: string }): null {
  session.text(text);
  return null;
}

function EmitRaw({ session, element }: { readonly session: EvaluationSession; readonly element: RawElement }): null {
  session.raw(element);
  return null;
}

interface UserComponentBoundaryProps {
  readonly session: EvaluationSession;
  readonly fn: (props: Record<string, unknown>, ref?: unknown) => unknown;
  readonly isForwardRef: boolean;
  readonly componentProps: Record<string, unknown>;
  readonly nextInvocation: SourceInvocation | undefined;
  readonly inheritedKey: string | undefined;
  readonly path: string;
}

function UserComponentBoundary(props: UserComponentBoundaryProps): ReactNode {
  if (props.session.renderedComponents.has(props)) {
    throw new Error(
      "React state updates during presentation evaluation are not supported. useState initial values are supported; compute derived values during render.",
    );
  }
  props.session.renderedComponents.add(props);
  const { session } = props;
  const name = componentName(props.fn);
  const key = `${props.path}|${name}`;
  const settled = session.async?.settled.get(key);
  let rendered: unknown;
  if (settled) {
    if ("error" in settled) throw settled.error;
    rendered = settled.value;
  } else {
    try {
      rendered = props.isForwardRef ? props.fn(props.componentProps, null) : props.fn(props.componentProps);
    } catch (thrown) {
      // A component may throw a promise to say its data is not ready yet.
      if (!isThenable(thrown)) throw thrown;
      if (!session.async) {
        void Promise.resolve(thrown).then(undefined, () => undefined);
        throw asyncHint(`${name} suspended while the presentation was evaluated synchronously.`);
      }
      session.async.pending.push({ promise: thrown });
      return null;
    }
    if (isThenable(rendered)) {
      if (!session.async) {
        void Promise.resolve(rendered).then(undefined, () => undefined);
        throw asyncHint(`${name} is an async component, so renderReactTree() cannot evaluate it.`);
      }
      session.async.pending.push({ key, promise: rendered });
      return null;
    }
  }
  return wrapNode(rendered, session, props.nextInvocation, props.inheritedKey, `${props.path}/r`);
}

function resolveLazy(type: LazyType, session: EvaluationSession): unknown {
  try {
    return type._init(type._payload);
  } catch (thrown) {
    if (!isThenable(thrown)) throw thrown;
    if (!session.async) {
      void Promise.resolve(thrown).then(undefined, () => undefined);
      throw asyncHint("React.lazy components load asynchronously, so renderReactTree() cannot evaluate them.");
    }
    session.async.pending.push({ promise: thrown });
    return undefined;
  }
}

function wrapNode(
  value: unknown,
  session: EvaluationSession,
  invocation: SourceInvocation | undefined,
  pendingKey: string | undefined,
  path: string,
  slotKey?: string | number,
): ReactNode {
  if (value === null || value === undefined || typeof value === "boolean") return null;
  if (typeof value === "string" || typeof value === "number" || typeof value === "bigint") {
    return createElement(EmitText, {
      ...(slotKey === undefined ? {} : { key: slotKey }),
      session,
      text: String(value),
    });
  }
  if (isPptxElement(value)) {
    return createElement(EmitRaw, {
      ...(slotKey === undefined ? {} : { key: slotKey }),
      session,
      element: value,
    });
  }
  if (Array.isArray(value)) {
    return value.map((item, index) => wrapNode(item, session, invocation, pendingKey, `${path}.${index}`, index));
  }
  if (isValidElement(value)) {
    const element = value as ReactElement<Record<string, unknown>>;
    const rawType: unknown = element.type;
    const rawProps = propsRecord(element.props);
    const ownKey = element.key === null || element.key === undefined ? undefined : String(element.key);
    const effectiveKey = ownKey ?? pendingKey;
    const here = ownKey === undefined ? path : `${path}#${ownKey}`;

    // Suspense renders its children: async evaluation waits for everything, so a
    // fallback never reaches the deck.
    if (
      rawType === REACT_FRAGMENT ||
      rawType === REACT_STRICT_MODE ||
      rawType === REACT_PROFILER ||
      isSuspense(rawType)
    ) {
      return createElement(
        Fragment,
        slotKey === undefined ? null : { key: slotKey },
        wrapNode(rawProps.children, session, invocation, effectiveKey, `${here}/f`),
      );
    }

    if (isLazy(rawType)) {
      const loaded = resolveLazy(rawType, session);
      if (loaded === undefined) return null;
      const { ref: _ref, ...loadedProps } = rawProps;
      return wrapNode(
        createElement(loaded as never, ownKey === undefined ? loadedProps : { ...loadedProps, key: ownKey }),
        session,
        invocation,
        pendingKey,
        `${here}/l`,
        slotKey,
      );
    }

    if (isContextProvider(rawType)) {
      return createElement(
        rawType as never,
        {
          ...(slotKey === undefined ? {} : { key: slotKey }),
          value: rawProps.value,
        },
        wrapNode(rawProps.children, session, invocation, effectiveKey, `${here}/p`),
      );
    }

    if (isContextConsumer(rawType)) {
      const renderChild = rawProps.children;
      if (typeof renderChild !== "function") {
        throw new Error("React Context.Consumer requires a function child.");
      }
      return createElement(rawType as never, slotKey === undefined ? null : { key: slotKey }, ((
        contextValue: unknown,
      ) =>
        wrapNode(
          (renderChild as (val: unknown) => unknown)(contextValue),
          session,
          invocation,
          effectiveKey,
          `${here}/c`,
        )) as never);
    }

    const { type, isForwardRef } = unwrapComponent(rawType);

    if (isClassComponent(type)) {
      throw new Error(
        "React class components are not supported while compiling presentations. Use a pure function component.",
      );
    }

    const transform = treeTransformOf(type);
    if (transform) {
      const node: TransformCollectedNode = {
        kind: "transform",
        transform,
        props: semanticProps(rawProps),
        children: [],
      };
      return createElement(
        Fragment,
        slotKey === undefined ? null : { key: slotKey },
        createElement(EnterNode, { session, node }),
        wrapNode(rawProps.children, session, invocation, undefined, `${here}/t`),
        createElement(ExitNode, { session }),
      );
    }

    const primitive = primitiveOf(type);
    if (primitive) {
      const source = sourceOfProps(rawProps);
      const node: PrimitiveCollectedNode = {
        kind: "primitive",
        primitive,
        props: semanticProps(rawProps),
        children: [],
        ...(effectiveKey === undefined ? {} : { key: effectiveKey }),
        ...(source === undefined ? {} : { source }),
        ...(invocation === undefined ? {} : { invocation }),
      };
      return createElement(
        Fragment,
        slotKey === undefined ? null : { key: slotKey },
        createElement(EnterNode, { session, node }),
        wrapNode(rawProps.children, session, invocation, undefined, `${here}/n`),
        createElement(ExitNode, { session }),
      );
    }

    if (typeof type === "function") {
      const callSource = sourceOfProps(rawProps);
      const nextInvocation =
        callSource === undefined ? invocation : { component: componentName(type), source: callSource };
      return createElement(UserComponentBoundary, {
        ...(slotKey === undefined ? {} : { key: slotKey }),
        session,
        fn: type as (props: Record<string, unknown>, ref?: unknown) => unknown,
        isForwardRef,
        componentProps: rawProps,
        nextInvocation,
        inheritedKey: effectiveKey,
        path: here,
      });
    }

    if (typeof type === "string") {
      throw unsupportedHtmlElement(type);
    }

    throw new Error("Unsupported React element type while compiling presentation.");
  }

  if (typeof value === "object" && (value as { $$typeof?: unknown }).$$typeof === REACT_PORTAL) {
    throw new Error("React portals are not supported while compiling presentations.");
  }

  if (isIterable(value)) {
    return Array.from(value, (item, index) =>
      wrapNode(item, session, invocation, pendingKey, `${path}.${index}`, index),
    );
  }

  throw new Error("Unsupported React child. Expected a React element, string, number, array, or null.");
}

function flatten(value: RawChild | readonly RawChild[]): RawChild[] {
  if (Array.isArray(value)) return value.flatMap((item) => flatten(item));
  if (value === null || value === undefined || value === false || value === true) return [];
  return [value];
}

function convertCollectedChild(child: CollectedChild): RawChild {
  if (child.kind === "text") return child.text;
  if (child.kind === "raw") return child.element;
  const children = child.children.flatMap((nested) => flatten(convertCollectedChild(nested)));
  if (child.kind === "transform") return child.transform(child.props, children);
  const element = createPptxElement(
    child.primitive,
    {
      ...child.props,
      ...(child.key === undefined ? {} : { key: child.key }),
      ...(child.source === undefined ? {} : { source: child.source }),
    },
    ...children,
  ) as RawElement;
  return child.invocation === undefined ? element : Object.freeze({ ...element, invocation: child.invocation });
}

function finalizeSession(session: EvaluationSession): RawElement {
  const values = session.root.children.flatMap((child) => flatten(convertCollectedChild(child)));
  if (values.length !== 1 || !isPptxElement(values[0])) {
    throw new Error("A React presentation must resolve to exactly one <Deck> root.");
  }
  return values[0];
}

function evaluationError(error: unknown): Error {
  const message = error instanceof Error ? error.message : String(error);
  return new Error(`Unable to evaluate React presentation. ${message}`, { cause: error });
}

function renderPass(element: ReactElement, session: EvaluationSession): void {
  renderToStaticMarkup(wrapNode(element, session, undefined, undefined, ""));
}

export const reactTreeEvaluator: ReactTreeEvaluator = Object.freeze({
  evaluate(element: ReactElement) {
    const session = new EvaluationSession();
    try {
      renderPass(element, session);
      return finalizeSession(session);
    } catch (error) {
      throw evaluationError(error);
    }
  },

  async evaluateAsync(element: ReactElement) {
    const state: AsyncState = { settled: new Map(), pending: [] };
    for (let pass = 0; pass < MAX_ASYNC_PASSES; pass += 1) {
      const session = new EvaluationSession(state);
      state.pending = [];
      try {
        renderPass(element, session);
        if (state.pending.length === 0) return finalizeSession(session);
      } catch (error) {
        for (const work of state.pending) void Promise.resolve(work.promise).then(undefined, () => undefined);
        throw evaluationError(error);
      }
      const work = state.pending;
      const outcomes = await Promise.allSettled(work.map((item) => item.promise));
      outcomes.forEach((outcome, index) => {
        const key = work[index]!.key;
        const settled: Settled = outcome.status === "fulfilled" ? { value: outcome.value } : { error: outcome.reason };
        // A rejected lazy load or thrown promise surfaces on the next pass when
        // the component runs again; an async component replays its settled result.
        if (key !== undefined) state.settled.set(key, settled);
      });
    }
    throw evaluationError(
      new Error(
        `Async components were still pending after ${MAX_ASYNC_PASSES} passes. Check for a component that never settles its data.`,
      ),
    );
  },
});
