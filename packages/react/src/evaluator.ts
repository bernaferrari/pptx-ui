import * as React from "react";
import { hostMetadata } from "./host-metadata.js";
export { sanitizeReactSource } from "./host-metadata.js";
import type { ReactElement } from "react";
import ReactReconciler from "react-reconciler";
import { DefaultEventPriority, ConcurrentRoot, NoEventPriority } from "react-reconciler/constants.js";
import { PPTX_UI_ELEMENT } from "@pptx-ui/core";
import type { PrimitiveType, RawChild, RawElement, SourceInvocation, SourceLocation } from "@pptx-ui/core";
import { createElement as createPptxElement } from "@pptx-ui/jsx";

export const REACT_PRIMITIVE_HOST_TYPE = "pptx-ui-internal-node";
export const REACT_TRANSFORM_HOST_TYPE = "pptx-ui-internal-transform";
export const REACT_PRIMITIVE_PROP = "__pptxUiPrimitive";
export const REACT_SEMANTIC_PROPS_PROP = "__pptxUiProps";
export const REACT_TREE_TRANSFORM_PROP = "__pptxUiTreeTransform";

type TreeTransform = (props: Readonly<Record<string, unknown>>, children: readonly RawChild[]) => RawChild;

interface PrimitiveHostInstance {
  readonly kind: "primitive";
  readonly primitive: PrimitiveType;
  readonly props: Readonly<Record<string, unknown>>;
  readonly key?: string;
  readonly source?: SourceLocation;
  readonly invocation?: SourceInvocation;
  readonly children: HostChild[];
}

interface TransformHostInstance {
  readonly kind: "transform";
  readonly transform: TreeTransform;
  readonly props: Readonly<Record<string, unknown>>;
  readonly children: HostChild[];
}

type HostInstance = PrimitiveHostInstance | TransformHostInstance;

interface TextInstance {
  readonly kind: "text";
  text: string;
}

type HostChild = HostInstance | TextInstance;

interface EvaluationContainer {
  readonly children: HostChild[];
}

export interface ReactTreeEvaluator {
  evaluate(element: ReactElement): RawElement;
}

function isPptxElement(value: unknown): value is RawElement {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    (value as RawElement).$$typeof === PPTX_UI_ELEMENT
  );
}

function semanticProps(value: unknown): Readonly<Record<string, unknown>> {
  if (typeof value !== "object" || value === null || Array.isArray(value)) return {};
  const { children: _children, source: _source, ...props } = value as Record<string, unknown>;
  return Object.freeze(props);
}

function createHostInstance(type: string, props: Record<string, unknown>, handle: unknown): HostInstance {
  if (type === REACT_PRIMITIVE_HOST_TYPE) {
    const primitive = props[REACT_PRIMITIVE_PROP];
    if (typeof primitive !== "string") throw new Error("React primitive host metadata is missing its semantic type.");
    const authoredProps = props[REACT_SEMANTIC_PROPS_PROP];
    const authoredRecord =
      typeof authoredProps === "object" && authoredProps !== null && !Array.isArray(authoredProps)
        ? (authoredProps as Readonly<Record<string, unknown>>)
        : {};
    const { key, source, invocation } = hostMetadata(handle, authoredRecord);
    return {
      kind: "primitive",
      primitive: primitive as PrimitiveType,
      props: semanticProps(authoredRecord),
      children: [],
      ...(key === undefined ? {} : { key }),
      ...(source === undefined ? {} : { source }),
      ...(invocation === undefined ? {} : { invocation }),
    };
  }
  if (type === REACT_TRANSFORM_HOST_TYPE) {
    hostMetadata(handle, props);
    const transform = props[REACT_TREE_TRANSFORM_PROP];
    if (typeof transform !== "function")
      throw new Error("React tree-transform host metadata is missing its transform.");
    return {
      kind: "transform",
      transform: transform as TreeTransform,
      props: semanticProps(props[REACT_SEMANTIC_PROPS_PROP]),
      children: [],
    };
  }
  throw unsupportedHtmlElement(type);
}

export function unsupportedHtmlElement(type: string): Error {
  const suggestion =
    type === "br" ? 'Insert a newline string {"\\n"} inside Text.' : "Use Box, Text, Shape, Line, or Image.";
  return new Error(`HTML element <${type}> is not part of the presentation primitive set. ${suggestion}`);
}

function flatten(value: RawChild | readonly RawChild[]): RawChild[] {
  if (Array.isArray(value)) return value.flatMap((item) => flatten(item));
  if (value === null || value === undefined || value === false || value === true) return [];
  return [value];
}

function convertHostChild(child: HostChild): RawChild {
  if (child.kind === "text") return child.text;
  const children = child.children.flatMap((nested) => flatten(convertHostChild(nested)));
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

function finalizeContainer(container: EvaluationContainer): RawElement {
  const values = container.children.flatMap((child) => flatten(convertHostChild(child)));
  if (values.length !== 1 || !isPptxElement(values[0])) {
    throw new Error("A React presentation must resolve to exactly one <Deck> root.");
  }
  return values[0];
}

const EFFECT_HOOKS = new Set<PropertyKey>(["useEffect", "useInsertionEffect", "useLayoutEffect"]);
const STATE_HOOKS = new Set<PropertyKey>(["useReducer", "useState"]);
let evaluatorOwnsDispatcher = false;

interface ReactInternals {
  H: Record<PropertyKey, unknown> | null;
}

function unsupportedEffect(): never {
  throw new Error(
    "React effects are not supported while compiling presentations. Move I/O and state synchronization outside renderReactTree().",
  );
}

function unsupportedStateUpdate(): never {
  throw new Error(
    "React state updates during presentation evaluation are not supported. useState initial values are supported; compute derived values during render.",
  );
}

function guardUnsupportedHooks(): () => void {
  if (evaluatorOwnsDispatcher) {
    throw new Error(
      "Nested renderReactTree() calls are not supported. Resolve the inner deck before rendering the outer component.",
    );
  }
  const holder = (
    React as unknown as {
      __CLIENT_INTERNALS_DO_NOT_USE_OR_WARN_USERS_THEY_CANNOT_UPGRADE?: ReactInternals;
    }
  ).__CLIENT_INTERNALS_DO_NOT_USE_OR_WARN_USERS_THEY_CANNOT_UPGRADE;
  if (!holder)
    throw new Error("The installed React runtime does not expose the React 19 dispatcher required by @pptx-ui/react.");
  const descriptor = Object.getOwnPropertyDescriptor(holder, "H");
  let current = holder.H;
  evaluatorOwnsDispatcher = true;
  Object.defineProperty(holder, "H", {
    configurable: true,
    enumerable: descriptor?.enumerable ?? true,
    get: () => current,
    set: (next: Record<PropertyKey, unknown> | null) => {
      current =
        next === null
          ? null
          : new Proxy(next, {
              get(target, property, receiver) {
                if (EFFECT_HOOKS.has(property)) return unsupportedEffect;
                const hook = Reflect.get(target, property, receiver);
                if (STATE_HOOKS.has(property) && typeof hook === "function") {
                  return (...args: unknown[]) => {
                    const pair = Reflect.apply(hook, target, args) as [unknown, unknown];
                    return [pair[0], unsupportedStateUpdate];
                  };
                }
                return hook;
              },
            });
    },
  });
  return () => {
    if (descriptor) Object.defineProperty(holder, "H", descriptor);
    else {
      delete (holder as { H?: unknown }).H;
      holder.H = current;
    }
    evaluatorOwnsDispatcher = false;
  };
}

function append(parent: { children: HostChild[] }, child: HostChild): void {
  const previousIndex = parent.children.indexOf(child);
  if (previousIndex >= 0) parent.children.splice(previousIndex, 1);
  parent.children.push(child);
}

function insertBefore(parent: { children: HostChild[] }, child: HostChild, before: HostChild): void {
  const previousIndex = parent.children.indexOf(child);
  if (previousIndex >= 0) parent.children.splice(previousIndex, 1);
  const index = parent.children.indexOf(before);
  parent.children.splice(index < 0 ? parent.children.length : index, 0, child);
}

function remove(parent: { children: HostChild[] }, child: HostChild): void {
  const index = parent.children.indexOf(child);
  if (index >= 0) parent.children.splice(index, 1);
}

const hostContext = Object.freeze({});
let updatePriority: ReactReconciler.EventPriority = NoEventPriority;
const reconciler = ReactReconciler<
  string,
  Record<string, unknown>,
  EvaluationContainer,
  HostInstance,
  TextInstance,
  never,
  never,
  never,
  never,
  HostChild,
  typeof hostContext,
  never,
  ReturnType<typeof setTimeout>,
  -1,
  null,
  null,
  never,
  never,
  never,
  never
>({
  rendererVersion: React.version,
  rendererPackageName: "@pptx-ui/react",
  extraDevToolsConfig: null,
  bindToConsole: (_method, args) => () => console.log(...args),
  NotPendingTransition: null,
  HostTransitionContext: React.createContext(null),
  setCurrentUpdatePriority: (priority) => {
    updatePriority = priority;
  },
  getCurrentUpdatePriority: () => updatePriority,
  resolveUpdatePriority: () => updatePriority || DefaultEventPriority,
  resetFormInstance: () => undefined,
  requestPostPaintCallback: (callback) => queueMicrotask(() => callback(performance.now())),
  shouldAttemptEagerTransition: () => false,
  trackSchedulerEvent: () => undefined,
  resolveEventType: () => null,
  resolveEventTimeStamp: () => -1,
  maySuspendCommit: () => false,
  maySuspendCommitOnUpdate: () => false,
  maySuspendCommitInSyncRender: () => false,
  preloadInstance: () => true,
  startSuspendingCommit: () => null,
  suspendInstance: () => undefined,
  suspendOnActiveViewTransition: () => undefined,
  waitForCommitToBeReady: () => null,
  getSuspendedCommitReason: () => null,
  supportsMutation: true,
  supportsPersistence: false,
  supportsHydration: false,
  isPrimaryRenderer: false,
  warnsIfNotActing: false,
  getRootHostContext: () => hostContext,
  getChildHostContext: () => hostContext,
  getPublicInstance: (instance) => instance,
  createInstance: (type, props, _container, _context, handle) => createHostInstance(type, props, handle),
  createTextInstance: (text) => ({ kind: "text", text }),
  appendInitialChild: append,
  finalizeInitialChildren: () => false,
  shouldSetTextContent: () => false,
  prepareForCommit: () => null,
  resetAfterCommit: () => undefined,
  preparePortalMount: () => undefined,
  scheduleTimeout: setTimeout,
  cancelTimeout: clearTimeout,
  noTimeout: -1,
  getInstanceFromNode: () => null,
  beforeActiveInstanceBlur: () => undefined,
  afterActiveInstanceBlur: () => undefined,
  prepareScopeUpdate: () => undefined,
  getInstanceFromScope: () => null,
  detachDeletedInstance: () => undefined,
  appendChild: append,
  appendChildToContainer: append,
  insertBefore,
  insertInContainerBefore: insertBefore,
  removeChild: remove,
  removeChildFromContainer: remove,
  clearContainer: (container) => container.children.splice(0, container.children.length),
  commitUpdate: () => undefined,
  commitTextUpdate: (instance, _oldText, newText) => {
    instance.text = newText;
  },
  resetTextContent: () => undefined,
  hideInstance: () => undefined,
  hideTextInstance: () => undefined,
  unhideInstance: () => undefined,
  unhideTextInstance: () => undefined,
});

export const reactTreeEvaluator: ReactTreeEvaluator = Object.freeze({
  evaluate(element: ReactElement) {
    const container: EvaluationContainer = { children: [] };
    const renderErrors: unknown[] = [];
    const recordError = (error: unknown) => {
      renderErrors.push(error);
    };
    const restoreDispatcher = guardUnsupportedHooks();
    let root: ReturnType<typeof reconciler.createContainer> | undefined;
    let committed = false;
    let result: RawElement | undefined;
    let failure: unknown;
    try {
      root = reconciler.createContainer(
        container,
        ConcurrentRoot,
        null,
        false,
        null,
        "pptx-ui-",
        recordError,
        recordError,
        recordError,
        () => undefined,
        null,
      );
      reconciler.updateContainerSync(element, root, null, () => {
        committed = true;
      });
      reconciler.flushSyncWork();
      if (renderErrors.length > 0) throw renderErrors[0];
      if (!committed) throw new Error("Asynchronous React rendering is not supported while compiling presentations.");
      result = finalizeContainer(container);
    } catch (error) {
      failure = error;
    } finally {
      try {
        if (root) {
          reconciler.updateContainerSync(null, root, null, null);
          reconciler.flushSyncWork();
        }
      } catch (cleanupError) {
        if (failure === undefined) failure = cleanupError;
      } finally {
        restoreDispatcher();
      }
    }
    if (failure !== undefined) {
      const message = failure instanceof Error ? failure.message : String(failure);
      throw new Error(`Unable to evaluate React presentation. ${message}`, { cause: failure });
    }
    if (!result) throw new Error("Unable to evaluate React presentation. The evaluator produced no deck.");
    return result;
  },
});
