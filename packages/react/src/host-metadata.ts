import { PPTX_UI_TREE_TRANSFORM, type PrimitiveType, type SourceLocation } from "@pptx-ui/core";
import type { SourceInvocation } from "@pptx-ui/core";
import { authoredLocation } from "./jsx-dev-runtime.js";
const HOST = Symbol.for("pptx-ui.react-host");
const REACT_MEMO = Symbol.for("react.memo");
const REACT_FORWARD_REF = Symbol.for("react.forward_ref");
const REACT_SUSPENSE = Symbol.for("react.suspense");

/**
 * The reconciler intentionally exposes its host handle as opaque. This
 * read-only shape is confined to createInstance metadata capture: it is never
 * used to reconstruct semantic children or walk a committed root.
 */
interface HostMetadataFiber {
  readonly key?: null | string;
  readonly type?: unknown;
  readonly elementType?: unknown;
  readonly memoizedProps?: unknown;
  readonly pendingProps?: unknown;
  readonly return?: HostMetadataFiber | null;
}

function unwrapReactType(type: unknown): unknown {
  if (typeof type !== "object" || type === null) return type;
  const candidate = type as { $$typeof?: unknown; type?: unknown; render?: unknown };
  if (candidate.$$typeof === REACT_MEMO) return candidate.type;
  if (candidate.$$typeof === REACT_FORWARD_REF) return candidate.render;
  return type;
}

function primitiveOf(type: unknown): PrimitiveType | undefined {
  const unwrapped = unwrapReactType(type);
  if (typeof unwrapped !== "function") return undefined;
  return (unwrapped as { readonly [HOST]?: PrimitiveType })[HOST];
}

function isTreeTransform(type: unknown): boolean {
  const unwrapped = unwrapReactType(type);
  return (
    (typeof unwrapped === "function" || (typeof unwrapped === "object" && unwrapped !== null)) &&
    PPTX_UI_TREE_TRANSFORM in unwrapped &&
    typeof unwrapped[PPTX_UI_TREE_TRANSFORM] === "function"
  );
}

function typeOfFiber(fiber: HostMetadataFiber): unknown {
  return fiber.elementType ?? fiber.type;
}

function propsOfFiber(fiber: HostMetadataFiber): Record<string, unknown> {
  const props = fiber.memoizedProps ?? fiber.pendingProps;
  return typeof props === "object" && props !== null && !Array.isArray(props) ? (props as Record<string, unknown>) : {};
}

function normalizeSlashes(value: string): string {
  return value.replaceAll("\\", "/");
}

function safeSourceFile(file: string): string {
  const normalized = normalizeSlashes(file).replace(/^file:\/\//u, "");
  const cwd = normalizeSlashes(process.cwd()).replace(/\/+$/u, "");
  const absolute = normalized.startsWith("/") || /^[A-Za-z]:\//u.test(normalized);
  if (absolute) {
    const cwdPrefix = `${cwd}/`;
    if (normalized.startsWith(cwdPrefix)) return normalized.slice(cwdPrefix.length);
    return normalized.split("/").filter(Boolean).at(-1) ?? "source.tsx";
  }
  const withoutDot = normalized.replace(/^\.\//u, "");
  if (withoutDot === ".." || withoutDot.startsWith("../") || withoutDot.includes("/../")) {
    return (
      withoutDot
        .split("/")
        .filter((part) => part !== "..")
        .at(-1) ?? "source.tsx"
    );
  }
  return withoutDot || "source.tsx";
}

export function sanitizeReactSource(source: SourceLocation | undefined): SourceLocation | undefined {
  if (!source) return undefined;
  return { ...source, ...(source.file === undefined ? {} : { file: safeSourceFile(source.file) }) };
}

function sourceOfFiber(fiber: HostMetadataFiber): SourceLocation | undefined {
  const explicit = propsOfFiber(fiber).source;
  if (typeof explicit === "object" && explicit !== null && !Array.isArray(explicit)) {
    return sanitizeReactSource(explicit as SourceLocation);
  }
  return sanitizeReactSource(authoredLocation(propsOfFiber(fiber)));
}

function componentName(type: unknown): string {
  const unwrapped = unwrapReactType(type);
  if ((typeof unwrapped !== "function" && typeof unwrapped !== "object") || unwrapped === null) {
    return "AnonymousComponent";
  }
  const candidate = unwrapped as { displayName?: string; name?: string };
  return candidate.displayName ?? candidate.name ?? "AnonymousComponent";
}

function isClassComponent(type: unknown): boolean {
  const unwrapped = unwrapReactType(type);
  return (
    typeof unwrapped === "function" &&
    Boolean((unwrapped as { prototype?: { isReactComponent?: unknown } }).prototype?.isReactComponent)
  );
}

function assertSupportedAncestors(hostFiber: HostMetadataFiber): void {
  let parent = hostFiber.return;
  while (parent) {
    const type = typeOfFiber(parent);
    if (type === REACT_SUSPENSE) {
      throw new Error("Suspense and asynchronous rendering are not supported while compiling presentations.");
    }
    if (isClassComponent(type)) {
      throw new Error(
        "React class components are not supported while compiling presentations. Use a pure function component.",
      );
    }
    parent = parent.return;
  }
}

function invocationOfHost(hostFiber: HostMetadataFiber): SourceInvocation | undefined {
  const primitiveFiber = hostFiber.return;
  let parent = primitiveFiber?.return;
  while (parent) {
    const type = typeOfFiber(parent);
    if (primitiveOf(type) === undefined && !isTreeTransform(type)) {
      const source = sourceOfFiber(parent);
      if (source !== undefined) return { component: componentName(type), source };
    }
    parent = parent.return;
  }
  return undefined;
}

function semanticKeyOfHost(hostFiber: HostMetadataFiber): string | undefined {
  const primitiveFiber = hostFiber.return;
  let candidate: HostMetadataFiber | null | undefined = primitiveFiber;
  while (candidate) {
    if (candidate !== primitiveFiber && primitiveOf(typeOfFiber(candidate)) !== undefined) return undefined;
    if (candidate.key !== null && candidate.key !== undefined) return String(candidate.key);
    candidate = candidate.return;
  }
  return undefined;
}

function primitiveSourceOfHost(
  hostFiber: HostMetadataFiber,
  props: Readonly<Record<string, unknown>>,
): SourceLocation | undefined {
  const explicit = props.source;
  if (typeof explicit === "object" && explicit !== null && !Array.isArray(explicit)) {
    return sanitizeReactSource(explicit as SourceLocation);
  }
  const primitiveFiber = hostFiber.return;
  return primitiveFiber ? sourceOfFiber(primitiveFiber) : undefined;
}

export function hostMetadata(handle: unknown, props: Readonly<Record<string, unknown>>) {
  if (!handle || typeof handle !== "object" || !("return" in handle)) {
    throw new Error("Unsupported React reconciler host handle. Check the React and reconciler versions.");
  }
  const fiber = handle as HostMetadataFiber;
  assertSupportedAncestors(fiber);
  return {
    key: semanticKeyOfHost(fiber),
    source: primitiveSourceOfHost(fiber, props),
    invocation: invocationOfHost(fiber),
  };
}
