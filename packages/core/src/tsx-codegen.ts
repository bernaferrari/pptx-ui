import { isPrimitiveType, TEXT_BEARING_TYPES } from "./types.js";
import { ENCODED_ELEMENT_KEY, isDeckSpec, type DeckSpec, type DeckSpecNode } from "./deckspec.js";

export interface TsxCodegenDiagnostic {
  readonly code: "tsx-codegen/invalid-document" | "tsx-codegen/unrepresentable-value" | "tsx-codegen/missing-node";
  readonly message: string;
  readonly nodeId?: string;
  readonly path?: string;
}

export interface GeneratedTsx {
  readonly code: string;
  readonly diagnostics: readonly TsxCodegenDiagnostic[];
  readonly ok: boolean;
}

const componentNames = Object.freeze({
  deck: "Deck",
  slide: "Slide",
  theme: "ThemeProvider",
  box: "Box",
  text: "Text",
  shape: "Shape",
  line: "Line",
  image: "Image",
  notes: "Notes",
  table: "Table",
  chart: "Chart",
  group: "Group",
  connector: "Connector",
  span: "Span",
  list: "List",
  item: "ListItem",
} as const);

function quote(value: string): string {
  return JSON.stringify(value)
    .replace(/\u2028/gu, "\\u2028")
    .replace(/\u2029/gu, "\\u2029");
}

function expression(
  value: unknown,
  path: string,
  diagnostics: TsxCodegenDiagnostic[],
  nodeId: string,
  seen: Set<object>,
  imports: Set<string>,
): string | undefined {
  if (value === null) return "null";
  if (typeof value === "string") return quote(value);
  if (typeof value === "boolean") return String(value);
  if (typeof value === "number") {
    if (!Number.isFinite(value)) {
      diagnostics.push({
        code: "tsx-codegen/unrepresentable-value",
        message: `${path} contains a non-finite number.`,
        nodeId,
        path,
      });
      return undefined;
    }
    return Object.is(value, -0) ? "-0" : String(value);
  }
  if (Array.isArray(value)) {
    if (seen.has(value)) {
      diagnostics.push({
        code: "tsx-codegen/unrepresentable-value",
        message: `${path} contains a cycle.`,
        nodeId,
        path,
      });
      return undefined;
    }
    seen.add(value);
    const items = value.map((item, index) => expression(item, `${path}[${index}]`, diagnostics, nodeId, seen, imports));
    seen.delete(value);
    return items.some((item) => item === undefined) ? undefined : `[${items.join(", ")}]`;
  }
  if (typeof value === "object" && value !== null) {
    if (seen.has(value)) {
      diagnostics.push({
        code: "tsx-codegen/unrepresentable-value",
        message: `${path} contains a cycle.`,
        nodeId,
        path,
      });
      return undefined;
    }
    const prototype = Object.getPrototypeOf(value);
    if (prototype !== Object.prototype && prototype !== null) {
      diagnostics.push({
        code: "tsx-codegen/unrepresentable-value",
        message: `${path} is not a plain JSON object.`,
        nodeId,
        path,
      });
      return undefined;
    }
    const encoded = value as Record<string, unknown>;
    if (encoded[ENCODED_ELEMENT_KEY] === true && isPrimitiveType(encoded.type)) {
      const propsPrototype =
        typeof encoded.props === "object" && encoded.props !== null && !Array.isArray(encoded.props)
          ? Object.getPrototypeOf(encoded.props)
          : undefined;
      if (
        (propsPrototype !== Object.prototype && propsPrototype !== null) ||
        !Array.isArray(encoded.children) ||
        (encoded.key !== undefined && typeof encoded.key !== "string")
      ) {
        diagnostics.push({
          code: "tsx-codegen/unrepresentable-value",
          message: `${path} is not a valid encoded semantic element.`,
          nodeId,
          path,
        });
        return undefined;
      }
      seen.add(value);
      const component = componentNames[encoded.type];
      imports.add(component);
      const props = expression(encoded.props, `${path}.props`, diagnostics, nodeId, seen, imports);
      const children = expression(encoded.children, `${path}.children`, diagnostics, nodeId, seen, imports);
      seen.delete(value);
      const key = typeof encoded.key === "string" ? ` key={${quote(encoded.key)}}` : "";
      return props !== undefined && children !== undefined
        ? `<${component} {...${props}}${key}>{${children}}</${component}>`
        : undefined;
    }
    seen.add(value);
    const fields: string[] = [];
    let valid = true;
    for (const key of Object.keys(value as Record<string, unknown>).sort()) {
      const item = (value as Record<string, unknown>)[key];
      const serialized = expression(item, `${path}.${key}`, diagnostics, nodeId, seen, imports);
      if (serialized === undefined) valid = false;
      else fields.push(`${key === "__proto__" ? `[${quote(key)}]` : quote(key)}: ${serialized}`);
    }
    seen.delete(value);
    if (!valid) return undefined;
    return `{ ${fields.join(", ")} }`;
  }
  diagnostics.push({
    code: "tsx-codegen/unrepresentable-value",
    message: `${path} contains an unsupported ${typeof value} value.`,
    nodeId,
    path,
  });
  return undefined;
}

function propsFor(document: DeckSpec, node: DeckSpecNode): Record<string, unknown> {
  const props: Record<string, unknown> = { ...node.props, id: node.id };
  if (node.key !== undefined) props.key = node.key;
  const asset = document.assets[node.id];
  if (asset) Object.assign(props, asset);
  return props;
}

/**
 * Generates a canonical primitive-only TSX file. This API always creates new
 * source text and is never an in-place rewrite mechanism.
 */
export function generatePrimitiveTsx(document: DeckSpec): GeneratedTsx {
  if (!isDeckSpec(document)) {
    return Object.freeze({
      code: "",
      diagnostics: Object.freeze([
        {
          code: "tsx-codegen/invalid-document" as const,
          message: "Generated TSX requires a valid DeckSpec document.",
        },
      ]),
      ok: false,
    });
  }
  const diagnostics: TsxCodegenDiagnostic[] = [];
  const imports = new Set<string>();
  const visiting = new Set<string>();

  function emit(id: string, depth: number): string {
    const indent = "  ".repeat(depth);
    const node = document.structure.nodes[id];
    if (!node) {
      diagnostics.push({
        code: "tsx-codegen/missing-node",
        message: `DeckSpec is missing child node ${id}.`,
        nodeId: id,
      });
      return `${indent}{/* missing node ${id} */}`;
    }
    if (visiting.has(id)) {
      diagnostics.push({
        code: "tsx-codegen/invalid-document",
        message: `DeckSpec contains a cycle at ${id}.`,
        nodeId: id,
      });
      return `${indent}{/* cyclic node ${id} */}`;
    }
    visiting.add(id);
    const component = componentNames[node.type];
    imports.add(component);
    const attributes: string[] = [];
    for (const [key, value] of Object.entries(propsFor(document, node)).sort(([left], [right]) =>
      left < right ? -1 : left > right ? 1 : 0,
    )) {
      if (!/^[$A-Z_a-z][$\w]*$/u.test(key)) {
        diagnostics.push({
          code: "tsx-codegen/unrepresentable-value",
          message: `Prop name ${JSON.stringify(key)} cannot be emitted as a JSX attribute.`,
          nodeId: id,
          path: `nodes.${id}.props.${key}`,
        });
        continue;
      }
      const serialized = expression(value, `nodes.${id}.props.${key}`, diagnostics, id, new Set<object>(), imports);
      if (serialized !== undefined) attributes.push(`${key}={${serialized}}`);
    }

    const content: string[] = [];
    const bound = document.data[id];
    if (bound !== undefined) {
      if (!TEXT_BEARING_TYPES.has(node.type) || (typeof bound !== "string" && typeof bound !== "number")) {
        diagnostics.push({
          code: "tsx-codegen/unrepresentable-value",
          message: `Data bound to ${id} is not a text/notes string or number.`,
          nodeId: id,
          path: `data.${id}`,
        });
      } else {
        content.push(`${"  ".repeat(depth + 1)}{${quote(String(bound))}}`);
      }
    }
    for (const childId of node.childIds) content.push(emit(childId, depth + 1));
    visiting.delete(id);
    const opening = attributes.length === 0 ? `<${component}` : `<${component} ${attributes.join(" ")}`;
    if (content.length === 0) return `${indent}${opening} />`;
    return `${indent}${opening}>\n${content.join("\n")}\n${indent}</${component}>`;
  }

  const body = emit(document.structure.rootId, 0);
  const importList = [...imports].sort().join(", ");
  const code = [
    "/** @jsxImportSource @pptx-ui/core */",
    `import { ${importList} } from "@pptx-ui/core/jsx";`,
    "",
    "export const deck = (",
    body
      .split("\n")
      .map((line) => `  ${line}`)
      .join("\n"),
    ");",
    "",
    "export default deck;",
    "",
  ].join("\n");
  return Object.freeze({ code, diagnostics: Object.freeze(diagnostics), ok: diagnostics.length === 0 });
}

export function generatePrimitiveTsxOrThrow(document: DeckSpec): string {
  const result = generatePrimitiveTsx(document);
  if (!result.ok) throw new Error(result.diagnostics.map((diagnostic) => diagnostic.message).join("\n"));
  return result.code;
}
