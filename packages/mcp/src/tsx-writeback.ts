import { createHash, randomBytes } from "node:crypto";
import { chmod, lstat, readFile, realpath, rename, rm, stat, writeFile } from "node:fs/promises";
import { basename, dirname, isAbsolute, relative, resolve } from "node:path";
import {
  SyntaxKind,
  type ArrayLiteralExpression,
  type Expression,
  type JsxAttribute,
  type JsxElement,
  type JsxOpeningLikeElement,
  type JsxSelfClosingElement,
  type Node,
  type SourceFile,
} from "typescript/ast";
import * as ast from "typescript/ast/is";
import { createFileSystem } from "typescript/fs";
import { API, flattenDiagnosticMessage, JsxEmit } from "typescript/sync";
import {
  validateSourceMapSpec,
  type DeckOperation,
  type DeckPatch,
  type DeckSpec,
  type PatternLiteralValue,
  type PatternSourceEdit,
  type PatternSourceEditAdapter,
  type PrimitiveType,
  type SourceMapEntry,
  type SourceMapSpec,
} from "@pptx-ui/core";

export type WritebackUnsupportedReason =
  | "NO_SOURCE_MAPPING"
  | "PATH_MISMATCH"
  | "STALE_SOURCE"
  | "DYNAMIC_ID"
  | "COMPONENT_BOUNDARY"
  | "AMBIGUOUS_TARGET"
  | "NON_LITERAL"
  | "VALUE_MISMATCH"
  | "UNSUPPORTED_OPERATION"
  | "UNSUPPORTED_PROP"
  | "PARSE_ERROR"
  | "REVISION_MISMATCH";

export interface TsxTextEdit {
  readonly start: number;
  readonly end: number;
  readonly oldText: string;
  readonly newText: string;
  readonly nodeId: string;
  readonly operationIndex: number;
  readonly description: string;
}

export interface SupportedWritebackAnalysis {
  readonly supported: true;
  readonly file: string;
  readonly fileHash: string;
  readonly edits: readonly TsxTextEdit[];
  readonly explanation: string;
}

export interface UnsupportedWritebackAnalysis {
  readonly supported: false;
  readonly reason: WritebackUnsupportedReason;
  readonly explanation: string;
  readonly nodeId?: string;
  readonly operationIndex?: number;
}

export type WritebackAnalysis = SupportedWritebackAnalysis | UnsupportedWritebackAnalysis;

export interface AnalyzeTsxWritebackInput {
  readonly relativeFile: string;
  readonly sourceText: string;
  readonly sourceMap: SourceMapSpec;
  readonly document: DeckSpec;
  readonly patch: DeckPatch;
  readonly patternAdapters?: readonly PatternSourceEditAdapter[];
}

interface TargetElement {
  readonly node: JsxElement | JsxSelfClosingElement;
  readonly opening: JsxOpeningLikeElement;
  readonly idKind: "static" | "dynamic" | "missing";
  readonly id?: string;
  readonly primitive?: PrimitiveType;
}

const primitiveByImport = Object.freeze({
  Deck: "deck",
  Slide: "slide",
  ThemeProvider: "theme",
  Box: "box",
  Row: "box",
  Column: "box",
  Stack: "box",
  Grid: "box",
  Text: "text",
  Shape: "shape",
  Line: "line",
  Image: "image",
  Notes: "notes",
  Table: "table",
  Chart: "chart",
  Group: "group",
  Connector: "connector",
  Span: "span",
  Strong: "span",
  Em: "span",
  Link: "span",
  List: "list",
  ListItem: "item",
} satisfies Readonly<Record<string, PrimitiveType>>);

function sha256(text: string): string {
  return createHash("sha256").update(text).digest("hex");
}

function unsupported(
  reason: WritebackUnsupportedReason,
  explanation: string,
  details: { nodeId?: string; operationIndex?: number } = {},
): UnsupportedWritebackAnalysis {
  return { supported: false, reason, explanation, ...details };
}

function targetIdOf(operation: DeckOperation): string {
  return operation.type === "insert-child" ? operation.parentId : operation.targetId;
}

const primitiveModules = new Set(["pptx-ui", "pptx-ui/jsx", "@pptx-ui/core/jsx", "@pptx-ui/react"]);

function importedPrimitives(sourceFile: SourceFile): Map<string, PrimitiveType> {
  const imports = new Map<string, PrimitiveType>();
  for (const statement of sourceFile.statements) {
    if (
      !ast.isImportDeclaration(statement) ||
      !ast.isStringLiteral(statement.moduleSpecifier) ||
      !primitiveModules.has(statement.moduleSpecifier.text) ||
      statement.importClause?.phaseModifier === SyntaxKind.TypeKeyword ||
      !statement.importClause?.namedBindings ||
      !ast.isNamedImports(statement.importClause.namedBindings)
    )
      continue;
    for (const specifier of statement.importClause.namedBindings.elements) {
      if (specifier.isTypeOnly) continue;
      const imported = specifier.propertyName?.text ?? specifier.name.text;
      const primitive = primitiveByImport[imported as keyof typeof primitiveByImport];
      if (Object.hasOwn(primitiveByImport, imported) && primitive) imports.set(specifier.name.text, primitive);
    }
  }
  return imports;
}

function staticId(opening: JsxOpeningLikeElement): { kind: TargetElement["idKind"]; value?: string } {
  const id = opening.attributes.properties.find(
    (property): property is JsxAttribute =>
      ast.isJsxAttribute(property) && ast.isIdentifier(property.name) && property.name.text === "id",
  );
  if (!id) return { kind: "missing" };
  if (!id.initializer) return { kind: "dynamic" };
  if (ast.isStringLiteral(id.initializer)) return { kind: "static", value: id.initializer.text };
  if (
    ast.isJsxExpression(id.initializer) &&
    id.initializer.expression &&
    ast.isStringLiteral(id.initializer.expression)
  ) {
    return { kind: "static", value: id.initializer.expression.text };
  }
  return { kind: "dynamic" };
}

function collectTargets(sourceFile: SourceFile): TargetElement[] {
  const primitives = importedPrimitives(sourceFile);
  const targets: TargetElement[] = [];
  function visit(node: Node): void {
    if (ast.isJsxElement(node) || ast.isJsxSelfClosingElement(node)) {
      const opening = ast.isJsxElement(node) ? node.openingElement : node;
      const id = staticId(opening);
      const tag = ast.isIdentifier(opening.tagName) ? opening.tagName.text : undefined;
      const primitive = tag === undefined ? undefined : primitives.get(tag);
      const target: TargetElement = {
        node,
        opening,
        idKind: id.kind,
        ...(id.value === undefined ? {} : { id: id.value }),
        ...(primitive === undefined ? {} : { primitive }),
      };
      targets.push(target);
    }
    node.forEachChild(visit);
  }
  visit(sourceFile);
  return targets;
}

function mappedPosition(sourceFile: SourceFile, entry: SourceMapEntry): number | undefined {
  const location = entry.invocation ?? entry.authored;
  if (!location) return undefined;
  try {
    return sourceFile.getPositionOfLineAndCharacter(location.startLine - 1, location.startColumn - 1);
  } catch {
    return undefined;
  }
}

function findTarget(
  targets: readonly TargetElement[],
  sourceFile: SourceFile,
  id: string,
  entry: SourceMapEntry,
): TargetElement | UnsupportedWritebackAnalysis {
  const exact = targets.filter((target) => target.idKind === "static" && target.id === id);
  if (exact.length > 1)
    return unsupported("AMBIGUOUS_TARGET", `Multiple JSX elements have the literal id ${JSON.stringify(id)}.`, {
      nodeId: id,
    });
  if (exact.length === 1) return exact[0]!;
  const position = mappedPosition(sourceFile, entry);
  const mapped =
    position === undefined
      ? []
      : targets
          .filter((target) => target.node.getStart(sourceFile) <= position && target.node.getEnd() >= position)
          .sort(
            (left, right) => left.node.getEnd() - left.node.getStart() - (right.node.getEnd() - right.node.getStart()),
          );
  const nearest = mapped[0];
  if (nearest?.idKind === "dynamic")
    return unsupported("DYNAMIC_ID", `Mapped JSX target for ${id} has a non-literal id.`, { nodeId: id });
  return unsupported("AMBIGUOUS_TARGET", `No unique JSX element has the literal id ${JSON.stringify(id)}.`, {
    nodeId: id,
  });
}

type Literal = {
  readonly value: string | number | boolean;
  readonly start: number;
  readonly end: number;
  readonly oldText: string;
};

function literalInitializer(attribute: JsxAttribute, sourceFile: SourceFile): Literal | undefined {
  const initializer = attribute.initializer;
  if (!initializer) {
    return {
      value: true,
      start: attribute.getStart(sourceFile),
      end: attribute.getEnd(),
      oldText: attribute.getText(sourceFile),
    };
  }
  if (ast.isStringLiteral(initializer)) {
    return {
      value: initializer.text,
      start: initializer.getStart(sourceFile),
      end: initializer.getEnd(),
      oldText: initializer.getText(sourceFile),
    };
  }
  if (!ast.isJsxExpression(initializer) || !initializer.expression) return undefined;
  const value = initializer.expression;
  if (ast.isStringLiteral(value)) {
    return {
      value: value.text,
      start: initializer.getStart(sourceFile),
      end: initializer.getEnd(),
      oldText: initializer.getText(sourceFile),
    };
  }
  if (ast.isNumericLiteral(value)) {
    return {
      value: Number(value.text),
      start: initializer.getStart(sourceFile),
      end: initializer.getEnd(),
      oldText: initializer.getText(sourceFile),
    };
  }
  if (
    ast.isPrefixUnaryExpression(value) &&
    (value.operator === SyntaxKind.MinusToken || value.operator === SyntaxKind.PlusToken) &&
    ast.isNumericLiteral(value.operand)
  ) {
    const magnitude = Number(value.operand.text);
    return {
      value: value.operator === SyntaxKind.MinusToken ? -magnitude : magnitude,
      start: initializer.getStart(sourceFile),
      end: initializer.getEnd(),
      oldText: initializer.getText(sourceFile),
    };
  }
  if (value.kind === SyntaxKind.TrueKeyword || value.kind === SyntaxKind.FalseKeyword) {
    return {
      value: value.kind === SyntaxKind.TrueKeyword,
      start: initializer.getStart(sourceFile),
      end: initializer.getEnd(),
      oldText: initializer.getText(sourceFile),
    };
  }
  return undefined;
}

function semanticProp(document: DeckSpec, id: string, key: string): unknown {
  const node = document.structure.nodes[id];
  if (!node) return undefined;
  if (key in node.props) return node.props[key];
  const asset = document.assets[id];
  return asset?.[key as keyof typeof asset];
}

function encodedLiteral(value: string | number | boolean): string {
  return `{${typeof value === "string" ? JSON.stringify(value) : String(value)}}`;
}

function importedComponentNames(sourceFile: SourceFile, component: string): Set<string> {
  const names = new Set<string>();
  for (const statement of sourceFile.statements) {
    if (
      !ast.isImportDeclaration(statement) ||
      !statement.importClause?.namedBindings ||
      !ast.isNamedImports(statement.importClause.namedBindings)
    )
      continue;
    for (const specifier of statement.importClause.namedBindings.elements) {
      if ((specifier.propertyName?.text ?? specifier.name.text) === component) names.add(specifier.name.text);
    }
  }
  return names;
}

function literalExpressionValue(value: Expression): PatternLiteralValue | undefined {
  if (ast.isStringLiteral(value) || ast.isNoSubstitutionTemplateLiteral(value)) return value.text;
  if (
    ast.isPrefixUnaryExpression(value) &&
    value.operator === SyntaxKind.MinusToken &&
    ast.isNumericLiteral(value.operand)
  ) {
    return -Number(value.operand.text);
  }
  if (ast.isNumericLiteral(value)) return Number(value.text);
  if (value.kind === SyntaxKind.TrueKeyword) return true;
  if (value.kind === SyntaxKind.FalseKeyword) return false;
  return undefined;
}

function literalObject(value: Expression): Record<string, PatternLiteralValue> | undefined {
  if (!ast.isObjectLiteralExpression(value)) return undefined;
  const output: Record<string, PatternLiteralValue> = Object.create(null);
  for (const property of value.properties) {
    if (!ast.isPropertyAssignment(property)) return undefined;
    const name = ast.isIdentifier(property.name) || ast.isStringLiteral(property.name) ? property.name.text : undefined;
    const item = literalExpressionValue(property.initializer);
    if (name === undefined || item === undefined || Object.hasOwn(output, name)) return undefined;
    output[name] = item;
  }
  return output;
}

function literalArrayAttribute(
  target: TargetElement,
  prop: string,
):
  | {
      readonly attribute: JsxAttribute;
      readonly array: ArrayLiteralExpression;
      readonly items: Record<string, PatternLiteralValue>[];
    }
  | undefined {
  const attributes = target.opening.attributes.properties.filter(
    (property): property is JsxAttribute =>
      ast.isJsxAttribute(property) && ast.isIdentifier(property.name) && property.name.text === prop,
  );
  if (attributes.length !== 1) return undefined;
  const initializer = attributes[0]!.initializer;
  if (
    !initializer ||
    !ast.isJsxExpression(initializer) ||
    !initializer.expression ||
    !ast.isArrayLiteralExpression(initializer.expression)
  )
    return undefined;
  const items = initializer.expression.elements.map((element) => literalObject(element));
  if (items.some((item) => item === undefined)) return undefined;
  return {
    attribute: attributes[0]!,
    array: initializer.expression,
    items: items as Record<string, PatternLiteralValue>[],
  };
}

function equalPatternValue(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (typeof left !== "object" || left === null || typeof right !== "object" || right === null) return false;
  const leftEntries = Object.entries(left as Record<string, unknown>);
  const rightRecord = right as Record<string, unknown>;
  return (
    leftEntries.length === Object.keys(rightRecord).length &&
    leftEntries.every(([key, value]) => Object.is(value, rightRecord[key]))
  );
}

function encodePatternObject(item: Readonly<Record<string, PatternLiteralValue>>): string {
  return `{ ${Object.entries(item)
    .map(([key, value]) => {
      const encodedKey =
        key === "__proto__" ? `[${JSON.stringify(key)}]` : /^[$A-Z_a-z][$\w]*$/u.test(key) ? key : JSON.stringify(key);
      return `${encodedKey}: ${typeof value === "string" ? JSON.stringify(value) : String(value)}`;
    })
    .join(", ")} }`;
}

function analyzePatternWriteback(
  input: AnalyzeTsxWritebackInput,
  sourceFile: SourceFile,
  targets: readonly TargetElement[],
  currentHash: string,
  adapter: PatternSourceEditAdapter,
): WritebackAnalysis {
  type ArrayPatternSourceEdit = Exclude<PatternSourceEdit, { readonly kind: "prop" }>;
  const plan = adapter.mapPatch(input.document, input.patch);
  if (!plan)
    return unsupported("COMPONENT_BOUNDARY", `${adapter.component} adapter does not own every requested operation.`);
  const componentNames = importedComponentNames(sourceFile, adapter.component);
  const candidates = targets.filter((target) => target.id === plan.invocationId && target.idKind === "static");
  if (candidates.length !== 1)
    return unsupported("AMBIGUOUS_TARGET", `No unique ${adapter.component} invocation has id ${plan.invocationId}.`);
  const target = candidates[0]!;
  const tag = ast.isIdentifier(target.opening.tagName) ? target.opening.tagName.text : undefined;
  if (!tag || !componentNames.has(tag))
    return unsupported("COMPONENT_BOUNDARY", `Mapped invocation is not an imported ${adapter.component}.`);
  if (hasSpread(target))
    return unsupported("NON_LITERAL", `${adapter.component} invocation contains a spread attribute.`);
  const edits: TsxTextEdit[] = [];
  const arrayEdits = new Map<string, ArrayPatternSourceEdit[]>();

  for (const [operationIndex, edit] of plan.edits.entries()) {
    if (edit.kind !== "prop") {
      const list = arrayEdits.get(edit.prop) ?? [];
      list.push(edit);
      arrayEdits.set(edit.prop, list);
      continue;
    }
    const attributes = target.opening.attributes.properties.filter(
      (property): property is JsxAttribute =>
        ast.isJsxAttribute(property) && ast.isIdentifier(property.name) && property.name.text === edit.prop,
    );
    if (attributes.length !== 1)
      return unsupported("AMBIGUOUS_TARGET", `Invocation prop ${edit.prop} must exist exactly once.`, {
        operationIndex,
      });
    const literal = literalInitializer(attributes[0]!, sourceFile);
    if (!literal)
      return unsupported("NON_LITERAL", `Invocation prop ${edit.prop} is not a literal.`, { operationIndex });
    if (!Object.is(literal.value, edit.current))
      return unsupported("VALUE_MISMATCH", `Invocation prop ${edit.prop} does not match DeckSpec.`, { operationIndex });
    edits.push({
      start: literal.start,
      end: literal.end,
      oldText: literal.oldText,
      newText: encodedLiteral(edit.next),
      nodeId: plan.invocationId,
      operationIndex,
      description: `Set ${adapter.component} prop ${edit.prop}`,
    });
  }

  for (const [prop, planned] of arrayEdits) {
    const literal = literalArrayAttribute(target, prop);
    if (!literal)
      return unsupported(
        "NON_LITERAL",
        `${adapter.component} prop ${prop} must be a literal array of literal objects.`,
      );
    const originalItems = literal.items.map((item) => ({ ...item }));
    const items = literal.items.map((item) => ({ ...item }));
    for (const edit of planned) {
      const itemId = edit.kind === "array-item-insert" ? edit.item.id : edit.itemId;
      if (typeof itemId !== "string") return unsupported("NON_LITERAL", `${prop} items require literal string ids.`);
      const index = items.findIndex((item) => item.id === itemId);
      const originalIndex = originalItems.findIndex((item) => item.id === itemId);
      if (edit.kind === "array-item-field") {
        if (index < 0 || originalIndex < 0) return unsupported("AMBIGUOUS_TARGET", `No ${prop} item has id ${itemId}.`);
        const actual = originalItems[originalIndex]![edit.field] ?? (edit.field === "tone" ? "primary" : undefined);
        if (!Object.is(actual, edit.current))
          return unsupported("VALUE_MISMATCH", `${prop}.${itemId}.${edit.field} does not match DeckSpec.`);
        items[index]![edit.field] = edit.next;
      } else if (edit.kind === "array-item-remove") {
        if (index < 0 || originalIndex < 0) return unsupported("AMBIGUOUS_TARGET", `No ${prop} item has id ${itemId}.`);
        const actual = {
          ...originalItems[originalIndex],
          ...(originalItems[originalIndex]!.tone === undefined ? { tone: "primary" } : {}),
        };
        if (!equalPatternValue(actual, edit.current))
          return unsupported("VALUE_MISMATCH", `${prop} item ${itemId} does not match DeckSpec.`);
        items.splice(index, 1);
      } else {
        if (index >= 0) return unsupported("AMBIGUOUS_TARGET", `${prop} already contains item ${itemId}.`);
        const insertionIndex = edit.index ?? items.length;
        if (!Number.isSafeInteger(insertionIndex) || insertionIndex < 0 || insertionIndex > items.length) {
          return unsupported("AMBIGUOUS_TARGET", `${prop} insertion index is out of bounds.`);
        }
        items.splice(insertionIndex, 0, { ...edit.item });
      }
    }
    edits.push({
      start: literal.array.getStart(sourceFile),
      end: literal.array.getEnd(),
      oldText: literal.array.getText(sourceFile),
      newText: `[${items.map(encodePatternObject).join(", ")}]`,
      nodeId: plan.invocationId,
      operationIndex: 0,
      description: `Update adapter-owned ${adapter.component} ${prop} literal`,
    });
  }
  const ordered = edits.sort((left, right) => left.start - right.start || left.end - right.end);
  for (let index = 1; index < ordered.length; index += 1) {
    if (ordered[index]!.start < ordered[index - 1]!.end) {
      return unsupported("AMBIGUOUS_TARGET", "DeckPatch produces overlapping source edits.");
    }
  }
  return {
    supported: true,
    file: input.relativeFile,
    fileHash: currentHash,
    edits: ordered,
    explanation: `${adapter.component} adapter ${adapter.id}@${adapter.version} mapped ${plan.edits.length} operation${plan.edits.length === 1 ? "" : "s"}.`,
  };
}

function textLiteral(target: TargetElement, sourceFile: SourceFile): Literal | UnsupportedWritebackAnalysis {
  if (!ast.isJsxElement(target.node)) return unsupported("NON_LITERAL", "A self-closing <Text> has no literal child.");
  const meaningful = target.node.children.filter(
    (child) => !(ast.isJsxText(child) && child.getText(sourceFile).trim().length === 0),
  );
  if (meaningful.length !== 1)
    return unsupported("NON_LITERAL", "<Text> must have exactly one string or number literal child.");
  const child = meaningful[0]!;
  if (ast.isJsxText(child)) {
    const oldText = child.getText(sourceFile);
    if (/\r|\n/u.test(oldText))
      return unsupported(
        "NON_LITERAL",
        "Multiline JSX text is not rewritten because whitespace normalization is ambiguous.",
      );
    return { value: oldText, start: child.getStart(sourceFile), end: child.getEnd(), oldText };
  }
  if (!ast.isJsxExpression(child) || !child.expression)
    return unsupported("NON_LITERAL", "<Text> child is an expression, not a literal.");
  const value = child.expression;
  if (ast.isStringLiteral(value)) {
    return {
      value: value.text,
      start: child.getStart(sourceFile),
      end: child.getEnd(),
      oldText: child.getText(sourceFile),
    };
  }
  if (ast.isNumericLiteral(value)) {
    return {
      value: Number(value.text),
      start: child.getStart(sourceFile),
      end: child.getEnd(),
      oldText: child.getText(sourceFile),
    };
  }
  if (
    ast.isPrefixUnaryExpression(value) &&
    (value.operator === SyntaxKind.MinusToken || value.operator === SyntaxKind.PlusToken) &&
    ast.isNumericLiteral(value.operand)
  ) {
    const magnitude = Number(value.operand.text);
    return {
      value: value.operator === SyntaxKind.MinusToken ? -magnitude : magnitude,
      start: child.getStart(sourceFile),
      end: child.getEnd(),
      oldText: child.getText(sourceFile),
    };
  }
  return unsupported("NON_LITERAL", "<Text> child is an expression, not a string or number literal.");
}

function hasSpread(target: TargetElement): boolean {
  return target.opening.attributes.properties.some((property) => ast.isJsxSpreadAttribute(property));
}

/** Parses TSX without importing or executing it and returns exact, bounded literal edits. */
export function analyzeTsxWriteback(input: AnalyzeTsxWritebackInput): WritebackAnalysis {
  return analyzeTsxPatches(input, [input.patch])[0]!;
}

// Inspecting a slide evaluates independent edits against one parsed source snapshot.
function analyzeTsxPatches(
  input: Omit<AnalyzeTsxWritebackInput, "patch">,
  patches: readonly DeckPatch[],
): WritebackAnalysis[] {
  try {
    validateSourceMapSpec(input.sourceMap, input.document);
  } catch (error) {
    return patches.map(() => unsupported("REVISION_MISMATCH", error instanceof Error ? error.message : String(error)));
  }
  const currentHash = sha256(input.sourceText);
  const file = "/deck.tsx";
  using compiler = new API();
  using snapshot = compiler.createSnapshot({
    fileSystem: createFileSystem([[file, input.sourceText]]),
    createPrograms: [
      { rootFiles: [file], compilerOptions: { jsx: JsxEmit.Preserve, noResolve: true, noLib: true, types: [] } },
    ],
  });
  const program = snapshot.operation.createdPrograms[0];
  const parseError = program.getSyntacticDiagnostics(file)[0];
  const sourceFile = program.getSourceFile(file);
  if (!sourceFile) throw new Error("TypeScript could not read the source snapshot.");
  const targets = parseError ? [] : collectTargets(sourceFile);
  return patches.map((patch) => {
    if (patch.baseRevision && patch.baseRevision !== input.document.provenance.revision) {
      return unsupported("REVISION_MISMATCH", "DeckPatch baseRevision does not match the analyzed DeckSpec revision.");
    }
    if (parseError) return unsupported("PARSE_ERROR", flattenDiagnosticMessage(parseError, "\n"));
    return analyzePreparedPatch({ ...input, patch }, sourceFile, targets, currentHash);
  });
}

function analyzePreparedPatch(
  input: AnalyzeTsxWritebackInput,
  sourceFile: SourceFile,
  targets: readonly TargetElement[],
  currentHash: string,
): WritebackAnalysis {
  const edits: TsxTextEdit[] = [];

  const invocationEntries = input.patch.operations.map(
    (operation) => input.sourceMap.sources[targetIdOf(operation)]?.invocation,
  );
  if (invocationEntries.some((entry) => entry !== undefined)) {
    if (invocationEntries.some((entry) => entry === undefined)) {
      return unsupported(
        "COMPONENT_BOUNDARY",
        "A single write-back preview cannot mix primitive and component-adapter operations.",
      );
    }
    const invocations = invocationEntries as NonNullable<SourceMapEntry["invocation"]>[];
    const first = invocations[0];
    if (!first) return unsupported("NO_SOURCE_MAPPING", "Component write-back has no mapped operation.");
    if (
      invocations.some(
        (entry) =>
          entry.component !== first.component || entry.file !== first.file || entry.fileHash !== first.fileHash,
      )
    ) {
      return unsupported("COMPONENT_BOUNDARY", "Component operations do not share one mapped invocation.");
    }
    if (first.file !== input.relativeFile)
      return unsupported("PATH_MISMATCH", `Component invocation is not mapped to ${input.relativeFile}.`);
    if (first.fileHash !== currentHash)
      return unsupported("STALE_SOURCE", `Source hash for ${input.relativeFile} changed after mapping.`);
    const adapter = input.patternAdapters?.find((candidate) => candidate.component === first.component);
    if (!adapter)
      return unsupported("COMPONENT_BOUNDARY", `${first.component ?? "Component"} has no registered edit adapter.`);
    return analyzePatternWriteback(input, sourceFile, targets, currentHash, adapter);
  }

  for (const [operationIndex, operation] of input.patch.operations.entries()) {
    const nodeId = targetIdOf(operation);
    const entry = input.sourceMap.sources[nodeId];
    if (!entry)
      return unsupported("NO_SOURCE_MAPPING", `Node ${nodeId} has no explicit source mapping.`, {
        nodeId,
        operationIndex,
      });
    const location = entry.invocation ?? entry.authored;
    if (!location || location.file !== input.relativeFile) {
      return unsupported("PATH_MISMATCH", `Node ${nodeId} is not mapped to ${input.relativeFile}.`, {
        nodeId,
        operationIndex,
      });
    }
    if (location.fileHash !== currentHash) {
      return unsupported("STALE_SOURCE", `Source hash for ${input.relativeFile} changed after mapping.`, {
        nodeId,
        operationIndex,
      });
    }
    if (entry.invocation) {
      return unsupported(
        "COMPONENT_BOUNDARY",
        `Node ${nodeId} was expanded from ${entry.invocation.component ?? "a component"}; a registered adapter is required.`,
        { nodeId, operationIndex },
      );
    }
    const found = findTarget(targets, sourceFile, nodeId, entry);
    if ("supported" in found) return { ...found, operationIndex };
    const target = found;
    const semanticNode = input.document.structure.nodes[nodeId];
    if (!semanticNode)
      return unsupported("NO_SOURCE_MAPPING", `DeckSpec does not contain mapped node ${nodeId}.`, {
        nodeId,
        operationIndex,
      });
    if (!target.primitive || target.primitive !== semanticNode.type) {
      return unsupported("COMPONENT_BOUNDARY", `Mapped target ${nodeId} is not the expected imported primitive.`, {
        nodeId,
        operationIndex,
      });
    }
    if (hasSpread(target))
      return unsupported("NON_LITERAL", `Mapped target ${nodeId} contains a spread attribute.`, {
        nodeId,
        operationIndex,
      });

    if (operation.type === "set-text") {
      if (semanticNode.type !== "text")
        return unsupported("UNSUPPORTED_OPERATION", "set-text write-back is limited to primitive <Text> nodes.", {
          nodeId,
          operationIndex,
        });
      const literal = textLiteral(target, sourceFile);
      if ("supported" in literal) return { ...literal, nodeId, operationIndex };
      const currentText = input.document.data[nodeId];
      if (String(literal.value) !== currentText) {
        return unsupported(
          "VALUE_MISMATCH",
          `Literal text for ${nodeId} does not match the pre-patch DeckSpec value.`,
          { nodeId, operationIndex },
        );
      }
      edits.push({
        start: literal.start,
        end: literal.end,
        oldText: literal.oldText,
        newText: `{${JSON.stringify(operation.text)}}`,
        nodeId,
        operationIndex,
        description: `Set literal text of ${nodeId}`,
      });
      continue;
    }

    if (operation.type === "set-props") {
      if ((operation.unset?.length ?? 0) > 0) {
        return unsupported("UNSUPPORTED_OPERATION", "Removing props requires a pattern-specific adapter.", {
          nodeId,
          operationIndex,
        });
      }
      for (const [key, nextValue] of Object.entries(operation.props ?? {})) {
        if (
          key === "id" ||
          (typeof nextValue !== "string" && typeof nextValue !== "number" && typeof nextValue !== "boolean") ||
          !Number.isFinite(typeof nextValue === "number" ? nextValue : 0)
        ) {
          return unsupported(
            "UNSUPPORTED_PROP",
            `Prop ${key} is not an editable string, finite number, or boolean literal.`,
            { nodeId, operationIndex },
          );
        }
        const matching = target.opening.attributes.properties.filter(
          (property): property is JsxAttribute =>
            ast.isJsxAttribute(property) && ast.isIdentifier(property.name) && property.name.text === key,
        );
        if (matching.length !== 1)
          return unsupported("AMBIGUOUS_TARGET", `Prop ${key} must exist exactly once on ${nodeId}.`, {
            nodeId,
            operationIndex,
          });
        const literal = literalInitializer(matching[0]!, sourceFile);
        if (!literal)
          return unsupported("NON_LITERAL", `Prop ${key} on ${nodeId} is not a literal.`, { nodeId, operationIndex });
        if (!Object.is(literal.value, semanticProp(input.document, nodeId, key))) {
          return unsupported(
            "VALUE_MISMATCH",
            `Literal prop ${key} on ${nodeId} does not match the pre-patch DeckSpec value.`,
            { nodeId, operationIndex },
          );
        }
        const replaceWholeAttribute = matching[0]!.initializer === undefined;
        edits.push({
          start: replaceWholeAttribute ? matching[0]!.getStart(sourceFile) : literal.start,
          end: replaceWholeAttribute ? matching[0]!.getEnd() : literal.end,
          oldText: replaceWholeAttribute ? matching[0]!.getText(sourceFile) : literal.oldText,
          newText: replaceWholeAttribute ? `${key}=${encodedLiteral(nextValue)}` : encodedLiteral(nextValue),
          nodeId,
          operationIndex,
          description: `Set literal prop ${key} of ${nodeId}`,
        });
      }
      continue;
    }

    return unsupported("UNSUPPORTED_OPERATION", `${operation.type} requires a registered pattern adapter.`, {
      nodeId,
      operationIndex,
    });
  }

  const ordered = [...edits].sort((left, right) => left.start - right.start || left.end - right.end);
  for (let index = 1; index < ordered.length; index += 1) {
    if (ordered[index]!.start < ordered[index - 1]!.end) {
      return unsupported("AMBIGUOUS_TARGET", "DeckPatch produces overlapping source edits.");
    }
  }
  return Object.freeze({
    supported: true,
    file: input.relativeFile,
    fileHash: currentHash,
    edits: Object.freeze(ordered),
    explanation: `${ordered.length} literal source edit${ordered.length === 1 ? "" : "s"} can be previewed safely.`,
  });
}

export function applyTsxTextEdits(sourceText: string, edits: readonly TsxTextEdit[]): string {
  let result = sourceText;
  for (const edit of [...edits].sort((left, right) => right.start - left.start)) {
    if (result.slice(edit.start, edit.end) !== edit.oldText)
      throw new Error(`Source edit no longer matches ${edit.nodeId}.`);
    result = result.slice(0, edit.start) + edit.newText + result.slice(edit.end);
  }
  return result;
}

export interface TsxWritebackPreview extends SupportedWritebackAnalysis {
  readonly token: string;
  readonly diff: string;
}

export interface TsxWritebackServiceOptions {
  readonly projectRoot: string;
  /** Validate the staged sibling file before replacement. sourceFile is the authored path. */
  readonly validate?: (context: {
    readonly file: string;
    readonly sourceFile: string;
    readonly sourceText: string;
  }) => void | Promise<void>;
}

interface PendingAnalysis {
  readonly expiresAt: number;
  readonly analysis: SupportedWritebackAnalysis;
  readonly sourceText: string;
  readonly nextText: string;
}

function assertRelativeFile(value: string): void {
  if (!value || isAbsolute(value) || value.split(/[\\/]/u).includes(".."))
    throw new Error("TSX write-back requires a project-relative file.");
}

function unifiedDiff(file: string, before: string, after: string): string {
  const oldLines = before.split(/(?<=\n)/u);
  const newLines = after.split(/(?<=\n)/u);
  let prefix = 0;
  while (prefix < oldLines.length && prefix < newLines.length && oldLines[prefix] === newLines[prefix]) prefix += 1;
  let suffix = 0;
  while (
    suffix < oldLines.length - prefix &&
    suffix < newLines.length - prefix &&
    oldLines[oldLines.length - 1 - suffix] === newLines[newLines.length - 1 - suffix]
  )
    suffix += 1;
  const contextStart = Math.max(0, prefix - 3);
  const oldEnd = Math.min(oldLines.length, oldLines.length - suffix + 3);
  const newEnd = Math.min(newLines.length, newLines.length - suffix + 3);
  const lines = [
    `--- a/${file}`,
    `+++ b/${file}`,
    `@@ -${contextStart + 1},${oldEnd - contextStart} +${contextStart + 1},${newEnd - contextStart} @@`,
  ];
  for (let index = contextStart; index < prefix; index += 1) lines.push(` ${oldLines[index]!.replace(/\n$/u, "")}`);
  for (let index = prefix; index < oldLines.length - suffix; index += 1)
    lines.push(`-${oldLines[index]!.replace(/\n$/u, "")}`);
  for (let index = prefix; index < newLines.length - suffix; index += 1)
    lines.push(`+${newLines[index]!.replace(/\n$/u, "")}`);
  for (let index = Math.max(prefix, newLines.length - suffix); index < newEnd; index += 1)
    lines.push(` ${newLines[index]!.replace(/\n$/u, "")}`);
  return `${lines.join("\n")}\n`;
}

// Services sharing a process must serialize the final revision check and rename.
const committingFiles = new Set<string>();

/** In-memory, hash-bound, project-root-confined preview/confirm/apply transaction. */
export class TsxWritebackService {
  readonly #projectRoot: string;
  readonly #validate?: TsxWritebackServiceOptions["validate"];
  readonly #pending = new Map<string, PendingAnalysis>();

  constructor(options: TsxWritebackServiceOptions) {
    if (!isAbsolute(options.projectRoot)) throw new Error("TSX write-back projectRoot must be absolute.");
    this.#projectRoot = resolve(options.projectRoot);
    this.#validate = options.validate;
  }

  async #resolveFile(relativeFile: string): Promise<string> {
    assertRelativeFile(relativeFile);
    const file = resolve(this.#projectRoot, relativeFile);
    const difference = relative(this.#projectRoot, file);
    if (difference.startsWith("..") || isAbsolute(difference))
      throw new Error("TSX write-back path escapes projectRoot.");
    const rootReal = await realpath(this.#projectRoot);
    let segment = this.#projectRoot;
    for (const part of relativeFile.split(/[\\/]/u)) {
      segment = resolve(segment, part);
      if ((await lstat(segment)).isSymbolicLink()) throw new Error("TSX write-back refuses symbolic links.");
    }
    const fileStat = await lstat(file);
    if (fileStat.isSymbolicLink()) throw new Error("TSX write-back refuses symbolic links.");
    const fileReal = await realpath(file);
    const realDifference = relative(rootReal, fileReal);
    if (realDifference.startsWith("..") || isAbsolute(realDifference))
      throw new Error("TSX write-back real path escapes projectRoot.");
    return file;
  }

  async preview(input: Omit<AnalyzeTsxWritebackInput, "sourceText">): Promise<WritebackAnalysis | TsxWritebackPreview> {
    const file = await this.#resolveFile(input.relativeFile);
    const sourceText = await readFile(file, "utf8");
    const analysis = analyzeTsxWriteback({ ...input, sourceText });
    if (!analysis.supported) return analysis;
    const nextText = applyTsxTextEdits(sourceText, analysis.edits);
    const token = randomBytes(24).toString("base64url");
    const now = Date.now();
    for (const [pendingToken, pending] of this.#pending) {
      if (pending.expiresAt <= now) this.#pending.delete(pendingToken);
    }
    if (this.#pending.size >= 64) this.#pending.delete(this.#pending.keys().next().value!);
    this.#pending.set(token, { analysis, sourceText, nextText, expiresAt: now + 15 * 60_000 });
    return Object.freeze({ ...analysis, token, diff: unifiedDiff(input.relativeFile, sourceText, nextText) });
  }

  async analyzePatches(
    input: Omit<AnalyzeTsxWritebackInput, "sourceText" | "patch">,
    patches: readonly DeckPatch[],
  ): Promise<WritebackAnalysis[]> {
    const file = await this.#resolveFile(input.relativeFile);
    return analyzeTsxPatches({ ...input, sourceText: await readFile(file, "utf8") }, patches);
  }

  async prepareAnalysis(input: Omit<AnalyzeTsxWritebackInput, "sourceText" | "patch">) {
    const file = await this.#resolveFile(input.relativeFile);
    const sourceText = await readFile(file, "utf8");
    return (patch: DeckPatch) => analyzeTsxWriteback({ ...input, sourceText, patch });
  }

  async analyze(input: Omit<AnalyzeTsxWritebackInput, "sourceText">): Promise<WritebackAnalysis> {
    return (await this.prepareAnalysis(input))(input.patch);
  }

  async apply(
    token: string,
    confirmed: boolean,
  ): Promise<
    { readonly applied: true; readonly fileHash: string } | { readonly applied: false; readonly cancelled: true }
  > {
    const pending = this.#pending.get(token);
    this.#pending.delete(token);
    if (!pending || pending.expiresAt <= Date.now())
      throw new Error("TSX write-back analysis token is invalid, expired, or already used.");
    if (!confirmed) return { applied: false, cancelled: true };
    const file = await this.#resolveFile(pending.analysis.file);
    const current = await readFile(file, "utf8");
    if (sha256(current) !== pending.analysis.fileHash || current !== pending.sourceText) {
      throw new Error("STALE_SOURCE: source changed after diff analysis.");
    }
    const temporary = resolve(dirname(file), `.pptx-ui-writeback-${randomBytes(8).toString("hex")}-${basename(file)}`);
    const originalMode = (await stat(file)).mode;
    await writeFile(temporary, pending.nextText, { encoding: "utf8", flag: "wx", mode: 0o600 });
    try {
      await this.#validate?.({ file: temporary, sourceFile: file, sourceText: pending.nextText });
      await chmod(temporary, originalMode);
      if (committingFiles.has(file)) throw new Error("STALE_SOURCE: another write-back is committing this file.");
      committingFiles.add(file);
      try {
        const confirmedFile = await this.#resolveFile(pending.analysis.file);
        if ((await readFile(confirmedFile, "utf8")) !== pending.sourceText) {
          throw new Error("STALE_SOURCE: source changed after diff analysis.");
        }
        await rename(temporary, confirmedFile);
        return { applied: true, fileHash: sha256(pending.nextText) };
      } finally {
        committingFiles.delete(file);
      }
    } finally {
      await rm(temporary, { force: true });
    }
  }
}
