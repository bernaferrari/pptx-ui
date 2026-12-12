import { createHash } from "node:crypto";
import { inflateRawSync } from "node:zlib";
import JSZip from "jszip";
import { XMLBuilder, XMLParser } from "fast-xml-parser";
import { DECK_SPEC_FORMAT, DECK_SPEC_SCHEMA_VERSION, fromDeckSpec, type DeckSpec } from "@pptx-ui/core";
import { parseStudioCompileRequest, type StudioTarget } from "../studio-protocol/index.js";

export const OWNED_SOURCE_ENVELOPE_SCHEMA_VERSION = 1 as const;
export const OWNED_SOURCE_NAMESPACE = "https://pptx-ui.dev/ns/owned-deck-source/v1" as const;
export const OWNED_SOURCE_PART_NAME = "customXml/pptx-ui-deck-source.xml" as const;
export const OWNED_SOURCE_PROPERTIES_PART_NAME = "customXml/pptx-ui-deck-source-properties.xml" as const;
export const OWNED_SOURCE_RELATIONSHIP_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" as const;
export const OWNED_SOURCE_PROPERTIES_RELATIONSHIP_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" as const;
export const OWNED_SOURCE_CONTENT_TYPE = "application/vnd.pptx-ui.deckspec+xml" as const;
export const OWNED_SOURCE_PROPERTIES_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.customXmlProperties+xml" as const;
export const OWNED_SOURCE_MAX_PAYLOAD_BYTES = 5 * 1024 * 1024;

const PACKAGE_RELATIONSHIPS_PART = "_rels/.rels";
const CONTENT_TYPES_PART = "[Content_Types].xml";
const OWNED_SOURCE_RELATIONSHIPS_PART = "customXml/_rels/pptx-ui-deck-source.xml.rels";
const OWNED_SOURCE_ITEM_ID = "{50C59459-531A-4AF8-A9D0-505054585549}";
const utf8 = new TextEncoder();
const utf8Decoder = new TextDecoder("utf-8", { fatal: true });

export interface OwnedSourcePatternVersion {
  readonly id: string;
  readonly version: number;
}

export interface OwnedSourceGenerator {
  readonly package: string;
  readonly version: string;
}

export interface OwnedSourceMetadata {
  readonly target: StudioTarget;
  readonly targetComposerVersion: number;
  readonly patterns?: readonly OwnedSourcePatternVersion[];
  readonly generator?: OwnedSourceGenerator;
  /** Optional portable provenance URI. Local paths and file: URLs are rejected. */
  readonly externalSource?: string;
}

export interface OwnedSourceEnvelope {
  readonly schemaVersion: typeof OWNED_SOURCE_ENVELOPE_SCHEMA_VERSION;
  readonly deckSpecSchemaVersion: typeof DECK_SPEC_SCHEMA_VERSION;
  readonly deckSpecFormat: typeof DECK_SPEC_FORMAT;
  readonly revision: string;
  readonly payloadSha256: string;
  readonly target: StudioTarget;
  readonly targetComposerVersion: number;
  readonly patterns: readonly OwnedSourcePatternVersion[];
  readonly generator: OwnedSourceGenerator;
  readonly externalSource?: string;
  readonly canonicalPayload: Uint8Array;
}

export interface OwnedPptxSafetyLimits {
  readonly maxEntries?: number;
  readonly maxEntryUncompressedBytes?: number;
  readonly maxTotalUncompressedBytes?: number;
  readonly maxDecompressionRatio?: number;
  readonly maxEnvelopeBytes?: number;
  readonly maxPayloadBytes?: number;
}

export type OwnedPackageReadResult =
  | Readonly<{ status: "owned"; document: unknown; envelope: OwnedSourceEnvelope }>
  | Readonly<{ status: "no-source" }>
  | Readonly<{ status: "invalid"; code: OwnedPptxInvalidCode; message: string }>;

export type OwnedPptxInvalidCode =
  | "ZIP_INVALID"
  | "ZIP_ENCRYPTED"
  | "ZIP_LIMIT_EXCEEDED"
  | "ZIP_UNSAFE_PATH"
  | "ZIP_DUPLICATE_ENTRY"
  | "SOURCE_RELATIONSHIP_INVALID"
  | "SOURCE_PART_MISSING"
  | "SOURCE_CONTENT_TYPE_INVALID"
  | "SOURCE_DUPLICATE"
  | "ENVELOPE_INVALID"
  | "ENVELOPE_VERSION_UNSUPPORTED"
  | "PAYLOAD_TOO_LARGE"
  | "PAYLOAD_HASH_MISMATCH"
  | "DECKSPEC_INVALID";

const defaultLimits: Required<OwnedPptxSafetyLimits> = Object.freeze({
  maxEntries: 2_048,
  maxEntryUncompressedBytes: 32 * 1024 * 1024,
  maxTotalUncompressedBytes: 128 * 1024 * 1024,
  maxDecompressionRatio: 200,
  maxEnvelopeBytes: 7 * 1024 * 1024,
  maxPayloadBytes: OWNED_SOURCE_MAX_PAYLOAD_BYTES,
});

class OwnedPackageError extends Error {
  constructor(
    readonly code: OwnedPptxInvalidCode,
    message: string,
  ) {
    super(message);
    this.name = "OwnedPackageError";
  }
}

function stableJsonValue(value: unknown, seen: Set<object>): unknown {
  if (value === null || typeof value === "string" || typeof value === "boolean") return value;
  if (typeof value === "number") {
    if (!Number.isFinite(value)) throw new Error("DeckSpec contains a non-finite number.");
    return value;
  }
  if (Array.isArray(value)) {
    if (seen.has(value)) throw new Error("DeckSpec contains a cycle.");
    seen.add(value);
    const result = value.map((item) => stableJsonValue(item, seen));
    seen.delete(value);
    return result;
  }
  if (typeof value !== "object" || value === undefined) {
    throw new Error("DeckSpec contains a non-JSON value.");
  }
  if (seen.has(value)) throw new Error("DeckSpec contains a cycle.");
  seen.add(value);
  const result: Record<string, unknown> = {};
  for (const key of Object.keys(value).sort()) {
    const item = (value as Record<string, unknown>)[key];
    if (item === undefined) throw new Error("DeckSpec contains an undefined value.");
    result[key] = stableJsonValue(item, seen);
  }
  seen.delete(value);
  return result;
}

/** Stable UTF-8 JSON bytes: recursively sorted keys and no insignificant whitespace. */
export function canonicalDeckSpecBytes(document: DeckSpec): Uint8Array {
  return utf8.encode(JSON.stringify(stableJsonValue(document, new Set())));
}

function sha256(value: Uint8Array): string {
  return createHash("sha256").update(value).digest("hex");
}

function isPortableExternalSource(value: string): boolean {
  if (value.startsWith("file:")) return false;
  if (/^(?:[A-Za-z]:[\\/]|[\\/]{1,2})/u.test(value)) return false;
  try {
    const url = new URL(value);
    return url.protocol === "https:" || url.protocol === "http:";
  } catch {
    return false;
  }
}

function assertPortableDocument(document: DeckSpec, externalSource: string | undefined): void {
  if (externalSource !== undefined && !isPortableExternalSource(externalSource)) {
    throw new Error("Owned PPTX externalSource must be an http(s) URI, never a local path.");
  }
  if (
    document.provenance.source !== undefined &&
    (/^file:/iu.test(document.provenance.source) || /^(?:[A-Za-z]:[\\/]|[\\/]{1,2})/u.test(document.provenance.source))
  ) {
    throw new Error("Owned PPTX cannot embed a DeckSpec containing an absolute local source path.");
  }
  for (const asset of Object.values(document.assets)) {
    if (asset.src.startsWith("data:") || /^https?:\/\//iu.test(asset.src)) continue;
    throw new Error("Owned PPTX DeckSpec assets must be embedded data URIs or portable http(s) references.");
  }
}

function normalizePatterns(
  patterns: readonly OwnedSourcePatternVersion[] | undefined,
): readonly OwnedSourcePatternVersion[] {
  const result = [...(patterns ?? [])].sort(
    (left, right) => left.id.localeCompare(right.id) || left.version - right.version,
  );
  const ids = new Set<string>();
  for (const pattern of result) {
    if (
      !/^[a-z0-9][a-z0-9._-]{0,127}$/u.test(pattern.id) ||
      !Number.isSafeInteger(pattern.version) ||
      pattern.version <= 0
    ) {
      throw new Error("Owned PPTX pattern metadata is invalid.");
    }
    if (ids.has(pattern.id)) throw new Error(`Owned PPTX pattern metadata contains duplicate id ${pattern.id}.`);
    ids.add(pattern.id);
  }
  return Object.freeze(result.map((pattern) => Object.freeze({ id: pattern.id, version: pattern.version })));
}

export function createOwnedSourceEnvelope(document: DeckSpec, metadata: OwnedSourceMetadata): OwnedSourceEnvelope {
  try {
    parseStudioCompileRequest({
      schemaVersion: 1,
      document,
      target: metadata.target,
      sourceRevision: document.provenance.revision,
    });
    fromDeckSpec(document);
  } catch {
    throw new Error("Owned PPTX embedding requires a valid DeckSpec graph and semantic revision.");
  }
  assertPortableDocument(document, metadata.externalSource);
  if (!Number.isSafeInteger(metadata.targetComposerVersion) || metadata.targetComposerVersion <= 0) {
    throw new Error("Owned PPTX target composer version must be a positive integer.");
  }
  const canonicalPayload = canonicalDeckSpecBytes(document);
  if (canonicalPayload.byteLength > OWNED_SOURCE_MAX_PAYLOAD_BYTES) {
    throw new Error(
      `Owned PPTX DeckSpec exceeds the ${OWNED_SOURCE_MAX_PAYLOAD_BYTES}-byte uncompressed payload limit.`,
    );
  }
  const generator = metadata.generator ?? { package: "pptx-ui/render-pptx", version: "0.0.0-alpha.3" };
  if (!generator.package || !generator.version) throw new Error("Owned PPTX generator metadata is required.");
  return Object.freeze({
    schemaVersion: OWNED_SOURCE_ENVELOPE_SCHEMA_VERSION,
    deckSpecSchemaVersion: DECK_SPEC_SCHEMA_VERSION,
    deckSpecFormat: DECK_SPEC_FORMAT,
    revision: document.provenance.revision,
    payloadSha256: sha256(canonicalPayload),
    target: metadata.target,
    targetComposerVersion: metadata.targetComposerVersion,
    patterns: normalizePatterns(metadata.patterns),
    generator: Object.freeze({ package: generator.package, version: generator.version }),
    ...(metadata.externalSource === undefined ? {} : { externalSource: metadata.externalSource }),
    canonicalPayload,
  });
}

const xmlBuilder = new XMLBuilder({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  format: false,
  suppressEmptyNode: true,
});

export function serializeOwnedSourceEnvelope(
  document: DeckSpec,
  metadata: OwnedSourceMetadata,
): {
  readonly envelope: OwnedSourceEnvelope;
  readonly xml: Uint8Array;
} {
  const envelope = createOwnedSourceEnvelope(document, metadata);
  const patterns =
    envelope.patterns.length === 0
      ? undefined
      : {
          "pptxui:pattern": envelope.patterns.map((pattern) => ({ "@_id": pattern.id, "@_version": pattern.version })),
        };
  const source = {
    "?xml": { "@_version": "1.0", "@_encoding": "UTF-8", "@_standalone": "yes" },
    "pptxui:ownedDeckSource": {
      "@_xmlns:pptxui": OWNED_SOURCE_NAMESPACE,
      "@_schemaVersion": envelope.schemaVersion,
      "@_deckSpecSchemaVersion": envelope.deckSpecSchemaVersion,
      "@_deckSpecFormat": envelope.deckSpecFormat,
      "@_revision": envelope.revision,
      "@_payloadSha256": envelope.payloadSha256,
      "@_target": envelope.target,
      "@_targetComposerVersion": envelope.targetComposerVersion,
      "pptxui:generator": {
        "@_package": envelope.generator.package,
        "@_version": envelope.generator.version,
      },
      ...(patterns === undefined ? {} : { "pptxui:patterns": patterns }),
      ...(envelope.externalSource === undefined
        ? {}
        : { "pptxui:provenance": { "@_externalSource": envelope.externalSource } }),
      "pptxui:payload": {
        "@_encoding": "base64",
        "#text": Buffer.from(envelope.canonicalPayload).toString("base64"),
      },
    },
  };
  return { envelope, xml: utf8.encode(xmlBuilder.build(source)) };
}

function parsePackageXml(text: string): unknown {
  if (/<!DOCTYPE/iu.test(text)) throw new Error("Document type declarations are unsupported.");
  return new XMLParser({
    ignoreAttributes: false,
    attributeNamePrefix: "@_",
    parseAttributeValue: false,
    parseTagValue: false,
    processEntities: true,
    trimValues: false,
  }).parse(text);
}

function asRecord(value: unknown): Record<string, unknown> | undefined {
  return typeof value === "object" && value !== null && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : undefined;
}

function asArray(value: unknown): readonly unknown[] {
  return value === undefined ? [] : Array.isArray(value) ? value : [value];
}

function requiredString(value: unknown, field: string): string {
  if (typeof value !== "string" || value.length === 0)
    throw new OwnedPackageError("ENVELOPE_INVALID", `Owned PPTX envelope ${field} is missing.`);
  return value;
}

function positiveInteger(value: unknown, field: string): number {
  const parsed = typeof value === "number" ? value : typeof value === "string" ? Number(value) : Number.NaN;
  if (!Number.isSafeInteger(parsed) || parsed <= 0)
    throw new OwnedPackageError("ENVELOPE_INVALID", `Owned PPTX envelope ${field} is invalid.`);
  return parsed;
}

function strictBase64(value: string): Uint8Array {
  if (value.length % 4 !== 0 || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(value)) {
    throw new OwnedPackageError("ENVELOPE_INVALID", "Owned PPTX payload is not valid base64.");
  }
  return Buffer.from(value, "base64");
}

function parseEnvelope(
  xml: Uint8Array,
  limits: Required<OwnedPptxSafetyLimits>,
): { document: unknown; envelope: OwnedSourceEnvelope } {
  if (xml.byteLength > limits.maxEnvelopeBytes)
    throw new OwnedPackageError("PAYLOAD_TOO_LARGE", "Owned PPTX source envelope exceeds the size limit.");
  let parsed: unknown;
  try {
    parsed = parsePackageXml(utf8Decoder.decode(xml));
  } catch {
    throw new OwnedPackageError("ENVELOPE_INVALID", "Owned PPTX source envelope is malformed XML.");
  }
  const root = asRecord(asRecord(parsed)?.["pptxui:ownedDeckSource"]);
  if (!root || root["@_xmlns:pptxui"] !== OWNED_SOURCE_NAMESPACE) {
    throw new OwnedPackageError("ENVELOPE_INVALID", "Owned PPTX source namespace is invalid.");
  }
  const schemaVersion = positiveInteger(root["@_schemaVersion"], "schemaVersion");
  if (schemaVersion !== OWNED_SOURCE_ENVELOPE_SCHEMA_VERSION) {
    throw new OwnedPackageError(
      "ENVELOPE_VERSION_UNSUPPORTED",
      `Unsupported owned PPTX envelope schema version ${schemaVersion}.`,
    );
  }
  const deckSpecSchemaVersion = positiveInteger(root["@_deckSpecSchemaVersion"], "deckSpecSchemaVersion");
  if (deckSpecSchemaVersion !== DECK_SPEC_SCHEMA_VERSION || root["@_deckSpecFormat"] !== DECK_SPEC_FORMAT) {
    throw new OwnedPackageError(
      "ENVELOPE_VERSION_UNSUPPORTED",
      "Owned PPTX contains an unsupported DeckSpec schema or format.",
    );
  }
  const target = root["@_target"];
  if (target !== "wide" && target !== "standard" && target !== "portrait") {
    throw new OwnedPackageError("ENVELOPE_INVALID", "Owned PPTX target metadata is invalid.");
  }
  const payloadNode = asRecord(root["pptxui:payload"]);
  if (!payloadNode || payloadNode["@_encoding"] !== "base64") {
    throw new OwnedPackageError("ENVELOPE_INVALID", "Owned PPTX payload encoding is invalid.");
  }
  const canonicalPayload = strictBase64(requiredString(payloadNode["#text"], "payload"));
  if (canonicalPayload.byteLength > limits.maxPayloadBytes)
    throw new OwnedPackageError("PAYLOAD_TOO_LARGE", "Owned PPTX DeckSpec payload exceeds the size limit.");
  const payloadSha256 = requiredString(root["@_payloadSha256"], "payloadSha256");
  if (!/^[a-f0-9]{64}$/u.test(payloadSha256) || sha256(canonicalPayload) !== payloadSha256) {
    throw new OwnedPackageError("PAYLOAD_HASH_MISMATCH", "Owned PPTX DeckSpec payload hash does not match.");
  }
  let document: unknown;
  try {
    document = JSON.parse(utf8Decoder.decode(canonicalPayload)) as unknown;
  } catch {
    throw new OwnedPackageError("DECKSPEC_INVALID", "Owned PPTX DeckSpec payload is not valid UTF-8 JSON.");
  }
  let recanonicalized: Uint8Array;
  try {
    recanonicalized = utf8.encode(JSON.stringify(stableJsonValue(document, new Set())));
  } catch {
    throw new OwnedPackageError("DECKSPEC_INVALID", "Owned PPTX DeckSpec payload is not canonical JSON.");
  }
  if (!Buffer.from(recanonicalized).equals(Buffer.from(canonicalPayload))) {
    throw new OwnedPackageError("DECKSPEC_INVALID", "Owned PPTX DeckSpec payload is not in canonical form.");
  }
  const generatorNode = asRecord(root["pptxui:generator"]);
  if (!generatorNode) throw new OwnedPackageError("ENVELOPE_INVALID", "Owned PPTX generator metadata is missing.");
  const patternParent = asRecord(root["pptxui:patterns"]);
  const patterns = asArray(patternParent?.["pptxui:pattern"]).map((value) => {
    const pattern = asRecord(value);
    if (!pattern) throw new OwnedPackageError("ENVELOPE_INVALID", "Owned PPTX pattern metadata is invalid.");
    return Object.freeze({
      id: requiredString(pattern["@_id"], "pattern id"),
      version: positiveInteger(pattern["@_version"], "pattern version"),
    });
  });
  const provenance = asRecord(root["pptxui:provenance"]);
  const externalSource = provenance?.["@_externalSource"];
  if (
    externalSource !== undefined &&
    (typeof externalSource !== "string" || !isPortableExternalSource(externalSource))
  ) {
    throw new OwnedPackageError("ENVELOPE_INVALID", "Owned PPTX external-source provenance is not portable.");
  }
  const envelope: OwnedSourceEnvelope = Object.freeze({
    schemaVersion: OWNED_SOURCE_ENVELOPE_SCHEMA_VERSION,
    deckSpecSchemaVersion: DECK_SPEC_SCHEMA_VERSION,
    deckSpecFormat: DECK_SPEC_FORMAT,
    revision: requiredString(root["@_revision"], "revision"),
    payloadSha256,
    target,
    targetComposerVersion: positiveInteger(root["@_targetComposerVersion"], "targetComposerVersion"),
    patterns: Object.freeze(patterns),
    generator: Object.freeze({
      package: requiredString(generatorNode["@_package"], "generator package"),
      version: requiredString(generatorNode["@_version"], "generator version"),
    }),
    ...(externalSource === undefined ? {} : { externalSource }),
    canonicalPayload,
  });
  return { document, envelope };
}

function readUint16(view: DataView, offset: number): number {
  if (offset < 0 || offset + 2 > view.byteLength)
    throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP metadata is truncated.");
  return view.getUint16(offset, true);
}

function readUint32(view: DataView, offset: number): number {
  if (offset < 0 || offset + 4 > view.byteLength)
    throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP metadata is truncated.");
  return view.getUint32(offset, true);
}

function normalizedSafePartName(name: string): string | undefined {
  let decoded: string;
  try {
    decoded = decodeURIComponent(name);
  } catch {
    return undefined;
  }
  const candidate = decoded.endsWith("/") ? decoded.slice(0, -1) : decoded;
  const safe =
    candidate.length > 0 &&
    name.length <= 1_024 &&
    !decoded.includes("\\") &&
    !decoded.includes("\0") &&
    !decoded.startsWith("/") &&
    !/^[A-Za-z]:/u.test(decoded) &&
    !candidate.split("/").some((segment) => segment === ".." || segment === "." || segment.length === 0);
  return safe ? candidate.normalize("NFC").toLocaleLowerCase("en-US") : undefined;
}

/** Validate ZIP metadata and check each entry against a bounded decompression. */
export function inspectPptxZip(bytes: Uint8Array, inputLimits: OwnedPptxSafetyLimits = {}): void {
  const limits = { ...defaultLimits, ...inputLimits };
  if (bytes.byteLength < 22) throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP package is truncated.");
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const minimum = Math.max(0, bytes.byteLength - 65_557);
  let eocd = -1;
  for (let offset = bytes.byteLength - 22; offset >= minimum; offset -= 1) {
    if (readUint32(view, offset) === 0x06054b50) {
      if (offset + 22 + readUint16(view, offset + 20) !== bytes.byteLength) continue;
      eocd = offset;
      break;
    }
  }
  if (eocd < 0) throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP end-of-central-directory record is missing.");
  if (readUint16(view, eocd + 4) !== 0 || readUint16(view, eocd + 6) !== 0) {
    throw new OwnedPackageError("ZIP_INVALID", "Multi-disk PPTX ZIP packages are unsupported.");
  }
  const entries = readUint16(view, eocd + 10);
  if (entries !== readUint16(view, eocd + 8))
    throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP directory entry counts disagree.");
  const centralSize = readUint32(view, eocd + 12);
  const centralOffset = readUint32(view, eocd + 16);
  if (entries === 0xffff || centralSize === 0xffffffff || centralOffset === 0xffffffff) {
    throw new OwnedPackageError("ZIP_LIMIT_EXCEEDED", "ZIP64 PPTX packages are outside owned-import limits.");
  }
  if (entries > limits.maxEntries)
    throw new OwnedPackageError("ZIP_LIMIT_EXCEEDED", "PPTX ZIP contains too many entries.");
  if (centralOffset + centralSize !== eocd)
    throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP central directory is out of bounds.");
  const names = new Set<string>();
  let offset = centralOffset;
  let totalUncompressed = 0;
  for (let index = 0; index < entries; index += 1) {
    if (offset + 46 > centralOffset + centralSize || readUint32(view, offset) !== 0x02014b50)
      throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP central-directory entry is malformed.");
    const flags = readUint16(view, offset + 8);
    if ((flags & 1) !== 0) throw new OwnedPackageError("ZIP_ENCRYPTED", "Encrypted PPTX packages are unsupported.");
    const method = readUint16(view, offset + 10);
    if (method !== 0 && method !== 8)
      throw new OwnedPackageError("ZIP_INVALID", `Unsupported PPTX ZIP compression method ${method}.`);
    const compressed = readUint32(view, offset + 20);
    const uncompressed = readUint32(view, offset + 24);
    const filenameLength = readUint16(view, offset + 28);
    const extraLength = readUint16(view, offset + 30);
    const commentLength = readUint16(view, offset + 32);
    const next = offset + 46 + filenameLength + extraLength + commentLength;
    if (next > centralOffset + centralSize)
      throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP central-directory entry is truncated.");
    let name: string;
    try {
      name = utf8Decoder.decode(bytes.subarray(offset + 46, offset + 46 + filenameLength));
    } catch {
      throw new OwnedPackageError("ZIP_UNSAFE_PATH", "PPTX ZIP contains a non-UTF-8 part name.");
    }
    const canonicalName = normalizedSafePartName(name);
    if (canonicalName === undefined)
      throw new OwnedPackageError("ZIP_UNSAFE_PATH", "PPTX ZIP contains an unsafe part name.");
    if (names.has(canonicalName))
      throw new OwnedPackageError("ZIP_DUPLICATE_ENTRY", `PPTX ZIP contains duplicate part ${name}.`);
    names.add(canonicalName);
    if (uncompressed > limits.maxEntryUncompressedBytes)
      throw new OwnedPackageError("ZIP_LIMIT_EXCEEDED", `PPTX ZIP part ${name} exceeds the entry size limit.`);
    totalUncompressed += uncompressed;
    if (totalUncompressed > limits.maxTotalUncompressedBytes)
      throw new OwnedPackageError("ZIP_LIMIT_EXCEEDED", "PPTX ZIP exceeds the total uncompressed size limit.");
    if (uncompressed > 0 && (compressed === 0 || uncompressed / compressed > limits.maxDecompressionRatio)) {
      throw new OwnedPackageError("ZIP_LIMIT_EXCEEDED", `PPTX ZIP part ${name} exceeds the decompression-ratio limit.`);
    }
    if (name === OWNED_SOURCE_PART_NAME && uncompressed > limits.maxEnvelopeBytes)
      throw new OwnedPackageError("PAYLOAD_TOO_LARGE", "Owned PPTX source envelope exceeds the size limit.");
    const localOffset = readUint32(view, offset + 42);
    if (localOffset + 30 > centralOffset || readUint32(view, localOffset) !== 0x04034b50)
      throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP local file header is malformed.");
    const dataStart = localOffset + 30 + readUint16(view, localOffset + 26) + readUint16(view, localOffset + 28);
    if (dataStart + compressed > centralOffset)
      throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP compressed data is out of bounds.");
    try {
      const actual =
        method === 0
          ? compressed
          : inflateRawSync(bytes.subarray(dataStart, dataStart + compressed), {
              maxOutputLength: Math.max(1, uncompressed),
            }).byteLength;
      if (actual !== uncompressed) throw new Error("Unexpected inflated size.");
    } catch {
      throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP entry does not match its declared size.");
    }
    offset = next;
  }
  if (offset !== centralOffset + centralSize)
    throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP central-directory size does not match its entries.");
}

function relationships(parsed: unknown): readonly Record<string, unknown>[] {
  const root = asRecord(asRecord(parsed)?.Relationships);
  if (!root || root["@_xmlns"] !== "http://schemas.openxmlformats.org/package/2006/relationships") {
    throw new OwnedPackageError("ZIP_INVALID", "PPTX package relationships part is invalid.");
  }
  return asArray(root.Relationship).map((item) => {
    const record = asRecord(item);
    if (!record) throw new OwnedPackageError("ZIP_INVALID", "PPTX package relationship is invalid.");
    return record;
  });
}

function overrides(parsed: unknown): readonly Record<string, unknown>[] {
  const root = asRecord(asRecord(parsed)?.Types);
  if (!root || root["@_xmlns"] !== "http://schemas.openxmlformats.org/package/2006/content-types") {
    throw new OwnedPackageError("ZIP_INVALID", "PPTX content-types part is invalid.");
  }
  return asArray(root.Override).map((item) => {
    const record = asRecord(item);
    if (!record) throw new OwnedPackageError("ZIP_INVALID", "PPTX content type override is invalid.");
    return record;
  });
}

function assertPresentationContentType(items: readonly Record<string, unknown>[]): void {
  if (
    !items.some(
      (item) =>
        typeof item["@_ContentType"] === "string" &&
        String(item["@_ContentType"]).includes("presentationml.presentation.main+xml"),
    )
  ) {
    throw new OwnedPackageError("ZIP_INVALID", "ZIP package is not an unencrypted PPTX presentation.");
  }
}

function insertBeforeClose(xml: string, closingTag: string, addition: string): string {
  const index = xml.lastIndexOf(closingTag);
  if (index < 0) throw new OwnedPackageError("ZIP_INVALID", `PPTX XML part is missing ${closingTag}.`);
  return `${xml.slice(0, index)}${addition}${xml.slice(index)}`;
}

async function requiredXml(zip: JSZip, name: string): Promise<{ text: string; parsed: unknown }> {
  const file = zip.file(name);
  if (!file || file.dir) throw new OwnedPackageError("ZIP_INVALID", `PPTX package is missing ${name}.`);
  const text = await file.async("string");
  try {
    return { text, parsed: parsePackageXml(text) };
  } catch {
    throw new OwnedPackageError("ZIP_INVALID", `PPTX XML part ${name} is malformed.`);
  }
}

function nextRelationshipId(items: readonly Record<string, unknown>[]): string {
  const ids = new Set(items.map((item) => item["@_Id"]).filter((value): value is string => typeof value === "string"));
  let index = 1;
  while (ids.has(`rId${index}`)) index += 1;
  return `rId${index}`;
}

function sourcePropertiesXml(): string {
  return xmlBuilder.build({
    "?xml": { "@_version": "1.0", "@_encoding": "UTF-8", "@_standalone": "no" },
    "ds:datastoreItem": {
      "@_ds:itemID": OWNED_SOURCE_ITEM_ID,
      "@_xmlns:ds": "http://schemas.openxmlformats.org/officeDocument/2006/customXml",
      "ds:schemaRefs": { "ds:schemaRef": { "@_ds:uri": OWNED_SOURCE_NAMESPACE } },
    },
  });
}

function sourceRelationshipsXml(): string {
  return xmlBuilder.build({
    "?xml": { "@_version": "1.0", "@_encoding": "UTF-8", "@_standalone": "yes" },
    Relationships: {
      "@_xmlns": "http://schemas.openxmlformats.org/package/2006/relationships",
      Relationship: {
        "@_Id": "rId1",
        "@_Type": OWNED_SOURCE_PROPERTIES_RELATIONSHIP_TYPE,
        "@_Target": "pptx-ui-deck-source-properties.xml",
      },
    },
  });
}

export async function embedDeckSpecInPptx(
  pptxBytes: Uint8Array,
  document: DeckSpec,
  metadata: OwnedSourceMetadata,
): Promise<{ readonly bytes: Uint8Array; readonly envelope: OwnedSourceEnvelope }> {
  inspectPptxZip(pptxBytes);
  const serialized = serializeOwnedSourceEnvelope(document, metadata);
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(pptxBytes, { checkCRC32: true, createFolders: false });
  } catch {
    throw new Error("PptxGenJS emitted a PPTX package that could not be reopened for source embedding.");
  }
  for (const name of [OWNED_SOURCE_PART_NAME, OWNED_SOURCE_PROPERTIES_PART_NAME, OWNED_SOURCE_RELATIONSHIPS_PART]) {
    if (zip.file(name)) throw new Error(`PPTX package already contains reserved owned-source part ${name}.`);
  }
  const packageRelationships = await requiredXml(zip, PACKAGE_RELATIONSHIPS_PART);
  const relationshipItems = relationships(packageRelationships.parsed);
  if (
    relationshipItems.some(
      (item) => item["@_Type"] === OWNED_SOURCE_RELATIONSHIP_TYPE && item["@_Target"] === OWNED_SOURCE_PART_NAME,
    )
  ) {
    throw new Error("PPTX package already contains the reserved PPTX UI source relationship.");
  }
  const relationshipId = nextRelationshipId(relationshipItems);
  const relationshipAddition = `<Relationship Id="${relationshipId}" Type="${OWNED_SOURCE_RELATIONSHIP_TYPE}" Target="${OWNED_SOURCE_PART_NAME}"/>`;
  zip.file(
    PACKAGE_RELATIONSHIPS_PART,
    insertBeforeClose(packageRelationships.text, "</Relationships>", relationshipAddition),
  );

  const contentTypes = await requiredXml(zip, CONTENT_TYPES_PART);
  const typeOverrides = overrides(contentTypes.parsed);
  assertPresentationContentType(typeOverrides);
  const reservedNames = new Set([`/${OWNED_SOURCE_PART_NAME}`, `/${OWNED_SOURCE_PROPERTIES_PART_NAME}`]);
  if (typeOverrides.some((item) => reservedNames.has(String(item["@_PartName"])))) {
    throw new Error("PPTX package already contains a reserved owned-source content-type override.");
  }
  const contentTypeAddition =
    `<Override PartName="/${OWNED_SOURCE_PART_NAME}" ContentType="${OWNED_SOURCE_CONTENT_TYPE}"/>` +
    `<Override PartName="/${OWNED_SOURCE_PROPERTIES_PART_NAME}" ContentType="${OWNED_SOURCE_PROPERTIES_CONTENT_TYPE}"/>`;
  zip.file(CONTENT_TYPES_PART, insertBeforeClose(contentTypes.text, "</Types>", contentTypeAddition));
  zip.file(OWNED_SOURCE_PART_NAME, serialized.xml);
  zip.file(OWNED_SOURCE_PROPERTIES_PART_NAME, sourcePropertiesXml());
  zip.file(OWNED_SOURCE_RELATIONSHIPS_PART, sourceRelationshipsXml());
  const output = await zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
  inspectPptxZip(output);
  return { bytes: output, envelope: serialized.envelope };
}

export async function readOwnedSourcePackage(
  pptxBytes: Uint8Array,
  inputLimits: OwnedPptxSafetyLimits = {},
): Promise<OwnedPackageReadResult> {
  const limits = { ...defaultLimits, ...inputLimits };
  try {
    inspectPptxZip(pptxBytes, limits);
    let zip: JSZip;
    try {
      zip = await JSZip.loadAsync(pptxBytes, { checkCRC32: true, createFolders: false });
    } catch {
      throw new OwnedPackageError("ZIP_INVALID", "PPTX ZIP package could not be decoded.");
    }
    const packageRelationships = await requiredXml(zip, PACKAGE_RELATIONSHIPS_PART);
    const sourceRelationships = relationships(packageRelationships.parsed).filter(
      (item) => item["@_Type"] === OWNED_SOURCE_RELATIONSHIP_TYPE,
    );
    const ownedRelationships = sourceRelationships.filter((item) => item["@_Target"] === OWNED_SOURCE_PART_NAME);
    const externalOwnedRelationship = ownedRelationships.some((item) => item["@_TargetMode"] === "External");
    if (externalOwnedRelationship)
      throw new OwnedPackageError("SOURCE_RELATIONSHIP_INVALID", "Owned PPTX source relationship must be internal.");
    if (ownedRelationships.length === 0) {
      if (zip.file(OWNED_SOURCE_PART_NAME))
        throw new OwnedPackageError(
          "SOURCE_RELATIONSHIP_INVALID",
          "Owned PPTX source part has no registered package relationship.",
        );
      return Object.freeze({ status: "no-source" });
    }
    if (ownedRelationships.length !== 1)
      throw new OwnedPackageError("SOURCE_DUPLICATE", "PPTX package contains duplicate owned-source relationships.");
    const sourcePart = zip.file(OWNED_SOURCE_PART_NAME);
    if (!sourcePart || sourcePart.dir)
      throw new OwnedPackageError("SOURCE_PART_MISSING", "Owned PPTX source relationship points to a missing part.");
    const contentTypes = await requiredXml(zip, CONTENT_TYPES_PART);
    const contentTypeItems = overrides(contentTypes.parsed);
    assertPresentationContentType(contentTypeItems);
    const matchingTypes = contentTypeItems.filter((item) => item["@_PartName"] === `/${OWNED_SOURCE_PART_NAME}`);
    if (matchingTypes.length !== 1 || matchingTypes[0]?.["@_ContentType"] !== OWNED_SOURCE_CONTENT_TYPE) {
      throw new OwnedPackageError(
        "SOURCE_CONTENT_TYPE_INVALID",
        "Owned PPTX source content type is missing or invalid.",
      );
    }
    const propertyTypes = contentTypeItems.filter(
      (item) => item["@_PartName"] === `/${OWNED_SOURCE_PROPERTIES_PART_NAME}`,
    );
    if (propertyTypes.length !== 1 || propertyTypes[0]?.["@_ContentType"] !== OWNED_SOURCE_PROPERTIES_CONTENT_TYPE) {
      throw new OwnedPackageError(
        "SOURCE_CONTENT_TYPE_INVALID",
        "Owned PPTX custom XML properties content type is missing or invalid.",
      );
    }
    const sourcePropertyPart = zip.file(OWNED_SOURCE_PROPERTIES_PART_NAME);
    if (!sourcePropertyPart || sourcePropertyPart.dir) {
      throw new OwnedPackageError("SOURCE_PART_MISSING", "Owned PPTX custom XML properties part is missing.");
    }
    const sourcePartRelationships = await requiredXml(zip, OWNED_SOURCE_RELATIONSHIPS_PART);
    const propertyRelationships = relationships(sourcePartRelationships.parsed).filter(
      (item) => item["@_Type"] === OWNED_SOURCE_PROPERTIES_RELATIONSHIP_TYPE,
    );
    if (
      propertyRelationships.length !== 1 ||
      propertyRelationships[0]?.["@_Target"] !== "pptx-ui-deck-source-properties.xml" ||
      propertyRelationships[0]?.["@_TargetMode"] === "External"
    ) {
      throw new OwnedPackageError(
        "SOURCE_RELATIONSHIP_INVALID",
        "Owned PPTX custom XML properties relationship is invalid.",
      );
    }
    const namespacedParts: string[] = [];
    for (const [name, file] of Object.entries(zip.files)) {
      if (
        file.dir ||
        name === OWNED_SOURCE_PART_NAME ||
        name === OWNED_SOURCE_PROPERTIES_PART_NAME ||
        name.startsWith("customXml/_rels/") ||
        !name.startsWith("customXml/")
      )
        continue;
      if ((await file.async("string")).includes(OWNED_SOURCE_NAMESPACE)) namespacedParts.push(name);
    }
    if (namespacedParts.length > 0)
      throw new OwnedPackageError("SOURCE_DUPLICATE", "PPTX package contains duplicate PPTX UI source parts.");
    const envelopeBytes = await sourcePart.async("uint8array");
    const parsed = parseEnvelope(envelopeBytes, limits);
    return Object.freeze({ status: "owned", document: parsed.document, envelope: parsed.envelope });
  } catch (error) {
    if (error instanceof OwnedPackageError)
      return Object.freeze({ status: "invalid", code: error.code, message: error.message });
    return Object.freeze({
      status: "invalid",
      code: "ZIP_INVALID",
      message: "PPTX package could not be inspected safely.",
    });
  }
}
