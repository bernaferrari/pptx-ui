import type { Diagnostic, DiagnosticSeverity, Frame, SourceLocation } from "./types.js";

export function pascalType(type: string): string {
  if (!type) return "Element";
  if (type === "item") return "ListItem";
  return type.charAt(0).toUpperCase() + type.slice(1);
}

export function formatSourceLocation(source?: SourceLocation): string | undefined {
  if (!source?.file) return undefined;
  return source.line === undefined ? source.file : `${source.file}:${source.line}`;
}

export function formatElementLabel(element?: string, id?: string): string | undefined {
  if (!element && !id) return undefined;
  const tag = element ? pascalType(element) : "Element";
  return id ? `<${tag} id="${id}">` : `<${tag}>`;
}

export function formatAuthoringMessage(
  message: string,
  options: { element?: string; id?: string; source?: SourceLocation } = {},
): string {
  const location = [formatSourceLocation(options.source), formatElementLabel(options.element, options.id)]
    .filter(Boolean)
    .join(" ");
  return location ? `${message} (${location})` : message;
}

export class AuthoringError extends Error {
  readonly element?: string;
  readonly nodeId?: string;
  readonly source?: SourceLocation;

  constructor(message: string, options: { element?: string; id?: string; source?: SourceLocation } = {}) {
    super(formatAuthoringMessage(message, options));
    this.name = "AuthoringError";
    if (options.element !== undefined) this.element = options.element;
    if (options.id !== undefined) this.nodeId = options.id;
    if (options.source !== undefined) this.source = options.source;
  }
}

export class DiagnosticCollector {
  readonly items: Diagnostic[] = [];

  add(
    code: string,
    severity: DiagnosticSeverity,
    message: string,
    options: {
      slideId?: string;
      nodeId?: string;
      element?: string;
      frame?: Frame;
      suggestion?: string;
      source?: SourceLocation;
    } = {},
  ): void {
    this.items.push({ code, severity, message, ...options });
  }

  error(code: string, message: string, options: Parameters<DiagnosticCollector["add"]>[3] = {}): void {
    this.add(code, "error", message, options);
  }

  warning(code: string, message: string, options: Parameters<DiagnosticCollector["add"]>[3] = {}): void {
    this.add(code, "warning", message, options);
  }

  info(code: string, message: string, options: Parameters<DiagnosticCollector["add"]>[3] = {}): void {
    this.add(code, "info", message, options);
  }

  hasErrors(): boolean {
    return this.items.some((item) => item.severity === "error");
  }
}

export function formatDiagnostic(diagnostic: Diagnostic): string {
  const location = [
    formatSourceLocation(diagnostic.source),
    formatElementLabel(diagnostic.element, diagnostic.nodeId),
    diagnostic.slideId && `slide=${diagnostic.slideId}`,
    !diagnostic.element && diagnostic.nodeId ? `node=${diagnostic.nodeId}` : undefined,
  ]
    .filter(Boolean)
    .join(" ");
  return `${diagnostic.severity.toUpperCase()} ${diagnostic.code}${location ? ` (${location})` : ""}: ${diagnostic.message}`;
}
