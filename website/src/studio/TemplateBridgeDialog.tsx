import { type DeckSpec } from "@pptx-ui/core";
import {
  TEMPLATE_BINDING_FORMAT,
  TEMPLATE_BINDING_SCHEMA_VERSION,
  validateTemplateBindings,
  type StudioTemplateExportSuccess,
  type StudioTemplateInspectSuccess,
  type TemplateBindingEntry,
  type TemplateBindingSpec,
  type TemplatePlaceholderSpec,
} from "pptx-ui/studio-protocol";
import { Download, FileStack, ShieldCheck, X } from "lucide-react";
import { useEffect, useMemo, useRef, useState, type CSSProperties, type RefObject } from "react";
import type { StudioClient } from "./client";

function labelForNode(nodeId: string): string {
  return (
    nodeId
      .split("--")
      .at(-1)
      ?.replaceAll("-", " ")
      .replace(/^./u, (value) => value.toUpperCase()) ?? nodeId
  );
}

function compatibleNodes(document: DeckSpec, placeholder: TemplatePlaceholderSpec): readonly string[] {
  if (placeholder.acceptedContentKinds.includes("text")) {
    return Object.values(document.structure.nodes)
      .filter((node) => node.type === "text" && typeof document.data[node.id] === "string")
      .map((node) => node.id);
  }
  if (placeholder.acceptedContentKinds.includes("image")) {
    return Object.values(document.structure.nodes)
      .filter((node) => node.type === "image" && document.assets[node.id] !== undefined)
      .map((node) => node.id);
  }
  return [];
}

function operationFor(placeholder: TemplatePlaceholderSpec): TemplateBindingEntry["operation"] | undefined {
  if (placeholder.acceptedContentKinds.includes("text")) return "set-text";
  if (placeholder.acceptedContentKinds.includes("image")) return "set-image";
  return undefined;
}

function bindingOf(
  inspection: StudioTemplateInspectSuccess,
  document: DeckSpec,
  layoutId: string,
  mapping: Readonly<Record<string, string>>,
): TemplateBindingSpec {
  const placeholders = new Map(inspection.spec.placeholders.map((item) => [item.id, item]));
  const bindings = Object.entries(mapping).flatMap(([placeholderId, nodeId]) => {
    const operation = operationFor(placeholders.get(placeholderId)!);
    return nodeId && operation ? [{ nodeId, placeholderId, operation }] : [];
  });
  return {
    schemaVersion: TEMPLATE_BINDING_SCHEMA_VERSION,
    format: TEMPLATE_BINDING_FORMAT,
    templateHash: inspection.spec.templateHash,
    sourceRevision: document.provenance.revision,
    layoutId,
    bindings,
  };
}

async function download(client: StudioClient, url: string, name: string): Promise<void> {
  const blob = await client.templateArtifact(url);
  const signature = new Uint8Array(await blob.slice(0, 2).arrayBuffer());
  if (signature[0] !== 0x50 || signature[1] !== 0x4b)
    throw new Error("Template artifact is not a valid PowerPoint package.");
  const objectUrl = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = objectUrl;
  anchor.download = name;
  anchor.rel = "noopener";
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  globalThis.setTimeout(() => URL.revokeObjectURL(objectUrl), 0);
}

export function TemplateBridgeDialog({
  client,
  document,
  fileName,
  inspection,
  onClose,
  onToast,
  returnFocusRef,
}: {
  readonly client: StudioClient;
  readonly document: DeckSpec;
  readonly fileName: string;
  readonly inspection: StudioTemplateInspectSuccess;
  readonly onClose: () => void;
  readonly onToast: (message: string) => void;
  readonly returnFocusRef?: RefObject<HTMLElement | null>;
}) {
  const supported = inspection.spec.layouts.filter((layout) => layout.support === "supported");
  const [layoutId, setLayoutId] = useState(supported[0]?.id ?? inspection.spec.layouts[0]?.id ?? "");
  const [mapping, setMapping] = useState<Readonly<Record<string, string>>>({});
  const [exporting, setExporting] = useState(false);
  const [downloading, setDownloading] = useState<"original" | "artifact">();
  const [error, setError] = useState<string>();
  const [result, setResult] = useState<StudioTemplateExportSuccess>();
  const modal = useRef<HTMLDialogElement>(null);
  const panel = useRef<HTMLElement>(null);
  const close = useRef<HTMLButtonElement>(null);
  const layout = inspection.spec.layouts.find((item) => item.id === layoutId);
  const placeholders = useMemo(
    () => inspection.spec.placeholders.filter((item) => item.layoutId === layoutId),
    [inspection.spec.placeholders, layoutId],
  );
  const binding = useMemo(
    () => bindingOf(inspection, document, layoutId, mapping),
    [document, inspection, layoutId, mapping],
  );
  const validation = useMemo(
    () => validateTemplateBindings(inspection.spec, binding, document),
    [binding, document, inspection.spec],
  );
  const canExport = binding.bindings.length > 0 && validation.ok && !exporting;

  useEffect(() => {
    const previousFocus =
      globalThis.document.activeElement instanceof HTMLElement ? globalThis.document.activeElement : undefined;
    if (modal.current && typeof modal.current.showModal === "function" && !modal.current.open)
      modal.current.showModal();
    else modal.current?.setAttribute("open", "");
    close.current?.focus();
    const onKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        onClose();
        return;
      }
      if (event.key !== "Tab" || !panel.current) return;
      const items = Array.from(
        panel.current.querySelectorAll<HTMLElement>(
          'button:not(:disabled), select:not(:disabled), [href], [tabindex]:not([tabindex="-1"])',
        ),
      );
      const first = items[0];
      const last = items.at(-1);
      if (!first || !last) return;
      if (event.shiftKey && globalThis.document.activeElement === first) {
        event.preventDefault();
        last.focus();
      } else if (!event.shiftKey && globalThis.document.activeElement === last) {
        event.preventDefault();
        first.focus();
      }
    };
    globalThis.document.addEventListener("keydown", onKeyDown);
    return () => {
      globalThis.document.removeEventListener("keydown", onKeyDown);
      if (modal.current?.open && typeof modal.current.close === "function") modal.current.close();
      else modal.current?.removeAttribute("open");
      (returnFocusRef?.current ?? previousFocus)?.focus();
    };
  }, [onClose, returnFocusRef]);

  useEffect(() => {
    setMapping({});
    setResult(undefined);
    setError(undefined);
  }, [layoutId]);

  const saveOriginal = async () => {
    if (downloading) return;
    setDownloading("original");
    setError(undefined);
    try {
      await download(
        client,
        inspection.originalUrl,
        fileName.toLowerCase().endsWith(".pptx") ? fileName : "original-template.pptx",
      );
      onToast("Untouched original PowerPoint downloaded.");
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "Original template download failed.");
    } finally {
      setDownloading(undefined);
    }
  };

  const exportCopy = async () => {
    if (!canExport) return;
    setExporting(true);
    setError(undefined);
    try {
      const response = await client.exportTemplate(inspection.templateId, { document, binding });
      if (!response.ok) {
        setError(response.message);
        return;
      }
      setResult(response);
      onToast(response.message);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "Template bridge export failed.");
    } finally {
      setExporting(false);
    }
  };

  const saveCopy = async () => {
    if (!result || downloading) return;
    setDownloading("artifact");
    setError(undefined);
    try {
      await download(client, result.artifactUrl, "template-bound-copy.pptx");
      onToast("Preserved template copy downloaded.");
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : "Template copy download failed.");
    } finally {
      setDownloading(undefined);
    }
  };

  return (
    <dialog
      ref={modal}
      className="studio-dialog-backdrop template-bridge-backdrop"
      aria-labelledby="template-bridge-title"
      aria-describedby="template-bridge-description"
      onCancel={(event) => {
        event.preventDefault();
        onClose();
      }}
    >
      <section ref={panel} className="studio-dialog template-bridge-dialog">
        <div className="studio-dialog-head">
          <span>
            <FileStack aria-hidden="true" />
          </span>
          <div>
            <strong id="template-bridge-title">Use a PowerPoint template</strong>
            <p id="template-bridge-description">
              Choose a layout, match your content, review the result, and export a new copy.
            </p>
          </div>
          <button
            ref={close}
            className="icon-button"
            type="button"
            aria-label="Close template dialog"
            onClick={onClose}
          >
            <X aria-hidden="true" />
          </button>
        </div>
        <div className="template-tier-grid" aria-label="PowerPoint support">
          <p>
            <strong>Made here</strong>
            <span>Reopens with full editing</span>
          </p>
          <p className="is-active">
            <strong>Template</strong>
            <span>Fills layouts and placeholders</span>
          </p>
          <p>
            <strong>Other content</strong>
            <span>Kept in the exported copy</span>
          </p>
        </div>
        <p className="template-honesty">
          <strong>Your responsive presentation stays editable.</strong> The template only controls the exported file.
          Unknown PowerPoint content stays untouched in a new copy.
        </p>
        <div className="template-workspace">
          <div className="template-controls">
            <label className="template-field" htmlFor="template-layout">
              <span>1. Choose a layout</span>
              <select
                id="template-layout"
                value={layoutId}
                onChange={(event) => setLayoutId(event.currentTarget.value)}
              >
                {inspection.spec.layouts.map((item) => (
                  <option key={item.id} value={item.id} disabled={item.support !== "supported"}>
                    {item.name}
                    {item.support === "metadata-only" ? " — inspect only" : ""}
                  </option>
                ))}
              </select>
            </label>
            <fieldset className="template-bindings">
              <legend>2. Match your content</legend>
              {placeholders.map((placeholder) => {
                const nodes = compatibleNodes(document, placeholder);
                const selectedElsewhere = new Set(
                  Object.entries(mapping)
                    .filter(([id]) => id !== placeholder.id)
                    .map(([, nodeId]) => nodeId),
                );
                return (
                  <label key={placeholder.id} className="template-field">
                    <span>
                      {placeholder.name}{" "}
                      <small>
                        {placeholder.type} ·{" "}
                        {placeholder.support === "supported"
                          ? placeholder.acceptedContentKinds.join("/")
                          : "preserved only"}
                      </small>
                    </span>
                    <select
                      aria-label={`Bind ${placeholder.name}`}
                      disabled={placeholder.support !== "supported" || nodes.length === 0}
                      value={mapping[placeholder.id] ?? ""}
                      onChange={(event) => {
                        const nodeId = event.currentTarget.value;
                        setMapping((current) => ({ ...current, [placeholder.id]: nodeId }));
                      }}
                    >
                      <option value="">Do not bind</option>
                      {nodes.map((nodeId) => (
                        <option key={nodeId} value={nodeId} disabled={selectedElsewhere.has(nodeId)}>
                          {labelForNode(nodeId)} · {nodeId}
                        </option>
                      ))}
                    </select>
                  </label>
                );
              })}
            </fieldset>
          </div>
          <div className="template-preview-column">
            <div className="template-preview-head">
              <strong>3. Review mapped placeholders</strong>
              <span>{binding.bindings.length} mapped</span>
            </div>
            <div
              className="template-schematic"
              role="img"
              aria-label={`${layout?.name ?? "Selected"} layout mapping preview`}
              style={{ aspectRatio: `${inspection.spec.slideSize.width} / ${inspection.spec.slideSize.height}` }}
            >
              {placeholders.map((placeholder) => {
                const mapped = mapping[placeholder.id];
                const style = {
                  left: `${(placeholder.bounds.x / inspection.spec.slideSize.width) * 100}%`,
                  top: `${(placeholder.bounds.y / inspection.spec.slideSize.height) * 100}%`,
                  width: `${(placeholder.bounds.width / inspection.spec.slideSize.width) * 100}%`,
                  height: `${(placeholder.bounds.height / inspection.spec.slideSize.height) * 100}%`,
                } as CSSProperties;
                return (
                  <span
                    key={placeholder.id}
                    className={`template-placeholder ${mapped ? "is-mapped" : ""}`}
                    style={style}
                  >
                    <strong>{placeholder.name}</strong>
                    <small>
                      {mapped
                        ? labelForNode(mapped)
                        : placeholder.support === "supported"
                          ? "Not mapped"
                          : "Preserved only"}
                    </small>
                  </span>
                );
              })}
            </div>
            <div
              className={`template-validation ${validation.ok && binding.bindings.length > 0 ? "is-valid" : ""}`}
              aria-live="polite"
            >
              <ShieldCheck aria-hidden="true" />
              <span>
                <strong>
                  {validation.ok && binding.bindings.length > 0
                    ? "Ready to export a preserved copy"
                    : "Choose at least one compatible mapping"}
                </strong>
                {validation.diagnostics.map((item) => (
                  <small key={`${item.code}-${item.targetId ?? "template"}`}>{item.message}</small>
                ))}
              </span>
            </div>
          </div>
        </div>
        {error ? (
          <p className="template-error" role="alert">
            {error}
          </p>
        ) : null}
        {result ? (
          <div className="template-preservation" role="status">
            <strong>{result.message}</strong>
            <span>
              {result.report.untouched.length} original parts byte-identical · {result.report.changed.length}{" "}
              infrastructure parts changed · {result.report.added.length} parts added · {result.report.removed.length}{" "}
              removed
            </span>
          </div>
        ) : null}
        <div className="studio-dialog-actions template-actions">
          <button
            className="button button-quiet button-editor"
            type="button"
            disabled={downloading !== undefined}
            onClick={() => void saveOriginal()}
          >
            <Download aria-hidden="true" />{" "}
            {downloading === "original" ? "Downloading…" : "Download untouched original"}
          </button>
          <button
            className="button button-dark button-editor"
            type="button"
            disabled={!canExport}
            onClick={() => void exportCopy()}
          >
            {exporting ? "Exporting copy…" : "Export preserved copy"}
          </button>
          {result ? (
            <button
              className="button button-dark button-editor"
              type="button"
              disabled={downloading !== undefined}
              onClick={() => void saveCopy()}
            >
              <Download aria-hidden="true" /> {downloading === "artifact" ? "Downloading…" : "Download new copy"}
            </button>
          ) : null}
        </div>
      </section>
    </dialog>
  );
}
