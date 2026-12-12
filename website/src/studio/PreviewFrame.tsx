import { useEffect, useRef, useState } from "react";
import {
  collectOverlayRects,
  installStudioPreviewOverlay,
  type MeasureKind,
  type OverlayNodeStyle,
  type OverlayRect,
} from "./canvas-overlay";
import type { StudioCompileState } from "./state";

const SRC_DOC_HOLD_MS = 1500;

export function PanelLoading({ label }: { readonly label: string }) {
  return (
    <div className="studio-empty" role="status">
      <span className="studio-spinner" aria-hidden="true" />
      <strong>{label}</strong>
    </div>
  );
}

export function PreviewFrame({
  compile,
  error,
  onOverlayRects,
  onReorderNode,
  onSectionGapChange,
  onSelectNode,
  onSetStyle,
  onSetText,
  persistFreeform,
  persistMeasure,
  previewHtml,
  readParentId,
  readStyle,
  sectionGap,
  selectedNodeId,
  semanticCanvas,
  slideId,
  title,
}: {
  readonly compile: StudioCompileState;
  readonly error?: string;
  readonly onOverlayRects?: (rects: readonly OverlayRect[], slide: Pick<OverlayRect, "width" | "height">) => void;
  readonly onReorderNode: (sourceNodeId: string, targetNodeId: string) => void;
  readonly onSectionGapChange: (gap: number) => void;
  readonly onSelectNode: (nodeId: string) => void;
  readonly onSetStyle: (nodeId: string, style: Readonly<Record<string, unknown>>) => void;
  readonly onSetText: (nodeId: string, text: string) => void;
  readonly persistFreeform: (nodeId: string) => boolean;
  readonly persistMeasure: (nodeId: string, kind: MeasureKind) => boolean;
  readonly previewHtml?: string;
  readonly readParentId: (nodeId: string) => string | undefined;
  readonly readStyle: (nodeId: string) => OverlayNodeStyle | undefined;
  readonly sectionGap: number;
  readonly selectedNodeId?: string;
  readonly semanticCanvas: boolean;
  readonly slideId: string;
  readonly title: string;
}) {
  const frame = useRef<HTMLIFrameElement>(null);
  const overlayRef = useRef<ReturnType<typeof installStudioPreviewOverlay> | undefined>(undefined);
  const [committedSrcDoc, setCommittedSrcDoc] = useState(previewHtml);
  const pendingSrcDoc = useRef(previewHtml);
  const selectedNodeIdRef = useRef(selectedNodeId);
  selectedNodeIdRef.current = selectedNodeId;
  const callbacks = useRef({
    onOverlayRects,
    onReorderNode,
    onSectionGapChange,
    onSelectNode,
    onSetStyle,
    onSetText,
    persistFreeform,
    persistMeasure,
    readParentId,
    readStyle,
  });
  callbacks.current = {
    onOverlayRects,
    onReorderNode,
    onSectionGapChange,
    onSelectNode,
    onSetStyle,
    onSetText,
    persistFreeform,
    persistMeasure,
    readParentId,
    readStyle,
  };
  useEffect(() => {
    pendingSrcDoc.current = previewHtml;
    if (previewHtml === undefined) return;
    const overlay = overlayRef.current;
    if (!overlay?.hasActiveTextEdit()) {
      setCommittedSrcDoc(previewHtml);
      return;
    }
    const timer = window.setTimeout(() => {
      overlay.cancelTextEdit();
      setCommittedSrcDoc(pendingSrcDoc.current);
    }, SRC_DOC_HOLD_MS);
    return () => window.clearTimeout(timer);
  }, [previewHtml]);
  useEffect(() => {
    const iframe = frame.current;
    if (!iframe || !committedSrcDoc) return;
    let activeDocument: Document | undefined;
    const connect = () => {
      const iframeDocument = iframe.contentDocument;
      if (!iframeDocument) return;
      if (iframeDocument === activeDocument && overlayRef.current?.style.isConnected) {
        overlayRef.current.sync({
          slideId,
          sectionGap,
          ...(selectedNodeIdRef.current === undefined ? {} : { selectedNodeId: selectedNodeIdRef.current }),
        });
        return;
      }
      overlayRef.current?.disconnect();
      activeDocument = iframeDocument;
      overlayRef.current = installStudioPreviewOverlay({
        iframe,
        iframeDocument,
        slideId,
        sectionGap,
        semanticCanvas,
        ...(selectedNodeIdRef.current === undefined ? {} : { selectedNodeId: selectedNodeIdRef.current }),
        onSelectNode: (nodeId) => callbacks.current.onSelectNode(nodeId),
        onReorderNode: (sourceNodeId, targetNodeId) => callbacks.current.onReorderNode(sourceNodeId, targetNodeId),
        onSectionGapChange: (gap) => callbacks.current.onSectionGapChange(gap),
        onSetStyle: (nodeId, nextStyle) => callbacks.current.onSetStyle(nodeId, nextStyle),
        onSetText: (nodeId, text) => {
          callbacks.current.onSetText(nodeId, text);
          if (pendingSrcDoc.current !== undefined) setCommittedSrcDoc(pendingSrcDoc.current);
        },
        readStyle: (nodeId) => callbacks.current.readStyle(nodeId),
        persistMeasure: (nodeId, kind) => callbacks.current.persistMeasure(nodeId, kind),
        persistFreeform: (nodeId) => callbacks.current.persistFreeform(nodeId),
        readParentId: (nodeId) => callbacks.current.readParentId(nodeId),
      });
      const slide =
        iframeDocument.getElementById(`preview-${slideId}`)?.querySelector<HTMLElement>(".slide") ??
        iframeDocument.querySelector<HTMLElement>(".slide");
      if (slide) {
        callbacks.current.onOverlayRects?.(
          collectOverlayRects(Array.from(iframeDocument.querySelectorAll<HTMLElement>("[data-node-id]")), slide),
          { width: slide.offsetWidth, height: slide.offsetHeight },
        );
      }
    };
    iframe.addEventListener("load", connect);
    connect();
    return () => {
      iframe.removeEventListener("load", connect);
      overlayRef.current?.disconnect();
      overlayRef.current = undefined;
    };
  }, [committedSrcDoc, sectionGap, semanticCanvas, slideId]);
  useEffect(() => {
    overlayRef.current?.sync({
      sectionGap,
      slideId,
      ...(selectedNodeId === undefined ? {} : { selectedNodeId }),
    });
  }, [committedSrcDoc, sectionGap, selectedNodeId, slideId]);
  if (committedSrcDoc)
    return (
      <iframe
        ref={frame}
        className="studio-preview-frame"
        srcDoc={committedSrcDoc}
        title={title}
        sandbox="allow-same-origin"
        referrerPolicy="no-referrer"
      />
    );
  const message =
    error ??
    (compile.status === "unavailable"
      ? compile.message
      : compile.status === "failed"
        ? compile.failure.message
        : compile.status === "network-error"
          ? compile.message
          : "The real HTML preview will appear when the compiler finishes.");
  return (
    <div className="studio-empty" role="status">
      <span className="studio-compiler-mark" aria-hidden="true">
        <span />
      </span>
      <strong>{compile.status === "unavailable" ? "Start the local compiler" : "Preparing compiler preview"}</strong>
      <p>{message}</p>
      {compile.status === "unavailable" ? (
        <code>pnpm website:dev</code>
      ) : (
        <span className="studio-spinner" aria-hidden="true" />
      )}
    </div>
  );
}
