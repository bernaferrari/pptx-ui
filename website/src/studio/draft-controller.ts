import type { DeckSpec, StudioTarget } from "@pptx-ui/core";
import { useCallback, useEffect, useRef, useState } from "react";
import {
  createIndexedDbDraftRepository,
  createStudioDraft,
  type StoredStudioDraftV1,
  type StudioDraftRepository,
} from "./drafts";
import { createPlacementMemory, type PlacementMemory } from "./placement-memory";

export type DraftSaveState =
  | Readonly<{ status: "loading" | "idle" | "saving" }>
  | Readonly<{ status: "saved"; updatedAt: string }>
  | Readonly<{ status: "error"; message: string }>;

export interface DraftConflict {
  readonly draftId: string;
  readonly remoteRevision: string;
  readonly remoteUpdatedAt: string;
}

interface DraftBroadcastMessage {
  readonly type: "draft-saved";
  readonly senderId: string;
  readonly draftId: string;
  readonly revision: string;
  readonly target: StudioTarget;
  readonly updatedAt: string;
}

interface BroadcastChannelLike {
  postMessage(message: unknown): void;
  addEventListener(type: "message", listener: (event: MessageEvent<unknown>) => void): void;
  removeEventListener(type: "message", listener: (event: MessageEvent<unknown>) => void): void;
  close(): void;
}

export interface UseStudioDraftControllerOptions {
  readonly document: DeckSpec;
  readonly target: StudioTarget;
  readonly hasLocalHistory: boolean;
  readonly openDocument: (document: DeckSpec, target: StudioTarget) => void;
  readonly repository?: StudioDraftRepository;
  readonly autosaveDelayMs?: number;
  readonly channelFactory?: (name: string) => BroadcastChannelLike;
}

export interface StudioDraftController {
  readonly activeDraftId?: string;
  readonly conflict?: DraftConflict;
  readonly drafts: readonly StoredStudioDraftV1[];
  readonly saveState: DraftSaveState;
  readonly placementMemory: PlacementMemory;
  readonly createDraftFromDocument: (document: DeckSpec, target: StudioTarget, name: string) => void;
  readonly deleteAll: () => Promise<void>;
  readonly flushPlacementMemory: () => void;
  readonly openConflictAsCopy: () => Promise<void>;
  readonly reloadConflict: () => Promise<void>;
  readonly restoreDraft: (id: string) => Promise<void>;
}

let draftSequence = 0;
function nextDraftId(): string {
  draftSequence += 1;
  return `draft_${Date.now().toString(36)}_${draftSequence.toString(36)}`;
}

function defaultRepository(): StudioDraftRepository | undefined {
  try {
    return createIndexedDbDraftRepository();
  } catch {
    return undefined;
  }
}

function defaultChannel(name: string): BroadcastChannelLike | undefined {
  return typeof BroadcastChannel === "function" ? new BroadcastChannel(name) : undefined;
}

function isDraftBroadcastMessage(value: unknown): value is DraftBroadcastMessage {
  if (typeof value !== "object" || value === null) return false;
  return Reflect.get(value, "type") === "draft-saved"
    && typeof Reflect.get(value, "senderId") === "string"
    && typeof Reflect.get(value, "draftId") === "string"
    && typeof Reflect.get(value, "revision") === "string"
    && ["wide", "standard", "portrait"].includes(String(Reflect.get(value, "target")))
    && typeof Reflect.get(value, "updatedAt") === "string";
}

export function useStudioDraftController(options: UseStudioDraftControllerOptions): StudioDraftController {
  const [repository] = useState(() => options.repository ?? defaultRepository());
  const [drafts, setDrafts] = useState<readonly StoredStudioDraftV1[]>([]);
  const [activeDraftId, setActiveDraftId] = useState<string>();
  const [saveState, setSaveState] = useState<DraftSaveState>({ status: repository ? "loading" : "error", ...(repository ? {} : { message: "Local drafts are unavailable in this browser." }) } as DraftSaveState);
  const [conflict, setConflict] = useState<DraftConflict>();
  const [sessionId] = useState(nextDraftId);
  const lastPersistedRevision = useRef<string>();
  const lastPersistedTarget = useRef<StudioTarget>();
  const placementMemoryRef = useRef<PlacementMemory>(createPlacementMemory());
  const [placementEpoch, setPlacementEpoch] = useState(0);
  const documentRef = useRef(options.document);
  const targetRef = useRef(options.target);
  documentRef.current = options.document;
  targetRef.current = options.target;

  const refresh = useCallback(async () => {
    if (!repository) return;
    try {
      setDrafts(await repository.list());
      setSaveState((state) => state.status === "loading" ? { status: "idle" } : state);
    } catch (error) {
      setSaveState({ status: "error", message: error instanceof Error ? error.message : "Local drafts could not be read." });
    }
  }, [repository]);

  useEffect(() => { void refresh(); }, [refresh]);

  const flushPlacementMemory = useCallback(() => {
    setPlacementEpoch((value) => value + 1);
    if (!repository || !activeDraftId) return;
    void repository.putPlacementMemory({
      draftId: activeDraftId,
      snapshots: placementMemoryRef.current.toRecord(),
    }).catch(() => undefined);
  }, [activeDraftId, repository]);

  useEffect(() => {
    if (!repository || !activeDraftId) return;
    void repository.putPlacementMemory({
      draftId: activeDraftId,
      snapshots: placementMemoryRef.current.toRecord(),
    }).catch(() => undefined);
  }, [activeDraftId, placementEpoch, repository]);

  useEffect(() => {
    const channel = options.channelFactory?.("pptx-ui-studio-drafts") ?? defaultChannel("pptx-ui-studio-drafts");
    if (!channel) return undefined;
    const onMessage = (event: MessageEvent<unknown>) => {
      if (!isDraftBroadcastMessage(event.data) || event.data.senderId === sessionId || event.data.draftId !== activeDraftId) return;
      if (event.data.revision === documentRef.current.provenance.revision && event.data.target === targetRef.current) {
        lastPersistedRevision.current = event.data.revision;
        lastPersistedTarget.current = event.data.target;
        void refresh();
        return;
      }
      setConflict({ draftId: event.data.draftId, remoteRevision: event.data.revision, remoteUpdatedAt: event.data.updatedAt });
    };
    channel.addEventListener("message", onMessage);
    return () => {
      channel.removeEventListener("message", onMessage);
      channel.close();
    };
  }, [activeDraftId, options.channelFactory, refresh, sessionId]);

  useEffect(() => {
    if (!repository || conflict) return undefined;
    let draftId = activeDraftId;
    if (!draftId) {
      if (!options.hasLocalHistory) return undefined;
      draftId = nextDraftId();
      setActiveDraftId(draftId);
      return undefined;
    }
    if (!options.hasLocalHistory && lastPersistedRevision.current !== undefined
      && options.document.provenance.revision !== lastPersistedRevision.current) return undefined;
    if (options.document.provenance.revision === lastPersistedRevision.current
      && options.target === lastPersistedTarget.current) return undefined;
    const controller = new AbortController();
    setSaveState({ status: "saving" });
    const timeout = globalThis.setTimeout(() => {
      void (async () => {
        try {
          const existing = await repository.get(draftId);
          if (controller.signal.aborted) return;
          const expectedRevision = lastPersistedRevision.current;
          if (existing && expectedRevision !== undefined
            && existing.document.provenance.revision !== expectedRevision
            && existing.document.provenance.revision !== options.document.provenance.revision) {
            setConflict({ draftId, remoteRevision: existing.document.provenance.revision, remoteUpdatedAt: existing.updatedAt });
            setSaveState({ status: "idle" });
            return;
          }
          const updatedAt = new Date().toISOString();
          const name = existing?.name ?? "Board update";
          const draft = createStudioDraft({ id: draftId, name, updatedAt, target: options.target, document: options.document });
          await repository.put(draft);
          if (controller.signal.aborted) return;
          lastPersistedRevision.current = draft.document.provenance.revision;
          lastPersistedTarget.current = draft.target;
          setSaveState({ status: "saved", updatedAt });
          await refresh();
          const channel = options.channelFactory?.("pptx-ui-studio-drafts") ?? defaultChannel("pptx-ui-studio-drafts");
          channel?.postMessage({ type: "draft-saved", senderId: sessionId, draftId, revision: draft.document.provenance.revision, target: draft.target, updatedAt } satisfies DraftBroadcastMessage);
          channel?.close();
        } catch (error) {
          if (!controller.signal.aborted) setSaveState({ status: "error", message: error instanceof Error ? error.message : "Local draft could not be saved." });
        }
      })();
    }, options.autosaveDelayMs ?? 500);
    return () => {
      controller.abort();
      globalThis.clearTimeout(timeout);
    };
  }, [activeDraftId, conflict, options.autosaveDelayMs, options.channelFactory, options.document, options.hasLocalHistory, options.target, refresh, repository, sessionId]);

  const createDraftFromDocument = useCallback((document: DeckSpec, target: StudioTarget, name: string) => {
    const id = nextDraftId();
    lastPersistedRevision.current = undefined;
    lastPersistedTarget.current = undefined;
    placementMemoryRef.current.replaceAll({});
    setPlacementEpoch((value) => value + 1);
    setConflict(undefined);
    setActiveDraftId(id);
    options.openDocument(document, target);
    if (repository) {
      const draft = createStudioDraft({ id, name, target, document });
      void repository.put(draft).then(() => {
        lastPersistedRevision.current = draft.document.provenance.revision;
        lastPersistedTarget.current = draft.target;
        setSaveState({ status: "saved", updatedAt: draft.updatedAt });
        return refresh();
      }).catch((error: unknown) => setSaveState({ status: "error", message: error instanceof Error ? error.message : "Local draft could not be saved." }));
    }
  }, [options.openDocument, refresh, repository]);

  const restoreDraft = useCallback(async (id: string) => {
    if (!repository) return;
    const draft = await repository.get(id);
    if (!draft) return;
    let memory: Awaited<ReturnType<StudioDraftRepository["getPlacementMemory"]>>;
    try {
      memory = await repository.getPlacementMemory(id);
    } catch {
      memory = undefined;
    }
    placementMemoryRef.current.replaceAll(memory?.snapshots ?? {});
    setPlacementEpoch((value) => value + 1);
    lastPersistedRevision.current = draft.document.provenance.revision;
    lastPersistedTarget.current = draft.target;
    setConflict(undefined);
    setActiveDraftId(draft.id);
    setSaveState({ status: "saved", updatedAt: draft.updatedAt });
    options.openDocument(draft.document, draft.target);
  }, [options.openDocument, repository]);

  const reloadConflict = useCallback(async () => {
    if (!conflict) return;
    await restoreDraft(conflict.draftId);
  }, [conflict, restoreDraft]);

  const openConflictAsCopy = useCallback(async () => {
    if (!conflict || !repository) return;
    const id = nextDraftId();
    const snapshots = placementMemoryRef.current.toRecord();
    const draft = createStudioDraft({ id, name: "Board update (conflict copy)", target: targetRef.current, document: documentRef.current });
    await repository.put(draft);
    await repository.putPlacementMemory({ draftId: id, snapshots });
    lastPersistedRevision.current = draft.document.provenance.revision;
    lastPersistedTarget.current = draft.target;
    setActiveDraftId(id);
    setConflict(undefined);
    setSaveState({ status: "saved", updatedAt: draft.updatedAt });
    await refresh();
  }, [conflict, refresh, repository]);

  const deleteAll = useCallback(async () => {
    if (!repository) return;
    await repository.deleteAll();
    placementMemoryRef.current.replaceAll({});
    setPlacementEpoch((value) => value + 1);
    setActiveDraftId(undefined);
    lastPersistedRevision.current = undefined;
    lastPersistedTarget.current = undefined;
    setConflict(undefined);
    setSaveState({ status: "idle" });
    await refresh();
  }, [refresh, repository]);

  return {
    ...(activeDraftId === undefined ? {} : { activeDraftId }),
    ...(conflict === undefined ? {} : { conflict }),
    drafts,
    saveState,
    placementMemory: placementMemoryRef.current,
    createDraftFromDocument,
    deleteAll,
    flushPlacementMemory,
    openConflictAsCopy,
    reloadConflict,
    restoreDraft,
  };
}
