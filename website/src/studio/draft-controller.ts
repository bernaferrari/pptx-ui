import type { DeckSpec } from "@pptx-ui/core";
import type { StudioTarget } from "pptx-ui/studio-protocol";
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
  return (
    Reflect.get(value, "type") === "draft-saved" &&
    typeof Reflect.get(value, "senderId") === "string" &&
    typeof Reflect.get(value, "draftId") === "string" &&
    typeof Reflect.get(value, "revision") === "string" &&
    ["wide", "standard", "portrait"].includes(String(Reflect.get(value, "target"))) &&
    typeof Reflect.get(value, "updatedAt") === "string"
  );
}

export function useStudioDraftController(options: UseStudioDraftControllerOptions): StudioDraftController {
  const [repository] = useState(() => options.repository ?? defaultRepository());
  const [drafts, setDrafts] = useState<readonly StoredStudioDraftV1[]>([]);
  const [activeDraftId, setActiveDraftId] = useState<string>();
  const [saveState, setSaveState] = useState<DraftSaveState>({
    status: repository ? "loading" : "error",
    ...(repository ? {} : { message: "Local drafts are unavailable in this browser." }),
  } as DraftSaveState);
  const [conflict, setConflict] = useState<DraftConflict>();
  const [sessionId] = useState(nextDraftId);
  const persisted = useRef(new Map<string, { revision: string; target: StudioTarget; updatedAt: string }>());
  const creating = useRef<StoredStudioDraftV1 | undefined>(undefined);
  const writing = useRef<string | undefined>(undefined);
  const placementMemoryRef = useRef<PlacementMemory>(createPlacementMemory());
  const [placementEpoch, setPlacementEpoch] = useState(0);
  const saveQueue = useRef<Promise<void>>(Promise.resolve());
  const saveIntent = useRef(0);
  const mounted = useRef(true);
  const documentRef = useRef(options.document);
  const targetRef = useRef(options.target);
  documentRef.current = options.document;
  targetRef.current = options.target;

  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
      saveIntent.current += 1;
    };
  }, []);

  const refresh = useCallback(async () => {
    if (!repository) return;
    try {
      setDrafts(await repository.list());
      setSaveState((state) => (state.status === "loading" ? { status: "idle" } : state));
    } catch (error) {
      setSaveState({
        status: "error",
        message: error instanceof Error ? error.message : "Local drafts could not be read.",
      });
    }
  }, [repository]);

  useEffect(() => {
    void refresh();
  }, [refresh]);

  const flushPlacementMemory = useCallback(() => {
    setPlacementEpoch((value) => value + 1);
    if (!repository || !activeDraftId) return;
    void repository
      .putPlacementMemory({
        draftId: activeDraftId,
        snapshots: placementMemoryRef.current.toRecord(),
      })
      .catch(() => undefined);
  }, [activeDraftId, repository]);

  useEffect(() => {
    if (!repository || !activeDraftId) return;
    void repository
      .putPlacementMemory({
        draftId: activeDraftId,
        snapshots: placementMemoryRef.current.toRecord(),
      })
      .catch(() => undefined);
  }, [activeDraftId, placementEpoch, repository]);

  useEffect(() => {
    const channel = options.channelFactory?.("pptx-ui-studio-drafts") ?? defaultChannel("pptx-ui-studio-drafts");
    if (!channel) return undefined;
    const onMessage = (event: MessageEvent<unknown>) => {
      if (
        !isDraftBroadcastMessage(event.data) ||
        event.data.senderId === sessionId ||
        event.data.draftId !== activeDraftId
      )
        return;
      if (event.data.revision === documentRef.current.provenance.revision && event.data.target === targetRef.current) {
        persisted.current.set(event.data.draftId, {
          revision: event.data.revision,
          target: event.data.target,
          updatedAt: event.data.updatedAt,
        });
        void refresh();
        return;
      }
      setConflict({
        draftId: event.data.draftId,
        remoteRevision: event.data.revision,
        remoteUpdatedAt: event.data.updatedAt,
      });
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
    const revision = options.document.provenance.revision;
    const saved = persisted.current.get(draftId);
    const initial = creating.current;
    // Import queues its initial save immediately. Subsequent edits use the same queue.
    if (
      !options.hasLocalHistory &&
      initial?.id === draftId &&
      initial.document.provenance.revision === revision &&
      initial.target === options.target
    )
      return;
    if (!options.hasLocalHistory && saved && revision !== saved.revision) return;
    const intent = ++saveIntent.current;
    if (saved?.revision === revision && saved.target === options.target && writing.current !== draftId) {
      setSaveState({ status: "saved", updatedAt: saved.updatedAt });
      return;
    }
    setSaveState({ status: "saving" });
    const timeout = globalThis.setTimeout(() => {
      saveQueue.current = saveQueue.current
        .catch(() => undefined)
        .then(async () => {
          if (!mounted.current || intent !== saveIntent.current) return;
          try {
            const existing = await repository.get(draftId);
            if (!mounted.current || intent !== saveIntent.current) return;
            const expected = persisted.current.get(draftId);
            const updatedAt = new Date().toISOString();
            const name = existing?.name ?? "Board update";
            const draft = createStudioDraft({
              id: draftId,
              name,
              updatedAt,
              target: options.target,
              document: options.document,
            });
            writing.current = draftId;
            const result = await repository.compareAndSwap(draft, expected);
            if (result.status === "conflict") {
              if (!mounted.current || intent !== saveIntent.current) return;
              const remote = result.current;
              if (remote)
                setConflict({
                  draftId,
                  remoteRevision: remote.document.provenance.revision,
                  remoteUpdatedAt: remote.updatedAt,
                });
              else setSaveState({ status: "error", message: "This local draft was removed in another Studio tab." });
              if (remote) setSaveState({ status: "idle" });
              return;
            }
            persisted.current.set(draftId, { revision, target: draft.target, updatedAt });
            if (!mounted.current || intent !== saveIntent.current) return;
            setSaveState({ status: "saved", updatedAt });
            await refresh();
            const channel =
              options.channelFactory?.("pptx-ui-studio-drafts") ?? defaultChannel("pptx-ui-studio-drafts");
            channel?.postMessage({
              type: "draft-saved",
              senderId: sessionId,
              draftId,
              revision: draft.document.provenance.revision,
              target: draft.target,
              updatedAt,
            } satisfies DraftBroadcastMessage);
            channel?.close();
          } catch (error) {
            if (mounted.current && intent === saveIntent.current)
              setSaveState({
                status: "error",
                message: error instanceof Error ? error.message : "Local draft could not be saved.",
              });
          } finally {
            writing.current = undefined;
          }
        });
    }, options.autosaveDelayMs ?? 500);
    return () => {
      globalThis.clearTimeout(timeout);
    };
  }, [
    activeDraftId,
    conflict,
    options.autosaveDelayMs,
    options.channelFactory,
    options.document,
    options.hasLocalHistory,
    options.target,
    refresh,
    repository,
    sessionId,
  ]);

  const createDraftFromDocument = useCallback(
    (document: DeckSpec, target: StudioTarget, name: string) => {
      const id = nextDraftId();
      const intent = ++saveIntent.current;
      placementMemoryRef.current.replaceAll({});
      setPlacementEpoch((value) => value + 1);
      setConflict(undefined);
      setActiveDraftId(id);
      options.openDocument(document, target);
      if (repository) {
        const draft = createStudioDraft({ id, name, target, document });
        creating.current = draft;
        setSaveState({ status: "saving" });
        saveQueue.current = saveQueue.current
          .catch(() => undefined)
          .then(async () => {
            const result = await repository.compareAndSwap(draft, undefined);
            if (result.status === "conflict") throw new Error("A local draft with this identifier already exists.");
            persisted.current.set(id, { revision: document.provenance.revision, target, updatedAt: draft.updatedAt });
            if (!mounted.current || intent !== saveIntent.current) return;
            setSaveState({ status: "saved", updatedAt: draft.updatedAt });
            await refresh();
          })
          .catch((error: unknown) => {
            if (mounted.current && intent === saveIntent.current)
              setSaveState({
                status: "error",
                message: error instanceof Error ? error.message : "Local draft could not be saved.",
              });
          })
          .finally(() => {
            if (creating.current?.id === id) creating.current = undefined;
          });
      }
    },
    [options.openDocument, refresh, repository],
  );

  const restoreDraft = useCallback(
    async (id: string) => {
      if (!repository) return;
      saveIntent.current += 1;
      await saveQueue.current.catch(() => undefined);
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
      persisted.current.set(id, {
        revision: draft.document.provenance.revision,
        target: draft.target,
        updatedAt: draft.updatedAt,
      });
      setConflict(undefined);
      setActiveDraftId(draft.id);
      setSaveState({ status: "saved", updatedAt: draft.updatedAt });
      options.openDocument(draft.document, draft.target);
    },
    [options.openDocument, repository],
  );

  const reloadConflict = useCallback(async () => {
    if (!conflict) return;
    await restoreDraft(conflict.draftId);
  }, [conflict, restoreDraft]);

  const openConflictAsCopy = useCallback(async () => {
    if (!conflict || !repository) return;
    const id = nextDraftId();
    const intent = ++saveIntent.current;
    const snapshots = placementMemoryRef.current.toRecord();
    const draft = createStudioDraft({
      id,
      name: "Board update (conflict copy)",
      target: targetRef.current,
      document: documentRef.current,
    });
    saveQueue.current = saveQueue.current
      .catch(() => undefined)
      .then(async () => {
        const result = await repository.compareAndSwap(draft, undefined);
        if (result.status === "conflict") throw new Error("A local draft with this identifier already exists.");
      });
    await saveQueue.current;
    if (!mounted.current || intent !== saveIntent.current) return;
    await repository.putPlacementMemory({ draftId: id, snapshots });
    persisted.current.set(id, {
      revision: draft.document.provenance.revision,
      target: draft.target,
      updatedAt: draft.updatedAt,
    });
    setActiveDraftId(id);
    setConflict(undefined);
    setSaveState({ status: "saved", updatedAt: draft.updatedAt });
    await refresh();
  }, [conflict, refresh, repository]);

  const deleteAll = useCallback(async () => {
    if (!repository) return;
    saveIntent.current += 1;
    saveQueue.current = saveQueue.current.catch(() => undefined).then(() => repository.deleteAll());
    await saveQueue.current;
    placementMemoryRef.current.replaceAll({});
    setPlacementEpoch((value) => value + 1);
    setActiveDraftId(undefined);
    persisted.current.clear();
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
