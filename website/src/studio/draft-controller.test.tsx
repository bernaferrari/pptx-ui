import { applyDeckPatch, type DeckSpec } from "@pptx-ui/core";
import { type StudioTarget } from "pptx-ui/studio-protocol";
import { act, renderHook, waitFor } from "@testing-library/react";
import { describe, expect, it, vi } from "vitest";
import { useStudioDraftController, type UseStudioDraftControllerOptions } from "./draft-controller";
import { createStudioDraft, type StoredStudioDraftV1, type StudioDraftRepository } from "./drafts";
import { createSetTextPatch } from "./patches";
import { studioTestDocument } from "./test-fixture";

function memoryRepository(initial: readonly StoredStudioDraftV1[]): StudioDraftRepository {
  const records = new Map(initial.map((draft) => [draft.id, draft]));
  const memory = new Map<string, Readonly<Record<string, Readonly<Record<string, unknown>>>>>();
  return {
    async list() {
      return [...records.values()].sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
    },
    async get(id) {
      return records.get(id);
    },
    async put(draft) {
      records.set(draft.id, draft);
    },
    async compareAndSwap(draft, expected) {
      const current = records.get(draft.id);
      if (
        expected === undefined
          ? current !== undefined
          : current?.document.provenance.revision !== expected.revision || current.target !== expected.target
      ) {
        return current === undefined ? { status: "conflict" as const } : { status: "conflict" as const, current };
      }
      records.set(draft.id, draft);
      return { status: "saved" as const };
    },
    async delete(id) {
      records.delete(id);
      memory.delete(id);
    },
    async deleteAll() {
      records.clear();
      memory.clear();
    },
    async getPlacementMemory(draftId) {
      const snapshots = memory.get(draftId);
      return snapshots === undefined ? undefined : { draftId, snapshots };
    },
    async putPlacementMemory(record) {
      memory.set(record.draftId, record.snapshots);
    },
  };
}

function channelHub() {
  type Listener = (event: MessageEvent<unknown>) => void;
  const channels = new Set<{ listeners: Set<Listener> }>();
  const factory = (_name: string) => {
    const channel = { listeners: new Set<Listener>() };
    channels.add(channel);
    return {
      postMessage(message: unknown) {
        for (const target of channels) {
          if (target !== channel)
            for (const listener of target.listeners) listener(new MessageEvent("message", { data: message }));
        }
      },
      addEventListener(_type: "message", listener: Listener) {
        channel.listeners.add(listener);
      },
      removeEventListener(_type: "message", listener: Listener) {
        channel.listeners.delete(listener);
      },
      close() {
        channels.delete(channel);
      },
    };
  };
  return {
    factory,
    broadcast(message: unknown) {
      for (const target of channels)
        for (const listener of target.listeners) listener(new MessageEvent("message", { data: message }));
    },
  };
}

interface HookProps {
  readonly document: DeckSpec;
  readonly target: StudioTarget;
  readonly hasLocalHistory: boolean;
}

describe("Studio draft conflicts", () => {
  it.each([false, true])(
    "persists a fresh import without conflicting with its first edit (edited: %s)",
    async (editDuringImport) => {
      const original = studioTestDocument();
      const backing = memoryRepository([]);
      let releaseImport!: () => void;
      const release = new Promise<void>((resolve) => {
        releaseImport = resolve;
      });
      const compareAndSwap = vi.fn<StudioDraftRepository["compareAndSwap"]>(async (draft, expected) => {
        await release;
        return backing.compareAndSwap(draft, expected);
      });
      const repository = { ...backing, compareAndSwap };
      const openDocument = vi.fn();
      const hook = renderHook(
        ({ document, target, hasLocalHistory }: HookProps) =>
          useStudioDraftController({ document, target, hasLocalHistory, openDocument, repository, autosaveDelayMs: 0 }),
        { initialProps: { document: original, target: "wide", hasLocalHistory: false } },
      );
      act(() => hook.result.current.createDraftFromDocument(original, "wide", "Presentation source"));
      await waitFor(() => expect(compareAndSwap).toHaveBeenCalledTimes(1));
      const latest = editDuringImport
        ? applyDeckPatch(original, createSetTextPatch(original, "slide-one--header--title", "Edited during import"))
            .document
        : original;
      if (editDuringImport) hook.rerender({ document: latest, target: "wide", hasLocalHistory: true });
      releaseImport();
      await waitFor(() => expect(hook.result.current.saveState.status).toBe("saved"));
      expect(hook.result.current.conflict).toBeUndefined();
      expect(compareAndSwap).toHaveBeenCalledTimes(editDuringImport ? 2 : 1);
      expect((await backing.list())[0]).toMatchObject({ name: "Presentation source", document: latest });
    },
  );

  it("serializes rapid save intents without treating its own in-flight write as a remote conflict", async () => {
    const original = studioTestDocument();
    const initial = createStudioDraft({
      id: "serialized_draft",
      name: "Serialized",
      target: "wide",
      document: original,
    });
    const backing = memoryRepository([initial]);
    const compare = backing.compareAndSwap.bind(backing);
    let releaseFirst!: () => void;
    let markFirstStarted!: () => void;
    const firstStarted = new Promise<void>((resolve) => {
      markFirstStarted = resolve;
    });
    const release = new Promise<void>((resolve) => {
      releaseFirst = resolve;
    });
    let calls = 0;
    const repository: StudioDraftRepository = {
      ...backing,
      async compareAndSwap(draft, expected) {
        calls += 1;
        if (calls === 1) {
          markFirstStarted();
          await release;
        }
        return compare(draft, expected);
      },
    };
    const openDocument = vi.fn();
    const useDrafts = ({ document, target, hasLocalHistory }: HookProps) =>
      useStudioDraftController({
        document,
        target,
        hasLocalHistory,
        openDocument,
        repository,
        autosaveDelayMs: 0,
      });
    const hook = renderHook(useDrafts, {
      initialProps: { document: original, target: "wide", hasLocalHistory: false },
    });
    await waitFor(() => expect(hook.result.current.drafts).toHaveLength(1));
    await act(async () => {
      await hook.result.current.restoreDraft("serialized_draft");
    });

    const first = applyDeckPatch(
      original,
      createSetTextPatch(original, "slide-one--header--title", "First local edit"),
    ).document;
    hook.rerender({ document: first, target: "wide", hasLocalHistory: true });
    await firstStarted;
    const second = applyDeckPatch(
      first,
      createSetTextPatch(first, "slide-one--header--title", "Newest local edit"),
    ).document;
    hook.rerender({ document: second, target: "wide", hasLocalHistory: true });
    releaseFirst();

    await waitFor(async () =>
      expect((await repository.get("serialized_draft"))?.document.provenance.revision).toBe(second.provenance.revision),
    );
    expect(hook.result.current.conflict).toBeUndefined();
  });

  it("warns two active tabs, can reload remote work, and can preserve local work as a copy", async () => {
    const original = studioTestDocument();
    const repository = memoryRepository([
      createStudioDraft({
        id: "shared_draft",
        name: "Shared draft",
        target: "wide",
        document: original,
        updatedAt: "2026-08-21T12:00:00.000Z",
      }),
    ]);
    const hub = channelHub();
    const firstOpen = vi.fn();
    const secondOpen = vi.fn();
    const useDrafts =
      (openDocument: UseStudioDraftControllerOptions["openDocument"]) =>
      ({ document, target, hasLocalHistory }: HookProps) =>
        useStudioDraftController({
          document,
          target,
          hasLocalHistory,
          openDocument,
          repository,
          autosaveDelayMs: 0,
          channelFactory: hub.factory,
        });
    const first = renderHook(useDrafts(firstOpen), {
      initialProps: { document: original, target: "wide", hasLocalHistory: false },
    });
    const second = renderHook(useDrafts(secondOpen), {
      initialProps: { document: original, target: "wide", hasLocalHistory: false },
    });

    await waitFor(() => expect(first.result.current.drafts).toHaveLength(1));
    await act(async () => {
      await Promise.all([
        first.result.current.restoreDraft("shared_draft"),
        second.result.current.restoreDraft("shared_draft"),
      ]);
    });

    const remote = applyDeckPatch(
      original,
      createSetTextPatch(original, "slide-one--header--title", "Remote tab title"),
    ).document;
    first.rerender({ document: remote, target: "wide", hasLocalHistory: true });
    await waitFor(async () =>
      expect((await repository.get("shared_draft"))?.document.provenance.revision).toBe(remote.provenance.revision),
    );
    await waitFor(() => expect(second.result.current.conflict?.remoteRevision).toBe(remote.provenance.revision));
    expect(secondOpen).toHaveBeenLastCalledWith(original, "wide");

    await act(async () => {
      await second.result.current.reloadConflict();
    });
    expect(secondOpen).toHaveBeenLastCalledWith(remote, "wide");
    expect(second.result.current.conflict).toBeUndefined();

    second.rerender({ document: remote, target: "wide", hasLocalHistory: false });
    const local = applyDeckPatch(
      remote,
      createSetTextPatch(remote, "slide-one--header--title", "Keep my tab as a copy"),
    ).document;
    second.rerender({ document: local, target: "wide", hasLocalHistory: true });
    const newerRemote = applyDeckPatch(
      remote,
      createSetTextPatch(remote, "slide-one--header--title", "Newer remote title"),
    ).document;
    const newerDraft = createStudioDraft({
      id: "shared_draft",
      name: "Shared draft",
      target: "wide",
      document: newerRemote,
    });
    await repository.put(newerDraft);
    act(() =>
      hub.broadcast({
        type: "draft-saved",
        senderId: "another_tab",
        draftId: "shared_draft",
        revision: newerRemote.provenance.revision,
        target: "wide",
        updatedAt: newerDraft.updatedAt,
      }),
    );
    await waitFor(() => expect(second.result.current.conflict?.remoteRevision).toBe(newerRemote.provenance.revision));

    await act(async () => {
      await second.result.current.openConflictAsCopy();
    });
    const saved = await repository.list();
    expect(saved).toHaveLength(2);
    expect(saved.find((draft) => draft.id !== "shared_draft")?.document.provenance.revision).toBe(
      local.provenance.revision,
    );
    expect((await repository.get("shared_draft"))?.document.provenance.revision).toBe(newerRemote.provenance.revision);
    expect(second.result.current.conflict).toBeUndefined();
  });
});
