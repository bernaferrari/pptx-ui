import { IDBFactory } from "fake-indexeddb";
import { describe, expect, it } from "vitest";
import {
  createIndexedDbDraftRepository,
  createStudioDraft,
  migrateStoredDraft,
  STUDIO_DRAFT_STORAGE_VERSION,
  StudioDraftStorageError,
} from "./drafts";
import { studioTestDocument } from "./test-fixture";

function repository(options: { readonly maxDrafts?: number; readonly maxDraftBytes?: number } = {}) {
  return createIndexedDbDraftRepository({
    indexedDB: new IDBFactory(),
    databaseName: `draft-test-${crypto.randomUUID()}`,
    ...options,
  });
}

describe("IndexedDB Studio drafts", () => {
  it("creates, updates, reloads, and deletes validated versioned drafts", async () => {
    const store = repository();
    const document = studioTestDocument();
    const first = createStudioDraft({
      id: "board_update",
      name: "Board update",
      target: "wide",
      document,
      updatedAt: "2026-08-21T12:00:00.000Z",
    });
    await store.put(first);
    expect(await store.get(first.id)).toEqual(first);

    const updated = createStudioDraft({
      ...first,
      name: "Board update v2",
      target: "portrait",
      updatedAt: "2026-08-21T13:00:00.000Z",
    });
    await store.put(updated);
    expect(await store.list()).toEqual([updated]);

    await store.delete(updated.id);
    expect(await store.get(updated.id)).toBeUndefined();
    await store.put(first);
    await store.deleteAll();
    expect(await store.list()).toEqual([]);
  });

  it("rejects quota-sized drafts without writing partial state", async () => {
    const store = repository({ maxDraftBytes: 64 });
    const draft = createStudioDraft({
      id: "too_large",
      name: "Too large",
      target: "wide",
      document: studioTestDocument(),
    });
    await expect(store.put(draft)).rejects.toMatchObject({ kind: "quota" } satisfies Partial<StudioDraftStorageError>);
    expect(await store.list()).toEqual([]);
  });

  it("prunes the oldest drafts at the documented retention bound", async () => {
    const store = repository({ maxDrafts: 2 });
    const document = studioTestDocument();
    await store.put(
      createStudioDraft({
        id: "draft_1",
        name: "One",
        target: "wide",
        document,
        updatedAt: "2026-08-21T10:00:00.000Z",
      }),
    );
    await store.put(
      createStudioDraft({
        id: "draft_2",
        name: "Two",
        target: "wide",
        document,
        updatedAt: "2026-08-21T11:00:00.000Z",
      }),
    );
    await store.put(
      createStudioDraft({
        id: "draft_3",
        name: "Three",
        target: "wide",
        document,
        updatedAt: "2026-08-21T12:00:00.000Z",
      }),
    );

    expect((await store.list()).map((draft) => draft.id)).toEqual(["draft_3", "draft_2"]);
  });

  it("compares and swaps a draft atomically without overwriting a newer revision", async () => {
    const store = repository();
    const document = studioTestDocument();
    const first = createStudioDraft({
      id: "shared_draft",
      name: "Shared",
      target: "wide",
      document,
      updatedAt: "2026-08-21T10:00:00.000Z",
    });
    expect(await store.compareAndSwap(first, undefined)).toEqual({ status: "saved" });

    const remote = createStudioDraft({ ...first, target: "portrait", updatedAt: "2026-08-21T11:00:00.000Z" });
    expect(await store.compareAndSwap(remote, { revision: document.provenance.revision, target: "wide" })).toEqual({
      status: "saved",
    });

    const stale = createStudioDraft({ ...first, name: "Stale tab", updatedAt: "2026-08-21T12:00:00.000Z" });
    const result = await store.compareAndSwap(stale, { revision: document.provenance.revision, target: "wide" });
    expect(result).toEqual({ status: "conflict", current: remote });
    expect(await store.get(first.id)).toEqual(remote);
  });

  it("applies retention inside the same transaction for concurrent writes", async () => {
    const store = repository({ maxDrafts: 2 });
    const document = studioTestDocument();
    const drafts = [
      createStudioDraft({
        id: "concurrent_1",
        name: "One",
        target: "wide",
        document,
        updatedAt: "2026-08-21T10:00:00.000Z",
      }),
      createStudioDraft({
        id: "concurrent_2",
        name: "Two",
        target: "wide",
        document,
        updatedAt: "2026-08-21T11:00:00.000Z",
      }),
      createStudioDraft({
        id: "concurrent_3",
        name: "Three",
        target: "wide",
        document,
        updatedAt: "2026-08-21T12:00:00.000Z",
      }),
    ];
    await Promise.all(drafts.map((draft) => store.put(draft)));
    expect((await store.list()).map((draft) => draft.id)).toEqual(["concurrent_3", "concurrent_2"]);
  });

  it("has an explicit migration hook and rejects invalid records safely", () => {
    const document = studioTestDocument();
    expect(() => migrateStoredDraft({ storageVersion: 2, id: "future", document })).toThrow(/version 2/u);
    expect(() =>
      migrateStoredDraft({
        storageVersion: 1,
        id: "bad id",
        name: "Bad",
        updatedAt: "today",
        target: "wide",
        document,
      }),
    ).toThrow(/id is invalid/u);
    expect(() =>
      migrateStoredDraft({
        storageVersion: 1,
        id: "revision_mismatch",
        name: "Mismatch",
        updatedAt: "2026-08-21T12:00:00.000Z",
        target: "wide",
        document: { ...document, provenance: { ...document.provenance, revision: "fnv1a64:dead" } },
      }),
    ).toThrow(/revision mismatch/u);
  });

  it("lists v1 drafts after opening the same database at v2 and drops memory when a draft is evicted", async () => {
    const factory = new IDBFactory();
    const databaseName = `draft-upgrade-${crypto.randomUUID()}`;
    const document = studioTestDocument();
    const first = createStudioDraft({
      id: "legacy_one",
      name: "Legacy one",
      target: "wide",
      document,
      updatedAt: "2026-08-21T10:00:00.000Z",
    });
    await new Promise<void>((resolve, reject) => {
      const request = factory.open(databaseName, 1);
      request.addEventListener("upgradeneeded", () => {
        request.result.createObjectStore("drafts", { keyPath: "id" });
      });
      request.addEventListener("success", () => {
        const db = request.result;
        const transaction = db.transaction("drafts", "readwrite");
        transaction.objectStore("drafts").put({ ...first, storageVersion: STUDIO_DRAFT_STORAGE_VERSION });
        transaction.addEventListener("complete", () => {
          db.close();
          resolve();
        });
        transaction.addEventListener("error", () => reject(transaction.error));
      });
      request.addEventListener("error", () => reject(request.error));
    });

    const store = createIndexedDbDraftRepository({ indexedDB: factory, databaseName, maxDrafts: 1 });
    expect((await store.list()).map((draft) => draft.id)).toEqual(["legacy_one"]);

    await store.putPlacementMemory({ draftId: "legacy_one", snapshots: { "slide-one--header": { height: 42 } } });
    expect((await store.getPlacementMemory("legacy_one"))?.snapshots["slide-one--header"]).toEqual({ height: 42 });
    await store.put(
      createStudioDraft({
        id: "newer",
        name: "Newer",
        target: "wide",
        document,
        updatedAt: "2026-08-21T12:00:00.000Z",
      }),
    );
    expect((await store.list()).map((draft) => draft.id)).toEqual(["newer"]);
    expect(await store.getPlacementMemory("legacy_one")).toBeUndefined();
  });
});
