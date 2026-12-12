import { fromDeckSpec, type DeckSpec } from "@pptx-ui/core";
import { type StudioTarget } from "pptx-ui/studio-protocol";
import { parseDeckSpec } from "./serialization";

export const STUDIO_DRAFT_STORAGE_VERSION = 1 as const;
export const STUDIO_IDB_VERSION = 2 as const;
export const STUDIO_DRAFT_LIMIT = 20;
export const STUDIO_DRAFT_BYTES_LIMIT = 5 * 1024 * 1024;
export const STUDIO_DRAFT_TOTAL_BYTES_LIMIT = 25 * 1024 * 1024;

export interface StoredStudioDraftV1 {
  readonly storageVersion: typeof STUDIO_DRAFT_STORAGE_VERSION;
  readonly id: string;
  readonly name: string;
  readonly updatedAt: string;
  readonly target: StudioTarget;
  readonly document: DeckSpec;
}

export class StudioDraftStorageError extends Error {
  readonly kind: "unavailable" | "invalid" | "quota" | "database";

  constructor(kind: StudioDraftStorageError["kind"], message: string) {
    super(message);
    this.name = "StudioDraftStorageError";
    this.kind = kind;
  }
}

export interface StoredPlacementMemoryV1 {
  readonly draftId: string;
  readonly snapshots: Readonly<Record<string, Readonly<Record<string, unknown>>>>;
}

export interface StudioDraftRepository {
  list(): Promise<readonly StoredStudioDraftV1[]>;
  get(id: string): Promise<StoredStudioDraftV1 | undefined>;
  put(draft: StoredStudioDraftV1): Promise<void>;
  compareAndSwap(draft: StoredStudioDraftV1, expected: DraftVersion | undefined): Promise<DraftCompareAndSwapResult>;
  delete(id: string): Promise<void>;
  deleteAll(): Promise<void>;
  getPlacementMemory(draftId: string): Promise<StoredPlacementMemoryV1 | undefined>;
  putPlacementMemory(record: StoredPlacementMemoryV1): Promise<void>;
}

export interface DraftVersion {
  readonly revision: string;
  readonly target: StudioTarget;
}

export type DraftCompareAndSwapResult =
  | Readonly<{ status: "saved" }>
  | Readonly<{ status: "conflict"; current?: StoredStudioDraftV1 }>;

export interface IndexedDbDraftRepositoryOptions {
  readonly indexedDB?: IDBFactory;
  readonly databaseName?: string;
  readonly maxDrafts?: number;
  readonly maxDraftBytes?: number;
  readonly maxTotalBytes?: number;
}

const targets = new Set<StudioTarget>(["wide", "standard", "portrait"]);
const draftId = /^[A-Za-z0-9][A-Za-z0-9_-]{0,127}$/u;
const fields = new Set(["storageVersion", "id", "name", "updatedAt", "target", "document"]);

function byteSize(value: unknown): number {
  return new TextEncoder().encode(JSON.stringify(value)).byteLength;
}

function safeDraft(value: unknown): StoredStudioDraftV1 {
  if (typeof value !== "object" || value === null || Array.isArray(value)) {
    throw new StudioDraftStorageError("invalid", "Stored draft is not an object.");
  }
  if (Object.keys(value).some((key) => !fields.has(key))) {
    throw new StudioDraftStorageError("invalid", "Stored draft contains unsupported fields.");
  }
  const storageVersion = Reflect.get(value, "storageVersion");
  if (storageVersion !== STUDIO_DRAFT_STORAGE_VERSION) {
    throw new StudioDraftStorageError("invalid", `Stored draft version ${String(storageVersion)} is not supported.`);
  }
  const id = Reflect.get(value, "id");
  const name = Reflect.get(value, "name");
  const updatedAt = Reflect.get(value, "updatedAt");
  const target = Reflect.get(value, "target");
  const documentValue = Reflect.get(value, "document");
  if (typeof id !== "string" || !draftId.test(id))
    throw new StudioDraftStorageError("invalid", "Stored draft id is invalid.");
  if (typeof name !== "string" || name.trim().length === 0 || name.length > 160)
    throw new StudioDraftStorageError("invalid", "Stored draft name is invalid.");
  if (typeof updatedAt !== "string" || !Number.isFinite(Date.parse(updatedAt)))
    throw new StudioDraftStorageError("invalid", "Stored draft timestamp is invalid.");
  if (typeof target !== "string" || !targets.has(target as StudioTarget))
    throw new StudioDraftStorageError("invalid", "Stored draft target is invalid.");
  let document: DeckSpec;
  try {
    document = parseDeckSpec(JSON.stringify(documentValue));
    fromDeckSpec(document);
  } catch (error) {
    throw new StudioDraftStorageError(
      "invalid",
      error instanceof Error ? error.message : "Stored draft DeckSpec is invalid.",
    );
  }
  return Object.freeze({ storageVersion, id, name: name.trim(), updatedAt, target: target as StudioTarget, document });
}

/** Version dispatch point for future atomic draft migrations. */
export function migrateStoredDraft(value: unknown): StoredStudioDraftV1 {
  return safeDraft(value);
}

function databaseError(error: unknown): StudioDraftStorageError {
  if (error instanceof DOMException && error.name === "QuotaExceededError") {
    return new StudioDraftStorageError(
      "quota",
      "Browser storage is full. Export DeckSpec JSON, then remove an older local draft.",
    );
  }
  return new StudioDraftStorageError("database", "The browser could not update local drafts.");
}

export function createIndexedDbDraftRepository(options: IndexedDbDraftRepositoryOptions = {}): StudioDraftRepository {
  const factory = options.indexedDB ?? globalThis.indexedDB;
  if (!factory) throw new StudioDraftStorageError("unavailable", "IndexedDB is unavailable in this browser.");
  const databaseName = options.databaseName ?? "pptx-ui-studio";
  const maxDrafts = options.maxDrafts ?? STUDIO_DRAFT_LIMIT;
  const maxDraftBytes = options.maxDraftBytes ?? STUDIO_DRAFT_BYTES_LIMIT;
  const maxTotalBytes = options.maxTotalBytes ?? STUDIO_DRAFT_TOTAL_BYTES_LIMIT;
  if (![maxDrafts, maxDraftBytes, maxTotalBytes].every((value) => Number.isSafeInteger(value) && value > 0)) {
    throw new StudioDraftStorageError("invalid", "Draft repository limits must be positive integers.");
  }

  const database = new Promise<IDBDatabase>((resolve, reject) => {
    const request = factory.open(databaseName, STUDIO_IDB_VERSION);
    request.addEventListener("upgradeneeded", () => {
      const db = request.result;
      if (!db.objectStoreNames.contains("drafts")) db.createObjectStore("drafts", { keyPath: "id" });
      if (!db.objectStoreNames.contains("placement-memory"))
        db.createObjectStore("placement-memory", { keyPath: "draftId" });
    });
    request.addEventListener(
      "success",
      () => {
        const db = request.result;
        db.addEventListener("versionchange", () => {
          db.close();
        });
        resolve(db);
      },
      { once: true },
    );
    request.addEventListener("error", () => reject(databaseError(request.error)), { once: true });
  });

  async function readAll(): Promise<readonly StoredStudioDraftV1[]> {
    const db = await database;
    return new Promise((resolve, reject) => {
      const transaction = db.transaction("drafts", "readonly");
      const request = transaction.objectStore("drafts").getAll();
      request.addEventListener(
        "success",
        () => {
          try {
            resolve(request.result.map(migrateStoredDraft).sort((a, b) => b.updatedAt.localeCompare(a.updatedAt)));
          } catch (error) {
            reject(error);
          }
        },
        { once: true },
      );
      request.addEventListener("error", () => reject(databaseError(request.error)), { once: true });
    });
  }

  async function mutate(action: (drafts: IDBObjectStore, memory: IDBObjectStore) => void): Promise<void> {
    const db = await database;
    return new Promise((resolve, reject) => {
      const transaction = db.transaction(["drafts", "placement-memory"], "readwrite");
      transaction.addEventListener("complete", () => resolve(), { once: true });
      transaction.addEventListener("abort", () => reject(databaseError(transaction.error)), { once: true });
      transaction.addEventListener("error", () => reject(databaseError(transaction.error)), { once: true });
      action(transaction.objectStore("drafts"), transaction.objectStore("placement-memory"));
    });
  }

  async function writeDraft(
    input: StoredStudioDraftV1,
    expected: DraftVersion | undefined,
    compareAndSwap: boolean,
  ): Promise<DraftCompareAndSwapResult> {
    const draft = migrateStoredDraft(input);
    const draftBytes = byteSize(draft);
    if (draftBytes > maxDraftBytes) {
      throw new StudioDraftStorageError(
        "quota",
        `This draft exceeds the ${Math.floor(maxDraftBytes / 1024 / 1024)} MiB browser-draft limit.`,
      );
    }
    const db = await database;
    return new Promise((resolve, reject) => {
      const transaction = db.transaction(["drafts", "placement-memory"], "readwrite");
      const store = transaction.objectStore("drafts");
      const memory = transaction.objectStore("placement-memory");
      const request = store.getAll();
      let outcome: DraftCompareAndSwapResult = { status: "saved" };
      let actionError: unknown;
      request.addEventListener(
        "success",
        () => {
          try {
            const all = request.result.map(migrateStoredDraft);
            const current = all.find((item) => item.id === draft.id);
            if (
              compareAndSwap &&
              (expected === undefined
                ? current !== undefined
                : current?.document.provenance.revision !== expected.revision || current.target !== expected.target)
            ) {
              outcome = current === undefined ? { status: "conflict" } : { status: "conflict", current };
              return;
            }
            const existing = all.filter((item) => item.id !== draft.id);
            const retained = [draft, ...existing].sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
            let retainedBytes = 0;
            const keep = new Set<string>();
            for (const item of retained) {
              const itemBytes = byteSize(item);
              if (keep.size >= maxDrafts || retainedBytes + itemBytes > maxTotalBytes) continue;
              keep.add(item.id);
              retainedBytes += itemBytes;
            }
            if (!keep.has(draft.id))
              throw new StudioDraftStorageError(
                "quota",
                "This draft does not fit within the local browser-draft budget.",
              );
            store.put(draft);
            for (const item of existing) {
              if (keep.has(item.id)) continue;
              store.delete(item.id);
              memory.delete(item.id);
            }
          } catch (error) {
            actionError = error;
            transaction.abort();
          }
        },
        { once: true },
      );
      request.addEventListener(
        "error",
        () => {
          actionError = databaseError(request.error);
          transaction.abort();
        },
        { once: true },
      );
      transaction.addEventListener("complete", () => resolve(outcome), { once: true });
      transaction.addEventListener("abort", () => reject(actionError ?? databaseError(transaction.error)), {
        once: true,
      });
      transaction.addEventListener(
        "error",
        () => {
          actionError ??= databaseError(transaction.error);
        },
        { once: true },
      );
    });
  }

  return Object.freeze({
    list: readAll,
    async get(id: string): Promise<StoredStudioDraftV1 | undefined> {
      if (!draftId.test(id)) return undefined;
      const db = await database;
      return new Promise<StoredStudioDraftV1 | undefined>((resolve, reject) => {
        const request = db.transaction("drafts", "readonly").objectStore("drafts").get(id);
        request.addEventListener(
          "success",
          () => {
            try {
              resolve(request.result === undefined ? undefined : migrateStoredDraft(request.result));
            } catch (error) {
              reject(error);
            }
          },
          { once: true },
        );
        request.addEventListener("error", () => reject(databaseError(request.error)), { once: true });
      });
    },
    async put(input: StoredStudioDraftV1) {
      await writeDraft(input, undefined, false);
    },
    compareAndSwap(input: StoredStudioDraftV1, expected: DraftVersion | undefined) {
      return writeDraft(input, expected, true);
    },
    async delete(id: string) {
      if (!draftId.test(id)) return;
      await mutate((store, memory) => {
        store.delete(id);
        memory.delete(id);
      });
    },
    async deleteAll() {
      await mutate((store, memory) => {
        store.clear();
        memory.clear();
      });
    },
    async getPlacementMemory(id: string): Promise<StoredPlacementMemoryV1 | undefined> {
      if (!draftId.test(id)) return undefined;
      const db = await database;
      return new Promise((resolve, reject) => {
        const request = db.transaction("placement-memory", "readonly").objectStore("placement-memory").get(id);
        request.addEventListener("success", () => resolve(request.result as StoredPlacementMemoryV1 | undefined), {
          once: true,
        });
        request.addEventListener("error", () => reject(databaseError(request.error)), { once: true });
      });
    },
    async putPlacementMemory(record: StoredPlacementMemoryV1) {
      if (!draftId.test(record.draftId)) {
        throw new StudioDraftStorageError("invalid", "Placement memory draft id is invalid.");
      }
      const db = await database;
      await new Promise<void>((resolve, reject) => {
        const transaction = db.transaction("placement-memory", "readwrite");
        transaction.addEventListener("complete", () => resolve(), { once: true });
        transaction.addEventListener("abort", () => reject(databaseError(transaction.error)), { once: true });
        transaction.addEventListener("error", () => reject(databaseError(transaction.error)), { once: true });
        transaction.objectStore("placement-memory").put(record);
      });
    },
  });
}

export function createStudioDraft(input: {
  readonly document: DeckSpec;
  readonly id: string;
  readonly name: string;
  readonly target: StudioTarget;
  readonly updatedAt?: string;
}): StoredStudioDraftV1 {
  return migrateStoredDraft({
    storageVersion: STUDIO_DRAFT_STORAGE_VERSION,
    id: input.id,
    name: input.name,
    updatedAt: input.updatedAt ?? new Date().toISOString(),
    target: input.target,
    document: input.document,
  });
}
