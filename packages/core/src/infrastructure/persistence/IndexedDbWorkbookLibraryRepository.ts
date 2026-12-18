import type {
  WorkbookLibraryRepository,
  WorkbookRecord,
  WorkbookRecordId,
} from "../../interfaces/WorkbookLibrary.js";
import {
  isIndexedDbAvailable,
  openMikrosheetsDatabase,
  runIndexedDbTransaction,
} from "./indexed-db-schema.js";

const DEFAULT_DATABASE_NAME = "mikrosheets-local";
const DEFAULT_STORE_NAME = "workbooks";
const STORAGE_UNAVAILABLE_MESSAGE =
  "Browser storage is unavailable. Workbooks cannot be saved in this browser session.";

function createRequestPromise<T>(request: IDBRequest<T>) {
  return new Promise<T>((resolve, reject) => {
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error("IndexedDB request failed"));
  });
}
export class IndexedDbWorkbookLibraryRepository implements WorkbookLibraryRepository {
  private databasePromise: Promise<IDBDatabase | null> | null = null;

  constructor(
    private readonly databaseName = DEFAULT_DATABASE_NAME,
    private readonly storeName = DEFAULT_STORE_NAME,
  ) {}

  async list() {
    return this.withStore("readonly", async (store) => {
      if ("getAll" in store) {
        return (await createRequestPromise(store.getAll())) ?? [];
      }

      return [];
    });
  }

  async load(id: WorkbookRecordId) {
    return this.withStore("readonly", async (store) => {
      const value = await createRequestPromise<WorkbookRecord | undefined>(store.get(id));
      return value ?? null;
    });
  }

  async save(record: WorkbookRecord) {
    await this.withStore("readwrite", async (store) => {
      await createRequestPromise(store.put(record));
      return null;
    });
  }

  async delete(id: WorkbookRecordId) {
    await this.withStore("readwrite", async (store) => {
      await createRequestPromise(store.delete(id));
      return null;
    });
  }

  async clear() {
    await this.withStore("readwrite", async (store) => {
      await createRequestPromise(store.clear());
      return null;
    });
  }

  private openDatabase(): Promise<IDBDatabase | null> {
    if (!isIndexedDbAvailable()) {
      return Promise.resolve(null);
    }

    if (!this.databasePromise) {
      this.databasePromise = openMikrosheetsDatabase(this.databaseName).catch((error) => {
        // Allow retry on the next operation instead of caching a failed open forever.
        this.databasePromise = null;
        throw error;
      });
    }

    return this.databasePromise;
  }

  private async withStore<T>(
    mode: IDBTransactionMode,
    handler: (store: IDBObjectStore) => Promise<T>,
    allowRetry = true,
  ): Promise<T> {
    const database = await this.openDatabase();
    if (!database) {
      throw new Error(STORAGE_UNAVAILABLE_MESSAGE);
    }

    try {
      return await runIndexedDbTransaction(database, this.storeName, mode, handler);
    } catch (error) {
      const name = (error as { name?: string } | null)?.name;
      if (allowRetry && (name === "InvalidStateError" || name === "NotFoundError")) {
        // A stale connection (e.g. after another tab closed/upgraded it) — retry once.
        this.databasePromise = null;
        return this.withStore(mode, handler, false);
      }
      throw error;
    }
  }
}

export function createIndexedDbWorkbookLibraryRepository(
  databaseName = DEFAULT_DATABASE_NAME,
  storeName = DEFAULT_STORE_NAME,
) {
  return new IndexedDbWorkbookLibraryRepository(databaseName, storeName);
}
