import type {
  WorkbookLibraryRepository,
  WorkbookRecord,
  WorkbookRecordId,
} from "../../interfaces/WorkbookLibrary.js";

const DEFAULT_DATABASE_NAME = "mikrosheets-local";
const DEFAULT_STORE_NAME = "workbooks";
const METADATA_STORE_NAME = "metadata";
const DATABASE_VERSION = 2;
const METADATA_KEY = "schema";
const STORAGE_UNAVAILABLE_MESSAGE =
  "Browser storage is unavailable. Workbooks cannot be saved in this browser session.";

function isIndexedDbAvailable() {
  return typeof globalThis !== "undefined" && typeof globalThis.indexedDB !== "undefined";
}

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
        return createRequestPromise<WorkbookRecord[]>(store.getAll());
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
    });
  }

  async delete(id: WorkbookRecordId) {
    await this.withStore("readwrite", async (store) => {
      await createRequestPromise(store.delete(id));
    });
  }

  async clear() {
    await this.withStore("readwrite", async (store) => {
      await createRequestPromise(store.clear());
    });
  }

  private openDatabase() {
    if (!isIndexedDbAvailable()) {
      return Promise.resolve(null);
    }

    if (this.databasePromise) {
      return this.databasePromise;
    }

    this.databasePromise = new Promise((resolve, reject) => {
      const request = globalThis.indexedDB.open(this.databaseName, DATABASE_VERSION);

      request.onupgradeneeded = () => {
        const database = request.result;
        if (!database.objectStoreNames.contains(this.storeName)) {
          database.createObjectStore(this.storeName, { keyPath: "id" });
        }

        if (!database.objectStoreNames.contains(METADATA_STORE_NAME)) {
          database.createObjectStore(METADATA_STORE_NAME);
        }

        request.transaction?.objectStore(METADATA_STORE_NAME).put(
          {
            schemaVersion: DATABASE_VERSION,
            migratedAt: new Date().toISOString(),
          },
          METADATA_KEY,
        );
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () =>
        reject(request.error ?? new Error("Could not open IndexedDB database"));
    });

    return this.databasePromise;
  }

  private async withStore<T>(
    mode: IDBTransactionMode,
    handler: (store: IDBObjectStore) => Promise<T>,
  ) {
    const database = await this.openDatabase();
    if (!database) {
      throw new Error(STORAGE_UNAVAILABLE_MESSAGE);
    }

    const transaction = database.transaction(this.storeName, mode);
    const store = transaction.objectStore(this.storeName);
    return handler(store);
  }
}

export function createIndexedDbWorkbookLibraryRepository(
  databaseName = DEFAULT_DATABASE_NAME,
  storeName = DEFAULT_STORE_NAME,
) {
  return new IndexedDbWorkbookLibraryRepository(databaseName, storeName);
}
