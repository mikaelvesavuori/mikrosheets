import type {
  PersistenceRepository,
  PersistenceSnapshot,
} from "../../interfaces/SpreadsheetService.js";
import {
  isIndexedDbAvailable,
  openMikrosheetsDatabase,
  runIndexedDbTransaction,
} from "./indexed-db-schema.js";

const DEFAULT_DATABASE_NAME = "mikrosheets-local";
const DEFAULT_STORE_NAME = "workbook_state";
const DEFAULT_STATE_KEY = "default";

function createRequestPromise<T>(request: IDBRequest<T>): Promise<T | null> {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result ?? null);
    request.onerror = () => reject(request.error ?? new Error("IndexedDB request failed"));
  });
}
export function createIndexedDbWorkbookRepository(
  databaseName = DEFAULT_DATABASE_NAME,
  storeName = DEFAULT_STORE_NAME,
  stateKey = DEFAULT_STATE_KEY,
) {
  let databasePromise: Promise<IDBDatabase | null> | null = null;

  function openDatabase(): Promise<IDBDatabase | null> {
    if (!isIndexedDbAvailable()) {
      return Promise.resolve(null);
    }

    if (!databasePromise) {
      databasePromise = openMikrosheetsDatabase(databaseName).catch((error) => {
        // Allow retry on the next operation instead of caching a failed open forever.
        databasePromise = null;
        throw error;
      });
    }

    return databasePromise;
  }

  async function withStore<T>(
    mode: IDBTransactionMode,
    handler: (store: IDBObjectStore) => Promise<T>,
    allowRetry = true,
  ): Promise<T | null> {
    const database = await openDatabase();
    if (!database) {
      return null;
    }

    try {
      return await runIndexedDbTransaction(database, storeName, mode, handler);
    } catch (error) {
      const name = (error as { name?: string } | null)?.name;
      if (allowRetry && (name === "InvalidStateError" || name === "NotFoundError")) {
        // A stale connection (e.g. after another tab closed/upgraded it) — retry once.
        databasePromise = null;
        return withStore(mode, handler, false);
      }
      throw error;
    }
  }

  const repository: PersistenceRepository = {
    async load() {
      return withStore("readonly", (store) =>
        createRequestPromise<PersistenceSnapshot>(
          store.get(stateKey) as IDBRequest<PersistenceSnapshot>,
        ),
      );
    },

    async save(state) {
      await withStore("readwrite", async (store) => {
        await createRequestPromise(store.put(state, stateKey));
        return null;
      });
    },

    async clear() {
      await withStore("readwrite", async (store) => {
        await createRequestPromise(store.delete(stateKey));
        return null;
      });
    },
  };

  return repository;
}
