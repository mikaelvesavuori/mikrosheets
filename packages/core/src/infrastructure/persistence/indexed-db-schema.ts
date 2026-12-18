const DEFAULT_DATABASE_NAME = "mikrosheets-local";
const DATABASE_VERSION = 3;

export const LEGACY_SINGLE_WORKBOOK_STORE = "workbook_state";
export const WORKBOOK_LIBRARY_STORE = "workbooks";
export const METADATA_STORE = "metadata";
const METADATA_KEY = "schema";

const STORE_DEFINITIONS = [
  { name: LEGACY_SINGLE_WORKBOOK_STORE },
  { name: WORKBOOK_LIBRARY_STORE, keyPath: "id" },
  { name: METADATA_STORE },
] as const;

function isIndexedDbAvailable() {
  return typeof globalThis !== "undefined" && typeof globalThis.indexedDB !== "undefined";
}

export function openMikrosheetsDatabase(databaseName = DEFAULT_DATABASE_NAME) {
  if (!isIndexedDbAvailable()) {
    return Promise.resolve(null);
  }

  return new Promise<IDBDatabase>((resolve, reject) => {
    const request = globalThis.indexedDB.open(databaseName, DATABASE_VERSION);

    request.onupgradeneeded = () => {
      const database = request.result;
      for (const definition of STORE_DEFINITIONS) {
        if (!database.objectStoreNames.contains(definition.name)) {
          database.createObjectStore(
            definition.name,
            "keyPath" in definition ? { keyPath: definition.keyPath } : undefined,
          );
        }
      }

      request.transaction?.objectStore(METADATA_STORE).put(
        {
          schemaVersion: DATABASE_VERSION,
          migratedAt: new Date().toISOString(),
        },
        METADATA_KEY,
      );
    };

    request.onsuccess = () => {
      // Drop the cached connection reference when the database is upgraded or
      // deleted by another tab, so the next open retries instead of failing forever.
      request.result.onversionchange = () => {
        request.result.close();
      };
      resolve(request.result);
    };
    request.onerror = () => reject(request.error ?? new Error("Could not open IndexedDB database"));
    request.onblocked = () =>
      reject(new Error("Could not open IndexedDB database because another tab is using it"));
  });
}

export { isIndexedDbAvailable };

export function runIndexedDbTransaction<T>(
  database: IDBDatabase,
  storeName: string,
  mode: IDBTransactionMode,
  operation: (store: IDBObjectStore) => Promise<T>,
): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    let transaction: IDBTransaction;
    try {
      transaction = database.transaction(storeName, mode);
    } catch (error) {
      reject(error instanceof Error ? error : new Error(String(error)));
      return;
    }

    const store = transaction.objectStore(storeName);
    let operationResult: T;
    let operationError: unknown = null;

    transaction.oncomplete = () => {
      if (operationError) {
        reject(
          operationError instanceof Error ? operationError : new Error(String(operationError)),
        );
        return;
      }
      resolve(operationResult);
    };
    transaction.onerror = () =>
      reject(transaction.error ?? new Error("IndexedDB transaction failed"));
    transaction.onabort = () =>
      reject(transaction.error ?? new Error("IndexedDB transaction aborted"));

    Promise.resolve()
      .then(() => operation(store))
      .then((value) => {
        operationResult = value;
      })
      .catch((error) => {
        operationError = error;
        try {
          transaction.abort();
        } catch {
          // Transaction may have already completed; nothing to abort.
        }
      });
  });
}
