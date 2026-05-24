const DEFAULT_DATABASE_NAME = "mikrosheets-local";
const DEFAULT_STORE_NAME = "workbook_state";
const DEFAULT_STATE_KEY = "default";
const DATABASE_VERSION = 2;

function isIndexedDbAvailable() {
  return typeof globalThis !== "undefined" && typeof globalThis.indexedDB !== "undefined";
}

function createRequestPromise(request) {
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
  let databasePromise = null;

  function openDatabase() {
    if (!isIndexedDbAvailable()) {
      return Promise.resolve(null);
    }

    if (databasePromise) {
      return databasePromise;
    }

    databasePromise = new Promise((resolve, reject) => {
      const request = globalThis.indexedDB.open(databaseName, DATABASE_VERSION);

      request.onupgradeneeded = () => {
        const database = request.result;
        if (!database.objectStoreNames.contains(storeName)) {
          database.createObjectStore(storeName);
        }
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () =>
        reject(request.error ?? new Error("Could not open IndexedDB database"));
    });

    return databasePromise;
  }

  async function withStore(mode, handler) {
    const database = await openDatabase();
    if (!database) {
      return null;
    }

    const transaction = database.transaction(storeName, mode);
    const store = transaction.objectStore(storeName);
    return handler(store);
  }

  return {
    async load() {
      try {
        return await withStore("readonly", (store) => createRequestPromise(store.get(stateKey)));
      } catch {
        return null;
      }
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
}
