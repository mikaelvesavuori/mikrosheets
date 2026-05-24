import { indexedDB } from "fake-indexeddb";
import { createIndexedDbWorkbookRepository } from "../../packages/core/src/infrastructure/index.js";

describe("indexeddb workbook repository", () => {
  beforeEach(() => {
    globalThis.indexedDB = indexedDB;
  });

  afterEach(async () => {
    if (!globalThis.indexedDB) {
      return;
    }

    await new Promise((resolve, reject) => {
      const request = globalThis.indexedDB.deleteDatabase("mikro-test-db");
      request.onsuccess = () => resolve(null);
      request.onerror = () => reject(request.error);
      request.onblocked = () => resolve(null);
    });
    delete globalThis.indexedDB;
  });

  test("loads, saves and clears JSON state", async () => {
    const repository = createIndexedDbWorkbookRepository(
      "mikro-test-db",
      "workbook_state",
      "default",
    );

    await repository.save({ ok: true, count: 2 });
    await expect(repository.load()).resolves.toEqual({ ok: true, count: 2 });

    await repository.clear();
    await expect(repository.load()).resolves.toBeNull();
  });

  test("returns null when indexeddb is unavailable", async () => {
    delete globalThis.indexedDB;
    const repository = createIndexedDbWorkbookRepository("anything");

    await expect(repository.load()).resolves.toBeNull();
    await expect(repository.save({ ok: true })).resolves.toBeUndefined();
  });
});
