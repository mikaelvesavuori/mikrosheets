import { indexedDB } from "fake-indexeddb";
import { describe, expect, test } from "vitest";
import { createWorkbook } from "../../packages/core/src/domain/index.js";
import { createIndexedDbWorkbookLibraryRepository } from "../../packages/core/src/infrastructure/index.js";

describe("indexeddb workbook library repository", () => {
  beforeEach(() => {
    globalThis.indexedDB = indexedDB;
  });

  afterEach(async () => {
    if (!globalThis.indexedDB) {
      return;
    }

    await new Promise((resolve, reject) => {
      const request = globalThis.indexedDB.deleteDatabase("mikro-library-test-db");
      request.onsuccess = () => resolve(null);
      request.onerror = () => reject(request.error);
      request.onblocked = () => resolve(null);
    });
    delete globalThis.indexedDB;
  });

  test("lists, loads, saves, deletes, and clears workbook records", async () => {
    const repository = createIndexedDbWorkbookLibraryRepository(
      "mikro-library-test-db",
      "workbooks",
    );
    const workbook = createWorkbook("Library Workbook");
    const record = {
      id: "record_1",
      name: "Library Workbook",
      workbook,
      createdAt: "2026-04-18T08:00:00.000Z",
      updatedAt: "2026-04-18T08:00:00.000Z",
      lastOpenedAt: "2026-04-18T08:00:00.000Z",
      schemaVersion: 1,
    };

    await repository.save(record);
    await expect(repository.list()).resolves.toEqual([record]);
    await expect(repository.load(record.id)).resolves.toEqual(record);

    await repository.delete(record.id);
    await expect(repository.load(record.id)).resolves.toBeNull();

    await repository.save(record);
    await repository.clear();
    await expect(repository.list()).resolves.toEqual([]);
  });
});
