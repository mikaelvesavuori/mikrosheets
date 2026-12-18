import { describe, expect, test } from "vitest";
import { WorkbookLibraryService } from "../../packages/core/src/application/index.js";

function createMemoryWorkbookRepository() {
  const records = new Map();
  return {
    async list() {
      return Array.from(records.values());
    },
    async load(id) {
      return records.get(id) ?? null;
    },
    async save(record) {
      records.set(record.id, record);
    },
    async delete(id) {
      records.delete(id);
    },
    async clear() {
      records.clear();
    },
  };
}

describe("workbook library service", () => {
  test("creates, renames, duplicates, and deletes workbook records", async () => {
    const service = new WorkbookLibraryService(createMemoryWorkbookRepository());

    const created = await service.create({ name: "Budget" });
    expect(created.name).toBe("Budget");

    const renamed = await service.rename(created.id, "Budget 2026");
    expect(renamed.name).toBe("Budget 2026");
    expect(renamed.workbook.name).toBe("Budget 2026");

    const duplicate = await service.duplicate(created.id);
    expect(duplicate.id).not.toBe(created.id);
    expect(duplicate.name).toBe("Budget 2026 copy");

    const records = await service.list();
    expect(records.map((record) => record.name)).toContain("Budget 2026");
    expect(records.map((record) => record.name)).toContain("Budget 2026 copy");

    await service.delete(created.id);
    expect(await service.load(created.id)).toBeNull();
  });

  test("creates a persistence adapter for the active workbook", async () => {
    const service = new WorkbookLibraryService(createMemoryWorkbookRepository());
    const record = await service.create({ name: "Active" });
    const adapter = service.createPersistenceAdapter(record.id);

    const loaded = await adapter.load();
    expect(loaded.workbook.name).toBe("Active");

    loaded.workbook.name = "Saved Active";
    await adapter.save({
      workbook: loaded.workbook,
      selection: loaded.selection,
      clock: 4,
    });

    const saved = await service.load(record.id);
    expect(saved.name).toBe("Saved Active");
    expect(saved.clock).toBe(4);
  });
});

describe("workbook library service robustness", () => {
  test("list skips corrupt records instead of failing entirely", async () => {
    const repository = createMemoryWorkbookRepository();
    const service = new WorkbookLibraryService(repository);
    const valid = await service.create({ name: "Valid" });

    // Simulate a corrupt entry that cannot be normalized.
    const list = repository.list.bind(repository);
    repository.list = async () => [...(await list()), { id: "broken", name: "Broken" }];

    const records = await service.list();
    expect(records.map((record) => record.id)).toEqual([valid.id]);
  });
});
