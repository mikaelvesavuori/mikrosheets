import { createWorkbook, normalizeWorkbook, recalculateWorkbook } from "../../domain/index.js";
import type {
  CreateWorkbookRecordInput,
  SaveWorkbookRecordInput,
  WorkbookLibraryRepository,
  WorkbookRecord,
  WorkbookRecordId,
} from "../../interfaces/WorkbookLibrary.js";
import type { PersistenceSnapshot } from "../../interfaces/SpreadsheetService.js";
import { createId, deepClone, nowIso } from "../../shared/index.js";

const workbookRecordSchemaVersion = 1;

function normalizeWorkbookRecord(
  record: Partial<WorkbookRecord> | null | undefined,
  { recalculate = true }: { recalculate?: boolean } = {},
) {
  const now = nowIso();
  if (!record?.workbook || typeof record.workbook !== "object") {
    throw new Error("Workbook record is missing its workbook payload");
  }

  const clonedWorkbook = deepClone(record.workbook);
  const normalized = normalizeWorkbook(clonedWorkbook);
  const workbook = recalculate ? recalculateWorkbook(normalized) : normalized;
  const name = String(record?.name ?? workbook.name ?? "").trim() || "Untitled Workbook";

  workbook.name = name;

  return {
    id: String(record?.id ?? createId("workbook")),
    name,
    workbook,
    selection: record?.selection,
    clock: Number.isFinite(record?.clock) ? Number(record.clock) : 0,
    createdAt: String(record?.createdAt ?? workbook.metadata.createdAt ?? now),
    updatedAt: String(record?.updatedAt ?? workbook.metadata.updatedAt ?? now),
    lastOpenedAt: String(record?.lastOpenedAt ?? record?.updatedAt ?? now),
    schemaVersion: workbookRecordSchemaVersion,
  } satisfies WorkbookRecord;
}

function createWorkbookRecord(input: CreateWorkbookRecordInput = {}) {
  const now = nowIso();
  const workbook = input.workbook
    ? recalculateWorkbook(normalizeWorkbook(deepClone(input.workbook)))
    : createWorkbook(input.name?.trim() || "Untitled Workbook");
  const name = input.name?.trim() || workbook.name || "Untitled Workbook";
  workbook.name = name;
  workbook.metadata.updatedAt = now;

  return normalizeWorkbookRecord({
    id: createId("workbook"),
    name,
    workbook,
    selection: input.selection,
    clock: input.clock ?? 0,
    createdAt: workbook.metadata.createdAt ?? now,
    updatedAt: now,
    lastOpenedAt: now,
  });
}

export class WorkbookLibraryService {
  constructor(private readonly repository: WorkbookLibraryRepository) {}

  async create(input: CreateWorkbookRecordInput = {}) {
    const record = createWorkbookRecord(input);
    await this.repository.save(record);
    return record;
  }

  async list() {
    const records = await this.repository.list();
    const normalized: WorkbookRecord[] = [];
    for (const record of records) {
      try {
        // The list view only needs metadata; recalculating every workbook is wasteful, and
        // one corrupt record must not hide the rest of the library.
        normalized.push(normalizeWorkbookRecord(record, { recalculate: false }));
      } catch (error) {
        console.error("Skipping unreadable workbook library record.", error);
      }
    }

    return normalized.sort((left, right) => right.lastOpenedAt.localeCompare(left.lastOpenedAt));
  }

  async load(id: WorkbookRecordId) {
    const record = await this.repository.load(id);
    return record ? normalizeWorkbookRecord(record) : null;
  }

  async save(id: WorkbookRecordId, input: SaveWorkbookRecordInput) {
    const existing = await this.repository.load(id);
    const now = nowIso();
    const workbook = recalculateWorkbook(normalizeWorkbook(deepClone(input.workbook)));
    const name = workbook.name?.trim() || existing?.name || "Untitled Workbook";
    workbook.name = name;
    workbook.metadata.updatedAt = workbook.metadata.updatedAt ?? now;

    const record = normalizeWorkbookRecord({
      ...(existing ?? {}),
      id,
      name,
      workbook,
      selection: input.selection,
      clock: input.clock ?? existing?.clock ?? 0,
      createdAt: existing?.createdAt ?? workbook.metadata.createdAt ?? now,
      updatedAt: now,
      lastOpenedAt: now,
    });

    await this.repository.save(record);
    return record;
  }

  async rename(id: WorkbookRecordId, name: string) {
    const existing = await this.load(id);
    if (!existing) {
      throw new Error(`Workbook not found: ${id}`);
    }

    const nextName = name.trim();
    if (!nextName) {
      return existing;
    }

    const now = nowIso();
    const workbook = normalizeWorkbook(deepClone(existing.workbook));
    workbook.name = nextName;
    workbook.metadata.updatedAt = now;

    const record = normalizeWorkbookRecord({
      ...existing,
      name: nextName,
      workbook,
      updatedAt: now,
      lastOpenedAt: now,
    });

    await this.repository.save(record);
    return record;
  }

  async duplicate(id: WorkbookRecordId) {
    const existing = await this.load(id);
    if (!existing) {
      throw new Error(`Workbook not found: ${id}`);
    }

    return this.create({
      name: `${existing.name} copy`,
      workbook: {
        ...deepClone(existing.workbook),
        id: createId("wb"),
        name: `${existing.name} copy`,
      },
      selection: existing.selection,
      clock: existing.clock,
    });
  }

  async delete(id: WorkbookRecordId) {
    await this.repository.delete(id);
  }

  async clear() {
    if (this.repository.clear) {
      await this.repository.clear();
      return;
    }

    const records = await this.repository.list();
    await Promise.all(records.map((record) => this.repository.delete(record.id)));
  }

  createPersistenceAdapter(id: WorkbookRecordId) {
    return {
      load: async () => {
        const record = await this.load(id);
        if (!record) {
          return null;
        }

        return {
          workbook: record.workbook,
          selection: record.selection,
          clock: record.clock,
          updatedAt: record.updatedAt,
        } satisfies PersistenceSnapshot;
      },
      save: async (state: PersistenceSnapshot) => {
        await this.save(id, {
          workbook: state.workbook,
          selection: state.selection,
          clock: state.clock,
        });
      },
    };
  }
}

export function createWorkbookLibraryService(repository: WorkbookLibraryRepository) {
  return new WorkbookLibraryService(repository);
}
