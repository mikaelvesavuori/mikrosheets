import type { SelectionState } from "./SpreadsheetService.js";
import type { WorkbookState } from "./Workbook.js";

export type WorkbookRecordId = string;

export type WorkbookRecord = {
  id: WorkbookRecordId;
  name: string;
  workbook: WorkbookState;
  selection?: SelectionState;
  clock?: number;
  createdAt: string;
  updatedAt: string;
  lastOpenedAt: string;
  schemaVersion: number;
};

export type CreateWorkbookRecordInput = {
  name?: string;
  workbook?: WorkbookState;
  selection?: SelectionState;
  clock?: number;
};

export type SaveWorkbookRecordInput = {
  workbook: WorkbookState;
  selection?: SelectionState;
  clock?: number;
};

export type WorkbookLibraryRepository = {
  list: () => WorkbookRecord[] | Promise<WorkbookRecord[]>;
  load: (id: WorkbookRecordId) => WorkbookRecord | null | Promise<WorkbookRecord | null>;
  save: (record: WorkbookRecord) => unknown | Promise<unknown>;
  delete: (id: WorkbookRecordId) => unknown | Promise<unknown>;
  clear?: () => unknown | Promise<unknown>;
};
