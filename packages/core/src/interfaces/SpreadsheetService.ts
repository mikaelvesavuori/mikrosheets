import type { StructuredWorkbookSelection } from "./StructuredWorkbook.js";
import type {
  SheetState,
  StructuredViewState,
  WorkbookCell,
  WorkbookCellStyle,
  WorkbookState,
} from "./Workbook.js";

export type UnknownRecord = Record<string, unknown>;
export type SelectionState = StructuredWorkbookSelection;

export type PersistenceSnapshot = {
  workbook: WorkbookState;
  selection?: SelectionState;
  clock?: number;
  updatedAt?: string;
};

export type PersistenceRepository = {
  load: () => PersistenceSnapshot | null | Promise<PersistenceSnapshot | null>;
  save: (state: PersistenceSnapshot) => unknown | Promise<unknown>;
  clear?: () => unknown | Promise<unknown>;
};

export type SpreadsheetServiceState = {
  workbook: WorkbookState;
  activeSheet: SheetState | null;
  activeStructuredView: StructuredViewState;
  selection: SelectionState;
  canUndo: boolean;
  canRedo: boolean;
  clientId: string;
  persistenceError: string | null;
};

export type GridCellStyle = WorkbookCellStyle;
export type GridCellEntry = WorkbookCell;
