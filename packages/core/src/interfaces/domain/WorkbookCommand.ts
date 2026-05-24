import type { Workbook, WorkbookCellVersion, WorkbookRevision } from "./Workbook.js";

export type WorkbookSortDirection = "asc" | "desc";

export type SetCellCommand = {
  type: "set_cell";
  sheetId: string;
  row: number;
  col: number;
  raw?: unknown;
  version?: WorkbookCellVersion;
  timestamp?: string;
};

export type ClearCellCommand = {
  type: "clear_cell";
  sheetId: string;
  row: number;
  col: number;
  timestamp?: string;
};

export type AddSheetCommand = {
  type: "add_sheet";
  sheetId?: string;
  name?: string;
  rowCount?: number;
  colCount?: number;
};

export type RemoveSheetCommand = {
  type: "remove_sheet";
  sheetId: string;
};

export type RenameSheetCommand = {
  type: "rename_sheet";
  sheetId: string;
  name: string;
};

export type MoveSheetCommand = {
  type: "move_sheet";
  fromIndex: number;
  toIndex: number;
};

export type SetActiveSheetCommand = {
  type: "set_active_sheet";
  sheetId: string;
};

export type InsertRowCommand = {
  type: "insert_row";
  sheetId: string;
  row: number;
};

export type DeleteRowCommand = {
  type: "delete_row";
  sheetId: string;
  row: number;
};

export type InsertColCommand = {
  type: "insert_col";
  sheetId: string;
  col: number;
};

export type DeleteColCommand = {
  type: "delete_col";
  sheetId: string;
  col: number;
};

export type MoveRowCommand = {
  type: "move_row";
  sheetId: string;
  fromRow: number;
  toRow: number;
};

export type MoveColCommand = {
  type: "move_col";
  sheetId: string;
  fromCol: number;
  toCol: number;
};

export type ResizeRowCommand = {
  type: "resize_row";
  sheetId: string;
  row: number;
  height: number;
};

export type ResizeColCommand = {
  type: "resize_col";
  sheetId: string;
  col: number;
  width: number;
};

export type FreezePanesCommand = {
  type: "freeze_panes";
  sheetId: string;
  rows?: number;
  cols?: number;
};

export type SortRowsCommand = {
  type: "sort_rows";
  sheetId: string;
  startRow?: number;
  endRow?: number;
  col: number;
  direction?: WorkbookSortDirection;
};

export type AddCommentCommand = {
  type: "add_comment";
  sheetId: string;
  row: number;
  col: number;
  commentId: string;
  text: string;
  author?: string;
  timestamp?: string;
};

export type ResolveCommentCommand = {
  type: "resolve_comment";
  sheetId: string;
  row: number;
  col: number;
  commentId: string;
};

export type SaveRevisionCommand = {
  type: "save_revision";
  revision: WorkbookRevision;
};

export type ReplaceWorkbookCommand = {
  type: "replace_workbook";
  workbook: Workbook;
};

export type RestoreRevisionCommand = {
  type: "restore_revision";
  revisionId: string;
};

export type WorkbookCommand =
  | SetCellCommand
  | ClearCellCommand
  | AddSheetCommand
  | RemoveSheetCommand
  | RenameSheetCommand
  | MoveSheetCommand
  | SetActiveSheetCommand
  | InsertRowCommand
  | DeleteRowCommand
  | InsertColCommand
  | DeleteColCommand
  | MoveRowCommand
  | MoveColCommand
  | ResizeRowCommand
  | ResizeColCommand
  | FreezePanesCommand
  | SortRowsCommand
  | AddCommentCommand
  | ResolveCommentCommand
  | SaveRevisionCommand
  | ReplaceWorkbookCommand
  | RestoreRevisionCommand;

export type WorkbookCommandType = WorkbookCommand["type"];
