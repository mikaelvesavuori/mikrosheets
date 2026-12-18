import type { WorkbookCell, Workbook as WorkbookState } from "../../interfaces/domain/Workbook.js";
import type {
  AddCommentCommand,
  AddSheetCommand,
  ClearCellCommand,
  DeleteColCommand,
  DeleteRowCommand,
  FreezePanesCommand,
  InsertColCommand,
  InsertRowCommand,
  MoveColCommand,
  MoveRowCommand,
  MoveSheetCommand,
  RemoveSheetCommand,
  RenameSheetCommand,
  ReplaceWorkbookCommand,
  ResizeColCommand,
  ResizeRowCommand,
  ResolveCommentCommand,
  RestoreRevisionCommand,
  SaveRevisionCommand,
  SetActiveSheetCommand,
  SetCellCommand,
  SortRowsCommand,
  WorkbookCommand,
  WorkbookCommandType,
} from "../../interfaces/domain/WorkbookCommand.js";
import { nowIso } from "../../shared/index.js";
import { moveIndex, Workbook, Worksheet } from "../entities/Workbook.js";
import { CellAddress } from "../valueObjects/CellAddress.js";
import { FormulaService, remapFormulaReferencesInWorkbook } from "./FormulaService.js";

const formulaService = new FormulaService();
const WORKBOOK_COMMAND_TYPES = new Set<WorkbookCommandType>([
  "set_cell",
  "clear_cell",
  "add_sheet",
  "remove_sheet",
  "rename_sheet",
  "move_sheet",
  "set_active_sheet",
  "insert_row",
  "delete_row",
  "insert_col",
  "delete_col",
  "move_row",
  "move_col",
  "resize_row",
  "resize_col",
  "freeze_panes",
  "sort_rows",
  "add_comment",
  "resolve_comment",
  "save_revision",
  "replace_workbook",
  "restore_revision",
]);

export function isWorkbookCommand(command: Record<string, unknown>): command is WorkbookCommand {
  return WORKBOOK_COMMAND_TYPES.has(String(command.type ?? "") as WorkbookCommandType);
}

function requireSheet(workbook: WorkbookState, sheetId: string) {
  const target = Workbook.getSheetById(workbook, sheetId);
  if (!target) {
    throw new Error(`Sheet ${sheetId} not found`);
  }
  return target;
}

function hasCellStyle(cell: WorkbookCell | null | undefined) {
  return Object.keys(cell?.style ?? {}).length > 0;
}

function maybeRecalculateSheet(workbook: WorkbookState, sheetId: string) {
  if (!workbook.sheets.some((sheet) => sheet.id === sheetId)) {
    return;
  }
  const recalculated = formulaService.recalculateWorkbook(workbook);
  workbook.sheets = recalculated.sheets;
}

function applySetCell(workbook: WorkbookState, command: SetCellCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const rawValue = command.raw ?? "";
  const key = new CellAddress(command.row, command.col).toCellKey();
  const existing = sheet.cells[key] ?? null;

  if (command.version && existing?.version) {
    const incomingClock = command.version.clock ?? 0;
    const currentClock = existing.version.clock ?? 0;
    const incomingClient = command.version.clientId ?? "";
    const currentClient = existing.version.clientId ?? "";

    if (incomingClock < currentClock) {
      return;
    }

    if (incomingClock === currentClock && incomingClient < currentClient) {
      return;
    }
  }

  if (rawValue === "") {
    if (hasCellStyle(existing)) {
      Worksheet.upsertCell(sheet, command.row, command.col, {
        ...existing,
        raw: "",
        value: "",
        error: null,
        version: command.version ?? existing?.version ?? null,
        updatedAt: command.timestamp ?? nowIso(),
      });
    } else {
      Worksheet.upsertCell(sheet, command.row, command.col, null);
    }
  } else {
    Worksheet.upsertCell(sheet, command.row, command.col, {
      ...existing,
      raw: String(rawValue),
      version: command.version ?? existing?.version ?? null,
      updatedAt: command.timestamp ?? nowIso(),
    });
  }

  maybeRecalculateSheet(workbook, command.sheetId);
}

function applyClearCell(workbook: WorkbookState, command: ClearCellCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const key = new CellAddress(command.row, command.col).toCellKey();
  const existing = sheet.cells[key] ?? null;
  if (hasCellStyle(existing)) {
    Worksheet.upsertCell(sheet, command.row, command.col, {
      ...existing,
      raw: "",
      value: "",
      error: null,
      updatedAt: command.timestamp ?? nowIso(),
    });
  } else {
    Worksheet.upsertCell(sheet, command.row, command.col, null);
  }
  maybeRecalculateSheet(workbook, command.sheetId);
}

function applyAddSheet(workbook: WorkbookState, command: AddSheetCommand) {
  const sheetCount = workbook.sheets.length + 1;
  const name = command.name?.trim() ? command.name.trim() : `Sheet ${sheetCount}`;
  const newSheet = Worksheet.create(name, command.rowCount ?? 100, command.colCount ?? 26);
  if (command.sheetId) {
    newSheet.id = command.sheetId;
  }
  workbook.sheets.push(newSheet);
  workbook.activeSheetId = newSheet.id;
}

function applyRemoveSheet(workbook: WorkbookState, command: RemoveSheetCommand) {
  if (workbook.sheets.length <= 1) {
    return;
  }

  const index = workbook.sheets.findIndex((sheet) => sheet.id === command.sheetId);
  if (index === -1) {
    return;
  }

  workbook.sheets.splice(index, 1);
  if (workbook.activeSheetId === command.sheetId) {
    workbook.activeSheetId = workbook.sheets[0].id;
  }
}

function applyRenameSheet(workbook: WorkbookState, command: RenameSheetCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  if (command.name?.trim()) {
    sheet.name = command.name.trim();
  }
}

function applyMoveSheet(workbook: WorkbookState, command: MoveSheetCommand) {
  const maxIndex = workbook.sheets.length - 1;
  if (maxIndex <= 0) {
    return;
  }

  const fromIndex = Math.max(0, Math.min(command.fromIndex, maxIndex));
  const toIndex = Math.max(0, Math.min(command.toIndex, maxIndex));
  if (fromIndex === toIndex) {
    return;
  }

  const [movedSheet] = workbook.sheets.splice(fromIndex, 1);
  workbook.sheets.splice(toIndex, 0, movedSheet);
}

function applySetActiveSheet(workbook: WorkbookState, command: SetActiveSheetCommand) {
  const sheet = Workbook.getSheetById(workbook, command.sheetId);
  if (!sheet) {
    return;
  }
  workbook.activeSheetId = sheet.id;
}

function applyInsertRow(workbook: WorkbookState, command: InsertRowCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const row = Math.max(0, Math.min(command.row, sheet.rowCount));
  remapFormulaReferencesInWorkbook(workbook, command.sheetId, "row", (index) =>
    index >= row ? index + 1 : index,
  );
  Worksheet.shiftRows(sheet, row, 1);
  sheet.rowCount += 1;
  maybeRecalculateSheet(workbook, command.sheetId);
}

function applyDeleteRow(workbook: WorkbookState, command: DeleteRowCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  if (sheet.rowCount <= 1) {
    return;
  }
  const row = Math.max(0, Math.min(command.row, sheet.rowCount - 1));
  remapFormulaReferencesInWorkbook(workbook, command.sheetId, "row", (index) =>
    index === row ? null : index > row ? index - 1 : index,
  );
  Worksheet.deleteRowAt(sheet, row);
  sheet.rowCount -= 1;
  maybeRecalculateSheet(workbook, command.sheetId);
}

function applyInsertCol(workbook: WorkbookState, command: InsertColCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const col = Math.max(0, Math.min(command.col, sheet.colCount));
  remapFormulaReferencesInWorkbook(workbook, command.sheetId, "col", (index) =>
    index >= col ? index + 1 : index,
  );
  Worksheet.shiftCols(sheet, col, 1);
  sheet.colCount += 1;
  maybeRecalculateSheet(workbook, command.sheetId);
}

function applyDeleteCol(workbook: WorkbookState, command: DeleteColCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  if (sheet.colCount <= 1) {
    return;
  }
  const col = Math.max(0, Math.min(command.col, sheet.colCount - 1));
  remapFormulaReferencesInWorkbook(workbook, command.sheetId, "col", (index) =>
    index === col ? null : index > col ? index - 1 : index,
  );
  Worksheet.deleteColAt(sheet, col);
  sheet.colCount -= 1;
  maybeRecalculateSheet(workbook, command.sheetId);
}

function applyMoveRow(workbook: WorkbookState, command: MoveRowCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const fromRow = Math.max(0, Math.min(command.fromRow, sheet.rowCount - 1));
  const toRow = Math.max(0, Math.min(command.toRow, sheet.rowCount - 1));
  remapFormulaReferencesInWorkbook(workbook, command.sheetId, "row", (index) =>
    moveIndex(index, fromRow, toRow),
  );
  Worksheet.moveRow(sheet, fromRow, toRow);
  maybeRecalculateSheet(workbook, command.sheetId);
}

function applyMoveCol(workbook: WorkbookState, command: MoveColCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const fromCol = Math.max(0, Math.min(command.fromCol, sheet.colCount - 1));
  const toCol = Math.max(0, Math.min(command.toCol, sheet.colCount - 1));
  remapFormulaReferencesInWorkbook(workbook, command.sheetId, "col", (index) =>
    moveIndex(index, fromCol, toCol),
  );
  Worksheet.moveCol(sheet, fromCol, toCol);
  maybeRecalculateSheet(workbook, command.sheetId);
}

function applyResizeRow(workbook: WorkbookState, command: ResizeRowCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const row = Math.max(0, Math.min(command.row, sheet.rowCount - 1));
  const size = Math.max(18, Math.min(command.height, 120));
  sheet.rowHeights[row] = size;
}

function applyResizeCol(workbook: WorkbookState, command: ResizeColCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const col = Math.max(0, Math.min(command.col, sheet.colCount - 1));
  const size = Math.max(64, Math.min(command.width, 320));
  sheet.colWidths[col] = size;
}

function applyFreeze(workbook: WorkbookState, command: FreezePanesCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  sheet.freeze.rows = Math.max(0, Math.min(command.rows ?? sheet.freeze.rows, sheet.rowCount - 1));
  sheet.freeze.cols = Math.max(0, Math.min(command.cols ?? sheet.freeze.cols, sheet.colCount - 1));
}

function getComparable(cell: WorkbookCell | null) {
  if (!cell) {
    return "";
  }
  if (cell.error) {
    return cell.error;
  }
  return cell.value ?? "";
}

function compareValues(left: unknown, right: unknown, direction: "asc" | "desc") {
  const leftNumber = Number(left);
  const rightNumber = Number(right);
  const bothNumeric = Number.isFinite(leftNumber) && Number.isFinite(rightNumber);

  let result = 0;
  if (bothNumeric) {
    result = leftNumber - rightNumber;
  } else {
    result = String(left).localeCompare(String(right), undefined, {
      numeric: true,
      sensitivity: "base",
    });
  }

  return direction === "desc" ? -result : result;
}

function applySortRows(workbook: WorkbookState, command: SortRowsCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const startRow = Math.max(0, command.startRow ?? 0);
  const endRow = Math.min(sheet.rowCount - 1, command.endRow ?? sheet.rowCount - 1);
  const column = Math.max(0, Math.min(command.col, sheet.colCount - 1));
  const direction = command.direction === "desc" ? "desc" : "asc";

  const rows: Array<{ row: number; cell: WorkbookCell | null }> = [];
  for (let row = startRow; row <= endRow; row += 1) {
    rows.push({
      row,
      cell: sheet.cells[new CellAddress(row, column).toCellKey()] ?? null,
    });
  }

  const sorted = [...rows].sort((left, right) =>
    compareValues(getComparable(left.cell), getComparable(right.cell), direction),
  );

  const rowOrder = rows.map((rowInfo) => {
    const targetIndex = sorted.findIndex((item) => item.row === rowInfo.row);
    return targetIndex;
  });

  remapFormulaReferencesInWorkbook(workbook, command.sheetId, "row", (index) => {
    if (index < startRow || index > endRow) {
      return index;
    }

    return startRow + rowOrder[index - startRow];
  });
  Worksheet.reorderRows(sheet, startRow, endRow, rowOrder);
  maybeRecalculateSheet(workbook, command.sheetId);
}

function applyAddComment(workbook: WorkbookState, command: AddCommentCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const key = new CellAddress(command.row, command.col).toCellKey();
  const thread = sheet.comments[key] ?? [];
  thread.push({
    id: command.commentId,
    text: command.text,
    author: command.author ?? "Anonymous",
    resolved: false,
    createdAt: command.timestamp ?? nowIso(),
  });
  sheet.comments[key] = thread;
}

function applyResolveComment(workbook: WorkbookState, command: ResolveCommentCommand) {
  const sheet = requireSheet(workbook, command.sheetId);
  const key = new CellAddress(command.row, command.col).toCellKey();
  const thread = sheet.comments[key] ?? [];
  sheet.comments[key] = thread.map((comment) =>
    comment.id === command.commentId ? { ...comment, resolved: true } : comment,
  );
}

function applyReplaceWorkbook(_workbook: WorkbookState, command: ReplaceWorkbookCommand) {
  return command.workbook;
}

function applySaveRevision(workbook: WorkbookState, command: SaveRevisionCommand) {
  const revision = command.revision;
  if (!revision?.id || !revision.snapshot) {
    return;
  }

  workbook.revisions = [...workbook.revisions, revision].slice(-100);
}

function applyRestoreRevision(workbook: WorkbookState, command: RestoreRevisionCommand) {
  const revision = workbook.revisions.find((item) => item.id === command.revisionId);
  if (!revision) {
    return workbook;
  }
  return revision.snapshot;
}

export class WorkbookCommandService {
  private apply(workbook: WorkbookState, command: WorkbookCommand): WorkbookState {
    switch (command.type) {
      case "set_cell":
        applySetCell(workbook, command);
        return workbook;
      case "clear_cell":
        applyClearCell(workbook, command);
        return workbook;
      case "add_sheet":
        applyAddSheet(workbook, command);
        return workbook;
      case "remove_sheet":
        applyRemoveSheet(workbook, command);
        return workbook;
      case "rename_sheet":
        applyRenameSheet(workbook, command);
        return workbook;
      case "move_sheet":
        applyMoveSheet(workbook, command);
        return workbook;
      case "set_active_sheet":
        applySetActiveSheet(workbook, command);
        return workbook;
      case "insert_row":
        applyInsertRow(workbook, command);
        return workbook;
      case "delete_row":
        applyDeleteRow(workbook, command);
        return workbook;
      case "insert_col":
        applyInsertCol(workbook, command);
        return workbook;
      case "delete_col":
        applyDeleteCol(workbook, command);
        return workbook;
      case "move_row":
        applyMoveRow(workbook, command);
        return workbook;
      case "move_col":
        applyMoveCol(workbook, command);
        return workbook;
      case "resize_row":
        applyResizeRow(workbook, command);
        return workbook;
      case "resize_col":
        applyResizeCol(workbook, command);
        return workbook;
      case "freeze_panes":
        applyFreeze(workbook, command);
        return workbook;
      case "sort_rows":
        applySortRows(workbook, command);
        return workbook;
      case "add_comment":
        applyAddComment(workbook, command);
        return workbook;
      case "resolve_comment":
        applyResolveComment(workbook, command);
        return workbook;
      case "save_revision":
        applySaveRevision(workbook, command);
        return workbook;
      case "replace_workbook":
        return applyReplaceWorkbook(workbook, command);
      case "restore_revision":
        return applyRestoreRevision(workbook, command);
      default:
        throw new Error(`Unknown command type '${String((command as { type: unknown }).type)}'`);
    }
  }

  public applyCommand(workbook: WorkbookState, command: WorkbookCommand): WorkbookState {
    const draft = Workbook.clone(workbook);
    const result = this.apply(draft, command);
    Workbook.touch(result);
    return result;
  }

  public applyCommands(workbook: WorkbookState, commands: WorkbookCommand[]): WorkbookState {
    let current = workbook;
    for (const command of commands) {
      current = this.applyCommand(current, command);
    }
    return current;
  }
}

const workbookCommandService = new WorkbookCommandService();

export function applyCommand(workbook: WorkbookState, command: WorkbookCommand) {
  return workbookCommandService.applyCommand(workbook, command);
}

export function applyCommands(workbook: WorkbookState, commands: WorkbookCommand[]) {
  return workbookCommandService.applyCommands(workbook, commands);
}
