import { describe, expect, test } from "vitest";
import {
  applyCommand,
  createWorkbook,
  getActiveSheet,
  toCellKey,
} from "../../../packages/core/src/domain/index.js";

describe("domain commands", () => {
  test("inserting row shifts existing cells down", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 1,
      col: 0,
      raw: "value",
    });

    workbook = applyCommand(workbook, {
      type: "insert_row",
      sheetId,
      row: 1,
    });

    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(2, 0)].raw).toBe("value");
    expect(sheet.cells[toCellKey(1, 0)]).toBeUndefined();
  });

  test("set_cell respects version ordering", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 0,
      col: 0,
      raw: "newer",
      version: { clock: 10, clientId: "b" },
    });

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 0,
      col: 0,
      raw: "older",
      version: { clock: 9, clientId: "a" },
    });

    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(0, 0)].raw).toBe("newer");
  });

  test("sort_rows reorders rows by selected column", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 0,
      col: 0,
      raw: "b",
    });

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 1,
      col: 0,
      raw: "a",
    });

    workbook = applyCommand(workbook, {
      type: "sort_rows",
      sheetId,
      startRow: 0,
      endRow: 1,
      col: 0,
      direction: "asc",
    });

    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(0, 0)].raw).toBe("a");
    expect(sheet.cells[toCellKey(1, 0)].raw).toBe("b");
  });

  test("move_row reorders the row and keeps its cell content", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 0,
      col: 0,
      raw: "first",
    });

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 1,
      col: 0,
      raw: "second",
    });

    workbook = applyCommand(workbook, {
      type: "move_row",
      sheetId,
      fromRow: 0,
      toRow: 1,
    });

    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(0, 0)].raw).toBe("second");
    expect(sheet.cells[toCellKey(1, 0)].raw).toBe("first");
  });

  test("move_col reorders the column and keeps its cell content", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 0,
      col: 0,
      raw: "left",
    });

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 0,
      col: 1,
      raw: "right",
    });

    workbook = applyCommand(workbook, {
      type: "move_col",
      sheetId,
      fromCol: 0,
      toCol: 1,
    });

    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(0, 0)].raw).toBe("right");
    expect(sheet.cells[toCellKey(0, 1)].raw).toBe("left");
  });

  test("move_col reorders freeform column labels with the column", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;
    const sheet = getActiveSheet(workbook);
    sheet.columnLabels[0] = "Status";

    workbook = applyCommand(workbook, {
      type: "move_col",
      sheetId,
      fromCol: 0,
      toCol: 1,
    });

    const nextSheet = getActiveSheet(workbook);
    expect(nextSheet.columnLabels[0]).toBeUndefined();
    expect(nextSheet.columnLabels[1]).toBe("Status");
  });

  test("move_sheet reorders sheets while preserving the active sheet", () => {
    let workbook = createWorkbook();
    const originalActiveSheetId = workbook.activeSheetId;

    workbook = applyCommand(workbook, {
      type: "add_sheet",
      sheetId: "sheet_2",
      name: "Sheet 2",
    });

    workbook = applyCommand(workbook, {
      type: "add_sheet",
      sheetId: "sheet_3",
      name: "Sheet 3",
    });

    workbook = applyCommand(workbook, {
      type: "set_active_sheet",
      sheetId: originalActiveSheetId,
    });

    workbook = applyCommand(workbook, {
      type: "move_sheet",
      fromIndex: 0,
      toIndex: 2,
    });

    expect(workbook.sheets.map((sheet) => sheet.name)).toEqual(["Sheet 2", "Sheet 3", "Sheet 1"]);
    expect(workbook.activeSheetId).toBe(originalActiveSheetId);
  });
});
