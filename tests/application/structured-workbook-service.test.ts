import { describe, expect, test } from "vitest";
import { StructuredWorkbookService } from "../../packages/core/src/application/index.js";
import { createWorkbook, toCellKey } from "../../packages/core/src/domain/index.js";

describe("structured workbook service", () => {
  test("applies structured commands directly to a workbook", () => {
    const service = new StructuredWorkbookService();
    const workbook = createWorkbook("Structured Workbook");
    const sheet = workbook.sheets[0];

    sheet.rowCount = 2;
    sheet.colCount = 2;
    sheet.cells[toCellKey(0, 0)] = {
      raw: "Name",
      value: "Name",
      error: null,
      version: null,
      updatedAt: "2026-04-19T12:00:00.000Z",
    };
    sheet.cells[toCellKey(0, 1)] = {
      raw: "Status",
      value: "Status",
      error: null,
      version: null,
      updatedAt: "2026-04-19T12:00:00.000Z",
    };
    sheet.cells[toCellKey(1, 0)] = {
      raw: "Alice",
      value: "Alice",
      error: null,
      version: null,
      updatedAt: "2026-04-19T12:00:00.000Z",
    };
    sheet.cells[toCellKey(1, 1)] = {
      raw: "Open",
      value: "Open",
      error: null,
      version: null,
      updatedAt: "2026-04-19T12:00:00.000Z",
    };

    const initialSelection = {
      sheetId: sheet.id,
      row: 0,
      col: 0,
      rowEnd: 0,
      colEnd: 0,
    };

    const convertedSelection = service.applyCommandToWorkbook(
      workbook,
      {
        type: "convert_sheet_mode",
        sheetId: sheet.id,
        mode: "structured",
      },
      initialSelection,
    );

    expect(convertedSelection).toEqual(initialSelection);
    expect(workbook.sheets[0].mode).toBe("structured");
    expect(workbook.sheets[0].structured.views).toHaveLength(1);
    expect(Object.keys(workbook.sheets[0].structured.recordIdsByRow)).toHaveLength(1);

    const nameField = workbook.sheets[0].structured.fields.find((field) => field.name === "Name");
    const statusField = workbook.sheets[0].structured.fields.find(
      (field) => field.name === "Status",
    );
    const viewId = workbook.sheets[0].structured.activeViewId;

    service.applyCommandToWorkbook(
      workbook,
      {
        type: "set_structured_view_sort",
        sheetId: sheet.id,
        viewId,
        fieldId: statusField.id,
        direction: "desc",
      },
      convertedSelection,
    );

    const addedSelection = service.applyCommandToWorkbook(
      workbook,
      {
        type: "add_structured_record",
        sheetId: sheet.id,
        recordId: "record_test",
        values: {
          [nameField.id]: "Bob",
          [statusField.id]: "Closed",
        },
      },
      convertedSelection,
    );

    expect(workbook.sheets[0].structured.views[0].sort).toEqual({
      fieldId: statusField.id,
      direction: "desc",
    });
    expect(Object.keys(workbook.sheets[0].structured.recordIdsByRow)).toHaveLength(2);
    expect(workbook.sheets[0].cells[toCellKey(1, nameField.col)]?.raw).toBe("Bob");
    expect(workbook.sheets[0].cells[toCellKey(1, statusField.col)]?.raw).toBe("Closed");
    expect(addedSelection).toMatchObject({
      sheetId: sheet.id,
      row: 1,
      rowEnd: 1,
    });
  });
});
