import {
  createWorkbook,
  createWorksheet,
  getActiveSheet,
  getCell,
  moveCol,
  moveRow,
  normalizeWorkbook,
  shiftCols,
  shiftRows,
  toCellKey,
} from "../../../packages/core/src/domain/index.js";

describe("workbook helpers", () => {
  test("normalizes workbook defaults and active sheet", () => {
    const workbook = normalizeWorkbook({
      sheets: [{ name: "Loose", rowCount: 0, colCount: 0 }],
      activeSheetId: "missing",
    });

    expect(workbook.sheets).toHaveLength(1);
    expect(workbook.sheets[0].rowCount).toBe(1);
    expect(workbook.sheets[0].colCount).toBe(1);
    expect(workbook.activeSheetId).toBe(workbook.sheets[0].id);
  });

  test("shifts and moves rows and columns across cells and labels", () => {
    const workbook = createWorkbook();
    const sheet = getActiveSheet(workbook);

    sheet.cells[toCellKey(0, 0)] = { raw: "A1" };
    sheet.cells[toCellKey(1, 1)] = { raw: "B2" };
    sheet.columnLabels[0] = "Status";
    sheet.conditionalFormats = [
      {
        id: "cf_1",
        range: {
          startRow: 1,
          endRow: 1,
          startCol: 1,
          endCol: 1,
        },
        operator: "equals",
        value: "B2",
        style: {
          fill: "mint",
        },
      },
    ];

    shiftRows(sheet, 1, 2);
    shiftCols(sheet, 1, 1);
    moveRow(sheet, 3, 0);
    moveCol(sheet, 2, 0);

    expect(getCell(sheet, 0, 0)?.raw).toBe("B2");
    expect(getCell(sheet, 1, 1)?.raw).toBe("A1");
    expect(sheet.columnLabels[1]).toBe("Status");
    expect(sheet.conditionalFormats[0].range).toEqual({
      startRow: 0,
      endRow: 0,
      startCol: 0,
      endCol: 0,
    });
  });

  test("createWorksheet sets sane defaults", () => {
    const sheet = createWorksheet("Tasks", 12, 8);

    expect(sheet.name).toBe("Tasks");
    expect(sheet.rowCount).toBe(12);
    expect(sheet.colCount).toBe(8);
    expect(sheet.freeze).toEqual({ rows: 0, cols: 0 });
    expect(sheet.conditionalFormats).toEqual([]);
    expect(toCellKey(2, 3)).toBe("2:3");
  });
});
