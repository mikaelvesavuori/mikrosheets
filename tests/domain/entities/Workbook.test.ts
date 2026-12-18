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

describe("workbook normalization sanitizers", () => {
  test("drops crafted rowHeights/colWidths but keeps valid ones", () => {
    const workbook = normalizeWorkbook({
      sheets: [
        {
          name: "Crafted",
          rowHeights: {
            0: 42,
            1: '30"><img src=x onerror=alert(1)>',
            2: Number.NaN,
            3: -50,
            4: 999999,
            nope: 100,
          },
          colWidths: {
            0: 120,
            1: "120;behavior:url(javascript:x)",
            2: "abc",
            3: 10000,
          },
        },
      ],
    } as never);

    const sheet = workbook.sheets[0];
    expect(sheet.rowHeights["0"]).toBe(42);
    expect(sheet.rowHeights["1"]).toBeUndefined();
    expect(sheet.rowHeights["2"]).toBeUndefined();
    expect(sheet.rowHeights["3"]).toBe(0);
    expect(sheet.rowHeights["4"]).toBe(2000);
    expect(sheet.rowHeights.nope).toBeUndefined();
    expect(sheet.colWidths["0"]).toBe(120);
    expect(sheet.colWidths["1"]).toBeUndefined();
    expect(sheet.colWidths["2"]).toBeUndefined();
    expect(sheet.colWidths["3"]).toBe(2000);
  });

  test("drops cells with unparseable keys but keeps valid ones", () => {
    const workbook = normalizeWorkbook({
      sheets: [
        {
          name: "Crafted",
          cells: {
            "0:0": { raw: "keep" },
            "NaN:NaN": { raw: "drop" },
            "-1:0": { raw: "drop" },
            "1:2:3": { raw: "normalized" },
            "abc:def": { raw: "drop" },
          },
        },
      ],
    } as never);

    const cells = workbook.sheets[0].cells;
    expect(cells["0:0"]?.raw).toBe("keep");
    expect(cells["NaN:NaN"]).toBeUndefined();
    expect(cells["-1:0"]).toBeUndefined();
    expect(cells["abc:def"]).toBeUndefined();
    expect(cells["1:2"]?.raw).toBe("normalized");
  });

  test("clamps structured field col to a bounded integer", () => {
    const workbook = normalizeWorkbook({
      sheets: [
        {
          name: "Crafted",
          mode: "structured",
          colCount: 5,
          structured: {
            fields: [
              { id: "f_ok", col: 1, name: "Ok", type: "text", options: [] },
              {
                id: "f_xss",
                col: '0"><svg onload=alert(1)>',
                name: "Xss",
                type: "text",
                options: [],
              },
              { id: "f_huge", col: 99999, name: "Huge", type: "text", options: [] },
            ],
            recordIdsByRow: { 0: "rec_1", "-1": "rec_bad", nope: "rec_bad2" },
            recordMetaById: {},
            views: [],
            activeViewId: null,
            primaryFieldId: null,
          },
        },
      ],
    } as never);

    const fields = workbook.sheets[0].structured.fields;
    expect(fields[0].col).toBe(1);
    expect(Number.isInteger(fields[1].col)).toBe(true);
    expect(fields[1].col).toBeGreaterThanOrEqual(0);
    expect(fields[1].col).toBeLessThan(5);
    expect(fields[2].col).toBe(4);
    expect(workbook.sheets[0].structured.recordIdsByRow["0"]).toBe("rec_1");
    expect(workbook.sheets[0].structured.recordIdsByRow["-1"]).toBeUndefined();
    expect(workbook.sheets[0].structured.recordIdsByRow.nope).toBeUndefined();
  });

  test("invalid structured payload degrades to freeform instead of crashing", () => {
    const workbook = normalizeWorkbook({
      sheets: [{ name: "Broken", mode: "structured", structured: "not-an-object" }],
    } as never);

    expect(workbook.sheets[0].mode).toBe("structured");
    expect(workbook.sheets[0].structured).toBeNull();
  });
});
