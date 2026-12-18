import { describe, expect, test, vi } from "vitest";
import {
  applyCommand,
  createWorkbook,
  getActiveSheet,
  getSheetById,
  toCellKey,
} from "../../../packages/core/src/domain/index.js";

function setCell(workbook, sheetId, row, col, raw) {
  return applyCommand(workbook, {
    type: "set_cell",
    sheetId,
    row,
    col,
    raw,
  });
}

function formatLocalIsoDate(date) {
  const pad = (value) => String(value).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

function formatLocalIsoDateTime(date) {
  const pad = (value) => String(value).padStart(2, "0");
  return `${formatLocalIsoDate(date)}T${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
}

describe("formula engine", () => {
  test("evaluates arithmetic, refs and core functions", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "2");
    workbook = setCell(workbook, sheetId, 1, 0, "3");
    workbook = setCell(workbook, sheetId, 2, 0, "=SUM(A1:A2)");
    workbook = setCell(workbook, sheetId, 3, 0, '=IF(A3>4,"ok","no")');

    const sheet = getActiveSheet(workbook);

    expect(sheet.cells[toCellKey(2, 0)].value).toBe(5);
    expect(sheet.cells[toCellKey(3, 0)].value).toBe("ok");
  });

  test("evaluates additional math and range functions", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "1");
    workbook = setCell(workbook, sheetId, 1, 0, "9");
    workbook = setCell(workbook, sheetId, 2, 0, "3");
    workbook = setCell(workbook, sheetId, 0, 1, "=ABS(-12.345)");
    workbook = setCell(workbook, sheetId, 1, 1, "=ROUND(-12.345,2)");
    workbook = setCell(workbook, sheetId, 2, 1, "=ROUNDUP(12.341,2)");
    workbook = setCell(workbook, sheetId, 3, 1, "=ROUNDDOWN(12.349,2)");
    workbook = setCell(workbook, sheetId, 4, 1, "=INT(-3.2)");
    workbook = setCell(workbook, sheetId, 5, 1, "=MOD(10,3)");
    workbook = setCell(workbook, sheetId, 6, 1, "=MEDIAN(A1:A3)");
    workbook = setCell(workbook, sheetId, 0, 2, "=COUNTA(A1:A4)");

    const sheet = getActiveSheet(workbook);

    expect(sheet.cells[toCellKey(0, 1)].value).toBe(12.345);
    expect(sheet.cells[toCellKey(1, 1)].value).toBe(-12.35);
    expect(sheet.cells[toCellKey(2, 1)].value).toBe(12.35);
    expect(sheet.cells[toCellKey(3, 1)].value).toBe(12.34);
    expect(sheet.cells[toCellKey(4, 1)].value).toBe(-4);
    expect(sheet.cells[toCellKey(5, 1)].value).toBe(1);
    expect(sheet.cells[toCellKey(6, 1)].value).toBe(3);
    expect(sheet.cells[toCellKey(0, 2)].value).toBe(3);
  });

  test("evaluates text functions", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, '=CONCAT("Mikro","Sheets")');
    workbook = setCell(workbook, sheetId, 1, 0, '=CONCATENATE("A","-","B")');
    workbook = setCell(workbook, sheetId, 2, 0, '=LEN(TRIM("  hello   world  "))');
    workbook = setCell(workbook, sheetId, 3, 0, '=UPPER("miKro")');
    workbook = setCell(workbook, sheetId, 4, 0, '=LOWER("SHEETS")');
    workbook = setCell(workbook, sheetId, 5, 0, '=LEFT("Mikro",2)');
    workbook = setCell(workbook, sheetId, 6, 0, '=RIGHT("Mikro",3)');

    const sheet = getActiveSheet(workbook);

    expect(sheet.cells[toCellKey(0, 0)].value).toBe("MikroSheets");
    expect(sheet.cells[toCellKey(1, 0)].value).toBe("A-B");
    expect(sheet.cells[toCellKey(2, 0)].value).toBe(11);
    expect(sheet.cells[toCellKey(3, 0)].value).toBe("MIKRO");
    expect(sheet.cells[toCellKey(4, 0)].value).toBe("sheets");
    expect(sheet.cells[toCellKey(5, 0)].value).toBe("Mi");
    expect(sheet.cells[toCellKey(6, 0)].value).toBe("kro");
  });

  test("evaluates richer text helpers", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "Alpha");
    workbook = setCell(workbook, sheetId, 1, 0, "");
    workbook = setCell(workbook, sheetId, 2, 0, "Gamma");
    workbook = setCell(workbook, sheetId, 0, 1, '=SUBSTITUTE("foo-bar-bar","bar","baz")');
    workbook = setCell(workbook, sheetId, 1, 1, '=SUBSTITUTE("foo-bar-bar","bar","baz",2)');
    workbook = setCell(workbook, sheetId, 2, 1, '=TEXTJOIN(" / ",TRUE,A1:A3,"Omega")');
    workbook = setCell(workbook, sheetId, 3, 1, '=TEXTJOIN("-",FALSE,"A","","B")');
    workbook = setCell(workbook, sheetId, 4, 1, '=SPLIT("red,green,blue",",")');

    const sheet = getActiveSheet(workbook);

    expect(sheet.cells[toCellKey(0, 1)].value).toBe("foo-baz-baz");
    expect(sheet.cells[toCellKey(1, 1)].value).toBe("foo-bar-baz");
    expect(sheet.cells[toCellKey(2, 1)].value).toBe("Alpha / Gamma / Omega");
    expect(sheet.cells[toCellKey(3, 1)].value).toBe("A--B");
    expect(sheet.cells[toCellKey(4, 1)].value).toEqual(["red", "green", "blue"]);
  });

  test("evaluates lookup, list, and conditional summary helpers", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "Open");
    workbook = setCell(workbook, sheetId, 1, 0, "Closed");
    workbook = setCell(workbook, sheetId, 2, 0, "Open");
    workbook = setCell(workbook, sheetId, 0, 1, "10");
    workbook = setCell(workbook, sheetId, 1, 1, "20");
    workbook = setCell(workbook, sheetId, 2, 1, "30");
    workbook = setCell(workbook, sheetId, 0, 2, '=SUMIF(A1:A3,"Open",B1:B3)');
    workbook = setCell(workbook, sheetId, 1, 2, '=COUNTIF(A1:A3,"Open")');
    workbook = setCell(workbook, sheetId, 2, 2, '=AVERAGEIF(A1:A3,"Open",B1:B3)');
    workbook = setCell(workbook, sheetId, 3, 2, '=TEXTJOIN(",",TRUE,UNIQUE(A1:A3))');
    workbook = setCell(workbook, sheetId, 4, 2, '=TEXTJOIN(",",TRUE,SORT(B1:B3,"desc"))');
    workbook = setCell(workbook, sheetId, 5, 2, '=TEXTJOIN(",",TRUE,FILTER(B1:B3,A1:A3="Open"))');
    workbook = setCell(workbook, sheetId, 6, 2, '=XLOOKUP("Closed",A1:A3,B1:B3,"Missing")');
    workbook = setCell(workbook, sheetId, 7, 2, '=MID("MikroSheets",6,6)');
    workbook = setCell(workbook, sheetId, 8, 2, '=SEARCH("sheet","MikroSheets")');
    workbook = setCell(workbook, sheetId, 9, 2, '=VALUE("42")');

    const sheet = getActiveSheet(workbook);

    expect(sheet.cells[toCellKey(0, 2)].value).toBe(40);
    expect(sheet.cells[toCellKey(1, 2)].value).toBe(2);
    expect(sheet.cells[toCellKey(2, 2)].value).toBe(20);
    expect(sheet.cells[toCellKey(3, 2)].value).toBe("Open,Closed");
    expect(sheet.cells[toCellKey(4, 2)].value).toBe("30,20,10");
    expect(sheet.cells[toCellKey(5, 2)].value).toBe("10,30");
    expect(sheet.cells[toCellKey(6, 2)].value).toBe(20);
    expect(sheet.cells[toCellKey(7, 2)].value).toBe("Sheets");
    expect(sheet.cells[toCellKey(8, 2)].value).toBe(6);
    expect(sheet.cells[toCellKey(9, 2)].value).toBe(42);
  });

  test("evaluates cross-sheet references and ranges", () => {
    let workbook = createWorkbook();
    const mainSheetId = workbook.activeSheetId;

    workbook = applyCommand(workbook, {
      type: "rename_sheet",
      sheetId: mainSheetId,
      name: "Summary",
    });
    workbook = applyCommand(workbook, {
      type: "add_sheet",
      sheetId: "sheet_budget",
      name: "Budget 2026",
    });

    workbook = setCell(workbook, "sheet_budget", 0, 0, "10");
    workbook = setCell(workbook, "sheet_budget", 1, 0, "20");
    workbook = setCell(workbook, mainSheetId, 0, 0, "5");
    workbook = setCell(workbook, mainSheetId, 0, 1, "='Budget 2026'!A1+Summary!A1");
    workbook = setCell(workbook, mainSheetId, 1, 1, "=SUM('Budget 2026'!A1:A2)");

    const summary = getSheetById(workbook, mainSheetId);

    expect(summary.cells[toCellKey(0, 1)].value).toBe(15);
    expect(summary.cells[toCellKey(1, 1)].value).toBe(30);
  });

  test("evaluates date and time functions", () => {
    vi.useFakeTimers();
    const fixedNow = new Date("2026-04-18T12:34:56.000Z");
    vi.setSystemTime(fixedNow);

    try {
      let workbook = createWorkbook();
      const sheetId = workbook.activeSheetId;

      workbook = setCell(workbook, sheetId, 0, 0, "=TODAY()");
      workbook = setCell(workbook, sheetId, 1, 0, "=NOW()");
      workbook = setCell(workbook, sheetId, 2, 0, "=DATE(2026,4,18)");
      workbook = setCell(workbook, sheetId, 3, 0, "=YEAR(A3)");
      workbook = setCell(workbook, sheetId, 4, 0, "=MONTH(A3)");
      workbook = setCell(workbook, sheetId, 5, 0, "=DAY(A3)");
      workbook = setCell(workbook, sheetId, 6, 0, "=HOUR(A2)");
      workbook = setCell(workbook, sheetId, 7, 0, "=MINUTE(A2)");
      workbook = setCell(workbook, sheetId, 8, 0, "=SECOND(A2)");

      const sheet = getActiveSheet(workbook);

      expect(sheet.cells[toCellKey(0, 0)].value).toBe(formatLocalIsoDate(fixedNow));
      expect(sheet.cells[toCellKey(1, 0)].value).toBe(formatLocalIsoDateTime(fixedNow));
      expect(sheet.cells[toCellKey(2, 0)].value).toBe("2026-04-18");
      expect(sheet.cells[toCellKey(3, 0)].value).toBe(2026);
      expect(sheet.cells[toCellKey(4, 0)].value).toBe(4);
      expect(sheet.cells[toCellKey(5, 0)].value).toBe(18);
      expect(sheet.cells[toCellKey(6, 0)].value).toBe(fixedNow.getHours());
      expect(sheet.cells[toCellKey(7, 0)].value).toBe(fixedNow.getMinutes());
      expect(sheet.cells[toCellKey(8, 0)].value).toBe(fixedNow.getSeconds());
    } finally {
      vi.useRealTimers();
    }
  });

  test("evaluates logic functions and lazily handles errors", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, '=AND(TRUE,1,"yes")');
    workbook = setCell(workbook, sheetId, 1, 0, '=OR(FALSE,0,"",5)');
    workbook = setCell(workbook, sheetId, 2, 0, "=NOT(0)");
    workbook = setCell(workbook, sheetId, 3, 0, '=IF(TRUE,1,"no")');
    workbook = setCell(workbook, sheetId, 4, 0, "=IF(TRUE,1,1/0)");
    workbook = setCell(workbook, sheetId, 5, 0, '=IF(FALSE,1/0,"safe")');
    workbook = setCell(workbook, sheetId, 6, 0, '=IFERROR(1/0,"fallback")');
    workbook = setCell(workbook, sheetId, 7, 0, "=IFERROR(42,0)");

    const sheet = getActiveSheet(workbook);

    expect(sheet.cells[toCellKey(0, 0)].value).toBe(true);
    expect(sheet.cells[toCellKey(1, 0)].value).toBe(true);
    expect(sheet.cells[toCellKey(2, 0)].value).toBe(true);
    expect(sheet.cells[toCellKey(3, 0)].value).toBe(1);
    expect(sheet.cells[toCellKey(4, 0)].value).toBe(1);
    expect(sheet.cells[toCellKey(5, 0)].value).toBe("safe");
    expect(sheet.cells[toCellKey(6, 0)].value).toBe("fallback");
    expect(sheet.cells[toCellKey(7, 0)].value).toBe(42);
  });

  test("detects circular references", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "=B1");
    workbook = setCell(workbook, sheetId, 0, 1, "=A1");

    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(0, 0)].error).toBe("#CYCLE!");
    expect(sheet.cells[toCellKey(0, 1)].error).toBe("#CYCLE!");
  });
});

describe("formula reference remapping", () => {
  test("insert_row shifts references in all sheets, delete_row produces #REF!", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "1");
    workbook = setCell(workbook, sheetId, 1, 0, "2");
    workbook = setCell(workbook, sheetId, 0, 1, "=A1+A2");

    workbook = applyCommand(workbook, { type: "insert_row", sheetId, row: 0 });
    let sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(1, 1)].raw).toBe("=A2+A3");
    expect(sheet.cells[toCellKey(1, 1)].value).toBe(3);

    // Deleting the row that holds the “2” (cell A3) must turn the reference into
    // #REF! rather than silently reading a shifted cell.
    workbook = applyCommand(workbook, { type: "delete_row", sheetId, row: 2 });
    sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(1, 1)].raw).toBe("=A2+#REF!");
    expect(sheet.cells[toCellKey(1, 1)].error).toBe("#REF!");
  });

  test("insert_col shifts column references", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "4");
    workbook = setCell(workbook, sheetId, 0, 2, "=A1*2");

    workbook = applyCommand(workbook, { type: "insert_col", sheetId, col: 0 });
    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(0, 3)].raw).toBe("=B1*2");
    expect(sheet.cells[toCellKey(0, 3)].value).toBe(8);
  });

  test("oversized ranges are rejected instead of freezing", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "=SUM(A1:XFD1048576)");
    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(0, 0)].error).toBe("#REF! Range too large");
  });

  test("non-numeric text in arithmetic raises #VALUE! instead of coercing to 0", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "abc");
    workbook = setCell(workbook, sheetId, 1, 0, "=A1+1");

    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(1, 0)].error).toBe("#VALUE!");
  });

  test("string comparisons are case-insensitive and dates compare chronologically", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, '=IF("b">"a","yes","no")');
    workbook = setCell(workbook, sheetId, 1, 0, '=IF("Alpha"="alpha","yes","no")');
    workbook = setCell(workbook, sheetId, 2, 0, '=IF("2026-12-18">"2026-01-01","yes","no")');

    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(0, 0)].value).toBe("yes");
    expect(sheet.cells[toCellKey(1, 0)].value).toBe("yes");
    expect(sheet.cells[toCellKey(2, 0)].value).toBe("yes");
  });

  test("AVERAGE of an empty range raises #DIV/0!", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;

    workbook = setCell(workbook, sheetId, 0, 0, "=AVERAGE(B1:B3)");
    const sheet = getActiveSheet(workbook);
    expect(sheet.cells[toCellKey(0, 0)].error).toBe("#DIV/0!");
  });

  test("MIN does not stack-overflow on very large ranges", () => {
    let workbook = createWorkbook();
    const sheetId = workbook.activeSheetId;
    const sheet = getActiveSheet(workbook);
    for (let row = 0; row < 5000; row += 1) {
      sheet.cells[toCellKey(row, 0)] = { raw: String(row), value: row, error: null };
    }

    workbook = applyCommand(workbook, {
      type: "set_cell",
      sheetId,
      row: 0,
      col: 1,
      raw: "=MIN(A1:A5000)",
    });
    expect(getActiveSheet(workbook).cells[toCellKey(0, 1)].value).toBe(0);
  });
});
