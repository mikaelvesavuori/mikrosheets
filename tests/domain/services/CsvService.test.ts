import { createWorksheet, parseCsv, sheetToCsv } from "../../../packages/core/src/domain/index.js";

describe("csv helpers", () => {
  test("parses quoted values, escaped quotes and line breaks", () => {
    expect(parseCsv('name,"hello, world","say ""hi"""\nrow2,"two\nlines",ok')).toEqual([
      ["name", "hello, world", 'say "hi"'],
      ["row2", "two\nlines", "ok"],
    ]);
  });

  test("serializes used sheet range and escapes values", () => {
    const sheet = createWorksheet("Data", 10, 10);
    sheet.cells["0:0"] = { raw: "plain" };
    sheet.cells["0:1"] = { raw: 'needs "quotes"' };
    sheet.cells["1:0"] = { raw: "line\nbreak" };

    expect(sheetToCsv(sheet)).toBe('plain,"needs ""quotes"""\n"line\nbreak",');
  });
});

describe("csv safety", () => {
  test("strips a UTF-8 BOM when parsing", () => {
    expect(parseCsv("\uFEFFname,count")).toEqual([["name", "count"]]);
  });

  test("text cells starting with formula triggers are neutralized on export", () => {
    const sheet = createWorksheet("Data", 10, 10);
    sheet.cells["0:0"] = { raw: "=cmd|'/c calc'!A1", value: "=cmd|'/c calc'!A1", error: null };
    sheet.cells["0:1"] = { raw: "-SUM(A1)", value: "-SUM(A1)", error: null };
    sheet.cells["0:2"] = { raw: "@SUM(A1)", value: "@SUM(A1)", error: null };
    sheet.cells["0:3"] = { raw: "+1+1", value: "+1+1", error: null };

    const csv = sheetToCsv(sheet);
    expect(csv).toContain("'=cmd|'/c calc'!A1");
    expect(csv).toContain("'-SUM(A1)");
    expect(csv).toContain("'@SUM(A1)");
    expect(csv).toContain("'+1+1");
  });

  test("formulas are exported as their computed values", () => {
    const sheet = createWorksheet("Data", 10, 10);
    sheet.cells["0:0"] = { raw: "=1+1", value: 2, error: null };
    sheet.cells["1:0"] = { raw: "=1+1", value: "#DIV/0!", error: "#DIV/0!" };

    const csv = sheetToCsv(sheet);
    expect(csv).toBe("2\n#DIV/0!");
  });
});
