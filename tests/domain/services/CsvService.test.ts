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
