import { describe, expect, test } from "vitest";
import { parseTsv, serializeTsv } from "../../apps/web/src/presentation/browser-files.js";

describe("browser file helpers", () => {
  test("parses spreadsheet clipboard TSV without a trailing blank row", () => {
    expect(parseTsv("Name\tValue\nAlpha\t1\nBeta\t2\n")).toEqual([
      ["Name", "Value"],
      ["Alpha", "1"],
      ["Beta", "2"],
    ]);
  });

  test("preserves quoted tabs, newlines, and quotes from spreadsheet clipboard TSV", () => {
    expect(parseTsv('"Name"\t"Notes"\n"Alpha"\t"Line 1\nLine 2"\n"Beta"\t"Has ""quote"""')).toEqual(
      [
        ["Name", "Notes"],
        ["Alpha", "Line 1\nLine 2"],
        ["Beta", 'Has "quote"'],
      ],
    );
  });

  test("serializes copied cell text so embedded newlines stay in a single cell", () => {
    const text = serializeTsv([
      ["Artist", "Album", "Condition\n(Current)", 'Has "quote"'],
      ["Miles Davis", "In a Silent Way", "New", ""],
    ]);

    expect(text).toBe(
      'Artist\tAlbum\t"Condition\n(Current)"\t"Has ""quote"""\nMiles Davis\tIn a Silent Way\tNew\t',
    );
    expect(parseTsv(text)).toEqual([
      ["Artist", "Album", "Condition\n(Current)", 'Has "quote"'],
      ["Miles Davis", "In a Silent Way", "New", ""],
    ]);
  });
});
