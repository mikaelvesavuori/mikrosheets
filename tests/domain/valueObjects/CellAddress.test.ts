import {
  columnIndexToLabel,
  columnLabelToIndex,
  fromCellKey,
  isCellRef,
  normalizeRange,
  parseA1Ref,
  toA1,
  toCellKey,
} from "../../../packages/core/src/domain/index.js";

describe("address helpers", () => {
  test("converts keys and A1 references both ways", () => {
    expect(toCellKey(3, 4)).toBe("3:4");
    expect(fromCellKey("3:4")).toEqual({ row: 3, col: 4 });
    expect(toA1(4, 27)).toBe("AB5");
    expect(parseA1Ref("$ab$5")).toEqual({ row: 4, col: 27 });
  });

  test("maps column labels to indexes and back", () => {
    expect(columnIndexToLabel(0)).toBe("A");
    expect(columnIndexToLabel(27)).toBe("AB");
    expect(columnLabelToIndex("A")).toBe(0);
    expect(columnLabelToIndex("AB")).toBe(27);
  });

  test("validates refs and normalizes ranges", () => {
    expect(isCellRef("B12")).toBe(true);
    expect(isCellRef("12B")).toBe(false);
    expect(normalizeRange("C3", "A1")).toEqual({
      startRow: 0,
      endRow: 2,
      startCol: 0,
      endCol: 2,
    });
    expect(normalizeRange("A1", "nope")).toBeNull();
  });
});
