import { buildVisibleRows, selectionContains } from "../../apps/web/src/presentation/index.js";

describe("grid presenter", () => {
  test("returns all rows when there are no filters", () => {
    const sheet = { rowCount: 3, cells: {} };
    expect(buildVisibleRows(sheet)).toEqual([0, 1, 2]);
  });

  test("detects whether a cell is inside the selection rectangle", () => {
    const selection = { row: 3, rowEnd: 1, col: 4, colEnd: 2 };

    expect(selectionContains(selection, 2, 3)).toBe(true);
    expect(selectionContains(selection, 0, 3)).toBe(false);
  });
});
