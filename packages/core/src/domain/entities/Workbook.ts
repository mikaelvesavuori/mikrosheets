import type { CellPosition } from "../../interfaces/domain/Address.js";
import type {
  ConditionalFormatRule,
  StructuredField,
  WorkbookCell,
  Workbook as WorkbookState,
  Worksheet as WorksheetState,
} from "../../interfaces/domain/Workbook.js";
import { createId, nowIso } from "../../shared/index.js";
import { CellAddress } from "../valueObjects/CellAddress.js";

type WorkbookNormalizationInput = Omit<Partial<WorkbookState>, "sheets"> & {
  sheets?: Array<Partial<WorksheetState>>;
};

function remapEntryMap<T>(
  source: Record<string, T>,
  remapKey: (key: string, value: T) => string | null,
) {
  const next: Record<string, T> = {};

  for (const [key, value] of Object.entries(source ?? {})) {
    const nextKey = remapKey(key, value);
    if (nextKey == null) {
      continue;
    }
    next[nextKey] = value;
  }

  return next;
}

function remapPositionMap<T>(
  source: Record<string, T>,
  transformPosition: (position: CellPosition) => CellPosition | null,
) {
  return remapEntryMap(source, (key) => {
    const position = CellAddress.fromCellKey(key);
    const next = transformPosition(position);
    if (!next || next.row < 0 || next.col < 0) {
      return null;
    }
    return new CellAddress(next.row, next.col).toCellKey();
  });
}

function remapIndexedMap<T>(source: Record<string, T>, transformIndex: (index: number) => number) {
  return remapEntryMap(source, (key) => {
    const index = Number.parseInt(key, 10);
    const nextIndex = transformIndex(index);
    if (!Number.isInteger(nextIndex) || nextIndex < 0) {
      return null;
    }
    return String(nextIndex);
  });
}

function isStructuredField(field: StructuredField | null): field is StructuredField {
  return field != null;
}

function remapStructuredRows(sheet: WorksheetState, transformRow: (row: number) => number) {
  if (!sheet.structured) {
    return;
  }

  sheet.structured.recordIdsByRow = remapIndexedMap(sheet.structured.recordIdsByRow, transformRow);
}

function remapStructuredCols(sheet: WorksheetState, transformCol: (col: number) => number) {
  if (!sheet.structured) {
    return;
  }

  sheet.structured.fields = (sheet.structured.fields ?? [])
    .map((field) => {
      const nextCol = transformCol(field.col);
      if (!Number.isInteger(nextCol) || nextCol < 0) {
        return null;
      }

      return {
        ...field,
        col: nextCol,
      };
    })
    .filter(isStructuredField)
    .sort((left, right) => left.col - right.col);
}

function remapIndexRange(
  startIndex: number,
  endIndex: number,
  transformIndex: (index: number) => number,
) {
  const nextIndexes: number[] = [];

  for (let index = startIndex; index <= endIndex; index += 1) {
    const nextIndex = transformIndex(index);
    if (Number.isInteger(nextIndex) && nextIndex >= 0) {
      nextIndexes.push(nextIndex);
    }
  }

  if (nextIndexes.length === 0) {
    return null;
  }

  return {
    start: Math.min(...nextIndexes),
    end: Math.max(...nextIndexes),
  };
}

function remapConditionalFormatRows(sheet: WorksheetState, transformRow: (row: number) => number) {
  if (!Array.isArray(sheet.conditionalFormats)) {
    return;
  }

  sheet.conditionalFormats = sheet.conditionalFormats
    .map((rule) => {
      const nextRange = remapIndexRange(
        rule?.range?.startRow ?? 0,
        rule?.range?.endRow ?? rule?.range?.startRow ?? 0,
        transformRow,
      );
      if (!nextRange) {
        return null;
      }

      return {
        ...rule,
        range: {
          ...rule.range,
          startRow: nextRange.start,
          endRow: nextRange.end,
        },
      } satisfies ConditionalFormatRule;
    })
    .filter((rule): rule is ConditionalFormatRule => rule != null);
}

function remapConditionalFormatCols(sheet: WorksheetState, transformCol: (col: number) => number) {
  if (!Array.isArray(sheet.conditionalFormats)) {
    return;
  }

  sheet.conditionalFormats = sheet.conditionalFormats
    .map((rule) => {
      const nextRange = remapIndexRange(
        rule?.range?.startCol ?? 0,
        rule?.range?.endCol ?? rule?.range?.startCol ?? 0,
        transformCol,
      );
      if (!nextRange) {
        return null;
      }

      return {
        ...rule,
        range: {
          ...rule.range,
          startCol: nextRange.start,
          endCol: nextRange.end,
        },
      } satisfies ConditionalFormatRule;
    })
    .filter((rule): rule is ConditionalFormatRule => rule != null);
}

function remapRows(sheet: WorksheetState, transformRow: (row: number) => number) {
  sheet.cells = remapPositionMap(sheet.cells, ({ row, col }) => ({
    row: transformRow(row),
    col,
  }));
  sheet.comments = remapPositionMap(sheet.comments, ({ row, col }) => ({
    row: transformRow(row),
    col,
  }));
  sheet.rowHeights = remapIndexedMap(sheet.rowHeights, transformRow);
  remapStructuredRows(sheet, transformRow);
  remapConditionalFormatRows(sheet, transformRow);
}

function remapCols(sheet: WorksheetState, transformCol: (col: number) => number) {
  sheet.cells = remapPositionMap(sheet.cells, ({ row, col }) => ({
    row,
    col: transformCol(col),
  }));
  sheet.columnLabels = remapIndexedMap(sheet.columnLabels, transformCol);
  sheet.comments = remapPositionMap(sheet.comments, ({ row, col }) => ({
    row,
    col: transformCol(col),
  }));
  sheet.colWidths = remapIndexedMap(sheet.colWidths, transformCol);
  remapStructuredCols(sheet, transformCol);
  remapConditionalFormatCols(sheet, transformCol);
}

function moveIndex(index: number, fromIndex: number, toIndex: number) {
  if (index === fromIndex) {
    return toIndex;
  }

  if (fromIndex < toIndex && index > fromIndex && index <= toIndex) {
    return index - 1;
  }

  if (fromIndex > toIndex && index >= toIndex && index < fromIndex) {
    return index + 1;
  }

  return index;
}

export class WorksheetEntity {
  public create(name = "Sheet 1", rowCount = 100, colCount = 26): WorksheetState {
    return {
      id: createId("sheet"),
      name,
      rowCount,
      colCount,
      cells: {},
      columnLabels: {},
      freeze: {
        rows: 0,
        cols: 0,
      },
      rowHeights: {},
      colWidths: {},
      comments: {},
      conditionalFormats: [],
      mode: "freeform",
      structured: null,
    };
  }

  public normalize(sheet: Partial<WorksheetState> | null | undefined): WorksheetState {
    return {
      id: sheet?.id ?? createId("sheet"),
      name: sheet?.name ?? "Sheet",
      rowCount: Math.max(1, sheet?.rowCount ?? 100),
      colCount: Math.max(1, sheet?.colCount ?? 26),
      cells: sheet?.cells ?? {},
      columnLabels: sheet?.columnLabels ?? {},
      freeze: {
        rows: Math.max(0, sheet?.freeze?.rows ?? 0),
        cols: Math.max(0, sheet?.freeze?.cols ?? 0),
      },
      rowHeights: sheet?.rowHeights ?? {},
      colWidths: sheet?.colWidths ?? {},
      comments: sheet?.comments ?? {},
      conditionalFormats: Array.isArray(sheet?.conditionalFormats) ? sheet.conditionalFormats : [],
      mode: sheet?.mode === "structured" ? "structured" : "freeform",
      structured: sheet?.mode === "structured" ? (sheet.structured ?? null) : null,
    };
  }

  public upsertCell(sheet: WorksheetState, row: number, col: number, cell: WorkbookCell | null) {
    const key = new CellAddress(row, col).toCellKey();
    if (cell === null) {
      delete sheet.cells[key];
      return;
    }
    sheet.cells[key] = cell;
  }

  public getCell(sheet: WorksheetState, row: number, col: number) {
    const key = new CellAddress(row, col).toCellKey();
    return sheet.cells[key] ?? null;
  }

  public mapCells(
    sheet: WorksheetState,
    mapper: (input: {
      key: string;
      cell: WorkbookCell;
    }) => { key: string; cell: WorkbookCell } | null,
  ) {
    const nextCells: Record<string, WorkbookCell> = {};
    for (const [key, cell] of Object.entries(sheet.cells)) {
      const next = mapper({ key, cell });
      if (!next) {
        continue;
      }
      nextCells[next.key] = next.cell;
    }
    sheet.cells = nextCells;
  }

  public shiftRows(sheet: WorksheetState, fromRow: number, delta: number) {
    remapRows(sheet, (row) => {
      if (row < fromRow) {
        return row;
      }
      return row + delta;
    });
  }

  public deleteRowAt(sheet: WorksheetState, rowToDelete: number) {
    remapRows(sheet, (row) => {
      if (row === rowToDelete) {
        return -1;
      }
      if (row > rowToDelete) {
        return row - 1;
      }
      return row;
    });
  }

  public shiftCols(sheet: WorksheetState, fromCol: number, delta: number) {
    remapCols(sheet, (col) => {
      if (col < fromCol) {
        return col;
      }
      return col + delta;
    });
  }

  public deleteColAt(sheet: WorksheetState, colToDelete: number) {
    remapCols(sheet, (col) => {
      if (col === colToDelete) {
        return -1;
      }
      if (col > colToDelete) {
        return col - 1;
      }
      return col;
    });
  }

  public reorderRows(sheet: WorksheetState, startRow: number, endRow: number, rowOrder: number[]) {
    const rangeLength = endRow - startRow + 1;
    if (rowOrder.length !== rangeLength) {
      return;
    }

    remapRows(sheet, (row) => {
      if (row < startRow || row > endRow) {
        return row;
      }

      const localIndex = row - startRow;
      const targetIndex = rowOrder[localIndex];
      return startRow + targetIndex;
    });
  }

  public reorderCols(sheet: WorksheetState, startCol: number, endCol: number, colOrder: number[]) {
    const rangeLength = endCol - startCol + 1;
    if (colOrder.length !== rangeLength) {
      return;
    }

    remapCols(sheet, (col) => {
      if (col < startCol || col > endCol) {
        return col;
      }

      const localIndex = col - startCol;
      const targetIndex = colOrder[localIndex];
      return startCol + targetIndex;
    });
  }

  public moveRow(sheet: WorksheetState, fromRow: number, toRow: number) {
    if (fromRow === toRow) {
      return;
    }

    remapRows(sheet, (row) => moveIndex(row, fromRow, toRow));
  }

  public moveCol(sheet: WorksheetState, fromCol: number, toCol: number) {
    if (fromCol === toCol) {
      return;
    }

    remapCols(sheet, (col) => moveIndex(col, fromCol, toCol));
  }
}

export const Worksheet = new WorksheetEntity();

export class WorkbookEntity {
  public create(name = "Untitled Workbook"): WorkbookState {
    const firstSheet = Worksheet.create("Sheet 1");
    const timestamp = nowIso();

    return {
      id: createId("wb"),
      name,
      activeSheetId: firstSheet.id,
      sheets: [firstSheet],
      revisions: [],
      metadata: {
        createdAt: timestamp,
        updatedAt: timestamp,
        schemaVersion: 2,
      },
    };
  }

  public normalize(workbook: WorkbookNormalizationInput | null | undefined): WorkbookState {
    const timestamp = nowIso();
    const metadata = (workbook?.metadata ?? {}) as Partial<WorkbookState["metadata"]>;
    const next: WorkbookState = {
      ...(workbook ?? {}),
      id: String(workbook?.id ?? createId("wb")),
      name: String(workbook?.name ?? "Untitled Workbook"),
      sheets: Array.isArray(workbook?.sheets)
        ? workbook.sheets.map((sheet) => Worksheet.normalize(sheet))
        : [Worksheet.create("Sheet 1")],
      revisions: Array.isArray(workbook?.revisions) ? workbook.revisions : [],
      metadata: {
        createdAt: metadata.createdAt ?? timestamp,
        updatedAt: metadata.updatedAt ?? timestamp,
        schemaVersion: 2,
      },
      activeSheetId: String(workbook?.activeSheetId ?? ""),
    };

    if (!next.activeSheetId || !next.sheets.some((sheet) => sheet.id === next.activeSheetId)) {
      next.activeSheetId = next.sheets[0]?.id ?? Worksheet.create("Sheet 1").id;
    }

    return next;
  }

  public getSheetById(workbook: WorkbookState, sheetId: string) {
    return workbook.sheets.find((sheet) => sheet.id === sheetId) ?? null;
  }

  public getActiveSheet(workbook: WorkbookState) {
    return Workbook.getSheetById(workbook, workbook.activeSheetId);
  }

  public touch(workbook: WorkbookState) {
    workbook.metadata.updatedAt = nowIso();
    return workbook;
  }

  public clone(workbook: WorkbookState): WorkbookState {
    return JSON.parse(JSON.stringify(workbook)) as WorkbookState;
  }
}

export const Workbook = new WorkbookEntity();

export function createWorksheet(name = "Sheet 1", rowCount = 100, colCount = 26) {
  return Worksheet.create(name, rowCount, colCount);
}

export function normalizeWorksheet(sheet: Partial<WorksheetState> | null | undefined) {
  return Worksheet.normalize(sheet);
}

export function createWorkbook(name = "Untitled Workbook") {
  return Workbook.create(name);
}

export function normalizeWorkbook(workbook: WorkbookNormalizationInput | null | undefined) {
  return Workbook.normalize(workbook);
}

export function getSheetById(workbook: WorkbookState, sheetId: string) {
  return Workbook.getSheetById(workbook, sheetId);
}

export function getActiveSheet(workbook: WorkbookState) {
  return Workbook.getActiveSheet(workbook);
}

export function touchWorkbook(workbook: WorkbookState) {
  return Workbook.touch(workbook);
}

export function cloneWorkbook(workbook: WorkbookState) {
  return Workbook.clone(workbook);
}

export function upsertCell(
  sheet: WorksheetState,
  row: number,
  col: number,
  cell: WorkbookCell | null,
) {
  return Worksheet.upsertCell(sheet, row, col, cell);
}

export function getCell(sheet: WorksheetState, row: number, col: number) {
  return Worksheet.getCell(sheet, row, col);
}

export function mapCells(
  sheet: WorksheetState,
  mapper: (input: {
    key: string;
    cell: WorkbookCell;
  }) => { key: string; cell: WorkbookCell } | null,
) {
  return Worksheet.mapCells(sheet, mapper);
}

export function shiftRows(sheet: WorksheetState, fromRow: number, delta: number) {
  return Worksheet.shiftRows(sheet, fromRow, delta);
}

export function deleteRowAt(sheet: WorksheetState, rowToDelete: number) {
  return Worksheet.deleteRowAt(sheet, rowToDelete);
}

export function shiftCols(sheet: WorksheetState, fromCol: number, delta: number) {
  return Worksheet.shiftCols(sheet, fromCol, delta);
}

export function deleteColAt(sheet: WorksheetState, colToDelete: number) {
  return Worksheet.deleteColAt(sheet, colToDelete);
}

export function reorderRows(
  sheet: WorksheetState,
  startRow: number,
  endRow: number,
  rowOrder: number[],
) {
  return Worksheet.reorderRows(sheet, startRow, endRow, rowOrder);
}

export function reorderCols(
  sheet: WorksheetState,
  startCol: number,
  endCol: number,
  colOrder: number[],
) {
  return Worksheet.reorderCols(sheet, startCol, endCol, colOrder);
}

export function moveRow(sheet: WorksheetState, fromRow: number, toRow: number) {
  return Worksheet.moveRow(sheet, fromRow, toRow);
}

export function moveCol(sheet: WorksheetState, fromCol: number, toCol: number) {
  return Worksheet.moveCol(sheet, fromCol, toCol);
}
