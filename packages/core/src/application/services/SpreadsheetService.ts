import {
  applyCommand,
  createWorkbook,
  createWorksheet,
  deleteColAt,
  deleteRowAt,
  fromCellKey,
  getActiveSheet,
  getSheetById,
  isWorkbookCommand,
  mapFormulaReferences,
  moveCol,
  moveRow,
  normalizeWorkbook,
  recalculateWorkbook,
  remapFormulaReferencesInWorkbook,
  moveIndex,
  shiftCols,
  shiftRows,
  toA1,
  toCellKey,
  touchWorkbook,
} from "../../domain/index.js";
import type {
  GridCellEntry,
  GridCellStyle,
  PersistenceRepository,
  SelectionState,
  SheetState,
  SpreadsheetServiceState,
  StructuredFieldDescriptor,
  StructuredViewFilterPatch,
  StructuredViewSortDirection,
  StructuredWorkbookCommand,
  UnknownRecord,
  WorkbookState,
} from "../../interfaces/index.js";
import { createEmitter, createId, deepClone, nowIso } from "../../shared/index.js";
import {
  convertSheetToStructured,
  createStructuredField,
  findStructuredFieldByColumn,
  findStructuredFieldById,
  getPrimaryStructuredField,
  getStructuredFieldDisplayValueFromWorkbook,
  getStructuredFieldRawValueFromWorkbook,
  getStructuredRecordId,
  isStructuredSheet,
  normalizeStructuredFieldInput,
  rebaseStructuredViewFieldOrder,
  StructuredWorkbookService,
  sanitizeStructuredSheet,
  updateStructuredRowAfterEdit,
} from "./StructuredWorkbookService.js";
import {
  exportSheetCsv,
  exportWorkbookJson,
  parseCsvRows,
  parseWorkbookJson,
} from "./WorkbookFileService.js";

const GRID_CELL_ALIGNMENTS = new Set(["left", "center", "right"]);
const GRID_CELL_FILLS = new Set([
  "sky",
  "blue",
  "indigo",
  "violet",
  "pink",
  "rose",
  "coral",
  "amber",
  "lime",
  "mint",
  "teal",
  "slate",
]);
const GRID_DISPLAY_FORMATS = new Set(["number", "percent", "date", "datetime"]);
const CONDITIONAL_FORMAT_OPERATORS = new Set([
  "contains",
  "does_not_contain",
  "equals",
  "not_equals",
  "starts_with",
  "ends_with",
  "greater_than",
  "greater_or_equal",
  "less_than",
  "less_or_equal",
  "is_empty",
  "is_not_empty",
]);
const CONDITIONAL_FORMAT_EMPTY_OPERATORS = new Set(["is_empty", "is_not_empty"]);
const DAY_IN_MS = 24 * 60 * 60 * 1000;

function normalizeSelection(selection: Partial<SelectionState>, sheet: SheetState): SelectionState {
  const maxRow = Math.max(0, sheet.rowCount - 1);
  const maxCol = Math.max(0, sheet.colCount - 1);
  const row = Math.max(0, Math.min(selection.row ?? 0, maxRow));
  const col = Math.max(0, Math.min(selection.col ?? 0, maxCol));
  const rowEnd = Math.max(0, Math.min(selection.rowEnd ?? row, maxRow));
  const colEnd = Math.max(0, Math.min(selection.colEnd ?? col, maxCol));

  return {
    row,
    col,
    rowEnd,
    colEnd,
    sheetId: sheet.id,
  };
}

function normalizeCellValue(value) {
  if (value == null) {
    return "";
  }
  return String(value);
}

function normalizeRangeBounds(range, sheet) {
  if (!range || !sheet) {
    return null;
  }

  const maxRow = Math.max(0, sheet.rowCount - 1);
  const maxCol = Math.max(0, sheet.colCount - 1);
  const startRow = Math.max(0, Math.min(range.startRow ?? range.row ?? 0, maxRow));
  const endRow = Math.max(0, Math.min(range.endRow ?? range.rowEnd ?? startRow, maxRow));
  const startCol = Math.max(0, Math.min(range.startCol ?? range.col ?? 0, maxCol));
  const endCol = Math.max(0, Math.min(range.endCol ?? range.colEnd ?? startCol, maxCol));

  return {
    startRow: Math.min(startRow, endRow),
    endRow: Math.max(startRow, endRow),
    startCol: Math.min(startCol, endCol),
    endCol: Math.max(startCol, endCol),
  };
}

function rangeHeight(range) {
  return range.endRow - range.startRow + 1;
}

function rangeWidth(range) {
  return range.endCol - range.startCol + 1;
}

function ensureSheetSize(sheet: SheetState, rowCount: number, colCount: number) {
  sheet.rowCount = Math.max(sheet.rowCount, rowCount);
  sheet.colCount = Math.max(sheet.colCount, colCount);

  if (!isStructuredSheet(sheet)) {
    return;
  }

  for (let col = 0; col < sheet.colCount; col += 1) {
    if (!findStructuredFieldByColumn(sheet, col)) {
      sheet.structured.fields.push(createStructuredField(col));
    }
  }
}

function cellHasContent(cell: GridCellEntry | null | undefined) {
  return cell?.error != null || String(cell?.raw ?? "") !== "" || String(cell?.value ?? "") !== "";
}

function getLastContentRow(sheet: SheetState, startRow = 0) {
  let lastRow = startRow - 1;

  for (const [key, cell] of Object.entries(sheet.cells ?? {})) {
    if (!cellHasContent(cell)) {
      continue;
    }

    const position = fromCellKey(key);
    if (position.row >= startRow) {
      lastRow = Math.max(lastRow, position.row);
    }
  }

  return lastRow;
}

function positiveModulo(value, size) {
  return ((value % size) + size) % size;
}

function getCellRawValueFromSheet(sheet, row, col) {
  return sheet.cells[toCellKey(row, col)]?.raw ?? "";
}

function parseIsoDateSerial(text) {
  const match = String(text ?? "")
    .trim()
    .match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) {
    return null;
  }

  const year = Number.parseInt(match[1], 10);
  const month = Number.parseInt(match[2], 10);
  const day = Number.parseInt(match[3], 10);
  return Math.floor(Date.UTC(year, month - 1, day) / DAY_IN_MS);
}

function formatIsoDateSerial(serial) {
  const date = new Date(serial * DAY_IN_MS);
  const year = date.getUTCFullYear();
  const month = String(date.getUTCMonth() + 1).padStart(2, "0");
  const day = String(date.getUTCDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function parseAutofillSeriesValue(raw) {
  const text = String(raw ?? "").trim();
  if (!text) {
    return null;
  }

  const dateSerial = parseIsoDateSerial(text);
  if (dateSerial != null) {
    return {
      kind: "date",
      value: dateSerial,
    };
  }

  const numeric = Number(text);
  if (Number.isFinite(numeric)) {
    return {
      kind: "number",
      value: numeric,
    };
  }

  return null;
}

function formatAutofillSeriesValue(seriesValue) {
  if (seriesValue.kind === "date") {
    return formatIsoDateSerial(seriesValue.value);
  }

  return String(seriesValue.value);
}

function getSeriesDefinition(values) {
  if (values.length < 2) {
    return null;
  }

  const parsed = values.map((value) => parseAutofillSeriesValue(value));
  if (parsed.some((entry) => entry == null)) {
    return null;
  }

  const first = parsed[0];
  if (!parsed.every((entry) => entry.kind === first.kind)) {
    return null;
  }

  const deltas = [];
  for (let index = 1; index < parsed.length; index += 1) {
    deltas.push(parsed[index].value - parsed[index - 1].value);
  }

  if (!deltas.every((delta) => delta === deltas[0])) {
    return null;
  }

  return {
    kind: first.kind,
    start: first.value,
    step: deltas[0],
  };
}

function shiftFormulaReferences(raw, rowDelta, colDelta) {
  if (!String(raw ?? "").startsWith("=") || (rowDelta === 0 && colDelta === 0)) {
    return String(raw ?? "");
  }

  return mapFormulaReferences(raw, ({ row, col, colFixed, rowFixed }) => ({
    row: rowFixed ? row : Math.max(0, row + rowDelta),
    col: colFixed ? col : Math.max(0, col + colDelta),
  }));
}

function tileMatrix(matrix, targetHeight, targetWidth) {
  const sourceHeight = matrix.length;
  const sourceWidth = Math.max(...matrix.map((row) => row.length), 0);
  if (sourceHeight === 0 || sourceWidth === 0) {
    return matrix;
  }

  const next = [];
  for (let row = 0; row < targetHeight; row += 1) {
    const sourceRow = matrix[row % sourceHeight] ?? [];
    const nextRow = [];
    for (let col = 0; col < targetWidth; col += 1) {
      nextRow.push(sourceRow[col % sourceWidth] ?? "");
    }
    next.push(nextRow);
  }
  return next;
}

function buildAutofillMatrix(sheet, sourceRange, targetRange) {
  const sourceHeight = rangeHeight(sourceRange);
  const sourceWidth = rangeWidth(sourceRange);
  const targetHeight = rangeHeight(targetRange);
  const targetWidth = rangeWidth(targetRange);
  const verticalSeries =
    sourceWidth === targetWidth &&
    sourceRange.startCol === targetRange.startCol &&
    sourceRange.endCol === targetRange.endCol &&
    sourceHeight >= 2 &&
    (targetRange.startRow < sourceRange.startRow || targetRange.endRow > sourceRange.endRow);
  const horizontalSeries =
    sourceHeight === targetHeight &&
    sourceRange.startRow === targetRange.startRow &&
    sourceRange.endRow === targetRange.endRow &&
    sourceWidth >= 2 &&
    (targetRange.startCol < sourceRange.startCol || targetRange.endCol > sourceRange.endCol);

  const verticalSeriesByCol = new Map();
  if (verticalSeries) {
    for (let col = sourceRange.startCol; col <= sourceRange.endCol; col += 1) {
      const values = [];
      for (let row = sourceRange.startRow; row <= sourceRange.endRow; row += 1) {
        values.push(getCellRawValueFromSheet(sheet, row, col));
      }
      verticalSeriesByCol.set(col, getSeriesDefinition(values));
    }
  }

  const horizontalSeriesByRow = new Map();
  if (horizontalSeries) {
    for (let row = sourceRange.startRow; row <= sourceRange.endRow; row += 1) {
      const values = [];
      for (let col = sourceRange.startCol; col <= sourceRange.endCol; col += 1) {
        values.push(getCellRawValueFromSheet(sheet, row, col));
      }
      horizontalSeriesByRow.set(row, getSeriesDefinition(values));
    }
  }

  const matrix = [];

  for (let row = targetRange.startRow; row <= targetRange.endRow; row += 1) {
    const nextRow = [];
    for (let col = targetRange.startCol; col <= targetRange.endCol; col += 1) {
      const sourceRow =
        sourceRange.startRow + positiveModulo(row - sourceRange.startRow, sourceHeight);
      const sourceCol =
        sourceRange.startCol + positiveModulo(col - sourceRange.startCol, sourceWidth);
      const templateRaw = getCellRawValueFromSheet(sheet, sourceRow, sourceCol);
      let nextRaw = templateRaw;

      if (verticalSeries && !templateRaw.startsWith("=")) {
        const series = verticalSeriesByCol.get(col);
        if (series) {
          nextRaw = formatAutofillSeriesValue({
            kind: series.kind,
            value: series.start + series.step * (row - sourceRange.startRow),
          });
        }
      } else if (horizontalSeries && !templateRaw.startsWith("=")) {
        const series = horizontalSeriesByRow.get(row);
        if (series) {
          nextRaw = formatAutofillSeriesValue({
            kind: series.kind,
            value: series.start + series.step * (col - sourceRange.startCol),
          });
        }
      } else if (templateRaw.startsWith("=")) {
        nextRaw = shiftFormulaReferences(templateRaw, row - sourceRow, col - sourceCol);
      }

      nextRow.push(nextRaw);
    }
    matrix.push(nextRow);
  }

  return matrix;
}

function normalizeGridCellStyle(style: GridCellStyle | null | undefined): GridCellStyle {
  const next: GridCellStyle = {};

  if (style?.bold === true) {
    next.bold = true;
  }

  if (style?.italic === true) {
    next.italic = true;
  }

  if (GRID_CELL_ALIGNMENTS.has(style?.align)) {
    next.align = style.align;
  }

  if (GRID_CELL_FILLS.has(style?.fill)) {
    next.fill = style.fill;
  }

  if (GRID_DISPLAY_FORMATS.has(style?.format)) {
    next.format = style.format;
  }

  return next;
}

function hasGridCellStyle(style: GridCellStyle | null | undefined) {
  return Object.keys(style ?? {}).length > 0;
}

function mergeGridCellStyle(
  currentStyle: GridCellStyle | null | undefined,
  patch: GridCellStyle | null | undefined,
) {
  const next: GridCellStyle = { ...normalizeGridCellStyle(currentStyle) };

  for (const [key, value] of Object.entries(patch ?? {})) {
    if (key === "bold" || key === "italic") {
      if (value === true) {
        next[key] = true;
      } else {
        delete next[key];
      }
      continue;
    }

    if (key === "align") {
      if (typeof value === "string" && GRID_CELL_ALIGNMENTS.has(value)) {
        next.align = value;
      } else {
        delete next.align;
      }
      continue;
    }

    if (key === "fill") {
      if (typeof value === "string" && GRID_CELL_FILLS.has(value)) {
        next.fill = value;
      } else {
        delete next.fill;
      }
      continue;
    }

    if (key === "format") {
      if (typeof value === "string" && GRID_DISPLAY_FORMATS.has(value)) {
        next.format = value;
      } else {
        delete next.format;
      }
    }
  }

  return normalizeGridCellStyle(next);
}

function normalizeGridCellEntry(cell: GridCellEntry | null | undefined) {
  if (!cell) {
    return null;
  }

  const raw = normalizeCellValue(cell.raw ?? "");
  const style = normalizeGridCellStyle(cell.style);

  if (!raw && !hasGridCellStyle(style)) {
    return null;
  }

  return {
    ...cell,
    raw,
    style: hasGridCellStyle(style) ? style : undefined,
  };
}

function formatFreeformDate(value, options) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    return String(value);
  }

  return date.toLocaleString(undefined, options);
}

function formatFreeformDisplayValue(value, format) {
  if (value == null || value === "") {
    return "";
  }

  if (!format) {
    return String(value);
  }

  if (format === "number" || format === "percent") {
    const numeric = Number(value);
    if (!Number.isFinite(numeric)) {
      return String(value);
    }

    return new Intl.NumberFormat(undefined, {
      style: format === "percent" ? "percent" : "decimal",
      maximumFractionDigits: 2,
    }).format(numeric);
  }

  if (format === "date") {
    return formatFreeformDate(value, {
      year: "numeric",
      month: "short",
      day: "numeric",
    });
  }

  if (format === "datetime") {
    return formatFreeformDate(value, {
      year: "numeric",
      month: "short",
      day: "numeric",
      hour: "2-digit",
      minute: "2-digit",
    });
  }

  return String(value);
}

function stripRevisionSnapshots(workbook) {
  const snapshot = deepClone(workbook);
  snapshot.revisions = [];
  return snapshot;
}

function normalizeConditionalFormatRange(range, sheet) {
  if (!range || !sheet) {
    return null;
  }

  const maxRow = Math.max(0, sheet.rowCount - 1);
  const maxCol = Math.max(0, sheet.colCount - 1);
  const startRow = Math.max(0, Math.min(range.startRow ?? 0, maxRow));
  const endRow = Math.max(0, Math.min(range.endRow ?? startRow, maxRow));
  const startCol = Math.max(0, Math.min(range.startCol ?? 0, maxCol));
  const endCol = Math.max(0, Math.min(range.endCol ?? startCol, maxCol));

  return {
    startRow: Math.min(startRow, endRow),
    endRow: Math.max(startRow, endRow),
    startCol: Math.min(startCol, endCol),
    endCol: Math.max(startCol, endCol),
  };
}

function normalizeConditionalFormatRule(rule, sheet) {
  const range = normalizeConditionalFormatRange(rule?.range, sheet);
  if (!range) {
    return null;
  }

  const operator = CONDITIONAL_FORMAT_OPERATORS.has(rule?.operator) ? rule.operator : "contains";
  const value = CONDITIONAL_FORMAT_EMPTY_OPERATORS.has(operator)
    ? ""
    : String(rule?.value ?? "").trim();
  const style = normalizeGridCellStyle(rule?.style);

  if (!hasGridCellStyle(style)) {
    return null;
  }

  if (!CONDITIONAL_FORMAT_EMPTY_OPERATORS.has(operator) && !value) {
    return null;
  }

  return {
    id: rule?.id ?? createId("cf"),
    range,
    operator,
    value,
    style,
  };
}

function getConditionalFormats(sheet) {
  if (!sheet || !Array.isArray(sheet.conditionalFormats)) {
    return [];
  }

  return sheet.conditionalFormats
    .map((rule) => normalizeConditionalFormatRule(rule, sheet))
    .filter(Boolean);
}

function conditionalFormatContainsCell(rule, row, col) {
  return (
    row >= rule.range.startRow &&
    row <= rule.range.endRow &&
    col >= rule.range.startCol &&
    col <= rule.range.endCol
  );
}

function parseConditionalComparableValue(value) {
  const text = String(value ?? "").trim();
  if (!text) {
    return null;
  }

  const numeric = Number(text);
  if (Number.isFinite(numeric)) {
    return {
      kind: "number",
      value: numeric,
    };
  }

  const timestamp = Date.parse(text);
  if (Number.isFinite(timestamp)) {
    return {
      kind: "date",
      value: timestamp,
    };
  }

  return {
    kind: "text",
    value: text.toLowerCase(),
  };
}

function matchesConditionalFormatRule(rule, cell) {
  const rawText = String(cell?.raw ?? "").trim();
  const comparableValue = cell?.error ? cell.error : (cell?.value ?? cell?.raw ?? "");
  const comparableText = String(comparableValue ?? "").trim();

  if (rule.operator === "is_empty") {
    return rawText === "";
  }

  if (rule.operator === "is_not_empty") {
    return rawText !== "";
  }

  if (!comparableText) {
    return false;
  }

  if (rule.operator === "contains") {
    return comparableText.toLowerCase().includes(rule.value.toLowerCase());
  }

  if (rule.operator === "does_not_contain") {
    return !comparableText.toLowerCase().includes(rule.value.toLowerCase());
  }

  if (rule.operator === "equals") {
    return (
      comparableText.localeCompare(rule.value, undefined, {
        sensitivity: "base",
      }) === 0
    );
  }

  if (rule.operator === "not_equals") {
    return (
      comparableText.localeCompare(rule.value, undefined, {
        sensitivity: "base",
      }) !== 0
    );
  }

  if (rule.operator === "starts_with") {
    return comparableText.toLowerCase().startsWith(rule.value.toLowerCase());
  }

  if (rule.operator === "ends_with") {
    return comparableText.toLowerCase().endsWith(rule.value.toLowerCase());
  }

  const left = parseConditionalComparableValue(comparableValue);
  const right = parseConditionalComparableValue(rule.value);
  if (!left || !right || left.kind !== right.kind) {
    return false;
  }

  switch (rule.operator) {
    case "greater_than":
      return left.value > right.value;
    case "greater_or_equal":
      return left.value >= right.value;
    case "less_than":
      return left.value < right.value;
    case "less_or_equal":
      return left.value <= right.value;
    default:
      return false;
  }
}

function getActiveStructuredView(sheet) {
  if (!isStructuredSheet(sheet)) {
    return null;
  }

  sanitizeStructuredSheet(sheet);
  return (
    sheet.structured.views.find((view) => view.id === sheet.structured.activeViewId) ??
    sheet.structured.views[0] ??
    null
  );
}

export class SpreadsheetService {
  persistenceRepository: PersistenceRepository | null;
  clientId: string;
  clientName: string;
  maxHistory: number;
  workbook: WorkbookState;
  undoStack: WorkbookState[];
  redoStack: WorkbookState[];
  selection: SelectionState;
  emitter: ReturnType<typeof createEmitter>;
  clock: number;
  structuredWorkbookService: StructuredWorkbookService;
  persistenceDisabled: boolean;
  persistenceError: string | null;

  constructor({
    persistenceRepository = null,
    clientId = createId("client"),
    clientName = "Anonymous",
    maxHistory = 120,
  } = {}) {
    this.persistenceRepository = persistenceRepository;
    this.clientId = clientId;
    this.clientName = clientName;
    this.maxHistory = maxHistory;

    this.workbook = createWorkbook("MikroSheets Workbook");
    this.undoStack = [];
    this.redoStack = [];
    this.selection = {
      sheetId: this.workbook.activeSheetId,
      row: 0,
      col: 0,
      rowEnd: 0,
      colEnd: 0,
    };

    this.emitter = createEmitter();
    this.clock = 0;
    this.persistenceDisabled = false;
    this.persistenceError = null;
    this.structuredWorkbookService = new StructuredWorkbookService();
  }

  async initialize() {
    await this.loadPersistedState();
    this.emitChange();
  }

  dispose() {}

  subscribe(listener: (state: SpreadsheetServiceState) => void) {
    listener(this.getState());
    return this.emitter.on("change", listener);
  }

  getState(): SpreadsheetServiceState {
    const activeSheet = getActiveSheet(this.workbook);
    const activeStructuredView = getActiveStructuredView(activeSheet);

    return {
      workbook: this.workbook,
      activeSheet,
      activeStructuredView,
      selection: this.selection,
      canUndo: this.undoStack.length > 0,
      canRedo: this.redoStack.length > 0,
      clientId: this.clientId,
      persistenceError: this.persistenceError,
    };
  }

  applyStructuredWorkbookCommand(
    command: StructuredWorkbookCommand,
    { trackHistory = true }: { trackHistory?: boolean } = {},
  ) {
    const previousWorkbook = deepClone(this.workbook);
    const draft = normalizeWorkbook(deepClone(this.workbook));
    const nextSelection = this.applyStructuredWorkbookCommandToWorkbook(draft, command);
    if (!nextSelection) {
      return;
    }

    this.workbook = normalizeWorkbook(touchWorkbook(draft));
    const targetSheet = getSheetById(this.workbook, nextSelection.sheetId);
    if (targetSheet) {
      this.selection = normalizeSelection(nextSelection, targetSheet);
    }

    if (trackHistory) {
      this.trackHistory(previousWorkbook);
      this.redoStack = [];
    }

    this.persistState();
    this.emitChange();
  }

  applyStructuredWorkbookCommandToWorkbook(
    workbook: WorkbookState,
    command: StructuredWorkbookCommand,
  ): SelectionState | null {
    return this.structuredWorkbookService.applyCommandToWorkbook(workbook, command, this.selection);
  }

  setSelection(selection: Partial<SelectionState>) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }
    this.selection = normalizeSelection(selection, sheet);
    this.emitChange();
  }

  setCell(row, col, value) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    if (isStructuredSheet(sheet)) {
      const raw = normalizeCellValue(value);
      const timestamp = nowIso();

      this.applyWorkbookTransform((workbook) => {
        const targetSheet = getActiveSheet(workbook);
        if (!targetSheet) {
          return workbook;
        }

        const key = toCellKey(row, col);
        const existing = targetSheet.cells[key] ?? null;
        const field = findStructuredFieldByColumn(targetSheet, col);
        if (
          field?.type === "created_time" ||
          field?.type === "updated_time" ||
          field?.type === "auto_number"
        ) {
          return workbook;
        }
        const normalizedValue = field
          ? normalizeStructuredFieldInput(field, value, String(existing?.raw ?? ""), {
              workbook,
              sheet: targetSheet,
            })
          : raw;

        if (normalizedValue === "") {
          delete targetSheet.cells[key];
        } else {
          targetSheet.cells[key] = {
            ...existing,
            raw: normalizedValue,
            version: null,
            updatedAt: timestamp,
          };
        }

        updateStructuredRowAfterEdit(targetSheet, row, timestamp);
        sanitizeStructuredSheet(targetSheet, timestamp);

        return workbook;
      });
      return;
    }

    this.applyWorkbookCommand({
      type: "set_cell",
      sheetId: sheet.id,
      row,
      col,
      raw: normalizeCellValue(value),
      version: {
        clock: this.clock + 1,
        clientId: this.clientId,
      },
    });
  }

  clearCell(row, col) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    if (isStructuredSheet(sheet)) {
      this.setCell(row, col, "");
      return;
    }

    this.applyWorkbookCommand({
      type: "clear_cell",
      sheetId: sheet.id,
      row,
      col,
    });
  }

  addSheet(name = "") {
    this.applyWorkbookCommand({
      type: "add_sheet",
      sheetId: createId("sheet"),
      name,
    });
  }

  addStructuredSheet(name = "") {
    this.applyWorkbookTransform((workbook) => {
      const sheetCount = workbook.sheets.length + 1;
      const nextName = String(name ?? "").trim() || `Sheet ${sheetCount}`;
      const newSheet = createWorksheet(nextName, 1, 5);
      convertSheetToStructured(newSheet);
      workbook.sheets.push(newSheet);
      workbook.activeSheetId = newSheet.id;
      this.selection = normalizeSelection(
        {
          row: 0,
          col: 0,
          rowEnd: 0,
          colEnd: 0,
          sheetId: newSheet.id,
        },
        newSheet,
      );
      return workbook;
    });
  }

  removeSheet(sheetId) {
    this.applyWorkbookCommand({
      type: "remove_sheet",
      sheetId,
    });
  }

  renameSheet(sheetId, name) {
    this.applyWorkbookCommand({
      type: "rename_sheet",
      sheetId,
      name,
    });
  }

  moveSheet(fromIndex, toIndex) {
    this.applyWorkbookCommand({
      type: "move_sheet",
      fromIndex,
      toIndex,
    });
  }

  renameColumnLabel(col, label) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet || isStructuredSheet(sheet)) {
      return;
    }

    this.applyWorkbookTransform((workbook) => {
      const targetSheet = getActiveSheet(workbook);
      if (!targetSheet) {
        return workbook;
      }

      const nextCol = Math.max(0, Math.min(col, targetSheet.colCount - 1));
      const nextLabel = String(label ?? "").trim();

      if (nextLabel) {
        targetSheet.columnLabels[nextCol] = nextLabel;
      } else {
        delete targetSheet.columnLabels[nextCol];
      }

      return workbook;
    });
  }

  setActiveSheet(sheetId) {
    this.applyWorkbookCommand(
      {
        type: "set_active_sheet",
        sheetId,
      },
      { trackHistory: false },
    );
  }

  insertRow(row) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    if (isStructuredSheet(sheet)) {
      this.applyWorkbookTransform((workbook) => {
        const targetSheet = getActiveSheet(workbook);
        if (!targetSheet) {
          return workbook;
        }

        const nextRow = Math.max(0, Math.min(row, targetSheet.rowCount));
        remapFormulaReferencesInWorkbook(workbook, targetSheet.id, "row", (index) =>
          index >= nextRow ? index + 1 : index,
        );
        shiftRows(targetSheet, nextRow, 1);
        targetSheet.rowCount += 1;
        sanitizeStructuredSheet(targetSheet);

        return workbook;
      });
      return;
    }

    this.applyWorkbookCommand({
      type: "insert_row",
      sheetId: sheet.id,
      row,
    });
  }

  deleteRow(row) {
    this.deleteRows(row, row);
  }

  deleteRows(startRow, endRow = startRow) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    const minRow = Math.min(startRow, endRow);
    const maxRow = Math.max(startRow, endRow);

    if (isStructuredSheet(sheet)) {
      if (sheet.rowCount <= 1) {
        return;
      }

      this.applyWorkbookTransform((workbook) => {
        const targetSheet = getActiveSheet(workbook);
        if (!targetSheet || targetSheet.rowCount <= 1) {
          return workbook;
        }

        const fromRow = Math.max(0, Math.min(minRow, targetSheet.rowCount - 1));
        const toRow = Math.max(0, Math.min(maxRow, targetSheet.rowCount - 1));
        const deleteCount = Math.min(toRow - fromRow + 1, targetSheet.rowCount - 1);
        remapFormulaReferencesInWorkbook(workbook, targetSheet.id, "row", (index) => {
          if (index >= fromRow && index <= toRow) {
            return null;
          }
          return index > toRow ? index - deleteCount : index;
        });
        for (let offset = deleteCount - 1; offset >= 0; offset -= 1) {
          deleteRowAt(targetSheet, fromRow + offset);
          targetSheet.rowCount -= 1;
        }

        sanitizeStructuredSheet(targetSheet);

        return workbook;
      });
      return;
    }

    this.applyWorkbookTransform((workbook) => {
      const targetSheet = getActiveSheet(workbook);
      if (!targetSheet || targetSheet.rowCount <= 1) {
        return workbook;
      }

      const fromRow = Math.max(0, Math.min(minRow, targetSheet.rowCount - 1));
      const toRow = Math.max(0, Math.min(maxRow, targetSheet.rowCount - 1));
      const deleteCount = Math.min(toRow - fromRow + 1, targetSheet.rowCount - 1);
      remapFormulaReferencesInWorkbook(workbook, targetSheet.id, "row", (index) => {
        if (index >= fromRow && index <= toRow) {
          return null;
        }
        return index > toRow ? index - deleteCount : index;
      });
      for (let offset = deleteCount - 1; offset >= 0; offset -= 1) {
        deleteRowAt(targetSheet, fromRow + offset);
        targetSheet.rowCount -= 1;
      }

      return workbook;
    });
  }

  insertCol(col) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    if (isStructuredSheet(sheet)) {
      this.applyWorkbookTransform((workbook) => {
        const targetSheet = getActiveSheet(workbook);
        if (!targetSheet) {
          return workbook;
        }

        const nextCol = Math.max(0, Math.min(col, targetSheet.colCount));
        remapFormulaReferencesInWorkbook(workbook, targetSheet.id, "col", (index) =>
          index >= nextCol ? index + 1 : index,
        );
        shiftCols(targetSheet, nextCol, 1);
        targetSheet.colCount += 1;
        targetSheet.structured.fields.push(createStructuredField(nextCol));
        rebaseStructuredViewFieldOrder(targetSheet);
        sanitizeStructuredSheet(targetSheet);

        return workbook;
      });
      return;
    }

    this.applyWorkbookCommand({
      type: "insert_col",
      sheetId: sheet.id,
      col,
    });
  }

  deleteCol(col) {
    this.deleteCols(col, col);
  }

  deleteCols(startCol, endCol = startCol) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    const minCol = Math.min(startCol, endCol);
    const maxCol = Math.max(startCol, endCol);

    if (isStructuredSheet(sheet)) {
      if (sheet.colCount <= 1) {
        return;
      }

      this.applyWorkbookTransform((workbook) => {
        const targetSheet = getActiveSheet(workbook);
        if (!targetSheet || targetSheet.colCount <= 1) {
          return workbook;
        }

        const fromCol = Math.max(0, Math.min(minCol, targetSheet.colCount - 1));
        const toCol = Math.max(0, Math.min(maxCol, targetSheet.colCount - 1));
        const deleteCount = Math.min(toCol - fromCol + 1, targetSheet.colCount - 1);
        remapFormulaReferencesInWorkbook(workbook, targetSheet.id, "col", (index) => {
          if (index >= fromCol && index <= toCol) {
            return null;
          }
          return index > toCol ? index - deleteCount : index;
        });
        for (let offset = deleteCount - 1; offset >= 0; offset -= 1) {
          deleteColAt(targetSheet, fromCol + offset);
          targetSheet.colCount -= 1;
        }

        rebaseStructuredViewFieldOrder(targetSheet);
        sanitizeStructuredSheet(targetSheet);

        return workbook;
      });
      return;
    }

    this.applyWorkbookTransform((workbook) => {
      const targetSheet = getActiveSheet(workbook);
      if (!targetSheet || targetSheet.colCount <= 1) {
        return workbook;
      }

      const fromCol = Math.max(0, Math.min(minCol, targetSheet.colCount - 1));
      const toCol = Math.max(0, Math.min(maxCol, targetSheet.colCount - 1));
      const deleteCount = Math.min(toCol - fromCol + 1, targetSheet.colCount - 1);
      remapFormulaReferencesInWorkbook(workbook, targetSheet.id, "col", (index) => {
        if (index >= fromCol && index <= toCol) {
          return null;
        }
        return index > toCol ? index - deleteCount : index;
      });
      for (let offset = deleteCount - 1; offset >= 0; offset -= 1) {
        deleteColAt(targetSheet, fromCol + offset);
        targetSheet.colCount -= 1;
      }

      return workbook;
    });
  }

  moveRow(fromRow, toRow) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    if (isStructuredSheet(sheet)) {
      this.applyWorkbookTransform((workbook) => {
        const targetSheet = getActiveSheet(workbook);
        if (!targetSheet) {
          return workbook;
        }

        const sourceRow = Math.max(0, Math.min(fromRow, targetSheet.rowCount - 1));
        const targetRow = Math.max(0, Math.min(toRow, targetSheet.rowCount - 1));
        remapFormulaReferencesInWorkbook(workbook, targetSheet.id, "row", (index) =>
          moveIndex(index, sourceRow, targetRow),
        );
        moveRow(targetSheet, sourceRow, targetRow);
        sanitizeStructuredSheet(targetSheet);

        return workbook;
      });
      return;
    }

    this.applyWorkbookCommand({
      type: "move_row",
      sheetId: sheet.id,
      fromRow,
      toRow,
    });
  }

  moveCol(fromCol, toCol) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    if (isStructuredSheet(sheet)) {
      this.applyWorkbookTransform((workbook) => {
        const targetSheet = getActiveSheet(workbook);
        if (!targetSheet) {
          return workbook;
        }

        const sourceCol = Math.max(0, Math.min(fromCol, targetSheet.colCount - 1));
        const targetCol = Math.max(0, Math.min(toCol, targetSheet.colCount - 1));
        remapFormulaReferencesInWorkbook(workbook, targetSheet.id, "col", (index) =>
          moveIndex(index, sourceCol, targetCol),
        );
        moveCol(targetSheet, sourceCol, targetCol);
        rebaseStructuredViewFieldOrder(targetSheet);
        sanitizeStructuredSheet(targetSheet);

        return workbook;
      });
      return;
    }

    this.applyWorkbookCommand({
      type: "move_col",
      sheetId: sheet.id,
      fromCol,
      toCol,
    });
  }

  freezePanes(rows, cols) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }
    this.applyWorkbookCommand({
      type: "freeze_panes",
      sheetId: sheet.id,
      rows,
      cols,
    });
  }

  resizeColumn(col, width) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }
    this.applyWorkbookCommand({
      type: "resize_col",
      sheetId: sheet.id,
      col,
      width,
    });
  }

  resizeRow(row, height) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }
    this.applyWorkbookCommand({
      type: "resize_row",
      sheetId: sheet.id,
      row,
      height,
    });
  }

  sortByColumn(col, direction = "asc") {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    if (isStructuredSheet(sheet)) {
      const field = findStructuredFieldByColumn(sheet, col);
      if (!field) {
        return;
      }

      this.setStructuredViewSortByField(field.id, direction === "desc" ? "desc" : "asc");
      return;
    }

    const startRow = Math.max(0, Math.min(sheet.freeze?.rows ?? 0, sheet.rowCount));
    const endRow = getLastContentRow(sheet, startRow);
    if (endRow <= startRow) {
      return;
    }

    this.applyWorkbookCommand({
      type: "sort_rows",
      sheetId: sheet.id,
      startRow,
      endRow,
      col,
      direction,
    });
  }

  clearStructuredSort() {
    const sheet = getActiveSheet(this.workbook);
    const view = getActiveStructuredView(sheet);
    if (!isStructuredSheet(sheet) || !view) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "set_structured_view_sort",
      sheetId: sheet.id,
      viewId: view.id,
      fieldId: null,
      direction: "asc",
    });
  }

  convertActiveSheetToFreeform() {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet || !isStructuredSheet(sheet)) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "convert_sheet_mode",
      sheetId: sheet.id,
      mode: "freeform",
    });
  }

  convertActiveSheetToStructured() {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet || isStructuredSheet(sheet)) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "convert_sheet_mode",
      sheetId: sheet.id,
      mode: "structured",
    });
  }

  addStructuredView(_kind = "grid", name = "") {
    const sheet = getActiveSheet(this.workbook);
    if (!isStructuredSheet(sheet)) {
      return;
    }

    const activeView = getActiveStructuredView(sheet);
    this.applyStructuredWorkbookCommand({
      type: "add_structured_view",
      sheetId: sheet.id,
      viewId: createId("view"),
      name,
      copyFromViewId: activeView?.id ?? null,
    });
  }

  setActiveStructuredView(viewId) {
    const sheet = getActiveSheet(this.workbook);
    if (!isStructuredSheet(sheet) || !viewId) {
      return;
    }

    this.applyStructuredWorkbookCommand(
      {
        type: "set_active_structured_view",
        sheetId: sheet.id,
        viewId,
      },
      { trackHistory: false },
    );
  }

  toggleStructuredFieldHidden(col) {
    const sheet = getActiveSheet(this.workbook);
    const field = findStructuredFieldByColumn(sheet, col);
    const view = getActiveStructuredView(sheet);
    if (!isStructuredSheet(sheet) || !field || !view) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "toggle_structured_field_hidden",
      sheetId: sheet.id,
      viewId: view.id,
      fieldId: field.id,
    });
  }

  moveStructuredFieldInActiveView(fieldId, delta = 0) {
    const sheet = getActiveSheet(this.workbook);
    const view = getActiveStructuredView(sheet);
    if (!isStructuredSheet(sheet) || !view || !fieldId || !Number.isInteger(delta) || delta === 0) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "move_structured_field_in_view",
      sheetId: sheet.id,
      viewId: view.id,
      fieldId,
      delta,
    });
  }

  setStructuredGroupByColumn(col) {
    const sheet = getActiveSheet(this.workbook);
    const field = findStructuredFieldByColumn(sheet, col);
    if (!isStructuredSheet(sheet) || !field) {
      return;
    }

    this.setStructuredViewGroupByField(
      getActiveStructuredView(sheet)?.groupFieldId === field.id ? null : field.id,
    );
  }

  renameActiveStructuredView(name) {
    const sheet = getActiveSheet(this.workbook);
    const view = getActiveStructuredView(sheet);
    if (!isStructuredSheet(sheet) || !view) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "rename_structured_view",
      sheetId: sheet.id,
      viewId: view.id,
      name,
    });
  }

  setStructuredViewSortByField(fieldId, direction: StructuredViewSortDirection = "asc") {
    const sheet = getActiveSheet(this.workbook);
    const view = getActiveStructuredView(sheet);
    if (!isStructuredSheet(sheet) || !view || !fieldId) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "set_structured_view_sort",
      sheetId: sheet.id,
      viewId: view.id,
      fieldId,
      direction,
    });
  }

  setStructuredViewGroupByField(fieldId = null) {
    const sheet = getActiveSheet(this.workbook);
    const view = getActiveStructuredView(sheet);
    if (!isStructuredSheet(sheet) || !view) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "set_structured_view_group",
      sheetId: sheet.id,
      viewId: view.id,
      fieldId,
    });
  }

  addStructuredViewFilter(fieldId, operator = "contains", value = "") {
    const sheet = getActiveSheet(this.workbook);
    const view = getActiveStructuredView(sheet);
    if (!isStructuredSheet(sheet) || !view || !fieldId) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "add_structured_view_filter",
      sheetId: sheet.id,
      viewId: view.id,
      filterId: createId("vf"),
      fieldId,
      operator,
      value,
    });
  }

  updateStructuredViewFilter(filterId: string, patch: StructuredViewFilterPatch = {}) {
    const sheet = getActiveSheet(this.workbook);
    const view = getActiveStructuredView(sheet);
    if (!isStructuredSheet(sheet) || !view || !filterId) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "update_structured_view_filter",
      sheetId: sheet.id,
      viewId: view.id,
      filterId,
      patch,
    });
  }

  removeStructuredViewFilter(filterId) {
    const sheet = getActiveSheet(this.workbook);
    const view = getActiveStructuredView(sheet);
    if (!isStructuredSheet(sheet) || !view || !filterId) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "remove_structured_view_filter",
      sheetId: sheet.id,
      viewId: view.id,
      filterId,
    });
  }

  setStructuredPrimaryField(col) {
    const sheet = getActiveSheet(this.workbook);
    const field = findStructuredFieldByColumn(sheet, col);
    if (!isStructuredSheet(sheet) || !field) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "set_structured_primary_field",
      sheetId: sheet.id,
      fieldId: field.id,
    });
  }

  renameStructuredField(col, name) {
    const sheet = getActiveSheet(this.workbook);
    const field = findStructuredFieldByColumn(sheet, col);
    if (!isStructuredSheet(sheet) || !field || !name?.trim()) {
      return;
    }

    this.saveStructuredField(col, {
      name: name.trim(),
    });
  }

  saveStructuredField(col: number, descriptor: StructuredFieldDescriptor = {}) {
    const sheet = getActiveSheet(this.workbook);
    const field = findStructuredFieldByColumn(sheet, col);
    if (!isStructuredSheet(sheet) || !field) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "save_structured_field",
      sheetId: sheet.id,
      fieldId: field.id,
      descriptor,
    });
  }

  updateStructuredFieldType(col, type, options = []) {
    this.saveStructuredField(col, {
      type,
      options,
    });
  }

  getCellStyle(sheetId, row, col) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!sheet) {
      return {};
    }

    const cell = sheet.cells[toCellKey(row, col)] ?? null;
    return normalizeGridCellStyle(cell?.style);
  }

  getEffectiveCellStyle(sheetId, row, col) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!sheet) {
      return {};
    }

    const baseStyle = this.getCellStyle(sheetId, row, col);
    if (isStructuredSheet(sheet)) {
      return baseStyle;
    }

    const cell = sheet.cells[toCellKey(row, col)] ?? null;
    for (const rule of getConditionalFormats(sheet)) {
      if (!conditionalFormatContainsCell(rule, row, col)) {
        continue;
      }

      if (!matchesConditionalFormatRule(rule, cell)) {
        continue;
      }

      return mergeGridCellStyle(baseStyle, rule.style);
    }

    return baseStyle;
  }

  getConditionalFormats(sheetId) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!sheet || isStructuredSheet(sheet)) {
      return [];
    }

    return getConditionalFormats(sheet);
  }

  addConditionalFormat(
    range: UnknownRecord,
    operator: string,
    value: unknown,
    style: GridCellStyle,
  ) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet || isStructuredSheet(sheet)) {
      return;
    }

    this.applyWorkbookTransform((workbook) => {
      const targetSheet = getActiveSheet(workbook);
      if (!targetSheet || isStructuredSheet(targetSheet)) {
        return workbook;
      }

      const nextRule = normalizeConditionalFormatRule(
        {
          id: createId("cf"),
          range,
          operator,
          value,
          style,
        },
        targetSheet,
      );

      if (!nextRule) {
        return workbook;
      }

      targetSheet.conditionalFormats = [...getConditionalFormats(targetSheet), nextRule];
      return workbook;
    });
  }

  removeConditionalFormat(ruleId) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet || isStructuredSheet(sheet) || !ruleId) {
      return;
    }

    this.applyWorkbookTransform((workbook) => {
      const targetSheet = getActiveSheet(workbook);
      if (!targetSheet || isStructuredSheet(targetSheet)) {
        return workbook;
      }

      targetSheet.conditionalFormats = getConditionalFormats(targetSheet).filter(
        (rule) => rule.id !== ruleId,
      );
      return workbook;
    });
  }

  moveConditionalFormat(ruleId, destinationIndex) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet || isStructuredSheet(sheet) || !ruleId || !Number.isInteger(destinationIndex)) {
      return;
    }

    this.applyWorkbookTransform((workbook) => {
      const targetSheet = getActiveSheet(workbook);
      if (!targetSheet || isStructuredSheet(targetSheet)) {
        return workbook;
      }

      const rules = getConditionalFormats(targetSheet);
      const fromIndex = rules.findIndex((rule) => rule.id === ruleId);
      if (fromIndex < 0) {
        return workbook;
      }

      const clampedDestination = Math.max(0, Math.min(destinationIndex, rules.length - 1));
      if (fromIndex === clampedDestination) {
        return workbook;
      }

      const [movedRule] = rules.splice(fromIndex, 1);
      rules.splice(clampedDestination, 0, movedRule);
      targetSheet.conditionalFormats = rules;
      return workbook;
    });
  }

  setCellStyleRange(
    startRow: number,
    endRow: number,
    startCol: number,
    endCol: number,
    patch: GridCellStyle,
  ) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet || isStructuredSheet(sheet)) {
      return;
    }

    this.applyWorkbookTransform((workbook) => {
      const targetSheet = getActiveSheet(workbook);
      if (!targetSheet || isStructuredSheet(targetSheet)) {
        return workbook;
      }

      const minRow = Math.max(0, Math.min(startRow, endRow));
      const maxRow = Math.min(targetSheet.rowCount - 1, Math.max(startRow, endRow));
      const minCol = Math.max(0, Math.min(startCol, endCol));
      const maxCol = Math.min(targetSheet.colCount - 1, Math.max(startCol, endCol));
      const timestamp = nowIso();

      for (let row = minRow; row <= maxRow; row += 1) {
        for (let col = minCol; col <= maxCol; col += 1) {
          const key = toCellKey(row, col);
          const existingCell = targetSheet.cells[key] ?? {
            raw: "",
            value: "",
            error: null,
            version: null,
            updatedAt: timestamp,
          };
          const nextCell = normalizeGridCellEntry({
            ...existingCell,
            style: mergeGridCellStyle(existingCell.style, patch),
            updatedAt: timestamp,
          });

          if (nextCell) {
            targetSheet.cells[key] = nextCell;
          } else {
            delete targetSheet.cells[key];
          }
        }
      }

      return workbook;
    });
  }

  addStructuredRecord(values: Record<string, unknown> = {}) {
    const sheet = getActiveSheet(this.workbook);
    if (!isStructuredSheet(sheet)) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "add_structured_record",
      sheetId: sheet.id,
      recordId: createId("record"),
      values,
    });
  }

  deleteStructuredRecord(row = this.selection.row) {
    const sheet = getActiveSheet(this.workbook);
    if (!isStructuredSheet(sheet)) {
      return;
    }

    const recordId = getStructuredRecordId(sheet, row);
    if (!recordId) {
      return;
    }

    this.applyStructuredWorkbookCommand({
      type: "delete_structured_record",
      sheetId: sheet.id,
      recordId,
    });
  }

  addComment(row, col, text) {
    if (!text?.trim()) {
      return;
    }
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }
    this.applyWorkbookCommand({
      type: "add_comment",
      sheetId: sheet.id,
      row,
      col,
      commentId: createId("comment"),
      text: text.trim(),
      author: this.clientName,
    });
  }

  resolveComment(row, col, commentId) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }
    this.applyWorkbookCommand({
      type: "resolve_comment",
      sheetId: sheet.id,
      row,
      col,
      commentId,
    });
  }

  createRevision(label = "") {
    const revision = {
      id: createId("rev"),
      label: label.trim() || `Revision ${this.workbook.revisions.length + 1}`,
      createdAt: nowIso(),
      snapshot: stripRevisionSnapshots(this.workbook),
    };

    this.applyWorkbookCommand(
      {
        type: "save_revision",
        revision,
      },
      { trackHistory: false },
    );
  }

  restoreRevision(revisionId) {
    this.applyWorkbookCommand(
      {
        type: "restore_revision",
        revisionId,
      },
      { trackHistory: false },
    );
  }

  undo() {
    if (this.undoStack.length === 0) {
      return;
    }

    const previous = this.undoStack.pop();
    this.redoStack.push(deepClone(this.workbook));
    this.workbook = previous;

    this.persistState();
    this.emitChange();
  }

  redo() {
    if (this.redoStack.length === 0) {
      return;
    }

    const next = this.redoStack.pop();
    this.undoStack.push(deepClone(this.workbook));
    this.workbook = next;

    this.persistState();
    this.emitChange();
  }

  exportCsv() {
    return exportSheetCsv(getActiveSheet(this.workbook));
  }

  importCsv(text) {
    const rows = parseCsvRows(text);
    if (rows.length === 0) {
      return;
    }
    this.setRangeValues(0, 0, rows);
  }

  exportJson() {
    return exportWorkbookJson(this.workbook);
  }

  importJson(text) {
    const nextWorkbook = parseWorkbookJson(text);
    this.trackHistory(deepClone(this.workbook));
    this.workbook = nextWorkbook;
    this.redoStack = [];
    this.persistState();
    this.emitChange();
  }

  exportMikroSheet() {
    return this.exportJson();
  }

  importMikroSheet(text) {
    return this.importJson(text);
  }

  getCellDisplayValue(sheetId, row, col) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!sheet) {
      return "";
    }

    const cell = sheet.cells[toCellKey(row, col)] ?? null;
    if (!cell) {
      return "";
    }

    if (cell.error) {
      return cell.error;
    }

    if (cell.value == null || cell.value === "") {
      return "";
    }

    return formatFreeformDisplayValue(cell.value, normalizeGridCellStyle(cell.style).format);
  }

  getCellRawValue(sheetId, row, col) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!sheet) {
      return "";
    }

    const cell = sheet.cells[toCellKey(row, col)] ?? null;
    return cell?.raw ?? "";
  }

  getStructuredFieldRawValue(sheetId, row, fieldId) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!isStructuredSheet(sheet)) {
      return "";
    }
    return getStructuredFieldRawValueFromWorkbook(this.workbook, sheet, row, fieldId);
  }

  getStructuredFieldDisplayValue(sheetId, row, fieldId) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!isStructuredSheet(sheet)) {
      return "";
    }
    return getStructuredFieldDisplayValueFromWorkbook(this.workbook, sheet, row, fieldId);
  }

  getStructuredRecordMeta(sheetId, row) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!isStructuredSheet(sheet)) {
      return null;
    }

    const recordId = getStructuredRecordId(sheet, row);
    if (!recordId) {
      return null;
    }

    return sheet.structured.recordMetaById?.[recordId] ?? null;
  }

  getStructuredPrimaryField(sheetId) {
    const sheet = getSheetById(this.workbook, sheetId);
    return getPrimaryStructuredField(sheet);
  }

  getStructuredLinkOptions(sheetId, fieldId) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!isStructuredSheet(sheet)) {
      return [];
    }

    const field = findStructuredFieldById(sheet, fieldId);
    if (!field || field.type !== "link" || !field.relatedSheetId) {
      return [];
    }

    const linkedSheet = getSheetById(this.workbook, field.relatedSheetId);
    if (!isStructuredSheet(linkedSheet)) {
      return [];
    }

    const primaryField = getPrimaryStructuredField(linkedSheet);
    return Object.entries(linkedSheet.structured.recordIdsByRow ?? {})
      .map(([rowText, recordId]) => {
        const row = Number.parseInt(rowText, 10);
        const label = primaryField
          ? getStructuredFieldDisplayValueFromWorkbook(
              this.workbook,
              linkedSheet,
              row,
              primaryField.id,
            )
          : `Record ${row + 1}`;
        return {
          recordId,
          row,
          label: label || `Record ${row + 1}`,
        };
      })
      .sort((left, right) =>
        left.label.localeCompare(right.label, undefined, { numeric: true, sensitivity: "base" }),
      );
  }

  getStructuredGridReferenceOptions(sheetId, fieldId) {
    const sheet = getSheetById(this.workbook, sheetId);
    if (!isStructuredSheet(sheet)) {
      return [];
    }

    const field = findStructuredFieldById(sheet, fieldId);
    if (!field || field.type !== "grid_ref" || !field.relatedSheetId) {
      return [];
    }

    const linkedSheet = getSheetById(this.workbook, field.relatedSheetId);
    if (!linkedSheet || isStructuredSheet(linkedSheet)) {
      return [];
    }

    const references: Array<{
      row: number;
      col: number;
      value: string;
      label: string;
    }> = [];
    const firstReferenceRow = Math.max(0, Number(linkedSheet.freeze?.rows ?? 0));
    for (const [key, cell] of Object.entries(linkedSheet.cells ?? {})) {
      if (!cellHasContent(cell)) {
        continue;
      }

      const position = fromCellKey(key);
      if (position.row < firstReferenceRow) {
        continue;
      }

      const cellValue = cell.value ?? cell.raw ?? "";
      const address = toA1(position.row, position.col);
      references.push({
        row: position.row,
        col: position.col,
        value: JSON.stringify({
          sheetId: linkedSheet.id,
          row: position.row,
          col: position.col,
        }),
        label: `${address}${cellValue ? `: ${cellValue}` : ""}`,
      });
    }

    return references.sort((left, right) => left.row - right.row || left.col - right.col);
  }

  setRangeValue(startRow, endRow, startCol, endCol, value) {
    const minRow = Math.min(startRow, endRow);
    const maxRow = Math.max(startRow, endRow);
    const minCol = Math.min(startCol, endCol);
    const maxCol = Math.max(startCol, endCol);
    const matrix = [];

    for (let row = minRow; row <= maxRow; row += 1) {
      matrix.push(Array.from({ length: maxCol - minCol + 1 }, () => value));
    }

    this.setRangeValues(minRow, minCol, matrix);
  }

  setRangeValues(startRow, startCol, matrix) {
    if (!Array.isArray(matrix) || matrix.length === 0) {
      return;
    }

    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    const matrixWidth = Math.max(...matrix.map((row) => (Array.isArray(row) ? row.length : 0)), 0);
    if (matrixWidth === 0) {
      return;
    }

    const requiredRowCount = startRow + matrix.length;
    const requiredColCount = startCol + matrixWidth;

    if (isStructuredSheet(sheet)) {
      const timestamp = nowIso();
      this.applyWorkbookTransform((workbook) => {
        const targetSheet = getActiveSheet(workbook);
        if (!targetSheet) {
          return workbook;
        }

        ensureSheetSize(targetSheet, requiredRowCount, requiredColCount);

        const touchedRows = new Set<number>();
        for (let rowOffset = 0; rowOffset < matrix.length; rowOffset += 1) {
          const sourceRow = matrix[rowOffset];
          if (!Array.isArray(sourceRow)) {
            continue;
          }

          for (let colOffset = 0; colOffset < sourceRow.length; colOffset += 1) {
            const row = startRow + rowOffset;
            const col = startCol + colOffset;
            const key = toCellKey(row, col);
            const existing = targetSheet.cells[key] ?? null;
            const field = findStructuredFieldByColumn(targetSheet, col);
            const raw = field
              ? normalizeStructuredFieldInput(
                  field,
                  sourceRow[colOffset],
                  String(existing?.raw ?? ""),
                  {
                    workbook,
                    sheet: targetSheet,
                  },
                )
              : normalizeCellValue(sourceRow[colOffset]);

            if (raw === "") {
              delete targetSheet.cells[key];
            } else {
              targetSheet.cells[key] = {
                ...existing,
                raw,
                value: raw,
                error: null,
                version: null,
                updatedAt: timestamp,
              };
            }

            touchedRows.add(row);
          }
        }

        for (const row of touchedRows) {
          updateStructuredRowAfterEdit(targetSheet, row, timestamp);
        }

        sanitizeStructuredSheet(targetSheet, timestamp);

        return workbook;
      });
      return;
    }

    this.trackHistory(deepClone(this.workbook));
    this.redoStack = [];

    let nextWorkbook = deepClone(this.workbook);
    const targetSheet = getSheetById(nextWorkbook, sheet.id);
    if (targetSheet) {
      ensureSheetSize(targetSheet, requiredRowCount, requiredColCount);
    }
    let nextClock = this.clock;

    for (let rowOffset = 0; rowOffset < matrix.length; rowOffset += 1) {
      const row = matrix[rowOffset];
      if (!Array.isArray(row)) {
        continue;
      }

      for (let colOffset = 0; colOffset < row.length; colOffset += 1) {
        const value = row[colOffset];
        nextClock += 1;
        nextWorkbook = applyCommand(nextWorkbook, {
          type: "set_cell",
          sheetId: sheet.id,
          row: startRow + rowOffset,
          col: startCol + colOffset,
          raw: normalizeCellValue(value),
          version: {
            clock: nextClock,
            clientId: this.clientId,
          },
        });
      }
    }

    this.clock = nextClock;
    this.workbook = nextWorkbook;
    this.persistState();
    this.emitChange();
  }

  pasteMatrix(selectionRange, matrix) {
    if (!Array.isArray(matrix) || matrix.length === 0) {
      return;
    }

    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    const bounds = normalizeRangeBounds(selectionRange, sheet);
    if (!bounds) {
      return;
    }

    const sourceHeight = matrix.length;
    const sourceWidth = Math.max(...matrix.map((row) => row.length), 0);
    if (sourceHeight === 0 || sourceWidth === 0) {
      return;
    }

    const targetHeight = rangeHeight(bounds);
    const targetWidth = rangeWidth(bounds);
    const shouldTile =
      (targetHeight > sourceHeight || targetWidth > sourceWidth) &&
      targetHeight % sourceHeight === 0 &&
      targetWidth % sourceWidth === 0;

    const nextMatrix = shouldTile ? tileMatrix(matrix, targetHeight, targetWidth) : matrix;
    this.setRangeValues(bounds.startRow, bounds.startCol, nextMatrix);
  }

  fillRange(sourceRange, targetRange) {
    const sheet = getActiveSheet(this.workbook);
    if (!sheet) {
      return;
    }

    const sourceBounds = normalizeRangeBounds(sourceRange, sheet);
    const targetBounds = normalizeRangeBounds(targetRange, sheet);
    if (!sourceBounds || !targetBounds) {
      return;
    }

    const matrix = buildAutofillMatrix(sheet, sourceBounds, targetBounds);
    this.setRangeValues(targetBounds.startRow, targetBounds.startCol, matrix);
  }

  applyWorkbookCommand(
    command: UnknownRecord,
    { trackHistory = true }: { trackHistory?: boolean } = {},
  ) {
    const previousWorkbook = deepClone(this.workbook);
    command.timestamp = command.timestamp ?? nowIso();

    if (!isWorkbookCommand(command)) {
      throw new Error("Invalid workbook command payload");
    }

    this.workbook = normalizeWorkbook(applyCommand(this.workbook, command));

    if (trackHistory) {
      this.trackHistory(previousWorkbook);
      this.redoStack = [];
    }

    this.persistState();
    this.emitChange();
  }

  applyWorkbookTransform(
    transform: (workbook: WorkbookState) => WorkbookState,
    { trackHistory = true }: { trackHistory?: boolean } = {},
  ) {
    const previousWorkbook = deepClone(this.workbook);
    const draft = normalizeWorkbook(deepClone(this.workbook));
    const nextWorkbook = transform(draft) ?? draft;

    this.workbook = normalizeWorkbook(recalculateWorkbook(touchWorkbook(nextWorkbook)));

    if (trackHistory) {
      this.trackHistory(previousWorkbook);
      this.redoStack = [];
    }

    this.persistState();
    this.emitChange();
  }

  trackHistory(previousWorkbook: WorkbookState) {
    this.undoStack.push(previousWorkbook);
    if (this.undoStack.length > this.maxHistory) {
      this.undoStack.shift();
    }
  }

  async loadPersistedState() {
    if (!this.persistenceRepository) {
      return;
    }

    let saved = null;
    try {
      saved = await Promise.resolve(this.persistenceRepository.load());
    } catch (error) {
      // Do not fall back to an empty default and keep autosaving: the next persist would
      // overwrite the previously stored (good) workbook with the empty one. Disable
      // persistence for this session instead and surface the failure.
      console.error(
        "Could not load persisted workbook; persistence disabled for this session.",
        error,
      );
      this.persistenceDisabled = true;
      this.persistenceError =
        "Stored workbook could not be read. Changes will not be saved. Reloading may help.";
      return;
    }

    if (!saved?.workbook) {
      return;
    }

    try {
      this.workbook = normalizeWorkbook(recalculateWorkbook(saved.workbook));
      this.selection = saved.selection ?? this.selection;
      this.clock = saved.clock ?? 0;
    } catch (error) {
      // A structurally invalid persisted workbook must not prevent the app from booting
      // or being autosaved over. Keep the in-memory default and disable persistence.
      console.error(
        "Persisted workbook was invalid; starting from a fresh in-memory workbook.",
        error,
      );
      this.persistenceDisabled = true;
      this.persistenceError = "Stored workbook was invalid. Changes will not be saved to it.";
    }
  }

  persistState() {
    if (!this.persistenceRepository || this.persistenceDisabled) {
      return;
    }

    void Promise.resolve(
      this.persistenceRepository.save({
        workbook: this.workbook,
        selection: this.selection,
        clock: this.clock,
        updatedAt: nowIso(),
      }),
    ).catch((error) => {
      console.error("Could not persist workbook state.", error);
      if (!this.persistenceError) {
        this.persistenceError = "Changes could not be saved. Check browser storage quota.";
        this.emitChange();
      }
    });
  }

  emitChange() {
    this.emitter.emit("change", this.getState());
  }

  setClientName(name: string) {
    const nextName = String(name ?? "").trim() || "Anonymous";
    if (this.clientName === nextName) {
      return;
    }

    this.clientName = nextName;
    this.emitChange();
  }
}
