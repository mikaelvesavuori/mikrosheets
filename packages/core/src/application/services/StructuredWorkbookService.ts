import {
  columnLabelToIndex,
  columnIndexToLabel,
  deleteRowAt,
  getSheetById,
  recalculateWorkbook,
  remapFormulaReferencesInWorkbook,
  toA1,
  toCellKey,
} from "../../domain/index.js";
import type {
  StructuredWorkbookCommand,
  StructuredWorkbookSelection,
} from "../../interfaces/StructuredWorkbook.js";
import type {
  SheetState,
  StructuredFieldState,
  StructuredView,
  WorkbookState,
} from "../../interfaces/Workbook.js";
import { createId, deepClone, nowIso } from "../../shared/index.js";

type UnknownRecord = Record<string, unknown>;
type RecordMeta = {
  createdAt?: string;
  updatedAt?: string;
  [key: string]: unknown;
};

export type {
  StructuredFieldDescriptor,
  StructuredSheetMode,
  StructuredViewFilterPatch,
  StructuredViewSortDirection,
  StructuredWorkbookCommand,
  StructuredWorkbookSelection,
} from "../../interfaces/StructuredWorkbook.js";

const STRUCTURED_COMMAND_TYPES = new Set<StructuredWorkbookCommand["type"]>([
  "convert_sheet_mode",
  "add_structured_view",
  "set_active_structured_view",
  "toggle_structured_field_hidden",
  "move_structured_field_in_view",
  "rename_structured_view",
  "set_structured_view_sort",
  "set_structured_view_group",
  "add_structured_view_filter",
  "update_structured_view_filter",
  "remove_structured_view_filter",
  "set_structured_primary_field",
  "save_structured_field",
  "add_structured_record",
  "upsert_structured_record",
  "delete_structured_record",
]);

const STRUCTURED_FIELD_TYPES = new Set([
  "text",
  "long_text",
  "number",
  "currency",
  "percent",
  "rating",
  "duration",
  "phone",
  "checkbox",
  "select",
  "multi_select",
  "date",
  "url",
  "email",
  "image",
  "link",
  "lookup",
  "grid_ref",
  "grid_lookup",
  "formula",
  "auto_number",
  "created_time",
  "updated_time",
]);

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
const EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

function normalizeSelection(
  selection: Partial<StructuredWorkbookSelection>,
  sheet: SheetState,
): StructuredWorkbookSelection {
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

function recalculateWorkbookInPlace(workbook: WorkbookState): void {
  // Recalculate the whole workbook in place: single-sheet recalculation breaks
  // cross-sheet references with bogus #REF! errors.
  const recalculated = recalculateWorkbook(workbook);
  workbook.sheets = recalculated.sheets;
}

function getCellRawValueFromSheet(sheet: SheetState, row: number, col: number) {
  const raw = sheet.cells[toCellKey(row, col)]?.raw;
  return raw == null ? "" : String(raw);
}

export function isStructuredSheet(sheet: SheetState | null | undefined) {
  return sheet?.mode === "structured" && !!sheet.structured;
}

function normalizeFieldType(type: unknown) {
  return STRUCTURED_FIELD_TYPES.has(String(type)) ? String(type) : "text";
}

function doesFieldTypeUseChoices(type: unknown) {
  return type === "select" || type === "multi_select";
}

function uniqueValues(values: string[]) {
  return Array.from(new Set(values.filter(Boolean)));
}

function parseStructuredUrl(value: unknown, { allowDataImage = false } = {}) {
  const text = String(value ?? "").trim();
  if (!text) {
    return "";
  }

  if (allowDataImage && text.startsWith("data:image/")) {
    return text;
  }

  try {
    const parsed = new URL(text);
    if (!["http:", "https:"].includes(parsed.protocol)) {
      return "";
    }
    return parsed.toString();
  } catch {
    return "";
  }
}

function parseStructuredMultiSelectValues(value: unknown, options: string[] = []) {
  let values: unknown[] = [];

  if (Array.isArray(value)) {
    values = value;
  } else {
    const text = String(value ?? "").trim();
    if (!text) {
      return [];
    }

    if (text.startsWith("[") && text.endsWith("]")) {
      try {
        const parsed = JSON.parse(text);
        if (Array.isArray(parsed)) {
          values = parsed;
        }
      } catch {
        values = [];
      }
    }

    if (values.length === 0) {
      values = text.split(",");
    }
  }

  const normalized = uniqueValues(values.map((entry) => String(entry ?? "").trim()));
  if (!Array.isArray(options) || options.length === 0) {
    return normalized;
  }

  const allowed = new Set(options);
  return normalized.filter((entry) => allowed.has(entry));
}

function serializeStructuredMultiSelectValues(values: unknown[]) {
  return uniqueValues(values.map((entry) => String(entry ?? "").trim())).join(", ");
}

function parseStructuredNumber(value: unknown, previousValue = "") {
  const text = String(value ?? "").trim();
  if (!text) {
    return "";
  }

  const numericValue = Number(text.replace(/[%,$\s]/g, ""));
  return Number.isFinite(numericValue) ? String(numericValue) : String(previousValue ?? "");
}

function parseStructuredDuration(value: unknown, previousValue = "") {
  const text = String(value ?? "")
    .trim()
    .toLowerCase();
  if (!text) {
    return "";
  }

  const numeric = Number(text);
  if (Number.isFinite(numeric)) {
    return String(Math.max(0, Math.round(numeric)));
  }

  const hours = text.match(/(\d+(?:\.\d+)?)\s*h/);
  const minutes = text.match(/(\d+(?:\.\d+)?)\s*m/);
  const totalMinutes = (hours ? Number(hours[1]) * 60 : 0) + (minutes ? Number(minutes[1]) : 0);

  return totalMinutes > 0 ? String(Math.round(totalMinutes)) : String(previousValue ?? "");
}

function formatStructuredCurrency(value: unknown) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) {
    return String(value ?? "");
  }

  return new Intl.NumberFormat(undefined, {
    style: "currency",
    currency: "USD",
    maximumFractionDigits: 2,
  }).format(numeric);
}

function formatStructuredPercent(value: unknown) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) {
    return String(value ?? "");
  }

  return `${new Intl.NumberFormat(undefined, { maximumFractionDigits: 2 }).format(numeric)}%`;
}

function formatStructuredDuration(value: unknown) {
  const minutes = Number(value);
  if (!Number.isFinite(minutes)) {
    return String(value ?? "");
  }

  const wholeMinutes = Math.max(0, Math.round(minutes));
  const hours = Math.floor(wholeMinutes / 60);
  const remainingMinutes = wholeMinutes % 60;
  if (hours === 0) {
    return `${remainingMinutes}m`;
  }
  if (remainingMinutes === 0) {
    return `${hours}h`;
  }
  return `${hours}h ${remainingMinutes}m`;
}

function isGridSheet(sheet: SheetState | null | undefined) {
  return !!sheet && !isStructuredSheet(sheet);
}

function parseGridReference(
  value: unknown,
  workbook: WorkbookState | null | undefined,
  fallbackSheetId: string | null | undefined,
) {
  if (!workbook) {
    return null;
  }

  if (typeof value === "string") {
    const text = value.trim();
    if (!text) {
      return null;
    }

    if (text.startsWith("{") && text.endsWith("}")) {
      try {
        const parsed = JSON.parse(text);
        const sheetId = String(parsed.sheetId ?? fallbackSheetId ?? "");
        const row = Number(parsed.row);
        const col = Number(parsed.col ?? 0);
        const sheet = getSheetById(workbook, sheetId);
        if (isGridSheet(sheet) && Number.isInteger(row) && Number.isInteger(col)) {
          return {
            sheetId,
            row: Math.max(0, Math.min(row, sheet.rowCount - 1)),
            col: Math.max(0, Math.min(col, sheet.colCount - 1)),
          };
        }
      } catch {
        return null;
      }
    }

    const match = /^(.+?)[!-]([A-Za-z]+)([1-9][0-9]*)(?:\s*(?::|·)\s*.*)?$/.exec(text);
    if (match) {
      const sheetName = match[1].trim();
      const sheet =
        workbook.sheets.find(
          (entry) => entry.id === sheetName || entry.name.toLowerCase() === sheetName.toLowerCase(),
        ) ?? null;
      const col = columnLabelToIndex(match[2].toUpperCase());
      const row = Number.parseInt(match[3], 10) - 1;
      if (isGridSheet(sheet) && Number.isInteger(row) && Number.isInteger(col)) {
        return {
          sheetId: sheet.id,
          row: Math.max(0, Math.min(row, sheet.rowCount - 1)),
          col: Math.max(0, Math.min(col, sheet.colCount - 1)),
        };
      }
    }

    const cellOnlyMatch = /^([A-Za-z]+)([1-9][0-9]*)(?:\s*(?::|·)\s*.*)?$/.exec(text);
    if (cellOnlyMatch && fallbackSheetId) {
      const sheet = getSheetById(workbook, fallbackSheetId);
      const col = columnLabelToIndex(cellOnlyMatch[1].toUpperCase());
      const row = Number.parseInt(cellOnlyMatch[2], 10) - 1;
      if (isGridSheet(sheet) && Number.isInteger(row) && Number.isInteger(col)) {
        return {
          sheetId: sheet.id,
          row: Math.max(0, Math.min(row, sheet.rowCount - 1)),
          col: Math.max(0, Math.min(col, sheet.colCount - 1)),
        };
      }
    }
  }

  return null;
}

function serializeGridReference(reference: { sheetId: string; row: number; col: number }) {
  return JSON.stringify(reference);
}

function getGridReferenceAddress(workbook: WorkbookState | null | undefined, raw: unknown) {
  const reference = parseGridReference(raw, workbook, null);
  if (!reference || !workbook) {
    return "";
  }

  const sheet = getSheetById(workbook, reference.sheetId);
  if (!isGridSheet(sheet)) {
    return "";
  }

  return `${sheet.name}!${toA1(reference.row, reference.col)}`;
}

function getGridReferenceCellValue(workbook: WorkbookState | null | undefined, raw: unknown) {
  const reference = parseGridReference(raw, workbook, null);
  if (!reference || !workbook) {
    return "";
  }

  const sheet = getSheetById(workbook, reference.sheetId);
  if (!isGridSheet(sheet)) {
    return "";
  }

  const cell = sheet.cells[toCellKey(reference.row, reference.col)] ?? null;
  return cell?.value ?? cell?.raw ?? "";
}

function getGridLookupValueFromWorkbook(
  workbook: WorkbookState | null | undefined,
  sheet: SheetState,
  row: number,
  field: StructuredFieldState,
) {
  const sourceField = findStructuredFieldById(sheet, field.lookupFieldId);
  if (!sourceField || sourceField.type !== "grid_ref") {
    return "";
  }

  const rawReference = getCellRawValueFromSheet(sheet, row, sourceField.col);
  const reference = parseGridReference(rawReference, workbook, sourceField.relatedSheetId);
  if (!reference || !workbook) {
    return "";
  }

  const targetSheet = getSheetById(workbook, reference.sheetId);
  if (!isGridSheet(targetSheet)) {
    return "";
  }

  const lookupCol = Number.parseInt(String(field.lookupTargetFieldId ?? reference.col), 10);
  const col = Number.isInteger(lookupCol)
    ? Math.max(0, Math.min(lookupCol, targetSheet.colCount - 1))
    : reference.col;
  const cell = targetSheet.cells[toCellKey(reference.row, col)] ?? null;
  return cell?.value ?? cell?.raw ?? "";
}

function getStructuredFields(sheet: SheetState | null | undefined) {
  if (!isStructuredSheet(sheet)) {
    return [];
  }

  return [...(sheet.structured.fields ?? [])].sort((left, right) => left.col - right.col);
}

export function createStructuredField(col: number, name = ""): StructuredFieldState {
  return {
    id: createId("field"),
    col,
    name: String(name ?? "").trim() || columnIndexToLabel(col),
    type: "text",
    options: [],
    relatedSheetId: null,
    lookupFieldId: null,
    lookupTargetFieldId: null,
  };
}

function createStructuredView(fields: Array<{ id: string }>, name = ""): StructuredView {
  const fieldIds = fields.map((field) => field.id);
  return {
    id: createId("view"),
    name: String(name ?? "").trim() || "Main view",
    filters: [],
    sort: null,
    hiddenFieldIds: [],
    fieldOrder: [...fieldIds],
    groupFieldId: null,
  };
}

function sanitizeStructuredView(
  view: Record<string, unknown>,
  fields: Array<{ id: string }>,
): StructuredView {
  const fieldIds = fields.map((field) => field.id);
  const validFieldIds = new Set(fieldIds);
  const order: string[] = [];

  for (const fieldId of (view.fieldOrder as string[] | undefined) ?? []) {
    if (validFieldIds.has(fieldId) && !order.includes(fieldId)) {
      order.push(fieldId);
    }
  }

  for (const fieldId of fieldIds) {
    if (!order.includes(fieldId)) {
      order.push(fieldId);
    }
  }

  const filters = ((view.filters as Array<Record<string, unknown>> | undefined) ?? [])
    .map((filter) => {
      if (!validFieldIds.has(String(filter.fieldId ?? ""))) {
        return null;
      }

      const operator = CONDITIONAL_FORMAT_OPERATORS.has(String(filter.operator))
        ? String(filter.operator)
        : "contains";
      const value = CONDITIONAL_FORMAT_EMPTY_OPERATORS.has(operator)
        ? ""
        : String(filter.value ?? filter.query ?? "").trim();
      if (!CONDITIONAL_FORMAT_EMPTY_OPERATORS.has(operator) && !value) {
        return null;
      }

      return {
        id: String(filter.id ?? createId("vf")),
        fieldId: String(filter.fieldId),
        operator,
        value,
      };
    })
    .filter((filter) => filter != null) as StructuredView["filters"];

  const sort: StructuredView["sort"] =
    validFieldIds.has(
      String((view.sort as { fieldId?: string } | null | undefined)?.fieldId ?? ""),
    ) && (view.sort as { direction?: unknown } | null | undefined)?.direction
      ? {
          fieldId: String((view.sort as { fieldId: string }).fieldId),
          direction: (view.sort as { direction?: string }).direction === "desc" ? "desc" : "asc",
        }
      : null;

  return {
    id: String(view.id ?? createId("view")),
    name: String(view.name ?? "").trim() || "View",
    hiddenFieldIds: uniqueValues(
      ((view.hiddenFieldIds as string[] | undefined) ?? []).filter((fieldId) =>
        validFieldIds.has(fieldId),
      ) as string[],
    ),
    fieldOrder: order,
    filters,
    sort,
    groupFieldId: validFieldIds.has(String(view.groupFieldId ?? ""))
      ? String(view.groupFieldId)
      : null,
  };
}

function findStructuredViewById(sheet: SheetState | null | undefined, viewId: string | null) {
  if (!isStructuredSheet(sheet) || !viewId) {
    return null;
  }

  return sheet.structured.views.find((view) => view.id === viewId) ?? null;
}

export function sanitizeStructuredSheet(
  sheet: SheetState | null | undefined,
  timestamp = nowIso(),
) {
  if (!isStructuredSheet(sheet)) {
    return;
  }

  const fields = getStructuredFields(sheet).map((field, index) => {
    // Coerced to a finite integer in [0, colCount): field.col is interpolated into
    // HTML attributes, and an imported workbook could inject markup through it.
    const parsedCol = Number(field.col);
    const fallbackCol = Math.min(Math.max(index, 0), Math.max(0, sheet.colCount - 1));
    const col =
      Number.isInteger(parsedCol) && parsedCol >= 0
        ? Math.min(parsedCol, Math.max(0, sheet.colCount - 1))
        : fallbackCol;

    return {
      ...field,
      col,
      type: normalizeFieldType(field.type),
      options: Array.isArray(field.options)
        ? uniqueValues(field.options.map((option) => String(option)))
        : [],
      relatedSheetId: field.relatedSheetId ?? null,
      lookupFieldId: field.lookupFieldId ?? null,
      lookupTargetFieldId: field.lookupTargetFieldId ?? null,
    };
  });

  if (fields.length === 0) {
    for (let col = 0; col < sheet.colCount; col += 1) {
      fields.push(createStructuredField(col));
    }
  }

  const recordIdsByRow: Record<string, string> = {};
  const recordMetaById: Record<string, RecordMeta> = {};

  for (const [rowText, recordId] of Object.entries(sheet.structured.recordIdsByRow ?? {}) as Array<
    [string, string]
  >) {
    const row = Number.parseInt(rowText, 10);
    if (!Number.isInteger(row) || row < 0 || row >= sheet.rowCount || !recordId) {
      continue;
    }

    recordIdsByRow[row] = recordId;
    const currentMeta = (sheet.structured.recordMetaById?.[recordId] ?? {}) as RecordMeta;
    recordMetaById[recordId] = {
      createdAt: currentMeta.createdAt ?? timestamp,
      updatedAt: currentMeta.updatedAt ?? currentMeta.createdAt ?? timestamp,
    };
  }

  const views: StructuredView[] = (sheet.structured.views ?? []).map((view) =>
    sanitizeStructuredView(view as Record<string, unknown>, fields),
  );

  if (views.length === 0) {
    views.push(createStructuredView(fields, "Main view"));
  }

  const activeViewId = views.some((view) => view.id === sheet.structured.activeViewId)
    ? sheet.structured.activeViewId
    : String(views[0].id);
  const primaryFieldId = fields.some((field) => field.id === sheet.structured.primaryFieldId)
    ? sheet.structured.primaryFieldId
    : (fields[0]?.id ?? null);

  sheet.structured = {
    fields,
    recordIdsByRow,
    recordMetaById,
    views,
    activeViewId,
    primaryFieldId,
  };
}

export function findStructuredFieldById(sheet: SheetState | null | undefined, fieldId: string) {
  return getStructuredFields(sheet).find((field) => field.id === fieldId) ?? null;
}

export function findStructuredFieldByColumn(sheet: SheetState | null | undefined, col: number) {
  return getStructuredFields(sheet).find((field) => field.col === col) ?? null;
}

export function getPrimaryStructuredField(sheet: SheetState | null | undefined) {
  if (!isStructuredSheet(sheet)) {
    return null;
  }

  sanitizeStructuredSheet(sheet);
  return (
    findStructuredFieldById(sheet, sheet.structured.primaryFieldId ?? "") ??
    getStructuredFields(sheet)[0] ??
    null
  );
}

function getStructuredRecordRowById(sheet: SheetState | null | undefined, recordId: string) {
  if (!isStructuredSheet(sheet) || !recordId) {
    return null;
  }

  for (const [rowText, currentRecordId] of Object.entries(sheet.structured.recordIdsByRow ?? {})) {
    if (currentRecordId === recordId) {
      const row = Number.parseInt(rowText, 10);
      return Number.isInteger(row) ? row : null;
    }
  }

  return null;
}

export function getStructuredFieldRawValueFromWorkbook(
  workbook: WorkbookState | null | undefined,
  sheet: SheetState | null | undefined,
  row: number,
  fieldId: string,
  trail = new Set<string>(),
) {
  if (!isStructuredSheet(sheet)) {
    return "";
  }

  const field = findStructuredFieldById(sheet, fieldId);
  if (!field) {
    return "";
  }

  const trailKey = `${sheet.id}:${row}:${field.id}`;
  if (trail.has(trailKey)) {
    return "";
  }

  const nextTrail = new Set(trail);
  nextTrail.add(trailKey);
  const recordId = getStructuredRecordId(sheet, row);
  const recordMeta = recordId ? sheet.structured.recordMetaById?.[recordId] : null;

  if (field.type === "created_time") {
    return recordMeta?.createdAt ?? "";
  }

  if (field.type === "updated_time") {
    return recordMeta?.updatedAt ?? "";
  }

  if (field.type === "auto_number") {
    return String(row + 1);
  }

  if (field.type === "lookup") {
    const linkField = findStructuredFieldById(sheet, field.lookupFieldId);
    if (!linkField?.relatedSheetId || !field.lookupTargetFieldId) {
      return "";
    }

    const linkedSheet = workbook ? getSheetById(workbook, linkField.relatedSheetId) : null;
    if (!isStructuredSheet(linkedSheet)) {
      return "";
    }

    const linkedRecordId = getCellRawValueFromSheet(sheet, row, linkField.col);
    const linkedRow = getStructuredRecordRowById(linkedSheet, linkedRecordId);
    if (!Number.isInteger(linkedRow)) {
      return "";
    }

    return getStructuredFieldRawValueFromWorkbook(
      workbook,
      linkedSheet,
      linkedRow,
      field.lookupTargetFieldId,
      nextTrail,
    );
  }

  if (field.type === "grid_lookup") {
    return getGridLookupValueFromWorkbook(workbook, sheet, row, field);
  }

  return getCellRawValueFromSheet(sheet, row, field.col);
}

export function getStructuredFieldDisplayValueFromWorkbook(
  workbook: WorkbookState | null | undefined,
  sheet: SheetState | null | undefined,
  row: number,
  fieldId: string,
  trail = new Set<string>(),
) {
  if (!isStructuredSheet(sheet)) {
    return "";
  }

  const field = findStructuredFieldById(sheet, fieldId);
  if (!field) {
    return "";
  }

  const trailKey = `${sheet.id}:${row}:${field.id}:display`;
  if (trail.has(trailKey)) {
    return "";
  }

  const nextTrail = new Set(trail);
  nextTrail.add(trailKey);
  const raw = getStructuredFieldRawValueFromWorkbook(workbook, sheet, row, fieldId, nextTrail);
  if (!raw) {
    return "";
  }

  if (field.type === "checkbox") {
    return raw === "TRUE" ? "Yes" : "No";
  }

  if (field.type === "multi_select") {
    return serializeStructuredMultiSelectValues(parseStructuredMultiSelectValues(raw));
  }

  if (field.type === "link") {
    const linkedSheet = workbook ? getSheetById(workbook, field.relatedSheetId) : null;
    if (!isStructuredSheet(linkedSheet)) {
      return "";
    }

    const linkedRow = getStructuredRecordRowById(linkedSheet, String(raw));
    if (!Number.isInteger(linkedRow)) {
      return "";
    }

    const primaryField = getPrimaryStructuredField(linkedSheet);
    if (!primaryField) {
      return `Record ${linkedRow + 1}`;
    }

    return (
      getStructuredFieldDisplayValueFromWorkbook(
        workbook,
        linkedSheet,
        linkedRow,
        primaryField.id,
        nextTrail,
      ) ||
      getStructuredFieldRawValueFromWorkbook(
        workbook,
        linkedSheet,
        linkedRow,
        primaryField.id,
        nextTrail,
      ) ||
      `Record ${linkedRow + 1}`
    );
  }

  if (field.type === "grid_ref") {
    return String(
      getGridReferenceCellValue(workbook, raw) || getGridReferenceAddress(workbook, raw),
    );
  }

  if (field.type === "lookup") {
    const linkField = findStructuredFieldById(sheet, field.lookupFieldId);
    const linkedSheet = linkField?.relatedSheetId
      ? getSheetById(workbook, linkField.relatedSheetId)
      : null;
    const linkedRecordId = linkField ? getCellRawValueFromSheet(sheet, row, linkField.col) : "";
    const linkedRow = linkedSheet ? getStructuredRecordRowById(linkedSheet, linkedRecordId) : null;
    if (
      !isStructuredSheet(linkedSheet) ||
      !Number.isInteger(linkedRow) ||
      !field.lookupTargetFieldId
    ) {
      return "";
    }

    return getStructuredFieldDisplayValueFromWorkbook(
      workbook,
      linkedSheet,
      linkedRow,
      field.lookupTargetFieldId,
      nextTrail,
    );
  }

  if (field.type === "grid_lookup") {
    return String(raw ?? "");
  }

  if (field.type === "currency") {
    return formatStructuredCurrency(raw);
  }

  if (field.type === "percent") {
    return formatStructuredPercent(raw);
  }

  if (field.type === "rating") {
    return raw ? `${raw}/5` : "";
  }

  if (field.type === "duration") {
    return formatStructuredDuration(raw);
  }

  if (field.type === "phone") {
    return String(raw);
  }

  const cell = sheet.cells[toCellKey(row, field.col)] ?? null;
  if (cell?.error) {
    return cell.error;
  }

  if (cell?.value != null && field.type !== "created_time" && field.type !== "updated_time") {
    return String(cell.value);
  }

  return String(raw);
}

function findRecordIdByPrimaryLabel(
  workbook: WorkbookState | null | undefined,
  sheet: SheetState | null | undefined,
  label: string,
) {
  if (!isStructuredSheet(sheet) || !label) {
    return null;
  }

  const primaryField = getPrimaryStructuredField(sheet);
  if (!primaryField) {
    return null;
  }

  const normalizedLabel = String(label).trim().toLowerCase();
  for (const [rowText, recordId] of Object.entries(sheet.structured.recordIdsByRow ?? {})) {
    const row = Number.parseInt(rowText, 10);
    if (!Number.isInteger(row)) {
      continue;
    }

    const display = getStructuredFieldDisplayValueFromWorkbook(
      workbook,
      sheet,
      row,
      primaryField.id,
    );
    if (display.trim().toLowerCase() === normalizedLabel) {
      return recordId;
    }
  }

  return null;
}

export function getStructuredRecordId(sheet: SheetState | null | undefined, row: number) {
  if (!isStructuredSheet(sheet)) {
    return null;
  }

  return sheet.structured.recordIdsByRow?.[row] ?? null;
}

function rowHasContent(sheet: SheetState, row: number) {
  for (const [key, cell] of Object.entries(sheet.cells ?? {}) as Array<
    [string, { raw?: unknown } | undefined]
  >) {
    const [rowText] = key.split(":");
    if (Number.parseInt(rowText, 10) !== row) {
      continue;
    }

    if (String(cell?.raw ?? "").trim() !== "") {
      return true;
    }
  }

  return false;
}

function ensureStructuredRecord(sheet: SheetState, row: number, timestamp = nowIso()) {
  if (!isStructuredSheet(sheet)) {
    return null;
  }

  const existingRecordId = getStructuredRecordId(sheet, row);
  if (existingRecordId) {
    const currentMeta = sheet.structured.recordMetaById?.[existingRecordId] ?? {};
    sheet.structured.recordMetaById[existingRecordId] = {
      createdAt: currentMeta.createdAt ?? timestamp,
      updatedAt: timestamp,
    };
    return existingRecordId;
  }

  const recordId = createId("record");
  sheet.structured.recordIdsByRow[row] = recordId;
  sheet.structured.recordMetaById[recordId] = {
    createdAt: timestamp,
    updatedAt: timestamp,
  };
  return recordId;
}

export function updateStructuredRowAfterEdit(sheet: SheetState, row: number, timestamp = nowIso()) {
  if (!isStructuredSheet(sheet)) {
    return;
  }

  if (rowHasContent(sheet, row)) {
    ensureStructuredRecord(sheet, row, timestamp);
    return;
  }

  const recordId = getStructuredRecordId(sheet, row);
  if (!recordId) {
    return;
  }

  const currentMeta = sheet.structured.recordMetaById?.[recordId] ?? {};
  sheet.structured.recordMetaById[recordId] = {
    createdAt: currentMeta.createdAt ?? timestamp,
    updatedAt: timestamp,
  };
}

export function rebaseStructuredViewFieldOrder(sheet: SheetState) {
  if (!isStructuredSheet(sheet)) {
    return;
  }

  const orderedFieldIds = getStructuredFields(sheet).map((field) => field.id);

  for (const view of sheet.structured.views ?? []) {
    view.fieldOrder = [...orderedFieldIds];
  }
}

export function convertSheetToStructured(sheet: SheetState) {
  if (isStructuredSheet(sheet)) {
    return;
  }

  const fields: Array<ReturnType<typeof createStructuredField>> = [];
  for (let col = 0; col < sheet.colCount; col += 1) {
    const headerValue = sheet.cells[toCellKey(0, col)]?.raw ?? "";
    fields.push(createStructuredField(col, String(headerValue)));
  }

  if (sheet.rowCount > 1) {
    deleteRowAt(sheet, 0);
    sheet.rowCount -= 1;
  } else {
    for (let col = 0; col < sheet.colCount; col += 1) {
      delete sheet.cells[toCellKey(0, col)];
      delete sheet.comments[toCellKey(0, col)];
    }
  }

  const timestamp = nowIso();
  const recordIdsByRow: Record<string, string> = {};
  const recordMetaById: Record<string, RecordMeta> = {};

  for (let row = 0; row < sheet.rowCount; row += 1) {
    if (!rowHasContent(sheet, row)) {
      continue;
    }

    const recordId = createId("record");
    recordIdsByRow[row] = recordId;
    recordMetaById[recordId] = {
      createdAt: timestamp,
      updatedAt: timestamp,
    };
  }

  const mainView = createStructuredView(fields, "Main view");

  sheet.mode = "structured";
  sheet.structured = {
    fields,
    recordIdsByRow,
    recordMetaById,
    views: [mainView],
    activeViewId: mainView.id,
  };

  sanitizeStructuredSheet(sheet, timestamp);
}

function convertStructuredSheetToFreeform(sheet: SheetState) {
  if (!isStructuredSheet(sheet)) {
    return;
  }

  const fields = getStructuredFields(sheet);
  sheet.columnLabels = {};

  for (let col = 0; col < sheet.colCount; col += 1) {
    const field = fields.find((entry) => entry.col === col);
    const name = field?.name?.trim() ?? "";
    const defaultLabel = columnIndexToLabel(col);
    if (name && name !== defaultLabel) {
      sheet.columnLabels[col] = name;
    }
  }

  sheet.mode = "freeform";
  sheet.structured = null;
}

function getNextStructuredRecordRow(sheet: SheetState) {
  const rows = Object.keys(sheet.structured?.recordIdsByRow ?? {})
    .map((rowText) => Number.parseInt(rowText, 10))
    .filter(Number.isInteger);

  if (rows.length === 0) {
    return 0;
  }

  return Math.max(...rows) + 1;
}

export function normalizeStructuredFieldInput(
  field: Record<string, unknown>,
  value: unknown,
  previousValue = "",
  context: { workbook?: WorkbookState | null; sheet?: SheetState | null } | null = null,
) {
  const nextValue = value ?? "";

  if (
    field.type === "created_time" ||
    field.type === "updated_time" ||
    field.type === "auto_number"
  ) {
    return "";
  }

  if (field.type === "lookup" || field.type === "grid_lookup") {
    return "";
  }

  if (field.type === "checkbox") {
    if (nextValue === true || nextValue === "true" || nextValue === "TRUE" || nextValue === "1") {
      return "TRUE";
    }
    return "FALSE";
  }

  if (field.type === "number" || field.type === "currency" || field.type === "percent") {
    return parseStructuredNumber(nextValue, previousValue);
  }

  if (field.type === "rating") {
    const text = String(nextValue).trim();
    if (!text) {
      return "";
    }
    const rating = Math.max(0, Math.min(5, Math.round(Number(text))));
    return Number.isFinite(rating) ? String(rating) : String(previousValue ?? "");
  }

  if (field.type === "duration") {
    return parseStructuredDuration(nextValue, previousValue);
  }

  if (field.type === "phone") {
    return String(nextValue ?? "").trim();
  }

  if (field.type === "date") {
    const text = String(nextValue).trim();
    if (!text) {
      return "";
    }

    if (/^\d{4}-\d{2}-\d{2}$/.test(text)) {
      return text;
    }

    const parsed = new Date(text);
    if (Number.isNaN(parsed.getTime())) {
      return String(previousValue ?? "");
    }

    return parsed.toISOString().slice(0, 10);
  }

  if (field.type === "email") {
    const text = String(nextValue).trim();
    if (!text) {
      return "";
    }

    return EMAIL_PATTERN.test(text) ? text : String(previousValue ?? "");
  }

  if (field.type === "url") {
    const normalized = parseStructuredUrl(nextValue);
    return normalized || String(previousValue ?? "");
  }

  if (field.type === "image") {
    const normalized = parseStructuredUrl(nextValue, { allowDataImage: true });
    return normalized || String(previousValue ?? "");
  }

  if (field.type === "link") {
    const text = String(nextValue).trim();
    if (!text) {
      return "";
    }

    const linkedSheet = context?.workbook
      ? getSheetById(context.workbook, String(field.relatedSheetId ?? ""))
      : null;
    if (!isStructuredSheet(linkedSheet)) {
      return String(previousValue ?? "");
    }

    if (getStructuredRecordRowById(linkedSheet, text) != null) {
      return text;
    }

    return (
      findRecordIdByPrimaryLabel(context?.workbook, linkedSheet, text) ||
      String(previousValue ?? "")
    );
  }

  if (field.type === "grid_ref") {
    const reference = parseGridReference(
      nextValue,
      context?.workbook,
      String(field.relatedSheetId ?? ""),
    );
    return reference ? serializeGridReference(reference) : String(previousValue ?? "");
  }

  if (field.type === "select") {
    const text = String(nextValue).trim();
    if (!text) {
      return "";
    }

    return ((field.options as string[] | undefined) ?? []).includes(text)
      ? text
      : String(previousValue ?? "");
  }

  if (field.type === "multi_select") {
    const normalized = serializeStructuredMultiSelectValues(
      parseStructuredMultiSelectValues(nextValue, (field.options as string[] | undefined) ?? []),
    );
    if (normalized) {
      return normalized;
    }

    const hasSubmittedValue = Array.isArray(nextValue)
      ? nextValue.length > 0
      : String(nextValue ?? "").trim() !== "";

    if (!hasSubmittedValue) {
      return "";
    }

    return serializeStructuredMultiSelectValues(
      parseStructuredMultiSelectValues(
        previousValue,
        (field.options as string[] | undefined) ?? [],
      ),
    );
  }

  if (field.type === "formula") {
    const text = String(nextValue ?? "");
    if (!text.startsWith("=") && text.trim() !== "") {
      return `=${text}`;
    }
    return text;
  }

  return String(nextValue ?? "");
}

export class StructuredWorkbookService {
  canApplyCommand(command: UnknownRecord): command is StructuredWorkbookCommand {
    return (
      typeof command?.type === "string" &&
      STRUCTURED_COMMAND_TYPES.has(command.type as StructuredWorkbookCommand["type"])
    );
  }

  applyCommandToWorkbook(
    workbook: WorkbookState,
    command: StructuredWorkbookCommand,
    selection: Partial<StructuredWorkbookSelection> = {
      row: 0,
      col: 0,
      rowEnd: 0,
      colEnd: 0,
      sheetId: workbook.activeSheetId,
    },
  ): StructuredWorkbookSelection | null {
    switch (command.type) {
      case "convert_sheet_mode": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        if (!targetSheet) {
          return null;
        }

        if (command.mode === "structured") {
          if (isStructuredSheet(targetSheet)) {
            return normalizeSelection(selection, targetSheet);
          }
          convertSheetToStructured(targetSheet);
        } else {
          if (!isStructuredSheet(targetSheet)) {
            return normalizeSelection(selection, targetSheet);
          }
          convertStructuredSheetToFreeform(targetSheet);
        }

        recalculateWorkbookInPlace(workbook);
        return normalizeSelection(selection, getSheetById(workbook, targetSheet.id) as SheetState);
      }

      case "add_structured_view": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        if (!isStructuredSheet(targetSheet)) {
          return null;
        }

        const fields = getStructuredFields(targetSheet);
        const sourceView = findStructuredViewById(targetSheet, command.copyFromViewId ?? null);
        const baseName =
          String(command.name ?? "").trim() || `View ${targetSheet.structured.views.length + 1}`;
        const nextView = sourceView
          ? {
              ...deepClone(sourceView),
              id: command.viewId,
              name: baseName,
            }
          : {
              ...createStructuredView(fields, baseName),
              id: command.viewId,
            };

        targetSheet.structured.views.push(sanitizeStructuredView(nextView, fields));
        targetSheet.structured.activeViewId = command.viewId;
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "set_active_structured_view": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        if (
          !isStructuredSheet(targetSheet) ||
          !findStructuredViewById(targetSheet, command.viewId)
        ) {
          return null;
        }

        targetSheet.structured.activeViewId = command.viewId;
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "toggle_structured_field_hidden": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const targetField = findStructuredFieldById(targetSheet, command.fieldId);
        const view = findStructuredViewById(targetSheet, command.viewId);
        if (!isStructuredSheet(targetSheet) || !targetField || !view) {
          return null;
        }

        const hidden = new Set(view.hiddenFieldIds ?? []);
        if (hidden.has(targetField.id)) {
          hidden.delete(targetField.id);
        } else {
          hidden.add(targetField.id);
        }

        view.hiddenFieldIds = [...hidden];
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "move_structured_field_in_view": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const view = findStructuredViewById(targetSheet, command.viewId);
        if (!isStructuredSheet(targetSheet) || !view || !Number.isInteger(command.delta)) {
          return null;
        }

        const order = [...(view.fieldOrder ?? [])];
        const fromIndex = order.indexOf(command.fieldId);
        if (fromIndex === -1) {
          return null;
        }

        const toIndex = Math.max(0, Math.min(order.length - 1, fromIndex + command.delta));
        if (toIndex === fromIndex) {
          return null;
        }

        const [movedFieldId] = order.splice(fromIndex, 1);
        order.splice(toIndex, 0, movedFieldId);
        view.fieldOrder = order;
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "rename_structured_view": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const view = findStructuredViewById(targetSheet, command.viewId);
        if (!isStructuredSheet(targetSheet) || !view) {
          return null;
        }

        view.name = String(command.name ?? "").trim() || view.name;
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "set_structured_view_sort": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const view = findStructuredViewById(targetSheet, command.viewId);
        if (!isStructuredSheet(targetSheet) || !view) {
          return null;
        }

        if (command.fieldId && findStructuredFieldById(targetSheet, command.fieldId)) {
          view.sort = {
            fieldId: command.fieldId,
            direction: command.direction === "desc" ? "desc" : "asc",
          };
        } else {
          view.sort = null;
        }

        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "set_structured_view_group": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const view = findStructuredViewById(targetSheet, command.viewId);
        if (!isStructuredSheet(targetSheet) || !view) {
          return null;
        }

        view.groupFieldId =
          command.fieldId && findStructuredFieldById(targetSheet, command.fieldId)
            ? command.fieldId
            : null;
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "add_structured_view_filter": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const view = findStructuredViewById(targetSheet, command.viewId);
        if (
          !isStructuredSheet(targetSheet) ||
          !view ||
          !findStructuredFieldById(targetSheet, command.fieldId)
        ) {
          return null;
        }

        view.filters = [
          ...(view.filters ?? []),
          {
            id: command.filterId,
            fieldId: command.fieldId,
            operator: command.operator,
            value: command.value,
          },
        ];
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "update_structured_view_filter": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const view = findStructuredViewById(targetSheet, command.viewId);
        if (!isStructuredSheet(targetSheet) || !view) {
          return null;
        }

        view.filters = (view.filters ?? []).map((filter) =>
          filter.id === command.filterId
            ? {
                ...filter,
                fieldId: String(command.patch.fieldId ?? filter.fieldId),
                operator: String(command.patch.operator ?? filter.operator),
                value: command.patch.value ?? filter.value,
              }
            : filter,
        );
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "remove_structured_view_filter": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const view = findStructuredViewById(targetSheet, command.viewId);
        if (!isStructuredSheet(targetSheet) || !view) {
          return null;
        }

        view.filters = (view.filters ?? []).filter((filter) => filter.id !== command.filterId);
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "set_structured_primary_field": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const targetField = findStructuredFieldById(targetSheet, command.fieldId);
        if (!isStructuredSheet(targetSheet) || !targetField) {
          return null;
        }

        targetSheet.structured.primaryFieldId = targetField.id;
        sanitizeStructuredSheet(targetSheet);
        return normalizeSelection(selection, targetSheet);
      }

      case "save_structured_field": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        const targetField = findStructuredFieldById(targetSheet, command.fieldId);
        if (!isStructuredSheet(targetSheet) || !targetField) {
          return null;
        }

        const descriptor = command.descriptor ?? {};
        const nextType = normalizeFieldType(descriptor.type ?? targetField.type);
        targetField.name = String(descriptor.name ?? targetField.name).trim() || targetField.name;
        targetField.type = nextType;
        targetField.options = doesFieldTypeUseChoices(nextType)
          ? uniqueValues(
              ((descriptor.options ?? targetField.options ?? []) as unknown[]).map((option) =>
                String(option).trim(),
              ),
            )
          : [];
        targetField.relatedSheetId =
          nextType === "link" || nextType === "grid_ref"
            ? String(descriptor.relatedSheetId ?? targetField.relatedSheetId ?? "").trim() || null
            : null;
        targetField.lookupFieldId =
          nextType === "lookup" || nextType === "grid_lookup"
            ? String(descriptor.lookupFieldId ?? targetField.lookupFieldId ?? "").trim() || null
            : null;
        targetField.lookupTargetFieldId =
          nextType === "lookup" || nextType === "grid_lookup"
            ? String(
                descriptor.lookupTargetFieldId ?? targetField.lookupTargetFieldId ?? "",
              ).trim() || null
            : null;

        const timestamp = nowIso();
        for (let row = 0; row < targetSheet.rowCount; row += 1) {
          const key = toCellKey(row, targetField.col);
          const existingCell = targetSheet.cells[key];
          if (!existingCell) {
            continue;
          }

          const normalizedValue = normalizeStructuredFieldInput(targetField, existingCell.raw, "", {
            workbook,
            sheet: targetSheet,
          });
          if (!normalizedValue) {
            delete targetSheet.cells[key];
            continue;
          }

          targetSheet.cells[key] = {
            ...existingCell,
            raw: normalizedValue,
            updatedAt: timestamp,
          };
        }

        if (descriptor.primary === true) {
          targetSheet.structured.primaryFieldId = targetField.id;
        }

        sanitizeStructuredSheet(targetSheet);
        recalculateWorkbookInPlace(workbook);
        return normalizeSelection(selection, getSheetById(workbook, targetSheet.id) as SheetState);
      }

      case "add_structured_record": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        if (!isStructuredSheet(targetSheet)) {
          return null;
        }

        const fields = getStructuredFields(targetSheet);
        const timestamp = nowIso();
        const row = getNextStructuredRecordRow(targetSheet);

        if (row >= targetSheet.rowCount) {
          targetSheet.rowCount = row + 1;
        }

        targetSheet.structured.recordIdsByRow[row] = command.recordId;
        targetSheet.structured.recordMetaById[command.recordId] = {
          createdAt: timestamp,
          updatedAt: timestamp,
        };

        for (const field of fields) {
          if (
            field.type === "created_time" ||
            field.type === "updated_time" ||
            field.type === "auto_number"
          ) {
            continue;
          }

          const raw = normalizeStructuredFieldInput(field, command.values[field.id], "", {
            workbook,
            sheet: targetSheet,
          });
          if (!String(raw).trim()) {
            continue;
          }

          targetSheet.cells[toCellKey(row, field.col)] = {
            raw,
            value: raw,
            error: null,
            version: null,
            updatedAt: timestamp,
          };
        }

        sanitizeStructuredSheet(targetSheet, timestamp);
        recalculateWorkbookInPlace(workbook);
        return normalizeSelection(
          {
            row,
            col: 0,
            rowEnd: row,
            colEnd: 0,
            sheetId: targetSheet.id,
          },
          getSheetById(workbook, targetSheet.id) as SheetState,
        );
      }

      case "upsert_structured_record": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        if (!isStructuredSheet(targetSheet)) {
          return null;
        }

        const fields = getStructuredFields(targetSheet);
        const timestamp = nowIso();
        const existingRow = getStructuredRecordRowById(targetSheet, command.recordId);
        const row = Number.isInteger(existingRow)
          ? existingRow
          : getNextStructuredRecordRow(targetSheet);

        if (row >= targetSheet.rowCount) {
          targetSheet.rowCount = row + 1;
        }

        const currentMeta = targetSheet.structured.recordMetaById[command.recordId] ?? {};
        targetSheet.structured.recordIdsByRow[row] = command.recordId;
        targetSheet.structured.recordMetaById[command.recordId] = {
          createdAt: currentMeta.createdAt ?? timestamp,
          updatedAt: timestamp,
        };

        for (const field of fields) {
          if (
            field.type === "created_time" ||
            field.type === "updated_time" ||
            field.type === "auto_number"
          ) {
            continue;
          }

          if (!Object.hasOwn(command.values, field.id)) {
            continue;
          }

          const key = toCellKey(row, field.col);
          const raw = normalizeStructuredFieldInput(field, command.values[field.id], "", {
            workbook,
            sheet: targetSheet,
          });
          if (!String(raw).trim()) {
            delete targetSheet.cells[key];
            continue;
          }

          targetSheet.cells[key] = {
            ...(targetSheet.cells[key] ?? {}),
            raw,
            value: raw,
            error: null,
            version: null,
            updatedAt: timestamp,
          };
        }

        sanitizeStructuredSheet(targetSheet, timestamp);
        recalculateWorkbookInPlace(workbook);
        return normalizeSelection(
          {
            row,
            col: 0,
            rowEnd: row,
            colEnd: 0,
            sheetId: targetSheet.id,
          },
          getSheetById(workbook, targetSheet.id) as SheetState,
        );
      }

      case "delete_structured_record": {
        const targetSheet = getSheetById(workbook, command.sheetId);
        if (!isStructuredSheet(targetSheet)) {
          return null;
        }

        const row = getStructuredRecordRowById(targetSheet, command.recordId);
        if (!Number.isInteger(row)) {
          return null;
        }

        for (const sheet of workbook.sheets) {
          if (!isStructuredSheet(sheet)) {
            continue;
          }

          for (const field of getStructuredFields(sheet)) {
            if (field.type !== "link" || field.relatedSheetId !== targetSheet.id) {
              continue;
            }

            for (let linkRow = 0; linkRow < sheet.rowCount; linkRow += 1) {
              const key = toCellKey(linkRow, field.col);
              if (sheet.cells[key]?.raw === command.recordId) {
                delete sheet.cells[key];
                updateStructuredRowAfterEdit(sheet, linkRow, nowIso());
              }
            }
          }
        }

        if (targetSheet.rowCount <= 1) {
          for (let col = 0; col < targetSheet.colCount; col += 1) {
            delete targetSheet.cells[toCellKey(row, col)];
            delete targetSheet.comments[toCellKey(row, col)];
          }
          delete targetSheet.structured.recordIdsByRow[row];
          delete targetSheet.structured.recordMetaById[command.recordId];
        } else {
          remapFormulaReferencesInWorkbook(workbook, targetSheet.id, "row", (index) =>
            index === row ? null : index > row ? index - 1 : index,
          );
          deleteRowAt(targetSheet, row);
          targetSheet.rowCount -= 1;
        }

        sanitizeStructuredSheet(targetSheet);
        for (const sheet of workbook.sheets) {
          if (isStructuredSheet(sheet)) {
            sanitizeStructuredSheet(sheet);
          }
        }

        recalculateWorkbookInPlace(workbook);
        const refreshedSheet = getSheetById(workbook, targetSheet.id) as SheetState;
        const clampedRow = Math.max(0, Math.min(row, refreshedSheet.rowCount - 1));
        return normalizeSelection(
          {
            row: clampedRow,
            col: 0,
            rowEnd: clampedRow,
            colEnd: 0,
            sheetId: targetSheet.id,
          },
          refreshedSheet,
        );
      }

      default:
        return null;
    }
  }
}

export function createStructuredWorkbookService() {
  return new StructuredWorkbookService();
}
