import {
  normalizeWorkbook,
  parseCsv,
  recalculateWorkbook,
  sheetToCsv,
} from "../../domain/index.js";
import type { SheetState, WorkbookState } from "../../interfaces/index.js";
import { deepClone, nowIso } from "../../shared/index.js";

const JSON_PAYLOAD_FORMATS = new Set(["mikrosheets.json", "mikrosheet"]);

export function exportSheetCsv(sheet: SheetState | null | undefined) {
  return sheet ? sheetToCsv(sheet) : "";
}

export function parseCsvRows(text: string) {
  return parseCsv(text);
}

export function exportWorkbookJson(workbook: WorkbookState) {
  return JSON.stringify(
    {
      format: "mikrosheets.json",
      version: 1,
      exportedAt: nowIso(),
      workbook,
    },
    null,
    2,
  );
}

export function parseWorkbookJson(text: string) {
  try {
    const parsed = JSON.parse(text);
    let workbookPayload = null;

    if (parsed?.workbook && typeof parsed.workbook === "object") {
      const format = parsed.format;
      if (format && !JSON_PAYLOAD_FORMATS.has(format)) {
        throw new Error("Invalid JSON payload format");
      }
      workbookPayload = parsed.workbook;
    } else if (parsed && Array.isArray(parsed.sheets) && parsed.activeSheetId) {
      workbookPayload = parsed;
    }

    if (!workbookPayload) {
      throw new Error("Invalid JSON payload");
    }

    return recalculateWorkbook(normalizeWorkbook(deepClone(workbookPayload)));
  } catch (error) {
    throw new Error(error instanceof Error ? error.message : "Could not import JSON file");
  }
}
