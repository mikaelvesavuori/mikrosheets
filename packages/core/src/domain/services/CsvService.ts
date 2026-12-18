import type { Worksheet } from "../../interfaces/domain/Workbook.js";
import { CellAddress } from "../valueObjects/CellAddress.js";

const FORMULA_TRIGGER_PATTERN = /^[\s]*[=+\-@]/;

function escapeCsv(value: unknown) {
  let text = value == null ? "" : String(value);
  if (FORMULA_TRIGGER_PATTERN.test(text)) {
    // Neutralize spreadsheet formula injection (CSV opened in Excel et al.) by forcing text.
    text = `'${text}`;
  }

  if (!/[",\n\r]/.test(text)) {
    return text;
  }
  return `"${text.replaceAll('"', '""')}"`;
}

function cellExportValue(
  cell: { raw?: unknown; value?: unknown; error?: string | null } | undefined,
) {
  if (!cell) {
    return "";
  }

  if (cell.error) {
    return cell.error;
  }

  // Formulas are exported as their computed value: CSV carries data, and re-evaluating
  // raw formula text under another application's semantics is both lossy and unsafe.
  const raw = cell.raw;
  if (typeof raw === "string" && raw.startsWith("=")) {
    return cell.value ?? "";
  }

  return raw ?? "";
}

function detectUsedRange(sheet: Worksheet) {
  let maxRow = 0;
  let maxCol = 0;

  for (const key of Object.keys(sheet.cells)) {
    const { row, col } = CellAddress.fromCellKey(key);
    if (row > maxRow) {
      maxRow = row;
    }
    if (col > maxCol) {
      maxCol = col;
    }
  }

  return {
    maxRow,
    maxCol,
  };
}

export class CsvService {
  public parse(text: string) {
    const rows: string[][] = [];
    let row: string[] = [];
    let value = "";
    let inQuotes = false;

    // Strip a UTF-8 BOM so the first cell of Excel-exported CSVs is not polluted.
    const source = typeof text === "string" && text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;

    for (let index = 0; index < source.length; index += 1) {
      const char = source[index];
      const nextChar = source[index + 1];

      if (inQuotes && char === '"' && nextChar === '"') {
        value += '"';
        index += 1;
        continue;
      }

      if (char === '"') {
        inQuotes = !inQuotes;
        continue;
      }

      if (!inQuotes && char === ",") {
        row.push(value);
        value = "";
        continue;
      }

      if (!inQuotes && (char === "\n" || char === "\r")) {
        if (char === "\r" && nextChar === "\n") {
          index += 1;
        }
        row.push(value);
        rows.push(row);
        row = [];
        value = "";
        continue;
      }

      value += char;
    }

    if (value.length > 0 || row.length > 0) {
      row.push(value);
      rows.push(row);
    }

    return rows;
  }

  public serializeSheet(sheet: Worksheet) {
    const { maxRow, maxCol } = detectUsedRange(sheet);
    const lines: string[] = [];

    for (let row = 0; row <= maxRow; row += 1) {
      const cells: string[] = [];
      for (let col = 0; col <= maxCol; col += 1) {
        const cell = sheet.cells[new CellAddress(row, col).toCellKey()];
        cells.push(escapeCsv(cellExportValue(cell)));
      }
      lines.push(cells.join(","));
    }

    return lines.join("\n");
  }
}

const csvService = new CsvService();

export function parseCsv(text: string) {
  return csvService.parse(text);
}

export function sheetToCsv(sheet: Worksheet) {
  return csvService.serializeSheet(sheet);
}
