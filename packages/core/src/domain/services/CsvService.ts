import type { Worksheet } from "../../interfaces/domain/Workbook.js";
import { CellAddress } from "../valueObjects/CellAddress.js";

function escapeCsv(value: unknown) {
  const text = value == null ? "" : String(value);
  if (!/[",\n\r]/.test(text)) {
    return text;
  }
  return `"${text.replaceAll('"', '""')}"`;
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

    for (let index = 0; index < text.length; index += 1) {
      const char = text[index];
      const nextChar = text[index + 1];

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
        cells.push(escapeCsv(cell?.raw ?? ""));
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
