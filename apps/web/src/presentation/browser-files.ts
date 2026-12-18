export function downloadText(filename: string, content: string, mimeType: string) {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
}

export function parseTsv(text: string) {
  const normalized = text.replaceAll("\r\n", "\n").replaceAll("\r", "\n");
  if (normalized === "") {
    return [];
  }

  const source = normalized.endsWith("\n") ? normalized.slice(0, -1) : normalized;
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let inQuotes = false;
  let atCellStart = true;

  for (let index = 0; index < source.length; index += 1) {
    const char = source[index];
    const nextChar = source[index + 1];

    if (char === '"' && atCellStart && !inQuotes) {
      inQuotes = true;
      atCellStart = false;
      continue;
    }

    if (char === '"' && inQuotes) {
      if (nextChar === '"') {
        cell += '"';
        index += 1;
        continue;
      }

      inQuotes = false;
      continue;
    }

    if (char === "\t" && !inQuotes) {
      row.push(cell);
      cell = "";
      atCellStart = true;
      continue;
    }

    if (char === "\n" && !inQuotes) {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
      atCellStart = true;
      continue;
    }

    cell += char;
    atCellStart = false;
  }

  row.push(cell);
  rows.push(row);
  return rows;
}

const FORMULA_TRIGGER_PATTERN = /^[\s]*[=+\-@]/;

function serializeTsvCell(value: unknown) {
  let text = String(value ?? "");
  if (FORMULA_TRIGGER_PATTERN.test(text)) {
    // Neutralize spreadsheet formula injection (TSV opened in Excel et al.) by forcing text.
    text = `'${text}`;
  }

  return /["\n\r\t]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text;
}

export function serializeTsv(matrix: unknown[][]) {
  return matrix.map((row) => row.map((cell) => serializeTsvCell(cell)).join("\t")).join("\n");
}

export function readFileAsDataUrl(file: File) {
  return new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener("load", () => {
      if (typeof reader.result === "string") {
        resolve(reader.result);
        return;
      }
      reject(new Error("Could not read file as data URL"));
    });
    reader.addEventListener("error", () =>
      reject(reader.error ?? new Error("Could not read file")),
    );
    reader.readAsDataURL(file);
  });
}
