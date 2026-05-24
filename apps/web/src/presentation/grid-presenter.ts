export function buildVisibleRows(sheet, selection = null, limit = Number.POSITIVE_INFINITY) {
  if (!Number.isFinite(limit) || sheet.rowCount <= limit) {
    return Array.from({ length: sheet.rowCount }, (_, row) => row);
  }

  const selectedRow = Math.max(0, Math.min(selection?.row ?? 0, sheet.rowCount - 1));
  const frozenRows = Array.from({ length: sheet.freeze?.rows ?? 0 }, (_entry, row) => row);
  const remainingLimit = Math.max(1, limit - frozenRows.length);
  const halfWindow = Math.floor(remainingLimit / 2);
  const start = Math.max(0, Math.min(selectedRow - halfWindow, sheet.rowCount - remainingLimit));
  const rows = new Set(frozenRows);

  for (let row = start; row < Math.min(sheet.rowCount, start + remainingLimit); row += 1) {
    rows.add(row);
  }

  return Array.from(rows).sort((left, right) => left - right);
}

export function selectionContains(selection, row, col) {
  const minRow = Math.min(selection.row, selection.rowEnd);
  const maxRow = Math.max(selection.row, selection.rowEnd);
  const minCol = Math.min(selection.col, selection.colEnd);
  const maxCol = Math.max(selection.col, selection.colEnd);

  return row >= minRow && row <= maxRow && col >= minCol && col <= maxCol;
}
