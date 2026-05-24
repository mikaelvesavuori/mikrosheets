import type { CellPosition, CellRange } from "../../interfaces/domain/Address.js";

const CELL_REF_REGEX = /^([A-Z]+)([1-9][0-9]*)$/;

export class CellAddress {
  constructor(
    public readonly row: number,
    public readonly col: number,
  ) {}

  public toCellKey() {
    return `${this.row}:${this.col}`;
  }

  public toA1() {
    return `${CellAddress.columnIndexToLabel(this.col)}${this.row + 1}`;
  }

  public static fromCellKey(key: string): CellPosition {
    const [rowText, colText] = key.split(":");
    return {
      row: Number.parseInt(rowText, 10),
      col: Number.parseInt(colText, 10),
    };
  }

  public static columnIndexToLabel(index: number) {
    let result = "";
    let value = index + 1;

    while (value > 0) {
      const remainder = (value - 1) % 26;
      result = String.fromCharCode(65 + remainder) + result;
      value = Math.floor((value - 1) / 26);
    }

    return result;
  }

  public static columnLabelToIndex(label: string) {
    let value = 0;
    for (const char of label) {
      value = value * 26 + (char.charCodeAt(0) - 64);
    }
    return value - 1;
  }

  public static parseA1Ref(ref: string): CellPosition | null {
    const cleanRef = ref.toUpperCase().replace(/\$/g, "");
    const match = cleanRef.match(CELL_REF_REGEX);
    if (!match) {
      return null;
    }

    return {
      col: CellAddress.columnLabelToIndex(match[1]),
      row: Number.parseInt(match[2], 10) - 1,
    };
  }

  public static isCellRef(value: string) {
    return CELL_REF_REGEX.test(value.toUpperCase().replace(/\$/g, ""));
  }

  public static normalizeRange(startRef: string, endRef: string): CellRange | null {
    const start = CellAddress.parseA1Ref(startRef);
    const end = CellAddress.parseA1Ref(endRef);
    if (!start || !end) {
      return null;
    }

    return {
      startRow: Math.min(start.row, end.row),
      endRow: Math.max(start.row, end.row),
      startCol: Math.min(start.col, end.col),
      endCol: Math.max(start.col, end.col),
    };
  }
}

export function toCellKey(row: number, col: number) {
  return new CellAddress(row, col).toCellKey();
}

export function fromCellKey(key: string) {
  return CellAddress.fromCellKey(key);
}

export function columnIndexToLabel(index: number) {
  return CellAddress.columnIndexToLabel(index);
}

export function columnLabelToIndex(label: string) {
  return CellAddress.columnLabelToIndex(label);
}

export function toA1(row: number, col: number) {
  return new CellAddress(row, col).toA1();
}

export function parseA1Ref(ref: string) {
  return CellAddress.parseA1Ref(ref);
}

export function isCellRef(value: string) {
  return CellAddress.isCellRef(value);
}

export function normalizeRange(startRef: string, endRef: string) {
  return CellAddress.normalizeRange(startRef, endRef);
}
