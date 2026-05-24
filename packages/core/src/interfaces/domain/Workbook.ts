import type { StructuredSheetMode, StructuredViewSortDirection } from "../StructuredWorkbook.js";

export type WorkbookCellVersion = {
  clock?: number;
  clientId?: string;
} | null;

export type WorkbookCellStyle = {
  bold?: boolean;
  italic?: boolean;
  align?: string;
  fill?: string;
  format?: string;
  [key: string]: unknown;
};

export type WorkbookCell = {
  raw?: unknown;
  value?: unknown;
  error?: string | null;
  style?: WorkbookCellStyle | null;
  version?: WorkbookCellVersion;
  updatedAt?: string;
  [key: string]: unknown;
};

export type WorkbookComment = {
  id: string;
  text: string;
  author?: string;
  resolved?: boolean;
  createdAt?: string;
  [key: string]: unknown;
};

export type ConditionalFormatRange = {
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
};

export type ConditionalFormatRule = {
  id: string;
  range: ConditionalFormatRange;
  operator: string;
  value?: unknown;
  style: WorkbookCellStyle;
  [key: string]: unknown;
};

export type StructuredRecordMeta = {
  createdAt?: string;
  updatedAt?: string;
  [key: string]: unknown;
};

export type StructuredRecord = {
  id: string;
  values: Record<string, unknown>;
  meta?: StructuredRecordMeta;
  [key: string]: unknown;
};

export type StructuredField = {
  id: string;
  col: number;
  name: string;
  type: string;
  options: string[];
  relatedSheetId: string | null;
  lookupFieldId: string | null;
  lookupTargetFieldId: string | null;
  primary?: boolean;
  [key: string]: unknown;
};

export type StructuredViewFilter = {
  id: string;
  fieldId: string;
  operator: string;
  value: unknown;
  [key: string]: unknown;
};

export type StructuredViewSort = {
  fieldId: string;
  direction: StructuredViewSortDirection;
};

export type StructuredView = {
  id: string;
  name: string;
  filters: StructuredViewFilter[];
  sort: StructuredViewSort | null;
  hiddenFieldIds: string[];
  fieldOrder: string[];
  groupFieldId: string | null;
  [key: string]: unknown;
};

export type StructuredWorksheet = {
  fields: StructuredField[];
  views: StructuredView[];
  activeViewId: string | null;
  recordIdsByRow: Record<string, string>;
  recordMetaById: Record<string, StructuredRecordMeta>;
  primaryFieldId?: string | null;
  [key: string]: unknown;
};

export type Worksheet = {
  id: string;
  name: string;
  rowCount: number;
  colCount: number;
  cells: Record<string, WorkbookCell>;
  columnLabels: Record<string, string>;
  freeze: {
    rows: number;
    cols: number;
  };
  rowHeights: Record<string, number>;
  colWidths: Record<string, number>;
  comments: Record<string, WorkbookComment[]>;
  conditionalFormats: ConditionalFormatRule[];
  mode: StructuredSheetMode;
  structured: StructuredWorksheet | null;
  [key: string]: unknown;
};

export type WorkbookMetadata = {
  createdAt: string;
  updatedAt: string;
  schemaVersion: number;
  [key: string]: unknown;
};

export interface WorkbookRevision {
  id: string;
  snapshot: Workbook;
  [key: string]: unknown;
}

export interface Workbook {
  id: string;
  name: string;
  activeSheetId: string;
  sheets: Worksheet[];
  revisions: WorkbookRevision[];
  metadata: WorkbookMetadata;
  [key: string]: unknown;
}
