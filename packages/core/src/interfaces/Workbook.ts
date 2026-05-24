export type {
  ConditionalFormatRange,
  ConditionalFormatRule,
  StructuredField,
  StructuredRecord,
  StructuredRecordMeta,
  StructuredView,
  StructuredViewFilter,
  StructuredViewSort,
  StructuredWorksheet,
  Workbook,
  WorkbookCell,
  WorkbookCellStyle,
  WorkbookCellVersion,
  WorkbookComment,
  WorkbookMetadata,
  WorkbookRevision,
  Worksheet,
} from "./domain/Workbook.js";

import type {
  StructuredField,
  StructuredView,
  StructuredWorksheet,
  Workbook,
  Worksheet,
} from "./domain/Workbook.js";

export type WorkbookState = Workbook;
export type SheetState = Worksheet;
export type StructuredSheetState = StructuredWorksheet;
export type StructuredFieldState = StructuredField;
export type StructuredViewState = StructuredView | null;
