import type { SpreadsheetServiceState } from "../../../../packages/core/src/interfaces/index.js";
import type { WorkbookRecord } from "../../../../packages/core/src/interfaces/index.js";
import type { loadAppConfig } from "../config/index.js";

export type AppState = SpreadsheetServiceState;
export type RuntimeAppConfig = Awaited<ReturnType<typeof loadAppConfig>>;

export type SortDirection = "asc" | "desc";

export type FreeformSortState = {
  col: number;
  direction: SortDirection;
};

export type HeaderSelectionAnchor = {
  kind: "col" | "row";
  index: number;
};

export type ResizeHintState = {
  kind: "col" | "row";
  index: number;
};

export type PointerActionState = {
  kind: "col" | "row" | "sheet";
  index: number;
  overIndex?: number;
  dropEdge?: "before" | "after";
  startX: number;
  startY: number;
  shiftKey: boolean;
};

export type ReorderState = {
  kind: "col" | "row" | "sheet";
  fromIndex: number;
  overIndex: number;
  dropEdge: "before" | "after";
  pointerX: number;
  pointerY: number;
};

export type ReorderTarget = {
  index: number;
  dropEdge: "before" | "after";
};

export type RangeBounds = {
  startRow: number;
  endRow: number;
  startCol: number;
  endCol: number;
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
};

export type FillDragState = {
  sourceBounds: RangeBounds;
  targetBounds: RangeBounds;
};

export type GridDraggingState = {
  anchorRow: number;
  anchorCol: number;
  endRow: number;
  endCol: number;
  moved: boolean;
};

export type ResizeState = {
  kind: "col" | "row";
  index: number;
  startPointer: number;
  startSize: number;
  lastSize: number;
};

export type ContextMenuTarget =
  | { kind: "sheet-create" }
  | { kind: "sheet"; index: number; sheetId?: string; name?: string }
  | { kind: "col"; index: number }
  | { kind: "row"; index: number }
  | { kind: "cell"; row: number; col: number };

export type ContextMenuItem = {
  action: string;
  label: string;
  danger?: boolean;
};

export type ConditionalRuleDrop = {
  ruleId: string;
  edge: "before" | "after";
};

export type FillSwatchRenderOptions = {
  selectedFill?: string;
  action?: string;
  includeClear?: boolean;
  compact?: boolean;
  disabled?: boolean;
};

export type UiState = {
  state: AppState | null;
  dragging: GridDraggingState | null;
  persistentRangeSelection: boolean;
  headerSelectionAnchor: HeaderSelectionAnchor | null;
  openPanel: string | null;
  recordPanelOpen: boolean;
  ignoreFormulaRender: boolean;
  hasFocusedGridOnce: boolean;
  pointerAction: PointerActionState | null;
  resizing: ResizeState | null;
  resizeHint: ResizeHintState | null;
  reorder: ReorderState | null;
  contextMenu: ContextMenuTarget | null;
  suppressNextSheetTabClick: boolean;
  suppressNextHeaderClick: boolean;
  freeformSortStateBySheetId: Record<string, FreeformSortState>;
  pendingHeaderSort: ReturnType<typeof globalThis.setTimeout> | null;
  conditionalFormattingOpen: boolean;
  formatFillPopoverOpen: boolean;
  conditionalRuleDragId: string | null;
  conditionalRuleDrop: ConditionalRuleDrop | null;
  revisionModalOpen: boolean;
  workbookLibraryOpen: boolean;
  workbookLibrarySelectionId: string | null;
  workbookRecords: WorkbookRecord[];
  fillDrag: FillDragState | null;
  formulaAutocompleteIndex: number;
  gridInteractionActive: boolean;
  dragPreview?: HTMLDivElement;
};
