import type { UiState } from "../interfaces/Ui.js";

export function createInitialUiState(): UiState {
  return {
    state: null,
    dragging: null,
    persistentRangeSelection: false,
    headerSelectionAnchor: null,
    openPanel: null,
    recordPanelOpen: false,
    ignoreFormulaRender: false,
    hasFocusedGridOnce: false,
    pointerAction: null,
    resizing: null,
    resizeHint: null,
    reorder: null,
    contextMenu: null,
    suppressNextSheetTabClick: false,
    suppressNextHeaderClick: false,
    freeformSortStateBySheetId: {},
    pendingHeaderSort: null,
    conditionalFormattingOpen: false,
    formatFillPopoverOpen: false,
    conditionalRuleDragId: null,
    conditionalRuleDrop: null,
    revisionModalOpen: false,
    workbookLibraryOpen: false,
    workbookLibrarySelectionId: null,
    workbookRecords: [],
    fillDrag: null,
    formulaAutocompleteIndex: 0,
    gridInteractionActive: true,
  };
}
