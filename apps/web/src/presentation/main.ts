import {
  SpreadsheetService,
  WorkbookLibraryService,
} from "../../../../packages/core/src/application/index.js";
import { columnIndexToLabel, toA1, toCellKey } from "../../../../packages/core/src/domain/index.js";
import {
  createIndexedDbWorkbookLibraryRepository,
  createIndexedDbWorkbookRepository,
} from "../../../../packages/core/src/infrastructure/index.js";
import { getBrowserSetting, loadAppConfig, setBrowserSetting } from "../config/index.js";
import type {
  ConditionalRuleDrop,
  ContextMenuItem,
  ReorderTarget,
  RuntimeAppConfig,
  SortDirection,
} from "../interfaces/Ui.js";
import { downloadText, parseTsv, readFileAsDataUrl, serializeTsv } from "./browser-files.js";
import {
  getCellDisplayValue,
  getFreeformCellAlignment,
  getGridFillColor,
  getGridFillForeground,
} from "./cell-display.js";
import { elements } from "./dom-elements.js";
import { closestFromEvent } from "./dom-events.js";
import { renderFillSwatchesMarkup, updateSwatchGroupSelection } from "./fill-swatches.js";
import {
  getFormulaArgumentHintContext,
  getFormulaAutocompleteContext,
  renderFormulaPreviewMarkup,
} from "./formula-helpers.js";
import { escapeHtml, iconUse, sanitizeImageUrl, sanitizeUrl } from "./html.js";
import {
  buildCommands,
  buildDynamicCommand,
  buildVisibleRows,
  CommandPalette,
  keyCommandFromEvent,
  selectionContains,
} from "./index.js";
import {
  CONDITIONAL_FORMAT_OPERATORS,
  clientNameKey,
  DEFAULT_CONDITIONAL_FILL,
  STRUCTURED_FIELD_TYPES,
  themeKey,
} from "./ui-constants.js";
import { createInitialUiState } from "./ui-state.js";

let service: SpreadsheetService | null = null;
let serviceUnsubscribe: (() => void) | null = null;
let runtimeAppConfig: RuntimeAppConfig | null = null;
let workbookLibraryService: WorkbookLibraryService | null = null;
let activeWorkbookRecordId = "";
let clientName = "";

const ui = createInitialUiState();

const dragPreview = document.createElement("div");
dragPreview.className = "drag-preview";
dragPreview.hidden = true;
document.body.append(dragPreview);
ui.dragPreview = dragPreview;

const commandPalette = new CommandPalette({
  dialog: elements.commandDialog,
  getActions: buildCommandActions,
  getDynamicAction: buildDynamicCommandAction,
  input: elements.commandInput,
  list: elements.commandList,
  onError: (error) => console.error(error),
});

function getPreferredTheme() {
  const savedTheme = getBrowserSetting(themeKey);
  if (savedTheme === "dark" || savedTheme === "light") {
    return savedTheme;
  }

  if (globalThis.matchMedia?.("(prefers-color-scheme: dark)").matches) {
    return "dark";
  }

  return "light";
}

function applyTheme(theme) {
  document.documentElement.dataset.theme = theme;
  const nextTheme = theme === "dark" ? "light" : "dark";
  const iconName = theme === "dark" ? "sun" : "moon";
  elements.themeToggleIcon.setAttribute("href", `#icon-${iconName}`);
  elements.themeToggleButton.setAttribute("aria-label", `Switch to ${nextTheme} mode`);
  elements.themeToggleButton.title = `Switch to ${nextTheme} mode`;
}

function toggleTheme() {
  const currentTheme = document.documentElement.dataset.theme === "dark" ? "dark" : "light";
  const nextTheme = currentTheme === "dark" ? "light" : "dark";
  setBrowserSetting(themeKey, nextTheme);
  applyTheme(nextTheme);
}

function focusGrid() {
  setGridInteractionActive(true);
  elements.gridScroll?.focus({ preventScroll: true });
}

function setGridInteractionActive(active) {
  const nextActive = active === true;
  if (ui.gridInteractionActive === nextActive) {
    return;
  }

  ui.gridInteractionActive = nextActive;
  if (ui.state) {
    render(ui.state);
  }
}

function isGridInteractionContextTarget(target) {
  return (
    target instanceof HTMLElement &&
    Boolean(target.closest("#grid-scroll, #grid-table, #sheet-tabs, .formula-strip"))
  );
}

applyTheme(getPreferredTheme());
if (elements.toolbarDetails) {
  elements.toolbarDetails.open = false;
}
if (elements.structuredSurfaceDetails) {
  elements.structuredSurfaceDetails.open = false;
}
if (elements.structuredFieldDetails) {
  elements.structuredFieldDetails.open = true;
}

function getOrCreateClientName() {
  let nextClientName = getBrowserSetting(clientNameKey);
  if (!nextClientName) {
    nextClientName = `User ${Math.floor(Math.random() * 1000)
      .toString()
      .padStart(3, "0")}`;
    setBrowserSetting(clientNameKey, nextClientName);
  }

  return nextClientName;
}

function getWorkbookStateKey(appConfig: RuntimeAppConfig) {
  return `${appConfig.storage.indexedDb.stateKey}::local`;
}

function getActiveWorkbookRecordKey(appConfig: RuntimeAppConfig) {
  return `${appConfig.storage.indexedDb.stateKey}::active-workbook`;
}

function getWorkbookLibraryStoreName() {
  return "workbooks";
}

async function refreshWorkbookLibrary() {
  if (!workbookLibraryService) {
    ui.workbookRecords = [];
    return [];
  }

  try {
    ui.workbookRecords = await workbookLibraryService.list();
  } catch {
    ui.workbookRecords = [];
  }
  renderWorkbookLibrary();
  return ui.workbookRecords;
}

async function ensureInitialWorkbookRecord() {
  if (!runtimeAppConfig || !workbookLibraryService) {
    return null;
  }

  const activeRecordKey = getActiveWorkbookRecordKey(runtimeAppConfig);
  const savedActiveRecordId = getBrowserSetting(activeRecordKey);
  let records = await refreshWorkbookLibrary();
  const savedRecord = records.find((record) => record.id === savedActiveRecordId);
  if (savedRecord) {
    return savedRecord;
  }

  if (records.length > 0) {
    return records[0];
  }

  const legacyRepository = createIndexedDbWorkbookRepository(
    runtimeAppConfig.storage.indexedDb.databaseName,
    runtimeAppConfig.storage.indexedDb.storeName,
    getWorkbookStateKey(runtimeAppConfig),
  );
  const legacySnapshot = await legacyRepository.load();
  const importedRecord = legacySnapshot?.workbook
    ? await workbookLibraryService.create({
        name: legacySnapshot.workbook.name,
        workbook: legacySnapshot.workbook,
        selection: legacySnapshot.selection,
        clock: legacySnapshot.clock,
      })
    : await workbookLibraryService.create({
        name: "MikroSheets Workbook",
      });

  records = await refreshWorkbookLibrary();
  return records.find((record) => record.id === importedRecord.id) ?? importedRecord;
}

async function startSpreadsheetService(recordId = activeWorkbookRecordId) {
  if (!runtimeAppConfig) {
    return;
  }
  if (!workbookLibraryService) {
    workbookLibraryService = new WorkbookLibraryService(
      createIndexedDbWorkbookLibraryRepository(
        runtimeAppConfig.storage.indexedDb.databaseName,
        getWorkbookLibraryStoreName(),
      ),
    );
  }

  let nextRecordId = recordId;
  if (!nextRecordId) {
    const initialRecord = await ensureInitialWorkbookRecord();
    nextRecordId = initialRecord?.id ?? "";
  }
  if (!nextRecordId) {
    return;
  }

  serviceUnsubscribe?.();
  serviceUnsubscribe = null;
  service?.dispose();

  activeWorkbookRecordId = nextRecordId;
  setBrowserSetting(getActiveWorkbookRecordKey(runtimeAppConfig), activeWorkbookRecordId);
  const persistenceRepository = workbookLibraryService.createPersistenceAdapter(nextRecordId);

  service = new SpreadsheetService({
    persistenceRepository,
    clientName,
  });

  await service.initialize();
  service.subscribe((state) => {
    ui.state = state;
    render(state);
    if (!ui.hasFocusedGridOnce) {
      ui.hasFocusedGridOnce = true;
      queueMicrotask(() => focusGrid());
    }
  });
}

async function openWorkbookLibrary() {
  ui.workbookLibraryOpen = true;
  if (!elements.workbookLibraryDialog.open) {
    elements.workbookLibraryDialog.showModal();
  }
  await refreshWorkbookLibrary();
  elements.workbookLibrarySearch.focus();
}

function closeWorkbookLibrary() {
  ui.workbookLibraryOpen = false;
  ui.workbookLibrarySelectionId = null;
  if (elements.workbookLibraryDialog.open) {
    elements.workbookLibraryDialog.close();
  }
}

function clickButton(button: HTMLButtonElement) {
  if (button.disabled || button.hidden) {
    return;
  }

  button.click();
}

function setShortcutsOpen(open: boolean) {
  elements.shortcutsOverlay.hidden = !open;
}

function openCommandPalette() {
  closeContextMenu();
  setFormatFillPopoverOpen(false);
  setRevisionModalOpen(false);
  closeWorkbookLibrary();
  setShortcutsOpen(false);
  commandPalette.open();
}

function closeCommandPalette() {
  commandPalette.close();
}

function buildCommandActions() {
  const state = ui.state;
  const activeSheet = state?.activeSheet ?? null;
  const structured = isStructuredSheet(activeSheet);
  const activeView = state?.activeStructuredView;

  return buildCommands(
    {
      addComment: () => clickButton(elements.commentButton),
      alignCenter: () => clickButton(elements.alignCenterButton),
      alignLeft: () => clickButton(elements.alignLeftButton),
      alignRight: () => clickButton(elements.alignRightButton),
      clearSort: () => clickButton(elements.clearSortButton),
      convertSheetMode: () => clickButton(elements.convertStructuredButton),
      deleteColumn: () => clickButton(elements.deleteColButton),
      deleteRow: () => clickButton(elements.deleteRowButton),
      exportCsv: () => clickButton(elements.exportCsvButton),
      exportJson: () => clickButton(elements.exportJsonButton),
      focusFormula: () => focusFormulaEditor({ selectAll: true }),
      focusGrid,
      freezeFirstColumn: () => clickButton(elements.freezeFirstColButton),
      freezeHeader: () => clickButton(elements.freezeHeaderButton),
      importCsv: () => clickButton(elements.importCsvButton),
      importJson: () => clickButton(elements.importJsonButton),
      insertColumn: () => clickButton(elements.insertColButton),
      insertRow: () => clickButton(elements.insertRowButton),
      newGridSheet: () => service.addSheet(""),
      newRecord: () => clickButton(elements.addRecordButton),
      newStructuredView: () => clickButton(elements.addGridViewButton),
      newTableSheet: () => service.addStructuredSheet(""),
      newWorkbook: () => clickButton(elements.newWorkbookButton),
      openComments: () => clickButton(elements.toggleCommentsButton),
      openDetails: () => clickButton(elements.toggleDetailsButton),
      openLibrary: () => openWorkbookLibrary(),
      openRevisions: () => clickButton(elements.openRevisionModalButton),
      openShortcuts: () => setShortcutsOpen(true),
      print: printActiveSheet,
      redo: () => clickButton(elements.redoButton),
      saveRevision: () => clickButton(elements.saveRevisionButton),
      sortAscending: () => clickButton(elements.sortAscButton),
      sortDescending: () => clickButton(elements.sortDescButton),
      toggleBold: () => clickButton(elements.formatBoldButton),
      toggleConditionalFormats: () => clickButton(elements.conditionalFormatButton),
      toggleItalic: () => clickButton(elements.formatItalicButton),
      toggleTheme,
      undo: () => clickButton(elements.undoButton),
    },
    {
      activeTheme: document.documentElement.dataset.theme,
      canRedo: state?.canRedo ?? false,
      canUndo: state?.canUndo ?? false,
      commentsOpen: ui.openPanel === "comments",
      conditionalFormattingOpen: ui.conditionalFormattingOpen,
      detailsOpen: ui.openPanel === "details",
      freezeFirstColumn: activeSheet?.freeze?.cols === 1,
      freezeHeader: activeSheet?.freeze?.rows === 1,
      hasRevisions: (state?.workbook.revisions.length ?? 0) > 0,
      sheetMode: structured ? "table" : "grid",
      sortActive: structured ? !!activeView?.sort : false,
    },
  );
}

function buildDynamicCommandAction(input: string) {
  return buildDynamicCommand(input, {
    newGridSheetNamed: (name) => service.addSheet(name),
    newTableSheetNamed: (name) => service.addStructuredSheet(name),
    newWorkbookNamed: createAndOpenWorkbook,
  });
}

async function createAndOpenWorkbook(name = "") {
  if (!workbookLibraryService) {
    return;
  }

  const record = await workbookLibraryService.create({
    name: name.trim() || "Untitled Workbook",
  });
  await startSpreadsheetService(record.id);
  ui.workbookLibrarySelectionId = record.id;
  await refreshWorkbookLibrary();
}

async function openWorkbookRecord(recordId: string) {
  if (!workbookLibraryService || !recordId || recordId === activeWorkbookRecordId) {
    closeWorkbookLibrary();
    return;
  }

  await startSpreadsheetService(recordId);
  ui.workbookLibrarySelectionId = recordId;
  await refreshWorkbookLibrary();
  closeWorkbookLibrary();
}

async function renameWorkbookRecord(recordId: string) {
  if (!workbookLibraryService || !recordId) {
    return;
  }

  const record = ui.workbookRecords.find((item) => item.id === recordId);
  const nextName = globalThis.prompt("Rename workbook", record?.name ?? "Untitled Workbook");
  if (!nextName?.trim()) {
    return;
  }

  await workbookLibraryService.rename(recordId, nextName);
  if (recordId === activeWorkbookRecordId && service?.workbook) {
    service.workbook.name = nextName.trim();
    service.persistState();
    service.emitChange();
  }
  await refreshWorkbookLibrary();
}

async function renameActiveWorkbook(name: string) {
  if (!workbookLibraryService || !service || !activeWorkbookRecordId) {
    return;
  }

  const currentName = service.workbook.name?.trim() || "Untitled Workbook";
  const nextName = name.trim() || "Untitled Workbook";
  if (nextName === currentName) {
    elements.workbookTitleInput.value = currentName;
    return;
  }

  await workbookLibraryService.rename(activeWorkbookRecordId, nextName);
  service.workbook.name = nextName;
  service.persistState();
  service.emitChange();
  await refreshWorkbookLibrary();
}

async function duplicateWorkbookRecord(recordId: string) {
  if (!workbookLibraryService || !recordId) {
    return;
  }

  const record = await workbookLibraryService.duplicate(recordId);
  await startSpreadsheetService(record.id);
  ui.workbookLibrarySelectionId = record.id;
  await refreshWorkbookLibrary();
}

async function deleteWorkbookRecord(recordId: string) {
  if (!workbookLibraryService || !recordId) {
    return;
  }

  const record = ui.workbookRecords.find((item) => item.id === recordId);
  const label = record?.name ?? "this workbook";
  if (!globalThis.confirm(`Delete "${label}" from this browser?`)) {
    return;
  }

  const currentRecords = getFilteredWorkbookRecords();
  const currentIndex = currentRecords.findIndex((item) => item.id === recordId);
  const fallbackSelection =
    currentRecords[currentIndex + 1]?.id ?? currentRecords[currentIndex - 1]?.id ?? null;
  await workbookLibraryService.delete(recordId);
  const records = await refreshWorkbookLibrary();
  ui.workbookLibrarySelectionId = fallbackSelection;
  if (recordId !== activeWorkbookRecordId) {
    renderWorkbookLibrary();
    return;
  }

  const nextRecord =
    records[0] ?? (await workbookLibraryService.create({ name: "Untitled Workbook" }));
  await startSpreadsheetService(nextRecord.id);
  ui.workbookLibrarySelectionId = nextRecord.id;
  await refreshWorkbookLibrary();
}

function printActiveSheet() {
  globalThis.print();
}

async function bootstrap() {
  runtimeAppConfig = await loadAppConfig();
  clientName = getOrCreateClientName();
  await startSpreadsheetService();
}

void bootstrap();

function syncFormulaPreview(value) {
  const markup = elements.formulaInput.type === "text" ? renderFormulaPreviewMarkup(value) : "";
  elements.formulaPreview.innerHTML = markup;
  elements.formulaPreview.hidden = markup === "" || elements.formulaInput.hidden;
  elements.formulaInput.classList.toggle("is-rich-preview", markup !== "");
  renderFormulaAssist();
}

function getSelectionBounds(selection) {
  const startRow = Math.min(selection.row, selection.rowEnd);
  const endRow = Math.max(selection.row, selection.rowEnd);
  const startCol = Math.min(selection.col, selection.colEnd);
  const endCol = Math.max(selection.col, selection.colEnd);

  return {
    startRow,
    endRow,
    startCol,
    endCol,
    minRow: startRow,
    maxRow: endRow,
    minCol: startCol,
    maxCol: endCol,
  };
}

function boundsContainCell(bounds, row, col) {
  return (
    bounds &&
    row >= bounds.minRow &&
    row <= bounds.maxRow &&
    col >= bounds.minCol &&
    col <= bounds.maxCol
  );
}

function getFormulaInputCursor() {
  return elements.formulaInput.selectionStart ?? elements.formulaInput.value.length;
}

function hideFormulaAssist() {
  elements.formulaAssist.hidden = true;
  elements.formulaSignature.hidden = true;
  elements.formulaAutocomplete.hidden = true;
  elements.formulaSignature.innerHTML = "";
  elements.formulaAutocomplete.innerHTML = "";
}

function renderFormulaAssist() {
  const inputVisible = !elements.formulaInput.hidden;
  const editingFormula =
    inputVisible &&
    document.activeElement === elements.formulaInput &&
    elements.formulaInput.value.trimStart().startsWith("=");

  if (!editingFormula) {
    hideFormulaAssist();
    return;
  }

  const value = elements.formulaInput.value;
  const cursor = getFormulaInputCursor();
  const autocomplete = getFormulaAutocompleteContext(value, cursor);
  const signature = getFormulaArgumentHintContext(value, cursor);

  elements.formulaSignature.hidden = !signature;
  if (signature) {
    elements.formulaSignature.innerHTML = `<strong>${escapeHtml(signature.signature)}</strong><span> · Argument ${signature.argIndex + 1}</span>`;
  } else {
    elements.formulaSignature.innerHTML = "";
  }

  if (autocomplete) {
    ui.formulaAutocompleteIndex = Math.min(
      ui.formulaAutocompleteIndex,
      autocomplete.matches.length - 1,
    );
    if (ui.formulaAutocompleteIndex < 0) {
      ui.formulaAutocompleteIndex = 0;
    }
    elements.formulaAutocomplete.hidden = false;
    elements.formulaAutocomplete.innerHTML = autocomplete.matches
      .map(
        (spec, index) => `
          <button
            class="${index === ui.formulaAutocompleteIndex ? "is-active" : ""}"
            type="button"
            data-action="insert-formula-function"
            data-function-name="${escapeHtml(spec.name)}"
          >
            <div class="formula-autocomplete-title"><code>${escapeHtml(spec.signature)}</code></div>
            <div class="formula-autocomplete-summary">${escapeHtml(spec.summary)}</div>
          </button>
        `,
      )
      .join("");
  } else {
    elements.formulaAutocomplete.hidden = true;
    elements.formulaAutocomplete.innerHTML = "";
    ui.formulaAutocompleteIndex = 0;
  }

  elements.formulaAssist.hidden =
    elements.formulaSignature.hidden && elements.formulaAutocomplete.hidden;
}

function insertTextIntoFormulaInput(text, { replaceStart = null, replaceEnd = null } = {}) {
  const start =
    replaceStart ?? elements.formulaInput.selectionStart ?? elements.formulaInput.value.length;
  const end = replaceEnd ?? elements.formulaInput.selectionEnd ?? start;
  const currentValue = elements.formulaInput.value;
  const nextValue = `${currentValue.slice(0, start)}${text}${currentValue.slice(end)}`;
  const nextCursor = start + text.length;
  elements.formulaInput.value = nextValue;
  elements.formulaInput.setSelectionRange(nextCursor, nextCursor);
  syncFormulaPreview(nextValue);
}

function applySelectedFormulaAutocomplete() {
  const context = getFormulaAutocompleteContext(
    elements.formulaInput.value,
    getFormulaInputCursor(),
  );
  if (!context) {
    return false;
  }

  const match = context.matches[ui.formulaAutocompleteIndex] ?? context.matches[0] ?? null;
  if (!match) {
    return false;
  }

  const currentValue = elements.formulaInput.value;
  const nextSuffix = currentValue.slice(context.end);
  const insertion = nextSuffix.startsWith("(") ? match.name : `${match.name}()`;
  insertTextIntoFormulaInput(insertion, {
    replaceStart: context.start,
    replaceEnd: context.end,
  });

  if (!nextSuffix.startsWith("(")) {
    const cursor = context.start + match.name.length + 1;
    elements.formulaInput.setSelectionRange(cursor, cursor);
  }

  renderFormulaAssist();
  return true;
}

function shouldInsertFormulaReference() {
  return (
    document.activeElement === elements.formulaInput &&
    !elements.formulaInput.hidden &&
    elements.formulaInput.value.trimStart().startsWith("=")
  );
}

function insertFormulaReference(ref) {
  if (!shouldInsertFormulaReference()) {
    return false;
  }

  insertTextIntoFormulaInput(ref);
  elements.formulaInput.focus();
  return true;
}

function doesConditionalOperatorUseValue(operator) {
  return operator !== "is_empty" && operator !== "is_not_empty";
}

function getConditionalValueFieldMeta(operator) {
  switch (operator) {
    case "starts_with":
      return {
        label: "Prefix",
        placeholder: "Starts with",
      };
    case "ends_with":
      return {
        label: "Suffix",
        placeholder: "Ends with",
      };
    case "greater_than":
    case "greater_or_equal":
    case "less_than":
    case "less_or_equal":
      return {
        label: "Threshold",
        placeholder: "Number, date, or text",
      };
    default:
      return {
        label: "Value",
        placeholder: "Value to match",
      };
  }
}

function setFormatFillPopoverOpen(open) {
  ui.formatFillPopoverOpen = open;
  elements.formatFillPopover.hidden = !open;
  elements.formatFillButton.setAttribute("aria-expanded", open ? "true" : "false");
  elements.formatFillButton.classList.toggle("is-active", open);
}

function setRevisionModalOpen(open) {
  ui.revisionModalOpen = open;
  elements.revisionModalOverlay.hidden = !open;
  if (!open) {
    focusGrid();
  }
}

function getRevisionLabel(revision, fallbackIndex) {
  const label = String(revision?.label ?? "").trim();
  return label || `Revision ${fallbackIndex + 1}`;
}

function resetConditionalRuleDragState(shouldRender = false) {
  const hadState = ui.conditionalRuleDragId !== null || ui.conditionalRuleDrop !== null;
  ui.conditionalRuleDragId = null;
  ui.conditionalRuleDrop = null;
  if (shouldRender && hadState && ui.state && ui.conditionalFormattingOpen) {
    render(ui.state);
  }
}

function getConditionalRuleDropTarget(event): ConditionalRuleDrop | null {
  if (!(event.target instanceof HTMLElement)) {
    return null;
  }

  const card = event.target.closest("[data-conditional-rule-id]");
  if (!(card instanceof HTMLElement)) {
    return null;
  }

  const rect = card.getBoundingClientRect();
  return {
    ruleId: card.dataset.conditionalRuleId ?? "",
    edge: event.clientY < rect.top + rect.height / 2 ? "before" : "after",
  };
}

function getConditionalRuleDestinationIndex(rules, draggingRuleId, dropTarget) {
  if (!dropTarget?.ruleId) {
    return -1;
  }

  const fromIndex = rules.findIndex((rule) => rule.id === draggingRuleId);
  const overIndex = rules.findIndex((rule) => rule.id === dropTarget.ruleId);
  if (fromIndex < 0 || overIndex < 0) {
    return -1;
  }

  let destinationIndex = overIndex;
  if (dropTarget.edge === "after") {
    destinationIndex += 1;
  }
  if (destinationIndex > fromIndex) {
    destinationIndex -= 1;
  }

  return Math.max(0, Math.min(destinationIndex, rules.length - 1));
}

function getActiveCellStyle(state) {
  if (!state?.activeSheet) {
    return {};
  }

  return service.getCellStyle(state.activeSheet.id, state.selection.row, state.selection.col);
}

function getColumnWidth(sheet, col) {
  const width = Number(sheet.colWidths[col]);
  return Number.isFinite(width) && width > 0 ? width : 110;
}

function getRowHeight(sheet, row) {
  const height = Number(sheet?.rowHeights?.[row]);
  return Number.isFinite(height) && height > 0 ? height : 30;
}

function getColumnDisplayLabel(sheet, col) {
  const customLabel = String(sheet?.columnLabels?.[col] ?? "").trim();
  return customLabel || columnIndexToLabel(col);
}

function getGridColumnDisplayLabel(sheet, col) {
  const columnLabel = getColumnDisplayLabel(sheet, col);
  const frozenRows = Math.max(0, Number(sheet?.freeze?.rows ?? 0));
  const candidateRows = frozenRows > 0 ? Array.from({ length: frozenRows }, (_, row) => row) : [0];
  const header = candidateRows
    .map((row) => {
      const cell = sheet?.cells?.[toCellKey(row, col)] ?? null;
      return String(cell?.value ?? cell?.raw ?? "").trim();
    })
    .find(Boolean);

  return header ? `${columnLabel} · ${header}` : columnLabel;
}

function hasCustomColumnLabel(sheet, col) {
  return String(sheet?.columnLabels?.[col] ?? "").trim() !== "";
}

function isStructuredSheet(sheet) {
  return sheet?.mode === "structured" && !!sheet.structured;
}

function getStructuredFields(sheet) {
  if (!isStructuredSheet(sheet)) {
    return [];
  }

  return [...(sheet.structured.fields ?? [])].sort((left, right) => left.col - right.col);
}

function getStructuredFieldByColumn(sheet, col) {
  return getStructuredFields(sheet).find((field) => field.col === col) ?? null;
}

function clearPendingHeaderSort() {
  if (ui.pendingHeaderSort != null) {
    globalThis.clearTimeout(ui.pendingHeaderSort);
    ui.pendingHeaderSort = null;
  }
}

function getVisibleSortDirection(state, col, field = null) {
  if (isStructuredSheet(state?.activeSheet)) {
    return state?.activeStructuredView?.sort?.fieldId === field?.id
      ? state.activeStructuredView.sort.direction
      : null;
  }

  const freeformSort = ui.freeformSortStateBySheetId[state?.activeSheet?.id ?? ""];
  return freeformSort?.col === col ? freeformSort.direction : null;
}

function sortColumn(col, direction) {
  const state = ui.state;
  if (!state?.activeSheet) {
    return;
  }

  if (!isStructuredSheet(state.activeSheet)) {
    ui.freeformSortStateBySheetId[state.activeSheet.id] = {
      col,
      direction,
    };
  }

  service.sortByColumn(col, direction);
}

function toggleSortForColumn(col) {
  const state = ui.state;
  if (!state?.activeSheet) {
    return;
  }

  const field = isStructuredSheet(state.activeSheet)
    ? getStructuredFieldByColumn(state.activeSheet, col)
    : null;
  const currentDirection = getVisibleSortDirection(state, col, field);
  const nextDirection = currentDirection === "asc" ? "desc" : "asc";
  sortColumn(col, nextDirection);
}

function getFormulaField(state) {
  return getSelectedStructuredField(state);
}

function getFormulaControlKind(state) {
  const type = getFormulaField(state)?.type;
  if (type === "select" || type === "link") {
    return "select";
  }
  if (type === "multi_select") {
    return "multi_select";
  }
  if (type === "checkbox") {
    return "checkbox";
  }
  return "input";
}

function isTextFormulaField(field) {
  return !field || ["text", "long_text", "formula", "lookup", "grid_lookup"].includes(field.type);
}

function getFormulaControl() {
  if (!elements.formulaMultiSelectWrap.hidden) {
    return elements.formulaMultiSelectAdd;
  }

  if (!elements.formulaCheckboxWrap.hidden) {
    return elements.formulaCheckbox;
  }

  return elements.formulaSelect.hidden ? elements.formulaInput : elements.formulaSelect;
}

function blurFormulaControls() {
  if (document.activeElement === elements.formulaInput) {
    elements.formulaInput.blur();
  }
  if (document.activeElement === elements.formulaSelect) {
    elements.formulaSelect.blur();
  }
  if (
    document.activeElement instanceof HTMLElement &&
    document.activeElement.closest("#formula-multi-select-wrap")
  ) {
    document.activeElement.blur();
  }
  if (document.activeElement === elements.formulaCheckbox) {
    elements.formulaCheckbox.blur();
  }
}

function focusFormulaEditor({ selectAll = false, initialValue = null } = {}) {
  const control = getFormulaControl();
  if (!(control instanceof HTMLElement)) {
    return;
  }

  setGridInteractionActive(true);
  control.focus();

  if (control === elements.formulaSelect || control === elements.formulaCheckbox) {
    return;
  }

  if (typeof initialValue === "string") {
    elements.formulaInput.value = initialValue;
  }

  if (!selectAll && typeof initialValue !== "string") {
    return;
  }

  try {
    if (typeof initialValue === "string") {
      const end = initialValue.length;
      elements.formulaInput.setSelectionRange(end, end);
    } else {
      elements.formulaInput.select();
    }
  } catch {
    // Some input types do not support programmatic selection ranges.
  }
}

function getOrderedStructuredFields(sheet, view) {
  const fields = getStructuredFields(sheet);
  if (!view) {
    return fields;
  }

  const fieldMap = new Map(fields.map((field) => [field.id, field]));
  const ordered = [];

  for (const fieldId of view.fieldOrder ?? []) {
    const field = fieldMap.get(fieldId);
    if (field) {
      ordered.push(field);
      fieldMap.delete(fieldId);
    }
  }

  for (const field of fieldMap.values()) {
    ordered.push(field);
  }

  return ordered;
}

function getVisibleStructuredFields(sheet, view) {
  const hidden = new Set(view?.hiddenFieldIds ?? []);
  return getOrderedStructuredFields(sheet, view).filter((field) => !hidden.has(field.id));
}

function getStructuredRecordRows(sheet, view) {
  if (!isStructuredSheet(sheet)) {
    return [];
  }

  const fields = getStructuredFields(sheet);
  const fieldMap = new Map(fields.map((field) => [field.id, field]));
  let rows = Object.keys(sheet.structured.recordIdsByRow ?? {})
    .map((rowText) => Number.parseInt(rowText, 10))
    .filter(Number.isInteger)
    .sort((left, right) => left - right);

  for (const filter of view?.filters ?? []) {
    const field = fieldMap.get(filter.fieldId);
    if (!field) {
      continue;
    }

    rows = rows.filter((row) => matchesStructuredViewFilter(sheet, row, field, filter));
  }

  if (view?.sort?.fieldId) {
    const field = fieldMap.get(view.sort.fieldId);
    if (field) {
      rows.sort((leftRow, rightRow) => {
        const leftValue = getStructuredComparableValue(sheet, leftRow, field);
        const rightValue = getStructuredComparableValue(sheet, rightRow, field);
        return compareStructuredValues(leftValue, rightValue, view.sort.direction);
      });
    }
  }

  return rows;
}

function getNextStructuredRecordRowIndex(sheet) {
  if (!isStructuredSheet(sheet)) {
    return 0;
  }

  const rows = Object.keys(sheet.structured.recordIdsByRow ?? {})
    .map((rowText) => Number.parseInt(rowText, 10))
    .filter(Number.isInteger);

  if (rows.length === 0) {
    return 0;
  }

  return Math.max(...rows) + 1;
}

function addStructuredRecordFromGrid() {
  const state = ui.state;
  const sheet = state?.activeSheet;
  if (!isStructuredSheet(sheet)) {
    return;
  }

  const nextRow = getNextStructuredRecordRowIndex(sheet);
  const firstVisibleField = getVisibleStructuredFields(sheet, state.activeStructuredView)[0];
  const nextCol = firstVisibleField?.col ?? 0;

  ui.recordPanelOpen = false;
  service.addStructuredRecord({});
  service.setSelection({
    row: nextRow,
    col: nextCol,
    rowEnd: nextRow,
    colEnd: nextCol,
  });
  focusGrid();
}

function advanceSelectionAfterCommit() {
  const state = ui.state;
  const sheet = state?.activeSheet;
  if (!sheet) {
    return;
  }

  if (isStructuredSheet(sheet)) {
    const visibleRows = getStructuredRecordRows(sheet, state.activeStructuredView);
    const currentVisibleIndex = visibleRows.indexOf(state.selection.row);
    const isLastVisibleRow =
      visibleRows.length === 0 || currentVisibleIndex === visibleRows.length - 1;

    if (isLastVisibleRow) {
      addStructuredRecordFromGrid();
      return;
    }

    moveSelection(state.selection.row + 1, state.selection.col);
    return;
  }

  if (state.selection.row === sheet.rowCount - 1) {
    const nextRow = sheet.rowCount;
    service.insertRow(nextRow);
    service.setSelection({
      row: nextRow,
      col: state.selection.col,
      rowEnd: nextRow,
      colEnd: state.selection.col,
    });
    focusGrid();
    return;
  }

  moveSelection(state.selection.row + 1, state.selection.col);
}

function getStructuredCellRawValue(sheet, row, field) {
  return service.getStructuredFieldRawValue(sheet.id, row, field.id);
}

function getStructuredCellDisplayValue(sheet, row, field) {
  return service.getStructuredFieldDisplayValue(sheet.id, row, field.id);
}

function getStructuredComparableValue(sheet, row, field) {
  if (
    field.type === "link" ||
    field.type === "lookup" ||
    field.type === "grid_ref" ||
    field.type === "grid_lookup"
  ) {
    return getStructuredCellDisplayValue(sheet, row, field);
  }
  return getStructuredCellRawValue(sheet, row, field);
}

function formatStructuredDate(value) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    return String(value);
  }

  return date.toLocaleDateString(undefined, {
    year: "numeric",
    month: "short",
    day: "numeric",
  });
}

function formatStructuredDateTime(value) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    return String(value);
  }

  return date.toLocaleString(undefined, {
    year: "numeric",
    month: "short",
    day: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}

function formatFormulaErrorMessage(errorCode) {
  switch (String(errorCode ?? "")) {
    case "#DIV/0!":
      return "Division by zero.";
    case "#CYCLE!":
      return "Circular reference detected.";
    case "#ERROR!":
      return "Formula could not be evaluated.";
    case "#NAME?":
      return "Unknown function or reference.";
    default:
      return String(errorCode ?? "");
  }
}

function getUrlDisplayLabel(value) {
  try {
    const parsed = new URL(value);
    return parsed.hostname || parsed.toString();
  } catch {
    return String(value);
  }
}

function getStructuredCellInputType(field) {
  if (
    field?.type === "number" ||
    field?.type === "currency" ||
    field?.type === "percent" ||
    field?.type === "rating" ||
    field?.type === "duration"
  ) {
    return "number";
  }
  if (field?.type === "phone") {
    return "tel";
  }
  if (field?.type === "date") {
    return "date";
  }
  if (field?.type === "email") {
    return "email";
  }
  if (field?.type === "url") {
    return "url";
  }
  return "text";
}

function isStructuredCellInlineEditable(field) {
  return (
    Boolean(field) &&
    !["lookup", "grid_lookup", "created_time", "updated_time", "auto_number", "image"].includes(
      field.type,
    )
  );
}

function getStructuredCellEditorMarkup(sheet, row, field) {
  const raw = getStructuredCellRawValue(sheet, row, field);
  const safeRaw = escapeHtml(raw);

  if (field.type === "checkbox") {
    return {
      classes: ["has-inline-editor"],
      markup: `
        <label class="cell-inline-checkbox" data-cell-editor-control="true">
          <input
            class="cell-inline-checkbox-input"
            data-cell-editor-control="true"
            data-cell-editor-kind="checkbox"
            type="checkbox"
            ${raw === "TRUE" ? "checked" : ""}
          />
          <span>${raw === "TRUE" ? "Yes" : "No"}</span>
        </label>
      `,
    };
  }

  if (field.type === "select" || field.type === "link" || field.type === "grid_ref") {
    const options =
      field.type === "link"
        ? service
            .getStructuredLinkOptions(sheet.id, field.id)
            .map(
              (option) =>
                `<option value="${escapeHtml(option.recordId)}"${option.recordId === raw ? " selected" : ""}>${escapeHtml(option.label)}</option>`,
            )
        : field.type === "grid_ref"
          ? service
              .getStructuredGridReferenceOptions(sheet.id, field.id)
              .map(
                (option) =>
                  `<option value="${escapeHtml(option.value)}"${option.value === raw ? " selected" : ""}>${escapeHtml(option.label)}</option>`,
              )
          : (field.options ?? []).map(
              (option) =>
                `<option value="${escapeHtml(option)}"${option === raw ? " selected" : ""}>${escapeHtml(option)}</option>`,
            );

    return {
      classes: ["has-inline-editor"],
      markup: `
        <select class="cell-inline-select" data-cell-editor-control="true" data-cell-editor-kind="${
          field.type === "link" || field.type === "grid_ref" ? field.type : "select"
        }">
          <option value=""></option>
          ${options.join("")}
        </select>
      `,
    };
  }

  if (field.type === "multi_select") {
    const selectedOptions = parseStructuredMultiSelectValues(raw);
    const availableOptions = (field.options ?? []).filter(
      (option) => !selectedOptions.includes(option),
    );

    return {
      classes: ["has-inline-editor", "has-chip-stack"],
      markup: `
        <div class="cell-inline-multi-select" data-cell-editor-control="true">
          <div class="cell-chip-stack">
            ${
              selectedOptions.length > 0
                ? selectedOptions
                    .map(
                      (option) => `
                        <button
                          class="surface-choice-token"
                          type="button"
                          data-cell-editor-control="true"
                          data-action="remove-cell-multi-select"
                          data-choice="${escapeHtml(option)}"
                        >
                          <span>${escapeHtml(option)}</span>
                          <span aria-hidden="true">×</span>
                        </button>
                      `,
                    )
                    .join("")
                : '<span class="cell-inline-empty">No options selected</span>'
            }
          </div>
          <select class="cell-inline-select" data-cell-editor-control="true" data-cell-editor-kind="multi_select_add">
            <option value="">${availableOptions.length > 0 ? "Add option..." : "No more options"}</option>
            ${availableOptions
              .map(
                (option) => `<option value="${escapeHtml(option)}">${escapeHtml(option)}</option>`,
              )
              .join("")}
          </select>
        </div>
      `,
    };
  }

  if (!isStructuredCellInlineEditable(field)) {
    return null;
  }

  return {
    classes: ["has-inline-editor"],
    markup: `
      <input
        class="cell-inline-input"
        data-cell-editor-control="true"
        data-cell-editor-kind="input"
        type="${getStructuredCellInputType(field)}"
        value="${safeRaw}"
        autocomplete="off"
        spellcheck="false"
      />
    `,
  };
}

function getStructuredCellMarkup(sheet, row, field, { editing = false } = {}) {
  if (editing) {
    return (
      getStructuredCellEditorMarkup(sheet, row, field) ?? {
        classes: [],
        markup: "",
      }
    );
  }

  const display = getStructuredCellDisplayValue(sheet, row, field);
  const raw = getStructuredCellRawValue(sheet, row, field);
  if (!display) {
    return {
      classes: [],
      markup: "",
    };
  }

  switch (field.type) {
    case "checkbox":
      return {
        classes: ["has-chip"],
        markup: `<span class="cell-chip ${display === "Yes" ? "cell-chip-success" : "cell-chip-muted"}">${escapeHtml(display)}</span>`,
      };
    case "select":
      return {
        classes: ["has-chip"],
        markup: `<span class="cell-chip cell-chip-select">${escapeHtml(display)}</span>`,
      };
    case "multi_select": {
      const selectedOptions = parseStructuredMultiSelectValues(raw);
      return {
        classes: ["has-chip", "has-chip-stack"],
        markup: `<span class="cell-chip-stack">${selectedOptions
          .map((option) => `<span class="cell-chip cell-chip-select">${escapeHtml(option)}</span>`)
          .join("")}</span>`,
      };
    }
    case "link":
    case "grid_ref":
      return {
        classes: ["has-chip"],
        markup: `<span class="cell-chip cell-chip-link">${escapeHtml(display)}</span>`,
      };
    case "lookup":
    case "grid_lookup":
      return {
        classes: ["has-chip"],
        markup: `<span class="cell-chip cell-chip-muted">${escapeHtml(display)}</span>`,
      };
    case "date":
      return {
        classes: ["has-chip"],
        markup: `<span class="cell-chip cell-chip-date">${escapeHtml(formatStructuredDate(display))}</span>`,
      };
    case "url": {
      const safeUrl = sanitizeUrl(raw);
      if (!safeUrl) {
        return {
          classes: ["has-chip"],
          markup: `<span class="cell-chip cell-chip-muted">${escapeHtml(display)}</span>`,
        };
      }

      return {
        classes: ["has-chip"],
        markup: `<a class="cell-chip cell-chip-link" href="${escapeHtml(safeUrl)}" target="_blank" rel="noreferrer noopener">${escapeHtml(getUrlDisplayLabel(display))}</a>`,
      };
    }
    case "email":
      return {
        classes: ["has-chip"],
        markup: `<a class="cell-chip cell-chip-email" href="mailto:${escapeHtml(raw)}">${escapeHtml(display)}</a>`,
      };
    case "image": {
      const safeImageSrc = sanitizeImageUrl(raw);
      if (!safeImageSrc) {
        return {
          classes: ["has-chip"],
          markup: `<span class="cell-chip cell-chip-muted">Invalid image URL</span>`,
        };
      }

      return {
        classes: ["cell-image"],
        markup: `<div class="cell-image-frame"><img src="${escapeHtml(safeImageSrc)}" alt="${escapeHtml(field.name)}" loading="lazy" referrerpolicy="no-referrer" /></div>`,
      };
    }
    case "created_time":
    case "updated_time":
      return {
        classes: ["has-chip"],
        markup: `<span class="cell-chip cell-chip-muted">${escapeHtml(formatStructuredDateTime(display))}</span>`,
      };
    case "number":
    case "currency":
    case "percent":
    case "duration":
      return {
        classes: ["cell-number"],
        markup: `<span class="cell-number-value">${escapeHtml(display)}</span>`,
      };
    case "rating":
      return {
        classes: ["has-chip"],
        markup: `<span class="cell-chip cell-chip-select">${escapeHtml(display)}</span>`,
      };
    case "phone":
      return {
        classes: ["has-chip"],
        markup: `<a class="cell-chip cell-chip-link" href="tel:${escapeHtml(raw)}">${escapeHtml(display)}</a>`,
      };
    case "auto_number":
      return {
        classes: ["has-chip"],
        markup: `<span class="cell-chip cell-chip-muted">${escapeHtml(display)}</span>`,
      };
    case "formula":
      return {
        classes: ["has-chip"],
        markup: `<span class="cell-chip cell-chip-formula">${escapeHtml(display)}</span>`,
      };
    default:
      return {
        classes: [],
        markup: escapeHtml(display),
      };
  }
}

function compareStructuredValues(left, right, direction = "asc") {
  const leftNumber = Number(left);
  const rightNumber = Number(right);
  const bothNumeric = Number.isFinite(leftNumber) && Number.isFinite(rightNumber);

  let result = 0;
  if (bothNumeric) {
    result = leftNumber - rightNumber;
  } else {
    result = String(left).localeCompare(String(right), undefined, {
      numeric: true,
      sensitivity: "base",
    });
  }

  return direction === "desc" ? -result : result;
}

function parseStructuredFilterComparableValue(value) {
  const text = String(value ?? "").trim();
  if (!text) {
    return null;
  }

  const numeric = Number(text);
  if (Number.isFinite(numeric)) {
    return {
      kind: "number",
      value: numeric,
    };
  }

  const timestamp = Date.parse(text);
  if (Number.isFinite(timestamp)) {
    return {
      kind: "date",
      value: timestamp,
    };
  }

  return {
    kind: "text",
    value: text.toLowerCase(),
  };
}

function matchesStructuredViewFilter(sheet, row, field, filter) {
  const display = getStructuredCellDisplayValue(sheet, row, field);
  const comparable = getStructuredComparableValue(sheet, row, field);
  const rawText = String(comparable ?? "").trim();
  const displayText = String(display ?? "").trim();

  if (filter.operator === "is_empty") {
    return rawText === "";
  }

  if (filter.operator === "is_not_empty") {
    return rawText !== "";
  }

  if (!displayText) {
    return false;
  }

  if (filter.operator === "contains") {
    return displayText.toLowerCase().includes(String(filter.value ?? "").toLowerCase());
  }

  if (filter.operator === "does_not_contain") {
    return !displayText.toLowerCase().includes(String(filter.value ?? "").toLowerCase());
  }

  if (filter.operator === "equals") {
    return (
      displayText.localeCompare(String(filter.value ?? ""), undefined, {
        sensitivity: "base",
      }) === 0
    );
  }

  if (filter.operator === "not_equals") {
    return (
      displayText.localeCompare(String(filter.value ?? ""), undefined, {
        sensitivity: "base",
      }) !== 0
    );
  }

  if (filter.operator === "starts_with") {
    return displayText.toLowerCase().startsWith(String(filter.value ?? "").toLowerCase());
  }

  if (filter.operator === "ends_with") {
    return displayText.toLowerCase().endsWith(String(filter.value ?? "").toLowerCase());
  }

  const left = parseStructuredFilterComparableValue(comparable);
  const right = parseStructuredFilterComparableValue(filter.value);
  if (!left || !right || left.kind !== right.kind) {
    return false;
  }

  switch (filter.operator) {
    case "greater_than":
      return left.value > right.value;
    case "greater_or_equal":
      return left.value >= right.value;
    case "less_than":
      return left.value < right.value;
    case "less_or_equal":
      return left.value <= right.value;
    default:
      return false;
  }
}

function formatFieldTypeLabel(type) {
  if (type === "url") {
    return "URL";
  }
  if (type === "grid_ref") {
    return "Grid Cell";
  }
  if (type === "grid_lookup") {
    return "Grid Lookup";
  }

  return String(type ?? "text")
    .replaceAll("_", " ")
    .replace(/\b\w/g, (match) => match.toUpperCase());
}

function doesFieldTypeUseChoices(type) {
  return type === "select" || type === "multi_select";
}

function doesFieldTypeUseRelatedSheet(type) {
  return type === "link" || type === "grid_ref";
}

function doesFieldTypeUseLookup(type) {
  return type === "lookup" || type === "grid_lookup";
}

function getStructuredSheetOptions(currentSheetId) {
  return (ui.state?.workbook.sheets ?? []).filter(
    (sheet) => sheet.id !== currentSheetId && isStructuredSheet(sheet),
  );
}

function getGridSheetOptions(currentSheetId) {
  return (ui.state?.workbook.sheets ?? []).filter(
    (sheet) => sheet.id !== currentSheetId && !isStructuredSheet(sheet),
  );
}

function getLookupSourceFields(sheet) {
  return getStructuredFields(sheet).filter(
    (field) => field.type === "link" || field.type === "grid_ref",
  );
}

function getLookupTargetFields(linkField) {
  const relatedSheet = (ui.state?.workbook.sheets ?? []).find(
    (sheet) => sheet.id === linkField?.relatedSheetId,
  );
  if (linkField?.type === "grid_ref" && relatedSheet && !isStructuredSheet(relatedSheet)) {
    return Array.from({ length: relatedSheet.colCount }, (_, col) => ({
      id: String(col),
      name: getGridColumnDisplayLabel(relatedSheet, col),
      col,
    }));
  }
  return isStructuredSheet(relatedSheet) ? getStructuredFields(relatedSheet) : [];
}

function parseStructuredMultiSelectValues(rawValue) {
  const text = String(rawValue ?? "").trim();
  if (!text) {
    return [];
  }

  if (text.startsWith("[") && text.endsWith("]")) {
    try {
      const parsed = JSON.parse(text);
      if (Array.isArray(parsed)) {
        return Array.from(
          new Set(parsed.map((entry) => String(entry ?? "").trim()).filter(Boolean)),
        );
      }
    } catch {
      return [];
    }
  }

  return Array.from(
    new Set(
      text
        .split(",")
        .map((entry) => entry.trim())
        .filter(Boolean),
    ),
  );
}

function formatConditionalOperatorLabel(operator) {
  switch (operator) {
    case "contains":
      return "Contains";
    case "does_not_contain":
      return "Does Not Contain";
    case "equals":
      return "Is";
    case "not_equals":
      return "Is Not";
    case "starts_with":
      return "Starts With";
    case "ends_with":
      return "Ends With";
    case "greater_than":
      return "Is Greater Than";
    case "greater_or_equal":
      return "Is Greater Than or Equal To";
    case "less_than":
      return "Is Less Than";
    case "less_or_equal":
      return "Is Less Than or Equal To";
    case "is_empty":
      return "Is Empty";
    case "is_not_empty":
      return "Is Not Empty";
    default:
      return "Contains";
  }
}

function formatConditionalRangeLabel(range) {
  const startRow = range?.startRow ?? range?.minRow ?? 0;
  const endRow = range?.endRow ?? range?.maxRow ?? startRow;
  const startCol = range?.startCol ?? range?.minCol ?? 0;
  const endCol = range?.endCol ?? range?.maxCol ?? startCol;
  const start = toA1(startRow, startCol);
  const end = toA1(endRow, endCol);
  return start === end ? start : `${start}:${end}`;
}

function formatSelectionLabel(selection) {
  return formatConditionalRangeLabel(getSelectionBounds(selection));
}

function syncConditionalFormatEditor(form) {
  if (!(form instanceof HTMLFormElement)) {
    return;
  }

  const operatorInput = form.querySelector('[name="operator"]');
  const valueField = form.querySelector("[data-conditional-value-field]");
  const valueLabel = form.querySelector('[for="conditional-value"]');
  const valueInput = form.querySelector("#conditional-value");
  const operator = operatorInput instanceof HTMLSelectElement ? operatorInput.value : "contains";
  const meta = getConditionalValueFieldMeta(operator);

  if (valueField instanceof HTMLElement) {
    valueField.hidden = !doesConditionalOperatorUseValue(operator);
  }

  if (valueLabel instanceof HTMLLabelElement) {
    valueLabel.textContent = meta.label;
  }

  if (valueInput instanceof HTMLInputElement) {
    valueInput.placeholder = meta.placeholder;
  }
}

function parseStructuredFieldOptionsState(input) {
  if (!(input instanceof HTMLInputElement) || !input.value) {
    return [];
  }

  try {
    const parsed = JSON.parse(input.value);
    return Array.isArray(parsed)
      ? parsed.map((option) => String(option).trim()).filter(Boolean)
      : [];
  } catch {
    return [];
  }
}

function syncStructuredFieldEditor(form) {
  if (!(form instanceof HTMLFormElement)) {
    return;
  }

  const typeInput = form.querySelector('[name="field_type"]');
  const optionsStateInput = form.querySelector('[name="field_options_state"]');
  const selectedType = typeInput instanceof HTMLSelectElement ? typeInput.value : "text";
  const choicesField = form.querySelector("[data-field-choices]");
  const choicesPreview = form.querySelector("[data-field-choices-preview]");
  const relatedSheetField = form.querySelector("[data-field-related-sheet]");
  const relatedSheetInput = form.querySelector('[name="field_related_sheet_id"]');
  const relatedSheetLabel = form.querySelector('[for="structured-field-related-sheet"]');
  const lookupConfigField = form.querySelector("[data-field-lookup-config]");
  const lookupFieldInput = form.querySelector('[name="field_lookup_field_id"]');
  const lookupTargetInput = form.querySelector('[name="field_lookup_target_field_id"]');
  const currentChoices = parseStructuredFieldOptionsState(optionsStateInput);

  if (choicesField instanceof HTMLElement) {
    choicesField.hidden = !doesFieldTypeUseChoices(selectedType);
  }

  if (relatedSheetField instanceof HTMLElement) {
    relatedSheetField.hidden = !doesFieldTypeUseRelatedSheet(selectedType);
  }

  if (
    doesFieldTypeUseRelatedSheet(selectedType) &&
    relatedSheetInput instanceof HTMLSelectElement &&
    ui.state?.activeSheet
  ) {
    const currentRelatedSheetValue = relatedSheetInput.value;
    const targets =
      selectedType === "grid_ref"
        ? getGridSheetOptions(ui.state.activeSheet.id)
        : getStructuredSheetOptions(ui.state.activeSheet.id);
    relatedSheetInput.innerHTML = [
      `<option value="">${selectedType === "grid_ref" ? "Choose source grid..." : "Choose table..."}</option>`,
      ...targets.map(
        (sheet) => `<option value="${escapeHtml(sheet.id)}">${escapeHtml(sheet.name)}</option>`,
      ),
    ].join("");
    relatedSheetInput.value = targets.some((sheet) => sheet.id === currentRelatedSheetValue)
      ? currentRelatedSheetValue
      : "";
  }

  if (relatedSheetLabel instanceof HTMLLabelElement) {
    relatedSheetLabel.textContent = selectedType === "grid_ref" ? "Source Grid" : "Related Table";
  }

  if (lookupConfigField instanceof HTMLElement) {
    lookupConfigField.hidden = !doesFieldTypeUseLookup(selectedType);
  }

  if (
    doesFieldTypeUseLookup(selectedType) &&
    lookupFieldInput instanceof HTMLSelectElement &&
    lookupTargetInput instanceof HTMLSelectElement &&
    ui.state?.activeSheet
  ) {
    const sourceFields = getLookupSourceFields(ui.state.activeSheet).filter((field) =>
      selectedType === "grid_lookup" ? field.type === "grid_ref" : field.type === "link",
    );
    const currentSourceValue = lookupFieldInput.value;
    const sourceField = sourceFields.find((field) => field.id === currentSourceValue);
    const targetFields = getLookupTargetFields(sourceField);
    const currentTargetValue = lookupTargetInput.value;
    lookupFieldInput.innerHTML = [
      `<option value="">${
        sourceFields.length > 0
          ? selectedType === "grid_lookup"
            ? "Choose grid cell field..."
            : "Choose link field..."
          : selectedType === "grid_lookup"
            ? "Add a Grid Cell field first..."
            : "Add a link field first..."
      }</option>`,
      ...sourceFields.map(
        (field) => `<option value="${escapeHtml(field.id)}">${escapeHtml(field.name)}</option>`,
      ),
    ].join("");
    lookupFieldInput.disabled = sourceFields.length === 0;
    lookupFieldInput.value = sourceFields.some((field) => field.id === currentSourceValue)
      ? currentSourceValue
      : "";
    lookupTargetInput.innerHTML = [
      `<option value="">${
        sourceField
          ? targetFields.length > 0
            ? selectedType === "grid_lookup"
              ? "Choose grid column..."
              : "Choose target field..."
            : "No target fields available"
          : sourceFields.length > 0
            ? selectedType === "grid_lookup"
              ? "Choose grid cell field first..."
              : "Choose link field first..."
            : selectedType === "grid_lookup"
              ? "Add a Grid Cell field first..."
              : "Add a link field first..."
      }</option>`,
      ...targetFields.map(
        (field) => `<option value="${escapeHtml(field.id)}">${escapeHtml(field.name)}</option>`,
      ),
    ].join("");
    lookupTargetInput.disabled = !(sourceField && targetFields.length > 0);
    lookupTargetInput.value = targetFields.some((field) => field.id === currentTargetValue)
      ? currentTargetValue
      : "";
  }

  if (choicesPreview instanceof HTMLElement) {
    const previewChoices = currentChoices
      .map(
        (choice) =>
          `<button class="surface-choice-token" type="button" data-action="remove-choice" data-choice="${escapeHtml(choice)}"><span>${escapeHtml(choice)}</span><span aria-hidden="true">×</span></button>`,
      )
      .join("");
    choicesPreview.innerHTML = previewChoices;
    choicesPreview.hidden = !doesFieldTypeUseChoices(selectedType) || currentChoices.length === 0;
  }
}

function isEditableTarget(target) {
  return (
    target instanceof HTMLElement &&
    !!target.closest('input, textarea, select, [contenteditable="true"]')
  );
}

function isFullColumnSelection(selection, sheet, col) {
  const bounds = getSelectionBounds(selection);
  return (
    bounds.minRow === 0 &&
    bounds.maxRow === sheet.rowCount - 1 &&
    col >= bounds.minCol &&
    col <= bounds.maxCol
  );
}

function isFullRowSelection(selection, sheet, row) {
  const bounds = getSelectionBounds(selection);
  return (
    bounds.minCol === 0 &&
    bounds.maxCol === sheet.colCount - 1 &&
    row >= bounds.minRow &&
    row <= bounds.maxRow
  );
}

function getFullColumnSelectionRange(state, col = null) {
  const sheet = state?.activeSheet;
  if (!sheet) {
    return null;
  }

  const bounds = getSelectionBounds(state.selection);
  if (bounds.minRow !== 0 || bounds.maxRow !== sheet.rowCount - 1) {
    return null;
  }

  if (col != null && (col < bounds.minCol || col > bounds.maxCol)) {
    return null;
  }

  return {
    startCol: bounds.minCol,
    endCol: bounds.maxCol,
    count: bounds.maxCol - bounds.minCol + 1,
  };
}

function getColumnDeleteRangeForTarget(target) {
  if (!ui.state || !target) {
    return null;
  }

  const col = target.kind === "col" ? target.index : target.kind === "cell" ? target.col : null;
  if (col == null) {
    return null;
  }

  return getFullColumnSelectionRange(ui.state, col) ?? { startCol: col, endCol: col, count: 1 };
}

function getFullRowSelectionRange(state, row = null) {
  const sheet = state?.activeSheet;
  if (!sheet) {
    return null;
  }

  const bounds = getSelectionBounds(state.selection);
  if (bounds.minCol !== 0 || bounds.maxCol !== sheet.colCount - 1) {
    return null;
  }

  if (row != null && (row < bounds.minRow || row > bounds.maxRow)) {
    return null;
  }

  return {
    startRow: bounds.minRow,
    endRow: bounds.maxRow,
    count: bounds.maxRow - bounds.minRow + 1,
  };
}

function getRowDeleteRangeForTarget(target) {
  if (!ui.state || !target) {
    return null;
  }

  const row = target.kind === "row" ? target.index : target.kind === "cell" ? target.row : null;
  if (row == null) {
    return null;
  }

  return getFullRowSelectionRange(ui.state, row) ?? { startRow: row, endRow: row, count: 1 };
}

function setResizeHint(nextHint) {
  const previousHint = ui.resizeHint;
  const sameHint = previousHint?.kind === nextHint?.kind && previousHint?.index === nextHint?.index;

  if (sameHint) {
    return;
  }

  ui.resizeHint = nextHint;
  if (ui.state) {
    render(ui.state);
  }
}

function hideDragPreview() {
  ui.dragPreview.hidden = true;
  ui.dragPreview.textContent = "";
}

function updateDragPreview(reorder) {
  if (!reorder) {
    hideDragPreview();
    return;
  }

  const sourceLabel =
    reorder.kind === "col"
      ? getColumnDisplayLabel(ui.state?.activeSheet, reorder.fromIndex)
      : reorder.kind === "row"
        ? `Row ${reorder.fromIndex + 1}`
        : (ui.state?.workbook.sheets[reorder.fromIndex]?.name ?? `Sheet ${reorder.fromIndex + 1}`);
  const destinationLabel =
    reorder.kind === "col"
      ? getColumnDisplayLabel(ui.state?.activeSheet, reorder.overIndex)
      : reorder.kind === "row"
        ? `Row ${reorder.overIndex + 1}`
        : (ui.state?.workbook.sheets[reorder.overIndex]?.name ?? `Sheet ${reorder.overIndex + 1}`);

  ui.dragPreview.textContent =
    reorder.kind === "col"
      ? `Move ${sourceLabel} to ${reorder.dropEdge === "before" ? "before" : "after"} ${destinationLabel}`
      : reorder.kind === "row"
        ? `Move ${sourceLabel} ${reorder.dropEdge === "before" ? "above" : "below"} ${destinationLabel}`
        : `Move ${sourceLabel} to ${reorder.dropEdge === "before" ? "before" : "after"} ${destinationLabel}`;
  ui.dragPreview.hidden = false;
  ui.dragPreview.style.left = `${reorder.pointerX + 18}px`;
  ui.dragPreview.style.top = `${reorder.pointerY + 18}px`;
}

function resetHeaderSelectionAnchor() {
  ui.headerSelectionAnchor = null;
}

function selectColumn(col, extend = false) {
  const state = ui.state;
  const sheet = state?.activeSheet;
  if (!sheet) {
    return;
  }

  const maxRow = sheet.rowCount - 1;
  const clampedCol = Math.max(0, Math.min(col, sheet.colCount - 1));
  const anchor =
    extend && ui.headerSelectionAnchor?.kind === "col"
      ? ui.headerSelectionAnchor.index
      : clampedCol;

  ui.headerSelectionAnchor = {
    kind: "col",
    index: anchor,
  };
  ui.persistentRangeSelection = extend && anchor !== clampedCol;
  service.setSelection({
    row: 0,
    col: Math.min(anchor, clampedCol),
    rowEnd: maxRow,
    colEnd: Math.max(anchor, clampedCol),
  });
}

function selectRow(row, extend = false) {
  const state = ui.state;
  const sheet = state?.activeSheet;
  if (!sheet) {
    return;
  }

  const maxCol = sheet.colCount - 1;
  const clampedRow = Math.max(0, Math.min(row, sheet.rowCount - 1));
  const anchor =
    extend && ui.headerSelectionAnchor?.kind === "row"
      ? ui.headerSelectionAnchor.index
      : clampedRow;

  ui.headerSelectionAnchor = {
    kind: "row",
    index: anchor,
  };
  ui.persistentRangeSelection = extend && anchor !== clampedRow;
  service.setSelection({
    row: Math.min(anchor, clampedRow),
    col: 0,
    rowEnd: Math.max(anchor, clampedRow),
    colEnd: maxCol,
  });
}

function resolveReorderTarget(kind, event): ReorderTarget | null {
  const target = document.elementFromPoint(event.clientX, event.clientY);
  if (!(target instanceof HTMLElement)) {
    return null;
  }

  if (kind === "col") {
    const header = target.closest("th[data-col]");
    if (!(header instanceof HTMLElement)) {
      return null;
    }
    const rect = header.getBoundingClientRect();
    return {
      index: Number.parseInt(header.dataset.col, 10),
      dropEdge: event.clientX < rect.left + rect.width / 2 ? "before" : "after",
    };
  }

  if (kind === "sheet") {
    const sheetTab = target.closest("button[data-sheet-id]");
    if (!(sheetTab instanceof HTMLElement)) {
      return null;
    }
    const rect = sheetTab.getBoundingClientRect();
    return {
      index: Number.parseInt(sheetTab.dataset.sheetIndex, 10),
      dropEdge: event.clientX < rect.left + rect.width / 2 ? "before" : "after",
    };
  }

  const rowLabel = target.closest("td.row-label");
  if (!(rowLabel instanceof HTMLElement)) {
    return null;
  }
  const rect = rowLabel.getBoundingClientRect();
  return {
    index: Number.parseInt(rowLabel.dataset.row, 10),
    dropEdge: event.clientY < rect.top + rect.height / 2 ? "before" : "after",
  };
}

function getGridCellFromPoint(clientX, clientY) {
  const target = document.elementFromPoint(clientX, clientY);
  const cell = target instanceof HTMLElement ? target.closest("td.cell") : null;
  if (!(cell instanceof HTMLElement)) {
    return null;
  }

  const row = Number.parseInt(cell.dataset.row, 10);
  const col = Number.parseInt(cell.dataset.col, 10);
  if (!Number.isInteger(row) || !Number.isInteger(col)) {
    return null;
  }

  return {
    row,
    col,
  };
}

function getReorderDestinationIndex(reorder) {
  const state = ui.state;
  const sheet = state?.activeSheet;
  if (!state || (!sheet && reorder.kind !== "sheet")) {
    return reorder.fromIndex;
  }

  let nextIndex = reorder.overIndex;
  if (reorder.dropEdge === "before") {
    if (reorder.fromIndex < reorder.overIndex) {
      nextIndex -= 1;
    }
  } else if (reorder.fromIndex > reorder.overIndex) {
    nextIndex += 1;
  }

  const upperBound =
    reorder.kind === "col"
      ? sheet.colCount - 1
      : reorder.kind === "row"
        ? sheet.rowCount - 1
        : state.workbook.sheets.length - 1;
  return Math.max(0, Math.min(nextIndex, upperBound));
}

function getSelectedStructuredField(state) {
  if (!isStructuredSheet(state?.activeSheet)) {
    return null;
  }

  return (
    getStructuredFieldByColumn(state.activeSheet, state.selection.col) ??
    getOrderedStructuredFields(state.activeSheet, state.activeStructuredView)[0] ??
    null
  );
}

function closeContextMenu() {
  ui.contextMenu = null;
  elements.contextMenu.hidden = true;
  elements.contextMenu.innerHTML = "";
}

function setSelectionForContextTarget(target) {
  if (!ui.state?.activeSheet || !target) {
    return;
  }

  if (target.kind === "col") {
    if (getFullColumnSelectionRange(ui.state, target.index)) {
      return;
    }
    selectColumn(target.index, false);
    return;
  }

  if (target.kind === "row") {
    if (getFullRowSelectionRange(ui.state, target.index)) {
      return;
    }
    selectRow(target.index, false);
    return;
  }

  if (target.kind === "cell") {
    resetHeaderSelectionAnchor();
    ui.persistentRangeSelection = false;
    service.setSelection({
      row: target.row,
      col: target.col,
      rowEnd: target.row,
      colEnd: target.col,
    });
  }
}

function getContextMenuItems(target) {
  if (!target) {
    return [];
  }

  if (target.kind === "sheet-create") {
    return [
      { action: "create-sheet-grid", label: "New Grid" },
      { action: "create-sheet-table", label: "New Table" },
    ];
  }

  if (target.kind === "sheet") {
    const items: ContextMenuItem[] = [{ action: "rename-sheet", label: "Rename Sheet" }];
    if ((ui.state?.workbook.sheets.length ?? 0) > 1) {
      items.push({ action: "delete-sheet", label: "Delete Sheet", danger: true });
    }
    return items;
  }

  if (target.kind === "col") {
    const deleteRange = getColumnDeleteRangeForTarget(target);
    return [
      { action: "sort-col-asc", label: "Sort A-Z" },
      { action: "sort-col-desc", label: "Sort Z-A" },
      { action: "insert-col-before", label: "Insert Column Left" },
      { action: "insert-col-after", label: "Insert Column Right" },
      {
        action: "delete-col",
        label: deleteRange && deleteRange.count > 1 ? "Delete Columns" : "Delete Column",
        danger: true,
      },
    ];
  }

  if (target.kind === "row") {
    const deleteRange = getRowDeleteRangeForTarget(target);
    return [
      { action: "insert-row-before", label: "Insert Row Above" },
      { action: "insert-row-after", label: "Insert Row Below" },
      {
        action: "delete-row",
        label: deleteRange && deleteRange.count > 1 ? "Delete Rows" : "Delete Row",
        danger: true,
      },
    ];
  }

  return [
    { action: "sort-col-asc", label: "Sort A-Z" },
    { action: "sort-col-desc", label: "Sort Z-A" },
    { action: "insert-row-after", label: "Insert Row Below" },
    {
      action: "delete-row",
      label: getRowDeleteRangeForTarget(target)?.count > 1 ? "Delete Rows" : "Delete Row",
      danger: true,
    },
    { action: "insert-col-after", label: "Insert Column Right" },
    {
      action: "delete-col",
      label: getColumnDeleteRangeForTarget(target)?.count > 1 ? "Delete Columns" : "Delete Column",
      danger: true,
    },
  ];
}

function openContextMenu(target, event) {
  if (!target) {
    closeContextMenu();
    return;
  }

  setSelectionForContextTarget(target);
  ui.contextMenu = target;
  const items = getContextMenuItems(target);
  elements.contextMenu.innerHTML = items
    .map(
      (item) =>
        `<button type="button" class="context-menu-item${item.danger ? " is-danger" : ""}" data-menu-action="${item.action}">${escapeHtml(item.label)}</button>`,
    )
    .join("");
  elements.contextMenu.hidden = false;

  const menuWidth = 220;
  const menuHeight = items.length * 38 + 12;
  const maxLeft = window.innerWidth - menuWidth - 12;
  const maxTop = window.innerHeight - menuHeight - 12;
  const left = Math.max(12, Math.min(event.clientX, maxLeft));
  const top = Math.max(12, Math.min(event.clientY, maxTop));

  elements.contextMenu.style.left = `${left}px`;
  elements.contextMenu.style.top = `${top}px`;
}

function runContextMenuAction(action, target) {
  if (!target) {
    return;
  }

  switch (action) {
    case "create-sheet-grid":
      service.addSheet("");
      break;
    case "create-sheet-table":
      service.addStructuredSheet("");
      break;
    case "rename-sheet": {
      const nextName = globalThis.prompt("Rename sheet", target.name ?? "");
      if (!nextName) {
        break;
      }
      service.renameSheet(target.sheetId, nextName);
      break;
    }
    case "delete-sheet":
      if ((ui.state?.workbook.sheets.length ?? 0) > 1) {
        service.removeSheet(target.sheetId);
      }
      break;
    case "sort-col-asc":
      sortColumn(target.kind === "col" ? target.index : target.col, "asc");
      break;
    case "sort-col-desc":
      sortColumn(target.kind === "col" ? target.index : target.col, "desc");
      break;
    case "insert-row-before":
      service.insertRow(target.kind === "row" ? target.index : target.row);
      break;
    case "insert-row-after":
      service.insertRow((target.kind === "row" ? target.index : target.row) + 1);
      break;
    case "delete-row": {
      const range = getRowDeleteRangeForTarget(target);
      if (range) {
        service.deleteRows(range.startRow, range.endRow);
      }
      break;
    }
    case "insert-col-before":
      service.insertCol(target.kind === "col" ? target.index : target.col);
      break;
    case "insert-col-after":
      service.insertCol((target.kind === "col" ? target.index : target.col) + 1);
      break;
    case "delete-col": {
      const range = getColumnDeleteRangeForTarget(target);
      if (range) {
        service.deleteCols(range.startCol, range.endCol);
      }
      break;
    }
    default:
      break;
  }
}

function render(state) {
  if (!state?.activeSheet) {
    return;
  }

  renderInspector();
  renderToolbarState(state);
  renderRevisions(state);
  renderWorkbookLibrary();
  renderSheetTabs(state);
  renderFormulaBar(state);
  renderGrid(state);
  renderStructuredSurface(state);
  renderComments(state);
  renderDetails(state);
  renderRecordPanel(state);
}

function renderInspector() {
  const isComments = ui.openPanel === "comments";
  const isDetails = ui.openPanel === "details";

  elements.inspectorPanel.hidden = !isComments && !isDetails;
  elements.commentsPanel.hidden = !isComments;
  elements.detailsPanel.hidden = !isDetails;

  elements.toggleCommentsButton.classList.toggle("is-active", isComments);
  elements.toggleDetailsButton.classList.toggle("is-active", isDetails);
}

function renderToolbarState(state) {
  const workbookName = state.workbook.name || "Untitled Workbook";
  if (document.activeElement !== elements.workbookTitleInput) {
    elements.workbookTitleInput.value = workbookName;
  }
  elements.workbookTitleInput.title = workbookName;
  document.title = `${workbookName} - MikroSheets`;
  elements.undoButton.disabled = !state.canUndo;
  elements.redoButton.disabled = !state.canRedo;
  elements.openRevisionModalButton.disabled = state.workbook.revisions.length === 0;
  const structured = isStructuredSheet(state.activeSheet);
  const activeView = state.activeStructuredView;
  const conditionalFormatCount = structured
    ? 0
    : service.getConditionalFormats(state.activeSheet.id).length;
  const activeCellStyle = getActiveCellStyle(state);
  const selectedKey = toCellKey(state.selection.row, state.selection.col);
  const selectedThread = (state.activeSheet.comments[selectedKey] ?? []) as Array<{
    resolved?: boolean;
  }>;
  const threads = Object.values(state.activeSheet.comments ?? {}) as Array<
    Array<{ resolved?: boolean }>
  >;
  const openCommentCount = threads.reduce(
    (count, thread) =>
      count + thread.filter((comment) => comment && comment.resolved !== true).length,
    0,
  );

  elements.convertStructuredButton.hidden = false;
  elements.convertStructuredButton.textContent = structured ? "Turn Into Grid" : "Turn Into Table";
  elements.structuredViewSelect.hidden = !structured;
  elements.addGridViewButton.hidden = !structured;
  elements.addRecordButton.hidden = !structured;
  elements.displayFormatToolbar.hidden = structured;
  elements.gridFormatToolbar.hidden = structured;
  elements.clearSortButton.hidden = !structured;
  elements.freezeHeaderButton.hidden = structured;
  elements.freezeFirstColButton.hidden = structured;
  elements.displayFormatSelect.hidden = structured;
  elements.structuredViewSelect.disabled = !structured;
  elements.addGridViewButton.disabled = !structured;
  elements.addRecordButton.disabled = !structured;
  elements.formatBoldButton.disabled = structured;
  elements.formatItalicButton.disabled = structured;
  elements.formatFillSelect.disabled = structured;
  elements.formatFillButton.disabled = structured;
  elements.formatFillSwatches.innerHTML = renderFillSwatchesMarkup({
    selectedFill: activeCellStyle.fill ?? "",
    action: "set-grid-fill",
    includeClear: true,
    disabled: structured,
  });
  elements.formatFillButtonSwatch.style.setProperty(
    "--swatch-color",
    getGridFillColor(activeCellStyle.fill) || "transparent",
  );
  elements.formatFillButtonSwatch.classList.toggle("is-clear", !activeCellStyle.fill);
  elements.alignLeftButton.disabled = structured;
  elements.alignCenterButton.disabled = structured;
  elements.alignRightButton.disabled = structured;
  elements.displayFormatSelect.disabled = structured;
  elements.conditionalFormatButton.hidden = structured;
  elements.conditionalFormatButton.disabled = structured;
  elements.clearSortButton.disabled = !structured || !activeView?.sort;
  elements.freezeHeaderButton.disabled = structured;
  elements.freezeFirstColButton.disabled = structured;
  elements.commentButton.textContent = selectedThread.length > 0 ? "Comment" : "Add Comment";
  elements.toggleCommentsButton.innerHTML =
    openCommentCount > 0
      ? `<svg class="icon" aria-hidden="true"><use href="#icon-message-square"></use></svg><span class="header-btn-count">${openCommentCount}</span>`
      : '<svg class="icon" aria-hidden="true"><use href="#icon-message-square"></use></svg>';
  elements.toggleCommentsButton.setAttribute(
    "aria-label",
    openCommentCount > 0 ? `Comments, ${openCommentCount} open` : "Comments",
  );
  elements.toggleCommentsButton.title =
    openCommentCount > 0 ? `Comments (${openCommentCount} open)` : "Comments";
  elements.toggleCommentsButton.classList.toggle("has-comments", openCommentCount > 0);
  elements.conditionalFormatButton.innerHTML =
    conditionalFormatCount > 0
      ? `Rules <span class="header-btn-count">${conditionalFormatCount}</span>`
      : "Rules";
  elements.conditionalFormatButton.classList.toggle("is-active", ui.conditionalFormattingOpen);
  elements.formatBoldButton.classList.toggle("is-active", activeCellStyle.bold === true);
  elements.formatItalicButton.classList.toggle("is-active", activeCellStyle.italic === true);
  elements.alignLeftButton.classList.toggle("is-active", activeCellStyle.align === "left");
  elements.alignCenterButton.classList.toggle("is-active", activeCellStyle.align === "center");
  elements.alignRightButton.classList.toggle("is-active", activeCellStyle.align === "right");
  elements.formatFillSelect.value = activeCellStyle.fill ?? "";
  elements.displayFormatSelect.value = activeCellStyle.format ?? "auto";
  setFormatFillPopoverOpen(ui.formatFillPopoverOpen && !structured);
  const savedSummary = state.persistenceError
    ? `Save failed — changes may not persist`
    : `Saved ${formatRelativeTimestamp(state.workbook.metadata.updatedAt)}`;
  elements.toolbarSummaryMeta.textContent = structured
    ? `${activeView?.name ?? "View"} · ${state.activeSheet.structured.fields.length} fields · ${savedSummary} · ${openCommentCount} comments · ${state.workbook.revisions.length} revisions`
    : `${formatSelectionLabel(state.selection)} · ${conditionalFormatCount} rules · ${savedSummary} · ${openCommentCount} comments · ${state.workbook.revisions.length} revisions`;

  if (!structured) {
    elements.structuredViewSelect.innerHTML = '<option value="">Views</option>';
    return;
  }

  const options = [...(state.activeSheet.structured.views ?? [])]
    .map((view) => `<option value="${escapeHtml(view.id)}">${escapeHtml(view.name)}</option>`)
    .join("");
  elements.structuredViewSelect.innerHTML = options;
  elements.structuredViewSelect.value = activeView?.id ?? "";
}

function formatRelativeTimestamp(value) {
  const timestamp = Date.parse(String(value ?? ""));
  if (!Number.isFinite(timestamp)) {
    return "locally";
  }

  const elapsedSeconds = Math.max(0, Math.round((Date.now() - timestamp) / 1000));
  if (elapsedSeconds < 5) {
    return "just now";
  }
  if (elapsedSeconds < 60) {
    return `${elapsedSeconds}s ago`;
  }
  const elapsedMinutes = Math.round(elapsedSeconds / 60);
  if (elapsedMinutes < 60) {
    return `${elapsedMinutes}m ago`;
  }
  return new Date(timestamp).toLocaleString();
}

function renderRevisions(state) {
  const revisions = [...state.workbook.revisions].reverse();

  if (!ui.revisionModalOpen) {
    elements.revisionModalOverlay.hidden = true;
  }

  if (revisions.length === 0) {
    elements.revisionModalList.innerHTML =
      '<div class="revision-empty">No saved revisions yet. Use the bookmark button to create one.</div>';
    return;
  }

  elements.revisionModalList.innerHTML = revisions
    .map(
      (revision, index) => `
        <article class="revision-item">
          <div class="revision-item-copy">
            <h3>${escapeHtml(getRevisionLabel(revision, index))}</h3>
            <p>${escapeHtml(new Date(revision.createdAt).toLocaleString())}</p>
          </div>
          <button
            class="button button-primary"
            type="button"
            data-action="restore-revision"
            data-revision-id="${escapeHtml(revision.id)}"
          >
            Restore
          </button>
        </article>
      `,
    )
    .join("");
}

function getFilteredWorkbookRecords() {
  const query = elements.workbookLibrarySearch.value.trim().toLowerCase();
  return ui.workbookRecords.filter((record) =>
    [record?.name, record?.workbook?.name]
      .filter((value): value is string => typeof value === "string")
      .some((value) => value.toLowerCase().includes(query)),
  );
}

function syncWorkbookLibrarySelection(records = getFilteredWorkbookRecords()) {
  if (records.some((record) => record.id === ui.workbookLibrarySelectionId)) {
    return;
  }

  ui.workbookLibrarySelectionId =
    records.find((record) => record.id === activeWorkbookRecordId)?.id ?? records[0]?.id ?? null;
}

function selectWorkbookLibraryRecord(recordId: string) {
  ui.workbookLibrarySelectionId = recordId;
  renderWorkbookLibrary();
}

function moveWorkbookLibrarySelection(delta: number) {
  const records = getFilteredWorkbookRecords();
  if (records.length === 0) {
    ui.workbookLibrarySelectionId = null;
    renderWorkbookLibrary();
    return;
  }

  const currentIndex = Math.max(
    0,
    records.findIndex((record) => record.id === ui.workbookLibrarySelectionId),
  );
  const nextIndex = Math.max(0, Math.min(records.length - 1, currentIndex + delta));
  ui.workbookLibrarySelectionId = records[nextIndex]?.id ?? records[0].id;
  renderWorkbookLibrary();
}

function openSelectedWorkbookRecord() {
  const recordId = ui.workbookLibrarySelectionId;
  if (recordId) {
    void openWorkbookRecord(recordId);
  }
}

function handleWorkbookLibraryKeydown(event: KeyboardEvent) {
  if (!elements.workbookLibraryDialog.open) {
    return;
  }

  if (event.key === "ArrowDown") {
    event.preventDefault();
    moveWorkbookLibrarySelection(1);
    return;
  }

  if (event.key === "ArrowUp") {
    event.preventDefault();
    moveWorkbookLibrarySelection(-1);
    return;
  }

  if (event.key === "Enter") {
    event.preventDefault();
    openSelectedWorkbookRecord();
  }
}

function renderWorkbookLibrary() {
  const records = getFilteredWorkbookRecords();
  syncWorkbookLibrarySelection(records);

  if (records.length === 0) {
    elements.workbookLibraryList.innerHTML =
      '<div class="revision-empty">No workbooks match the current search.</div>';
    return;
  }

  elements.workbookLibraryList.innerHTML = records
    .map((record) => {
      const active = record.id === activeWorkbookRecordId;
      const selected = record.id === ui.workbookLibrarySelectionId;
      return `
        <article
          class="workbook-library-item"
          data-active="${active}"
          data-selected="${selected}"
          role="option"
          aria-selected="${selected}"
        >
          <button
            class="workbook-library-open"
            type="button"
            data-action="open-workbook"
            data-workbook-id="${escapeHtml(record.id)}"
          >
            <span>${escapeHtml(record.name)}</span>
            <small>${active ? "Open now" : `Saved ${escapeHtml(formatRelativeTimestamp(record.updatedAt))}`} · ${record.workbook.sheets.length} sheets</small>
          </button>
          <div class="workbook-library-item-actions">
            <button class="icon-btn" type="button" data-action="rename-workbook" data-workbook-id="${escapeHtml(record.id)}" aria-label="Rename workbook" title="Rename">Aa</button>
            <button class="icon-btn" type="button" data-action="duplicate-workbook" data-workbook-id="${escapeHtml(record.id)}" aria-label="Duplicate workbook" title="Duplicate">${iconUse("copy")}</button>
            <button class="icon-btn danger-btn" type="button" data-action="delete-workbook" data-workbook-id="${escapeHtml(record.id)}" aria-label="Delete workbook" title="Delete">${iconUse("trash")}</button>
          </div>
        </article>
      `;
    })
    .join("");

  elements.workbookLibraryList
    .querySelector<HTMLElement>('[data-selected="true"]')
    ?.scrollIntoView({ block: "nearest" });
}

function renderSheetTabs(state) {
  const tabs = state.workbook.sheets
    .map((sheet, index) => {
      const classes = ["sheet-tab"];
      if (sheet.id === state.activeSheet.id) {
        classes.push("active");
      }
      if (ui.reorder?.kind === "sheet" && ui.reorder.fromIndex === index) {
        classes.push("is-drag-source");
      }
      if (ui.reorder?.kind === "sheet" && ui.reorder.overIndex === index) {
        classes.push("is-drop-target");
        classes.push(
          ui.reorder.dropEdge === "before" ? "is-drop-target-before" : "is-drop-target-after",
        );
      }
      return `<button type="button" class="${classes.join(" ")}" data-sheet-id="${escapeHtml(sheet.id)}" data-sheet-index="${index}" title="${escapeHtml(`${sheet.name} · Right-click for sheet actions. Drag to reorder.`)}">${escapeHtml(sheet.name)}</button>`;
    })
    .join("");

  elements.sheetTabs.innerHTML = `${tabs}<button type="button" class="sheet-tab add icon-btn" data-action="add-sheet" aria-label="Add sheet" title="Add sheet">${iconUse("plus")}</button>`;
}

function renderFormulaBar(state) {
  const cellAddress = formatSelectionLabel(state.selection);
  elements.formulaLabel.textContent = cellAddress;
  const field = getFormulaField(state);
  const selectedCell =
    state.activeSheet.cells[toCellKey(state.selection.row, state.selection.col)] ?? null;
  const rawValue = field
    ? service.getStructuredFieldRawValue(state.activeSheet.id, state.selection.row, field.id)
    : service.getCellRawValue(state.activeSheet.id, state.selection.row, state.selection.col);
  const controlKind = getFormulaControlKind(state);
  const isReadOnly =
    field?.type === "created_time" ||
    field?.type === "updated_time" ||
    field?.type === "auto_number" ||
    field?.type === "lookup" ||
    field?.type === "grid_lookup";
  const showsImageUpload = field?.type === "image";
  const formulaErrorMessage =
    typeof selectedCell?.raw === "string" &&
    selectedCell.raw.trimStart().startsWith("=") &&
    selectedCell.error
      ? formatFormulaErrorMessage(selectedCell.error)
      : "";
  const showFormulaError =
    Boolean(formulaErrorMessage) && document.activeElement !== elements.formulaInput;

  elements.formulaLabel.htmlFor =
    controlKind === "select"
      ? "formula-select"
      : controlKind === "multi_select"
        ? "formula-multi-select-add"
        : controlKind === "checkbox"
          ? "formula-checkbox"
          : "formula-input";
  elements.formulaInput.hidden = controlKind !== "input";
  elements.formulaSelect.hidden = controlKind !== "select";
  elements.formulaMultiSelectWrap.hidden = controlKind !== "multi_select";
  elements.formulaCheckboxWrap.hidden = controlKind !== "checkbox";
  elements.formulaActions.hidden = !showsImageUpload;
  elements.formulaCheckbox.disabled = isReadOnly;
  elements.formulaSelect.disabled = isReadOnly;
  elements.formulaMultiSelectAdd.disabled = isReadOnly;
  elements.formulaInput.readOnly = isReadOnly;
  elements.formulaPreview.hidden = true;
  elements.formulaInput.classList.remove("is-rich-preview");
  elements.formulaError.hidden = !showFormulaError;
  elements.formulaError.textContent = formulaErrorMessage;

  if (controlKind === "checkbox") {
    elements.formulaCheckbox.checked = rawValue === "TRUE";
    return;
  }

  if (controlKind === "select") {
    const linkOptions =
      field?.type === "link"
        ? service.getStructuredLinkOptions(state.activeSheet.id, field.id)
        : [];
    const gridReferenceOptions =
      field?.type === "grid_ref"
        ? service.getStructuredGridReferenceOptions(state.activeSheet.id, field.id)
        : [];
    const options = [
      '<option value=""></option>',
      ...(field?.type === "link"
        ? linkOptions.map(
            (option) =>
              `<option value="${escapeHtml(option.recordId)}">${escapeHtml(option.label)}</option>`,
          )
        : field?.type === "grid_ref"
          ? gridReferenceOptions.map(
              (option) =>
                `<option value="${escapeHtml(option.value)}">${escapeHtml(option.label)}</option>`,
            )
          : (field.options ?? []).map(
              (option) => `<option value="${escapeHtml(option)}">${escapeHtml(option)}</option>`,
            )),
    ];
    elements.formulaSelect.innerHTML = options.join("");
    elements.formulaSelect.value = String(rawValue ?? "");
    return;
  }

  if (controlKind === "multi_select") {
    const selectedOptions = parseStructuredMultiSelectValues(rawValue);
    const availableOptions = (field.options ?? []).filter(
      (option) => !selectedOptions.includes(option),
    );
    const optionMarkup = [
      `<option value="">${availableOptions.length > 0 ? "Add option..." : "No more options"}</option>`,
      ...availableOptions.map(
        (option) => `<option value="${escapeHtml(option)}">${escapeHtml(option)}</option>`,
      ),
    ];

    elements.formulaMultiSelectAdd.innerHTML = optionMarkup.join("");
    elements.formulaMultiSelectAdd.value = "";
    elements.formulaMultiSelectList.innerHTML = selectedOptions
      .map(
        (option) =>
          `<button class="surface-choice-token" type="button" data-action="remove-formula-multi-select" data-choice="${escapeHtml(option)}"><span>${escapeHtml(option)}</span><span aria-hidden="true">×</span></button>`,
      )
      .join("");
    return;
  }

  elements.formulaInput.type =
    field?.type === "number"
      ? "number"
      : field?.type === "date"
        ? "date"
        : field?.type === "email"
          ? "email"
          : field?.type === "url"
            ? "url"
            : "text";

  if (ui.ignoreFormulaRender) {
    if (isTextFormulaField(field)) {
      syncFormulaPreview(elements.formulaInput.value);
    } else {
      elements.formulaPreview.hidden = true;
      elements.formulaInput.classList.remove("is-rich-preview");
    }
    return;
  }

  if (field?.type === "grid_ref") {
    const selectedOption = service
      .getStructuredGridReferenceOptions(state.activeSheet.id, field.id)
      .find((option) => option.value === rawValue);
    elements.formulaInput.value = selectedOption?.label ?? String(rawValue ?? "");
    elements.formulaPreview.hidden = true;
    elements.formulaInput.classList.remove("is-rich-preview");
    return;
  }

  elements.formulaInput.value = String(rawValue ?? "");
  if (isTextFormulaField(field)) {
    syncFormulaPreview(rawValue);
  } else {
    elements.formulaPreview.hidden = true;
    elements.formulaInput.classList.remove("is-rich-preview");
  }
}

function renderGrid(state) {
  const sheet = state.activeSheet;
  const structured = isStructuredSheet(sheet);
  const activeView = state.activeStructuredView;
  const maxRenderedRows = 600;
  const visibleRows = structured
    ? getStructuredRecordRows(sheet, activeView).slice(0, maxRenderedRows)
    : buildVisibleRows(sheet, state.selection, maxRenderedRows);
  const freezeRows = sheet.freeze.rows;
  const freezeCols = structured ? 0 : sheet.freeze.cols;
  const selectionBounds = getSelectionBounds(state.selection);
  const hasRange =
    state.selection.row !== state.selection.rowEnd ||
    state.selection.col !== state.selection.colEnd;
  const visibleFields = structured ? getVisibleStructuredFields(sheet, activeView) : [];
  const hasColumnSelection =
    selectionBounds.minRow === 0 && selectionBounds.maxRow === sheet.rowCount - 1;
  const hasRowSelection =
    selectionBounds.minCol === 0 && selectionBounds.maxCol === sheet.colCount - 1;
  const showRange =
    ui.gridInteractionActive &&
    hasRange &&
    (ui.dragging !== null || ui.persistentRangeSelection || hasColumnSelection || hasRowSelection);
  const fillPreviewRange = ui.fillDrag?.targetBounds ?? null;
  const showFillHandle =
    ui.gridInteractionActive && !hasColumnSelection && !hasRowSelection && ui.fillDrag == null;

  elements.gridScroll.hidden = false;

  const frozenOffsets = [];
  let offset = 56;
  const columnIndexes = structured ? visibleFields.map((field) => field.col) : [];
  for (let col = 0; col < freezeCols; col += 1) {
    frozenOffsets[col] = offset;
    offset += getColumnWidth(sheet, structured ? columnIndexes[col] : col);
  }

  const frozenRowOffsets = [];
  let topOffset = 30;
  for (let row = 0; row < freezeRows; row += 1) {
    frozenRowOffsets[row] = topOffset;
    topOffset += getRowHeight(sheet, row);
  }

  let headerHtml = '<thead><tr><th class="corner"></th>';
  const columns = structured
    ? visibleFields
    : Array.from({ length: sheet.colCount }, (_, col) => col);
  for (const column of columns) {
    const col = structured ? column.col : column;
    const width = getColumnWidth(sheet, col);
    const frozenClass = col < freezeCols ? "frozen-col" : "";
    const frozenStyle = col < freezeCols ? `left:${frozenOffsets[col]}px;z-index:5;` : "";
    const dragClasses = ["column-header"];
    const sortDirection = getVisibleSortDirection(state, col, structured ? column : null);
    if (ui.reorder?.kind === "col" && ui.reorder.fromIndex === col) {
      dragClasses.push("is-drag-source");
    }
    if (ui.reorder?.kind === "col" && ui.reorder.overIndex === col) {
      dragClasses.push("is-drop-target");
      dragClasses.push(
        ui.reorder.dropEdge === "before" ? "is-drop-target-before" : "is-drop-target-after",
      );
    }
    if (ui.resizeHint?.kind === "col" && ui.resizeHint.index === col) {
      dragClasses.push("is-resize-ready");
    }
    if (
      ui.gridInteractionActive &&
      hasColumnSelection &&
      isFullColumnSelection(state.selection, sheet, col)
    ) {
      dragClasses.push("is-axis-selected");
    }
    const selectedFieldClass =
      structured && ui.gridInteractionActive && state.selection.col === col
        ? "is-selected-field"
        : "";
    if (sortDirection) {
      dragClasses.push("is-sorted");
    }
    const defaultLabel = columnIndexToLabel(col);
    const customLabel = getColumnDisplayLabel(sheet, col);
    const headerTitle = structured
      ? `${column.name} · Click to sort and edit in schema. Right-click for column actions. Drag to move. Drag the edge to resize.`
      : `${customLabel} · Click to sort. Right-click for column actions. Double-click to rename heading. Drag to move. Drag the edge to resize.`;
    const nextSortDirection = sortDirection === "asc" ? "desc" : "asc";
    const sortButtonLabel = sortDirection
      ? `Sorted ${sortDirection === "asc" ? "A-Z" : "Z-A"}. Sort ${nextSortDirection === "asc" ? "A-Z" : "Z-A"}`
      : "Sort A-Z";
    const sortButton = `<button class="column-sort-button${sortDirection ? " is-active" : ""}" type="button" data-action="sort-column" data-col="${col}" data-direction="${nextSortDirection}" aria-label="${escapeHtml(sortButtonLabel)}" title="${escapeHtml(sortButtonLabel)}"><span aria-hidden="true">${sortDirection === "desc" ? "↓" : "↑"}</span></button>`;
    const label = structured
      ? `<div class="field-header"><div class="field-header-top"><span class="field-header-name">${escapeHtml(column.name)}</span>${sortButton}</div><div class="field-header-meta"><span class="field-type-pill">${escapeHtml(formatFieldTypeLabel(column.type))}</span>${sheet.structured?.primaryFieldId === column.id ? '<span class="field-type-pill is-primary">Primary</span>' : ""}</div></div>`
      : hasCustomColumnLabel(sheet, col)
        ? `<div class="freeform-header"><div class="freeform-header-top"><span class="freeform-header-name">${escapeHtml(customLabel)}</span>${sortButton}</div><span class="freeform-header-meta">${escapeHtml(defaultLabel)}</span></div>`
        : `<div class="freeform-header"><div class="freeform-header-top"><span class="freeform-header-name">${escapeHtml(defaultLabel)}</span>${sortButton}</div></div>`;
    headerHtml += `<th class="${[frozenClass, selectedFieldClass, ...dragClasses].filter(Boolean).join(" ")}" style="min-width:${width}px;max-width:${width}px;${frozenStyle}" data-col="${col}" title="${escapeHtml(headerTitle)}">${label}</th>`;
  }
  headerHtml += "</tr></thead>";

  let bodyHtml = "<tbody>";
  let currentGroup = "__ungrouped__";
  const groupField =
    structured && activeView?.groupFieldId
      ? (getStructuredFields(sheet).find((field) => field.id === activeView.groupFieldId) ?? null)
      : null;
  for (const row of visibleRows) {
    if (structured && groupField) {
      const groupValue = getStructuredCellDisplayValue(sheet, row, groupField) || "Empty";
      if (groupValue !== currentGroup) {
        currentGroup = groupValue;
        bodyHtml += `<tr class="group-row"><td colspan="${columns.length + 1}">${escapeHtml(groupValue)}</td></tr>`;
      }
    }

    const rowHeight = getRowHeight(sheet, row);
    const rowLabelClasses = ["row-label"];
    const rowLabelStyles = [`height:${rowHeight}px`];
    if (row < freezeRows) {
      rowLabelClasses.push("frozen-row");
      rowLabelStyles.push(`top:${frozenRowOffsets[row]}px`);
      rowLabelStyles.push("z-index:8");
    }
    if (ui.resizeHint?.kind === "row" && ui.resizeHint.index === row) {
      rowLabelClasses.push("is-resize-ready");
    }
    if (ui.reorder?.kind === "row" && ui.reorder.fromIndex === row) {
      rowLabelClasses.push("is-drag-source");
    }
    if (ui.reorder?.kind === "row" && ui.reorder.overIndex === row) {
      rowLabelClasses.push("is-drop-target");
      rowLabelClasses.push(
        ui.reorder.dropEdge === "before" ? "is-drop-target-before" : "is-drop-target-after",
      );
    }
    if (
      ui.gridInteractionActive &&
      hasRowSelection &&
      isFullRowSelection(state.selection, sheet, row)
    ) {
      rowLabelClasses.push("is-axis-selected");
    }

    bodyHtml += `<tr><td class="${rowLabelClasses.join(" ")}" style="${rowLabelStyles.join(";")}" data-row="${row}" title="${escapeHtml(`Row ${row + 1} · Right-click for row actions. Drag to move. Drag the edge to resize.`)}">${row + 1}</td>`;

    for (const column of columns) {
      const col = structured ? column.col : column;
      const key = toCellKey(row, col);
      const cell = sheet.cells[key] ?? null;
      const selected =
        ui.gridInteractionActive && row === state.selection.row && col === state.selection.col;
      const canInlineEditStructuredCell =
        structured &&
        selected &&
        !hasRange &&
        ui.gridInteractionActive &&
        isStructuredCellInlineEditable(column);
      const display = structured
        ? getStructuredCellDisplayValue(sheet, row, column)
        : getCellDisplayValue(cell);
      const structuredCellContent = structured
        ? getStructuredCellMarkup(sheet, row, column, {
            editing: canInlineEditStructuredCell,
          })
        : null;
      const freeformStyle = structured
        ? {}
        : service.getEffectiveCellStyle(state.activeSheet.id, row, col);
      const commentThread = sheet.comments[key] ?? [];
      const hasComments = commentThread.length > 0;
      const hasOpenComments = commentThread.some((comment) => comment.resolved !== true);
      const inRange = selectionContains(state.selection, row, col);
      const inFillPreview =
        ui.fillDrag &&
        boundsContainCell(fillPreviewRange, row, col) &&
        !boundsContainCell(ui.fillDrag.sourceBounds, row, col);
      const width = getColumnWidth(sheet, col);
      const isFillHandleCell =
        showFillHandle && row === selectionBounds.maxRow && col === selectionBounds.maxCol;
      const isFormulaCell =
        !structured && typeof cell?.raw === "string" && cell.raw.trimStart().startsWith("=");

      const classes = ["cell"];
      if (selected) {
        classes.push("selected");
      }
      if (showRange && inRange && !selected) {
        classes.push("selected-range");
      }
      if (isFillHandleCell) {
        classes.push("has-fill-handle");
      }
      if (inFillPreview) {
        classes.push("fill-preview");
      }
      if (cell?.error) {
        classes.push("error");
      }
      if (col < freezeCols) {
        classes.push("frozen-col");
      }
      if (row < freezeRows) {
        classes.push("frozen-row");
      }
      if (structuredCellContent) {
        classes.push(...structuredCellContent.classes);
      }
      if (
        !structured &&
        (freeformStyle.format === "number" || freeformStyle.format === "percent")
      ) {
        classes.push("cell-number");
      }
      if (isFormulaCell) {
        classes.push("cell-formula");
      }
      if (hasComments) {
        classes.push("has-comments");
      }
      if (hasOpenComments) {
        classes.push("has-open-comments");
      }

      const style = [];
      style.push(`min-width:${width}px`);
      style.push(`max-width:${width}px`);
      if (col < freezeCols) {
        style.push(`left:${frozenOffsets[col]}px`);
        style.push("z-index:6");
      }
      if (row < freezeRows) {
        style.push(`top:${frozenRowOffsets[row]}px`);
        style.push("z-index:7");
      }
      if (!structured) {
        const fillColor = getGridFillColor(freeformStyle.fill);
        if (fillColor) {
          style.push(`--cell-background:${fillColor}`);
          style.push(`--cell-foreground:${getGridFillForeground(freeformStyle.fill)}`);
        }
        style.push(`--cell-text-align:${getFreeformCellAlignment(freeformStyle)}`);
        if (freeformStyle.bold) {
          style.push("--cell-font-weight:700");
        }
        if (freeformStyle.italic) {
          style.push("--cell-font-style:italic");
        }
      }

      const fillHandleMarkup = isFillHandleCell
        ? '<button class="fill-handle" type="button" data-fill-handle="true" aria-label="Autofill selection"></button>'
        : "";
      const displayMarkup = structured
        ? structuredCellContent.markup
        : isFormulaCell && !cell?.error && display !== ""
          ? `<span class="formula-result-display"><span class="formula-result-prefix">fx</span><span>${escapeHtml(display)}</span></span>`
          : escapeHtml(display);
      const cellTitle =
        !structured && isFormulaCell
          ? cell?.error
            ? `Formula error: ${formatFormulaErrorMessage(cell.error)}${cell.raw ? ` · ${cell.raw}` : ""}`
            : `Formula ${cell.raw}`
          : "";
      bodyHtml += `<td class="${classes.join(" ")}" style="${style.join(";")}" data-row="${row}" data-col="${col}"${cellTitle ? ` title="${escapeHtml(cellTitle)}"` : ""}>${displayMarkup}${fillHandleMarkup}</td>`;
    }

    bodyHtml += "</tr>";
  }
  bodyHtml += "</tbody>";

  if (structured) {
    bodyHtml = bodyHtml.replace(
      "</tbody>",
      `<tr class="table-add-record-row"><td class="table-add-record-cell" colspan="${columns.length + 1}"><button class="table-add-record-btn" type="button" data-action="table-add-record">${iconUse("plus")}<span>Add record</span></button></td></tr></tbody>`,
    );
  }

  elements.table.innerHTML = headerHtml + bodyHtml;
  elements.table.classList.toggle("is-column-dragging", ui.reorder?.kind === "col");
  elements.table.classList.toggle("is-row-dragging", ui.reorder?.kind === "row");
}

function renderStructuredSurface(state) {
  const sheet = state.activeSheet;
  const structured = isStructuredSheet(sheet);
  const activeView = state.activeStructuredView;

  if (!structured) {
    if (!ui.conditionalFormattingOpen) {
      resetConditionalRuleDragState();
      elements.structuredSurfaceDetails.hidden = true;
      elements.structuredFieldDetails.hidden = true;
      elements.structuredSurface.innerHTML = "";
      elements.structuredFieldSurface.innerHTML = "";
      return;
    }

    const selectionRange = getSelectionBounds(state.selection);
    const rules = service.getConditionalFormats(sheet.id);
    const rulesMarkup =
      rules.length > 0
        ? rules
            .map((rule, index) => {
              const fillColor = getGridFillColor(rule.style.fill);
              const cardClasses = ["conditional-rule-card"];
              if (ui.conditionalRuleDragId === rule.id) {
                cardClasses.push("is-drag-source");
              }
              if (ui.conditionalRuleDrop?.ruleId === rule.id) {
                cardClasses.push("is-drop-target");
                cardClasses.push(
                  ui.conditionalRuleDrop.edge === "before"
                    ? "is-drop-target-before"
                    : "is-drop-target-after",
                );
              }
              return `
                <div class="${cardClasses.join(" ")}" data-conditional-rule-id="${escapeHtml(rule.id)}" draggable="true">
                  <div class="conditional-rule-copy">
                    <div class="conditional-rule-priority">Rule ${index + 1}</div>
                    <div class="conditional-rule-title">${escapeHtml(formatConditionalOperatorLabel(rule.operator))}${doesConditionalOperatorUseValue(rule.operator) ? ` <span class="conditional-rule-value">${escapeHtml(rule.value)}</span>` : ""}</div>
                    <div class="conditional-rule-meta">Applies to ${escapeHtml(formatConditionalRangeLabel(rule.range))}</div>
                  </div>
                  <div class="conditional-rule-actions">
                    <span class="conditional-rule-swatch" style="--swatch-color:${fillColor || getGridFillColor(DEFAULT_CONDITIONAL_FILL)}"></span>
                    <button class="button button-secondary" type="button" data-action="remove-conditional-format" data-rule-id="${escapeHtml(rule.id)}" draggable="false">Delete</button>
                  </div>
                </div>
              `;
            })
            .join("")
        : '<div class="conditional-rule-empty">No rules yet for this sheet.</div>';

    elements.structuredSurfaceDetails.hidden = false;
    elements.structuredFieldDetails.hidden = true;
    elements.structuredFieldSurface.innerHTML = "";
    elements.structuredSurfaceDetails.open = true;
    elements.structuredSurfaceSummaryTitle.textContent = "Rules";
    elements.structuredSurfaceSummaryMeta.textContent = `${rules.length} rules · ${formatConditionalRangeLabel(selectionRange)}`;
    elements.structuredSurface.innerHTML = `
      <section class="surface-overview">
        <div class="surface-overview-copy">
          <h2>Conditional Formatting</h2>
        </div>
      </section>
      <section class="surface-section">
        <form id="conditional-format-editor" class="surface-grid surface-form conditional-form">
          <div class="schema-row conditional-row">
            <div class="record-field conditional-range-field">
              <label>Applies To</label>
              <div class="record-readonly">${escapeHtml(formatConditionalRangeLabel(selectionRange))}</div>
            </div>
            <div class="record-field conditional-operator-field">
              <label for="conditional-operator">Condition</label>
              <select id="conditional-operator" name="operator">
                ${CONDITIONAL_FORMAT_OPERATORS.map(
                  (operator) =>
                    `<option value="${operator}">${escapeHtml(formatConditionalOperatorLabel(operator))}</option>`,
                ).join("")}
              </select>
            </div>
            <div class="record-field conditional-value-field" data-conditional-value-field>
              <label for="conditional-value">Value</label>
              <input id="conditional-value" name="value" type="text" autocomplete="off" placeholder="Value to match" />
            </div>
            <div class="record-field conditional-fill-field">
              <label for="conditional-fill">Fill</label>
              <input id="conditional-fill" name="fill" type="hidden" value="${DEFAULT_CONDITIONAL_FILL}" />
              <div class="color-swatch-group color-swatch-group-compact" data-swatch-group="conditional-fill">
                ${renderFillSwatchesMarkup({
                  selectedFill: DEFAULT_CONDITIONAL_FILL,
                  action: "set-conditional-fill",
                  compact: true,
                })}
              </div>
            </div>
            <div class="surface-actions schema-actions conditional-actions">
              <button class="button button-primary" type="submit">Add Rule</button>
              <button class="button button-secondary" type="button" data-action="close-conditional-formatting">Done</button>
            </div>
          </div>
        </form>
        <div class="conditional-rule-list">${rulesMarkup}</div>
      </section>
    `;

    const conditionalForm = elements.structuredSurface.querySelector("#conditional-format-editor");
    if (conditionalForm instanceof HTMLFormElement) {
      syncConditionalFormatEditor(conditionalForm);
    }
    return;
  }

  ui.conditionalFormattingOpen = false;

  const orderedFields = getOrderedStructuredFields(sheet, activeView);
  const selectedField = getSelectedStructuredField(state);
  const isSelectedFieldHidden =
    selectedField && (activeView?.hiddenFieldIds ?? []).includes(selectedField.id);
  const isSelectedFieldGrouped = selectedField && activeView?.groupFieldId === selectedField.id;
  const primaryField = service.getStructuredPrimaryField(sheet.id);
  const isSelectedFieldPrimary = selectedField && primaryField?.id === selectedField.id;
  const relatedSheets = getStructuredSheetOptions(sheet.id);
  const relatedGridSheets = getGridSheetOptions(sheet.id);
  const relatedTargets = selectedField?.type === "grid_ref" ? relatedGridSheets : relatedSheets;
  const lookupSourceFields = getLookupSourceFields(sheet).filter((field) =>
    selectedField?.type === "grid_lookup" ? field.type === "grid_ref" : field.type === "link",
  );
  const selectedLookupSourceField =
    selectedField && doesFieldTypeUseLookup(selectedField.type)
      ? (lookupSourceFields.find((field) => field.id === selectedField.lookupFieldId) ?? null)
      : null;
  const lookupTargetFields = getLookupTargetFields(selectedLookupSourceField);
  const hasLookupSourceFields = lookupSourceFields.length > 0;
  const hasLookupTargetFields = lookupTargetFields.length > 0;
  const selectedLookupTargetField =
    selectedField && doesFieldTypeUseLookup(selectedField.type)
      ? (lookupTargetFields.find((field) => field.id === selectedField.lookupTargetFieldId) ?? null)
      : null;
  const selectedRelatedSheet =
    selectedField && doesFieldTypeUseRelatedSheet(selectedField.type)
      ? (relatedTargets.find((entry) => entry.id === selectedField.relatedSheetId) ?? null)
      : null;

  const fieldOptionsState = escapeHtml(JSON.stringify(selectedField?.options ?? []));
  const recordCount = getStructuredRecordRows(sheet, activeView).length;
  const fieldChoicePreview =
    selectedField &&
    doesFieldTypeUseChoices(selectedField.type) &&
    (selectedField.options?.length ?? 0) > 0
      ? selectedField.options
          .map(
            (option) =>
              `<button class="surface-choice-token" type="button" data-action="remove-choice" data-choice="${escapeHtml(option)}"><span>${escapeHtml(option)}</span><span aria-hidden="true">×</span></button>`,
          )
          .join("")
      : "";
  const relatedSheetOptions = [
    `<option value="">${selectedField?.type === "grid_ref" ? "Choose source grid..." : "Choose table..."}</option>`,
    ...relatedTargets.map(
      (entry) =>
        `<option value="${escapeHtml(entry.id)}"${selectedField?.relatedSheetId === entry.id ? " selected" : ""}>${escapeHtml(entry.name)}</option>`,
    ),
  ].join("");
  const lookupSourceOptions = [
    `<option value="">${
      selectedField?.type === "grid_lookup"
        ? hasLookupSourceFields
          ? "Choose grid cell field..."
          : "Add a Grid Cell field first..."
        : hasLookupSourceFields
          ? "Choose link field..."
          : "Add a link field first..."
    }</option>`,
    ...lookupSourceFields.map(
      (field) =>
        `<option value="${escapeHtml(field.id)}"${selectedField?.lookupFieldId === field.id ? " selected" : ""}>${escapeHtml(field.name)}</option>`,
    ),
  ].join("");
  const lookupTargetOptions = [
    `<option value="">${
      selectedLookupSourceField
        ? hasLookupTargetFields
          ? selectedField?.type === "grid_lookup"
            ? "Choose grid column..."
            : "Choose target field..."
          : "No target fields available"
        : hasLookupSourceFields
          ? selectedField?.type === "grid_lookup"
            ? "Choose grid cell field first..."
            : "Choose link field first..."
          : selectedField?.type === "grid_lookup"
            ? "Add a Grid Cell field first..."
            : "Add a link field first..."
    }</option>`,
    ...lookupTargetFields.map(
      (field) =>
        `<option value="${escapeHtml(field.id)}"${selectedField?.lookupTargetFieldId === field.id ? " selected" : ""}>${escapeHtml(field.name)}</option>`,
    ),
  ].join("");
  const fieldContextMarkup = (() => {
    if (!selectedField) {
      return "";
    }

    if (selectedField.type === "link") {
      if (!selectedRelatedSheet) {
        return '<div class="record-readonly schema-context-note">Choose another table to turn this into a real record link.</div>';
      }

      const relatedPrimaryField = service.getStructuredPrimaryField(selectedRelatedSheet.id);
      const availableLinkCount = service.getStructuredLinkOptions(
        sheet.id,
        selectedField.id,
      ).length;
      return `<div class="record-readonly schema-context-note">Links to <strong>${escapeHtml(selectedRelatedSheet.name)}</strong> using the primary field <strong>${escapeHtml(relatedPrimaryField?.name ?? "Primary field")}</strong>. ${availableLinkCount} record${availableLinkCount === 1 ? "" : "s"} available.</div>`;
    }

    if (selectedField.type === "grid_ref") {
      if (!selectedRelatedSheet) {
        return '<div class="record-readonly schema-context-note">Choose the source grid. Each value in this field can then reference a grid cell like B2 and display that cell value.</div>';
      }

      const availableReferenceCount = service.getStructuredGridReferenceOptions(
        sheet.id,
        selectedField.id,
      ).length;
      return `<div class="record-readonly schema-context-note">References cells in <strong>${escapeHtml(selectedRelatedSheet.name)}</strong>. ${availableReferenceCount} cell${availableReferenceCount === 1 ? "" : "s"} available; lookup fields can pull another column from the same row.</div>`;
    }

    if (selectedField.type === "lookup" || selectedField.type === "grid_lookup") {
      if (selectedLookupSourceField && selectedLookupTargetField) {
        const sourceSheet = (ui.state?.workbook.sheets ?? []).find(
          (entry) => entry.id === selectedLookupSourceField.relatedSheetId,
        );
        return `<div class="record-readonly schema-context-note">Reads through <strong>${escapeHtml(selectedLookupSourceField.name)}</strong> and pulls <strong>${escapeHtml(selectedLookupTargetField.name)}</strong>${sourceSheet ? ` from <strong>${escapeHtml(sourceSheet.name)}</strong>` : ""}.</div>`;
      }

      return `<div class="record-readonly schema-context-note">Choose a ${selectedField.type === "grid_lookup" ? "Grid Cell" : "link"} field first, then pick which ${selectedField.type === "grid_lookup" ? "grid column from the same row" : "field from the related table"} to pull into this column.</div>`;
    }

    if (isSelectedFieldPrimary) {
      return '<div class="record-readonly schema-context-note">Primary field values become the main record labels used across links, lookup flows, and record identity.</div>';
    }

    return "";
  })();
  const viewSortFieldId = activeView?.sort?.fieldId ?? "";
  const viewSortDirection = activeView?.sort?.direction ?? "asc";
  const viewSortOptions = orderedFields
    .map(
      (field) =>
        `<option value="${escapeHtml(field.id)}"${field.id === viewSortFieldId ? " selected" : ""}>${escapeHtml(field.name)}</option>`,
    )
    .join("");
  const viewFiltersMarkup =
    (activeView?.filters ?? []).length > 0
      ? (activeView.filters ?? [])
          .map(
            (filter) => `
              <div class="view-filter-row" data-filter-id="${escapeHtml(filter.id)}">
                <select data-filter-field>
                  ${orderedFields
                    .map(
                      (field) =>
                        `<option value="${escapeHtml(field.id)}"${field.id === filter.fieldId ? " selected" : ""}>${escapeHtml(field.name)}</option>`,
                    )
                    .join("")}
                </select>
                <select data-filter-operator>
                  ${CONDITIONAL_FORMAT_OPERATORS.map(
                    (operator) =>
                      `<option value="${operator}"${operator === filter.operator ? " selected" : ""}>${escapeHtml(formatConditionalOperatorLabel(operator))}</option>`,
                  ).join("")}
                </select>
                <input
                  type="text"
                  data-filter-value
                  value="${escapeHtml(filter.value ?? "")}"
                  placeholder="${escapeHtml(getConditionalValueFieldMeta(filter.operator).placeholder)}"
                  ${doesConditionalOperatorUseValue(filter.operator) ? "" : "disabled"}
                />
                <button class="button button-secondary" type="button" data-action="remove-view-filter" data-filter-id="${escapeHtml(filter.id)}">Delete</button>
              </div>
            `,
          )
          .join("")
      : '<div class="record-readonly">No filters on this view yet.</div>';
  const viewEditor = `
    <section class="surface-section is-first">
      <form id="structured-view-editor" class="surface-grid surface-form schema-form">
        <div class="schema-row">
          <div class="record-field schema-field-name">
            <label for="structured-view-name">View Name</label>
            <input id="structured-view-name" name="view_name" type="text" value="${escapeHtml(activeView?.name ?? "Main view")}" />
          </div>
          <div class="record-field schema-field-type">
            <label for="structured-view-sort-field">Sort By</label>
            <select id="structured-view-sort-field" name="view_sort_field">
              <option value="">None</option>
              ${viewSortOptions}
            </select>
          </div>
          <div class="record-field schema-field-type">
            <label for="structured-view-sort-direction">Direction</label>
            <select id="structured-view-sort-direction" name="view_sort_direction">
              <option value="asc"${viewSortDirection === "asc" ? " selected" : ""}>Ascending</option>
              <option value="desc"${viewSortDirection === "desc" ? " selected" : ""}>Descending</option>
            </select>
          </div>
          <div class="record-field schema-field-type">
            <label for="structured-view-group-field">Group By</label>
            <select id="structured-view-group-field" name="view_group_field">
              <option value="">None</option>
              ${orderedFields
                .map(
                  (field) =>
                    `<option value="${escapeHtml(field.id)}"${activeView?.groupFieldId === field.id ? " selected" : ""}>${escapeHtml(field.name)}</option>`,
                )
                .join("")}
            </select>
          </div>
          <div class="surface-actions schema-actions">
            <button class="button button-primary" type="submit">Save View</button>
            <button class="button button-secondary" type="button" data-action="add-view-filter">Add Filter</button>
          </div>
        </div>
        <div class="record-field view-filter-field">
          <label>Filters</label>
          <div class="view-filter-list">${viewFiltersMarkup}</div>
        </div>
      </form>
    </section>
  `;
  const fieldEditor = selectedField
    ? `
      <section class="surface-section is-first">
        <form id="structured-field-editor" class="surface-grid surface-form schema-form">
          <div class="schema-row">
            <div class="record-field schema-field-name">
              <label for="structured-field-name">Field Name</label>
              <input id="structured-field-name" name="field_name" type="text" value="${escapeHtml(selectedField.name)}" />
            </div>
            <div class="record-field schema-field-type">
              <label for="structured-field-type">Field Type</label>
              <select id="structured-field-type" name="field_type">
                ${STRUCTURED_FIELD_TYPES.map(
                  (type) =>
                    `<option value="${type}"${type === selectedField.type ? " selected" : ""}>${escapeHtml(formatFieldTypeLabel(type))}</option>`,
                ).join("")}
              </select>
            </div>
            <div class="surface-actions schema-actions">
              <button class="button button-primary" type="submit">Save Field</button>
              <button class="button button-secondary" type="button" data-action="set-primary-field"${isSelectedFieldPrimary ? " disabled" : ""}>${isSelectedFieldPrimary ? "Primary Field" : "Set Primary Field"}</button>
              <button class="button button-secondary" type="button" data-action="toggle-hidden">${isSelectedFieldHidden ? "Show Field" : "Hide Field"}</button>
              <button class="button button-secondary" type="button" data-action="toggle-group">${isSelectedFieldGrouped ? "Ungroup" : "Group By Field"}</button>
            </div>
          </div>
          ${fieldContextMarkup}
          <div class="record-field schema-choices" data-field-choices${doesFieldTypeUseChoices(selectedField.type) ? "" : " hidden"}>
            <label for="structured-field-options">Choices</label>
            <input id="structured-field-options" data-field-option-entry type="text" autocomplete="off" placeholder="Type and press Enter" />
            <input name="field_options_state" type="hidden" value="${fieldOptionsState}" />
            <div class="surface-choice-list" data-field-choices-preview${doesFieldTypeUseChoices(selectedField.type) ? "" : " hidden"}>${fieldChoicePreview}</div>
          </div>
          <div class="record-field schema-related-sheet" data-field-related-sheet${doesFieldTypeUseRelatedSheet(selectedField.type) ? "" : " hidden"}>
            <label for="structured-field-related-sheet">${selectedField.type === "grid_ref" ? "Source Grid" : "Related Table"}</label>
            <select id="structured-field-related-sheet" name="field_related_sheet_id">
              ${relatedSheetOptions}
            </select>
          </div>
          <div class="schema-lookup-grid" data-field-lookup-config${doesFieldTypeUseLookup(selectedField.type) ? "" : " hidden"}>
            <div class="record-field">
              <label for="structured-field-lookup-source">${selectedField.type === "grid_lookup" ? "Grid Cell Field" : "Link Field"}</label>
              <select id="structured-field-lookup-source" name="field_lookup_field_id"${hasLookupSourceFields ? "" : " disabled"}>
                ${lookupSourceOptions}
              </select>
            </div>
            <div class="record-field">
              <label for="structured-field-lookup-target">${selectedField.type === "grid_lookup" ? "Grid Column" : "Target Field"}</label>
              <select id="structured-field-lookup-target" name="field_lookup_target_field_id"${
                selectedLookupSourceField && hasLookupTargetFields ? "" : " disabled"
              }>
                ${lookupTargetOptions}
              </select>
            </div>
          </div>
        </form>
      </section>
    `
    : `
      <section class="surface-section is-first">
        <div class="record-readonly">Select a visible table field to edit its configuration.</div>
      </section>
    `;

  elements.structuredSurfaceDetails.hidden = false;
  elements.structuredFieldDetails.hidden = false;
  elements.structuredSurfaceSummaryTitle.textContent = "Table Setup";
  elements.structuredSurfaceSummaryMeta.textContent = `${activeView?.name ?? "View"} · ${recordCount} records · ${(activeView?.filters ?? []).length} filters`;
  elements.structuredFieldSummaryTitle.textContent = "Field Setup";
  elements.structuredFieldSummaryMeta.textContent = selectedField
    ? `${selectedField.name} · ${formatFieldTypeLabel(selectedField.type)}`
    : `${orderedFields.length} fields`;
  elements.structuredSurface.innerHTML = viewEditor;
  elements.structuredFieldSurface.innerHTML = fieldEditor;

  const editorForm = elements.structuredFieldSurface.querySelector("#structured-field-editor");
  if (editorForm instanceof HTMLFormElement) {
    syncStructuredFieldEditor(editorForm);
  }
}

function renderRecordPanel(state) {
  const sheet = state.activeSheet;
  const structured = isStructuredSheet(sheet);
  const recordMeta = structured
    ? service.getStructuredRecordMeta(sheet.id, state.selection.row)
    : null;

  if (!structured || !ui.recordPanelOpen || !recordMeta) {
    elements.recordPanel.hidden = true;
    elements.recordFields.innerHTML = "";
    return;
  }

  const fields = getOrderedStructuredFields(sheet, state.activeStructuredView);
  const primaryField = service.getStructuredPrimaryField(sheet.id);
  const primaryLabel = primaryField
    ? service.getStructuredFieldDisplayValue(sheet.id, state.selection.row, primaryField.id)
    : "";
  elements.recordPanel.hidden = false;
  elements.recordTitle.textContent = primaryLabel || `Record ${state.selection.row + 1}`;
  elements.recordMeta.textContent = `Created ${new Date(recordMeta.createdAt).toLocaleString()} · Updated ${new Date(recordMeta.updatedAt).toLocaleString()}`;

  elements.recordFields.innerHTML = fields
    .map((field) => {
      const rawValue = service.getStructuredFieldRawValue(sheet.id, state.selection.row, field.id);
      const safeValue = escapeHtml(rawValue);

      if (field.type === "created_time" || field.type === "updated_time") {
        return `<div class="record-field"><label>${escapeHtml(field.name)}</label><div class="record-readonly">${safeValue || "Automatic"}</div></div>`;
      }

      if (field.type === "lookup") {
        const displayValue = service.getStructuredFieldDisplayValue(
          sheet.id,
          state.selection.row,
          field.id,
        );
        return `<div class="record-field"><label>${escapeHtml(field.name)}</label><div class="record-readonly">${escapeHtml(displayValue || "Automatic")}</div></div>`;
      }

      if (field.type === "long_text") {
        return `<div class="record-field"><label>${escapeHtml(field.name)}</label><textarea data-col="${field.col}">${safeValue}</textarea></div>`;
      }

      if (field.type === "select") {
        const options = (field.options ?? [])
          .map(
            (option) =>
              `<option value="${escapeHtml(option)}"${option === rawValue ? " selected" : ""}>${escapeHtml(option)}</option>`,
          )
          .join("");
        return `<div class="record-field"><label>${escapeHtml(field.name)}</label><select data-col="${field.col}"><option value=""></option>${options}</select></div>`;
      }

      if (field.type === "link") {
        const options = service
          .getStructuredLinkOptions(sheet.id, field.id)
          .map(
            (option) =>
              `<option value="${escapeHtml(option.recordId)}"${option.recordId === rawValue ? " selected" : ""}>${escapeHtml(option.label)}</option>`,
          )
          .join("");
        return `<div class="record-field"><label>${escapeHtml(field.name)}</label><select data-col="${field.col}"><option value=""></option>${options}</select></div>`;
      }

      if (field.type === "multi_select") {
        const selectedOptions = new Set(parseStructuredMultiSelectValues(rawValue));
        const options = (field.options ?? [])
          .map(
            (option) => `
              <label class="record-multiselect-option">
                <input type="checkbox" data-col="${field.col}" data-multi-select-option="${escapeHtml(option)}"${selectedOptions.has(option) ? " checked" : ""} />
                <span>${escapeHtml(option)}</span>
              </label>
            `,
          )
          .join("");

        return `<div class="record-field"><label>${escapeHtml(field.name)}</label><div class="record-multiselect-list">${options || '<div class="record-readonly">No choices configured.</div>'}</div></div>`;
      }

      if (field.type === "checkbox") {
        return `<div class="record-field"><label>${escapeHtml(field.name)}</label><input type="checkbox" data-col="${field.col}"${rawValue === "TRUE" ? " checked" : ""} /></div>`;
      }

      if (field.type === "image") {
        const safeImageSrc = escapeHtml(sanitizeImageUrl(rawValue));
        return `<div class="record-field"><label>${escapeHtml(field.name)}</label><div class="record-image-stack"><input type="text" data-col="${field.col}" value="${safeValue}" placeholder="Paste an image URL or use the upload button above" />${rawValue && safeImageSrc ? `<div class="record-image-preview"><img src="${safeImageSrc}" alt="${escapeHtml(field.name)}" loading="lazy" referrerpolicy="no-referrer" /></div>` : ""}</div></div>`;
      }

      const inputType =
        field.type === "number"
          ? "number"
          : field.type === "date"
            ? "date"
            : field.type === "email"
              ? "email"
              : field.type === "url"
                ? "url"
                : "text";

      return `<div class="record-field"><label>${escapeHtml(field.name)}</label><input type="${inputType}" data-col="${field.col}" value="${safeValue}" /></div>`;
    })
    .join("");
}

function renderComments(state) {
  const key = toCellKey(state.selection.row, state.selection.col);
  const thread = state.activeSheet.comments[key] ?? [];

  if (thread.length === 0) {
    elements.commentsList.innerHTML = '<div class="comment-empty">No comments for this cell.</div>';
    return;
  }

  elements.commentsList.innerHTML = thread
    .map((comment) => {
      const status = comment.resolved ? "Resolved" : "Open";
      const button = comment.resolved
        ? ""
        : `<button type="button" data-action="resolve-comment" data-comment-id="${escapeHtml(comment.id)}">Resolve</button>`;

      return `<div class="comment-card"><div>${escapeHtml(comment.text)}</div><div class="comment-meta">${escapeHtml(comment.author)} · ${new Date(comment.createdAt).toLocaleString()} · ${status}</div>${button}</div>`;
    })
    .join("");
}

function renderDetails(state) {
  const sheet = state.activeSheet;
  const key = toCellKey(state.selection.row, state.selection.col);
  const cell = sheet.cells[key] ?? null;
  const structuredField = isStructuredSheet(sheet)
    ? getStructuredFieldByColumn(sheet, state.selection.col)
    : null;
  const rawValue = structuredField
    ? service.getStructuredFieldRawValue(sheet.id, state.selection.row, structuredField.id)
    : (cell?.raw ?? "");
  const displayValue = structuredField
    ? service.getStructuredFieldDisplayValue(sheet.id, state.selection.row, structuredField.id)
    : getCellDisplayValue(cell);

  const infoRows = [
    { label: "Sheet", value: sheet.name },
    { label: "Selected", value: formatSelectionLabel(state.selection) },
    ...(structuredField
      ? [
          { label: "Field", value: structuredField.name },
          { label: "Type", value: formatFieldTypeLabel(structuredField.type) },
        ]
      : []),
    { label: "Raw", value: rawValue || "Empty" },
    { label: "Value", value: displayValue || "Empty" },
    { label: "Freeze rows", value: String(sheet.freeze.rows) },
    { label: "Freeze cols", value: String(sheet.freeze.cols) },
    { label: "Rows", value: String(sheet.rowCount) },
    { label: "Columns", value: String(sheet.colCount) },
  ];

  elements.detailsList.innerHTML = `
    <div class="details-grid">
      ${infoRows
        .map(
          (row) => `
            <div class="info-row">
              <span>${escapeHtml(row.label)}</span>
              <strong>${escapeHtml(row.value)}</strong>
            </div>
          `,
        )
        .join("")}
    </div>
  `;
}

function selectionMatrix(state, raw = true) {
  const bounds = getSelectionBounds(state.selection);
  const matrix = [];

  for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
    const outRow = [];
    for (let col = bounds.minCol; col <= bounds.maxCol; col += 1) {
      const structuredField = isStructuredSheet(state.activeSheet)
        ? getStructuredFieldByColumn(state.activeSheet, col)
        : null;
      if (raw) {
        if (
          structuredField &&
          ["link", "lookup", "created_time", "updated_time"].includes(structuredField.type)
        ) {
          outRow.push(
            service.getStructuredFieldDisplayValue(state.activeSheet.id, row, structuredField.id),
          );
        } else {
          outRow.push(service.getCellRawValue(state.activeSheet.id, row, col));
        }
      } else {
        outRow.push(service.getCellDisplayValue(state.activeSheet.id, row, col));
      }
    }
    matrix.push(outRow);
  }

  return matrix;
}

function getStructuredVisibleColumnIndexes(sheet, view) {
  return getVisibleStructuredFields(sheet, view).map((field) => field.col);
}

function getStructuredTargetIndex(values, currentValue, requestedValue) {
  if (values.length === 0) {
    return 0;
  }

  const currentIndex = values.indexOf(currentValue);
  if (requestedValue > currentValue) {
    const nextIndex = values.findIndex((value) => value >= requestedValue);
    if (nextIndex >= 0) {
      return nextIndex;
    }
    return values.length - 1;
  }

  if (requestedValue < currentValue) {
    for (let index = values.length - 1; index >= 0; index -= 1) {
      if (values[index] <= requestedValue) {
        return index;
      }
    }
    return 0;
  }

  return currentIndex >= 0 ? currentIndex : 0;
}

function applyStylePatchToSelection(patch) {
  const state = ui.state;
  if (!state?.activeSheet || isStructuredSheet(state.activeSheet)) {
    return;
  }

  const bounds = getSelectionBounds(state.selection);
  service.setCellStyleRange(bounds.minRow, bounds.maxRow, bounds.minCol, bounds.maxCol, patch);
}

function moveSelection(nextRow, nextCol, extend = false) {
  const state = ui.state;
  if (!state?.activeSheet) {
    return;
  }

  let row = nextRow;
  let col = nextCol;

  if (isStructuredSheet(state.activeSheet)) {
    const visibleRows = getStructuredRecordRows(state.activeSheet, state.activeStructuredView);
    const visibleCols = getStructuredVisibleColumnIndexes(
      state.activeSheet,
      state.activeStructuredView,
    );

    row =
      visibleRows.length > 0
        ? visibleRows[getStructuredTargetIndex(visibleRows, state.selection.row, nextRow)]
        : 0;
    col =
      visibleCols.length > 0
        ? visibleCols[getStructuredTargetIndex(visibleCols, state.selection.col, nextCol)]
        : 0;
  } else {
    const maxRow = state.activeSheet.rowCount - 1;
    const maxCol = state.activeSheet.colCount - 1;
    row = Math.max(0, Math.min(nextRow, maxRow));
    col = Math.max(0, Math.min(nextCol, maxCol));
  }

  if (extend) {
    resetHeaderSelectionAnchor();
    ui.persistentRangeSelection = true;
    service.setSelection({
      row: state.selection.row,
      col: state.selection.col,
      rowEnd: row,
      colEnd: col,
    });
    return;
  }

  resetHeaderSelectionAnchor();
  ui.persistentRangeSelection = false;
  service.setSelection({
    row,
    col,
    rowEnd: row,
    colEnd: col,
  });
}

function commitFormulaInput(moveDown = false) {
  const state = ui.state;
  if (!state?.activeSheet) {
    return;
  }

  const control = getFormulaControl();
  const value =
    control instanceof HTMLSelectElement
      ? control.value
      : control instanceof HTMLInputElement && control.type === "checkbox"
        ? control.checked
        : elements.formulaInput.value;
  const bounds = getSelectionBounds(state.selection);
  const hasRange = bounds.minRow !== bounds.maxRow || bounds.minCol !== bounds.maxCol;

  if (hasRange) {
    service.setRangeValue(bounds.minRow, bounds.maxRow, bounds.minCol, bounds.maxCol, value);
  } else {
    service.setCell(state.selection.row, state.selection.col, value);
  }

  if (moveDown) {
    advanceSelectionAfterCommit();
  }
}

function updateFormulaMultiSelectSelection(nextValues) {
  const state = ui.state;
  const field = getFormulaField(state);
  if (!state?.activeSheet || !field || field.type !== "multi_select") {
    return;
  }

  service.setCell(state.selection.row, state.selection.col, nextValues);
}

function updateRecordFieldFromInput(input) {
  if (!ui.state?.activeSheet || !isStructuredSheet(ui.state.activeSheet)) {
    return;
  }

  const col = Number.parseInt(input.dataset.col, 10);
  if (!Number.isInteger(col)) {
    return;
  }

  if (
    input instanceof HTMLInputElement &&
    input.type === "checkbox" &&
    input.dataset.multiSelectOption
  ) {
    const selectedValues = Array.from(
      elements.recordFields.querySelectorAll<HTMLInputElement>(
        `input[data-col="${col}"][data-multi-select-option]`,
      ),
    )
      .filter((optionInput) => optionInput instanceof HTMLInputElement && optionInput.checked)
      .map((optionInput) => optionInput.dataset.multiSelectOption ?? "");
    service.setCell(ui.state.selection.row, col, selectedValues);
    return;
  }

  const value =
    input instanceof HTMLInputElement && input.type === "checkbox" ? input.checked : input.value;
  service.setCell(ui.state.selection.row, col, value);
}

function getStructuredCellEditorContext(target) {
  const cell = target instanceof HTMLElement ? target.closest("td.cell") : null;
  if (!(cell instanceof HTMLTableCellElement) || !isStructuredSheet(ui.state?.activeSheet)) {
    return null;
  }

  const row = Number.parseInt(cell.dataset.row, 10);
  const col = Number.parseInt(cell.dataset.col, 10);
  if (!Number.isInteger(row) || !Number.isInteger(col)) {
    return null;
  }

  const field = getStructuredFieldByColumn(ui.state.activeSheet, col);
  if (!field) {
    return null;
  }

  return {
    cell,
    row,
    col,
    field,
  };
}

function commitStructuredGridEditorValue(target, value, { moveDown = false } = {}) {
  const context = getStructuredCellEditorContext(target);
  if (!context) {
    return;
  }

  service.setCell(context.row, context.col, value);
  if (moveDown) {
    advanceSelectionAfterCommit();
  }
}

elements.undoButton.addEventListener("click", () => service.undo());
elements.redoButton.addEventListener("click", () => service.redo());
elements.themeToggleButton.addEventListener("click", () => toggleTheme());
elements.workbookTitleInput.addEventListener("change", () => {
  void renameActiveWorkbook(elements.workbookTitleInput.value);
});
elements.workbookTitleInput.addEventListener("keydown", (event) => {
  if (event.key === "Enter") {
    elements.workbookTitleInput.blur();
  }
});
elements.newWorkbookButton.addEventListener("click", () => {
  void createAndOpenWorkbook();
});
elements.workbookLibraryButton.addEventListener("click", () => {
  void openWorkbookLibrary();
});
elements.printWorkbookButton.addEventListener("click", () => printActiveSheet());
elements.toggleCommentsButton.addEventListener("click", () => {
  ui.openPanel = ui.openPanel === "comments" ? null : "comments";
  renderInspector();
  if (ui.state) {
    renderComments(ui.state);
  }
});
elements.toggleDetailsButton.addEventListener("click", () => {
  ui.openPanel = ui.openPanel === "details" ? null : "details";
  renderInspector();
  if (ui.state) {
    renderDetails(ui.state);
  }
});

elements.insertRowButton.addEventListener("click", () => {
  if (!ui.state) {
    return;
  }
  service.insertRow(ui.state.selection.row);
});

elements.deleteRowButton.addEventListener("click", () => {
  if (!ui.state) {
    return;
  }

  const range = getFullRowSelectionRange(ui.state);
  if (range) {
    service.deleteRows(range.startRow, range.endRow);
    return;
  }

  service.deleteRow(ui.state.selection.row);
});

elements.insertColButton.addEventListener("click", () => {
  if (!ui.state) {
    return;
  }
  service.insertCol(ui.state.selection.col);
});

elements.deleteColButton.addEventListener("click", () => {
  if (!ui.state) {
    return;
  }

  const range = getFullColumnSelectionRange(ui.state);
  if (range) {
    service.deleteCols(range.startCol, range.endCol);
    return;
  }

  service.deleteCol(ui.state.selection.col);
});

elements.sortAscButton.addEventListener("click", () => {
  if (!ui.state) {
    return;
  }
  sortColumn(ui.state.selection.col, "asc");
});

elements.sortDescButton.addEventListener("click", () => {
  if (!ui.state) {
    return;
  }
  sortColumn(ui.state.selection.col, "desc");
});

elements.formatBoldButton.addEventListener("click", () => {
  const nextBold = !getActiveCellStyle(ui.state).bold;
  applyStylePatchToSelection({ bold: nextBold ? true : null });
});

elements.formatItalicButton.addEventListener("click", () => {
  const nextItalic = !getActiveCellStyle(ui.state).italic;
  applyStylePatchToSelection({ italic: nextItalic ? true : null });
});

elements.formatFillButton.addEventListener("click", () => {
  if (elements.formatFillButton.disabled) {
    return;
  }

  setFormatFillPopoverOpen(!ui.formatFillPopoverOpen);
});

elements.formatFillSwatches.addEventListener("click", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(event, 'button[data-action="set-grid-fill"]');
  if (!(button instanceof HTMLButtonElement) || button.disabled) {
    return;
  }

  const fill = button.dataset.fill ?? "";
  elements.formatFillSelect.value = fill;
  applyStylePatchToSelection({ fill: fill || null });
  setFormatFillPopoverOpen(false);
});

elements.alignLeftButton.addEventListener("click", () => {
  applyStylePatchToSelection({ align: "left" });
});

elements.alignCenterButton.addEventListener("click", () => {
  applyStylePatchToSelection({ align: "center" });
});

elements.alignRightButton.addEventListener("click", () => {
  applyStylePatchToSelection({ align: "right" });
});

elements.displayFormatSelect.addEventListener("change", () => {
  applyStylePatchToSelection({
    format:
      elements.displayFormatSelect.value === "auto" ? null : elements.displayFormatSelect.value,
  });
});

elements.conditionalFormatButton.addEventListener("click", () => {
  if (!ui.state?.activeSheet || isStructuredSheet(ui.state.activeSheet)) {
    return;
  }

  ui.conditionalFormattingOpen = !ui.conditionalFormattingOpen;
  render(ui.state);
});

elements.freezeHeaderButton.addEventListener("click", () => {
  if (!ui.state?.activeSheet) {
    return;
  }
  const rows = ui.state.activeSheet.freeze.rows === 1 ? 0 : 1;
  service.freezePanes(rows, ui.state.activeSheet.freeze.cols);
});

elements.freezeFirstColButton.addEventListener("click", () => {
  if (!ui.state?.activeSheet) {
    return;
  }
  const cols = ui.state.activeSheet.freeze.cols === 1 ? 0 : 1;
  service.freezePanes(ui.state.activeSheet.freeze.rows, cols);
});

elements.commentButton.addEventListener("click", () => {
  if (!ui.state) {
    return;
  }
  const text = globalThis.prompt("Comment text");
  if (!text) {
    return;
  }
  ui.openPanel = "comments";
  renderInspector();
  service.addComment(ui.state.selection.row, ui.state.selection.col, text);
});

elements.convertStructuredButton.addEventListener("click", () => {
  if (isStructuredSheet(ui.state?.activeSheet)) {
    service.convertActiveSheetToFreeform();
    return;
  }
  service.convertActiveSheetToStructured();
});

elements.structuredViewSelect.addEventListener("change", () => {
  if (!elements.structuredViewSelect.value) {
    return;
  }
  ui.recordPanelOpen = false;
  service.setActiveStructuredView(elements.structuredViewSelect.value);
});

elements.addGridViewButton.addEventListener("click", () => {
  ui.recordPanelOpen = false;
  service.addStructuredView("grid");
});

elements.closeRecordButton.addEventListener("click", () => {
  ui.recordPanelOpen = false;
  if (ui.state) {
    renderRecordPanel(ui.state);
  }
});

elements.deleteRecordButton.addEventListener("click", () => {
  const state = ui.state;
  if (!state?.activeSheet || !isStructuredSheet(state.activeSheet)) {
    return;
  }

  const primaryField = service.getStructuredPrimaryField(state.activeSheet.id);
  const label = primaryField
    ? service.getStructuredFieldDisplayValue(
        state.activeSheet.id,
        state.selection.row,
        primaryField.id,
      )
    : "";
  const confirmed = globalThis.confirm(
    `Delete ${label ? `"${label}"` : "this record"}? This also clears links to it.`,
  );
  if (!confirmed) {
    return;
  }

  ui.recordPanelOpen = false;
  service.deleteStructuredRecord(state.selection.row);
  focusGrid();
});

elements.addRecordButton.addEventListener("click", () => {
  addStructuredRecordFromGrid();
});

elements.clearSortButton.addEventListener("click", () => {
  service.clearStructuredSort();
});

elements.saveRevisionButton.addEventListener("click", () => {
  const label = globalThis.prompt("Revision name (optional)", "");
  service.createRevision(label ?? "");
});

elements.openRevisionModalButton.addEventListener("click", () => {
  if (elements.openRevisionModalButton.disabled) {
    return;
  }

  setRevisionModalOpen(true);
});

elements.closeRevisionModalButton.addEventListener("click", () => setRevisionModalOpen(false));
elements.cancelRevisionModalButton.addEventListener("click", () => setRevisionModalOpen(false));

elements.closeWorkbookLibraryButton.addEventListener("click", () => closeWorkbookLibrary());
elements.workbookLibraryDialog.addEventListener("click", (event) => {
  if (event.target === elements.workbookLibraryDialog) {
    closeWorkbookLibrary();
  }
});
elements.workbookLibraryDialog.addEventListener("close", () => {
  ui.workbookLibraryOpen = false;
  ui.workbookLibrarySelectionId = null;
});
elements.closeShortcutsButton.addEventListener("click", () => setShortcutsOpen(false));
elements.cancelShortcutsButton.addEventListener("click", () => setShortcutsOpen(false));
elements.workbookLibrarySearch.addEventListener("input", () => {
  ui.workbookLibrarySelectionId = null;
  renderWorkbookLibrary();
});
elements.workbookLibrarySearch.addEventListener("keydown", handleWorkbookLibraryKeydown);
elements.workbookLibraryList.addEventListener("keydown", handleWorkbookLibraryKeydown);
elements.workbookLibraryList.addEventListener("mousemove", (event) => {
  const row = closestFromEvent<HTMLElement>(event, ".workbook-library-item");
  const button = closestFromEvent<HTMLButtonElement>(event, "button[data-workbook-id]");
  const recordId =
    button?.dataset.workbookId ??
    row?.querySelector<HTMLElement>("[data-workbook-id]")?.dataset.workbookId ??
    "";
  if (recordId && recordId !== ui.workbookLibrarySelectionId) {
    selectWorkbookLibraryRecord(recordId);
  }
});
elements.workbookLibraryList.addEventListener("click", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(event, "button[data-action]");
  if (!(button instanceof HTMLButtonElement)) {
    return;
  }

  const recordId = button.dataset.workbookId ?? "";
  ui.workbookLibrarySelectionId = recordId;
  switch (button.dataset.action) {
    case "open-workbook":
      void openWorkbookRecord(recordId);
      break;
    case "rename-workbook":
      void renameWorkbookRecord(recordId);
      break;
    case "duplicate-workbook":
      void duplicateWorkbookRecord(recordId);
      break;
    case "delete-workbook":
      void deleteWorkbookRecord(recordId);
      break;
  }
});

elements.revisionModalList.addEventListener("click", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(
    event,
    'button[data-action="restore-revision"]',
  );
  if (!(button instanceof HTMLButtonElement)) {
    return;
  }

  setRevisionModalOpen(false);
  service.restoreRevision(button.dataset.revisionId);
});

elements.exportCsvButton.addEventListener("click", () => {
  const csv = service.exportCsv();
  downloadText("mikrosheets.csv", csv, "text/csv;charset=utf-8");
});

elements.importCsvButton.addEventListener("click", () => elements.csvFileInput.click());
elements.importJsonButton.addEventListener("click", () => elements.jsonFileInput.click());

elements.exportJsonButton.addEventListener("click", () => {
  const payload = service.exportJson();
  downloadText("mikrosheets.json", payload, "application/json;charset=utf-8");
});

elements.csvFileInput.addEventListener("change", async (event) => {
  const input = event.currentTarget;
  if (!(input instanceof HTMLInputElement)) {
    return;
  }

  const file = input.files?.[0];
  if (!file) {
    return;
  }
  const text = await file.text();
  try {
    service.importCsv(text);
  } catch (error) {
    console.error("Could not import CSV file.", error);
    globalThis.alert("Could not import the CSV file. Check that it is valid CSV.");
  }
  input.value = "";
});

elements.jsonFileInput.addEventListener("change", async (event) => {
  const input = event.currentTarget;
  if (!(input instanceof HTMLInputElement)) {
    return;
  }

  const file = input.files?.[0];
  if (!file) {
    return;
  }
  const text = await file.text();
  try {
    service.importJson(text);
  } catch (error) {
    console.error("Could not import workbook JSON.", error);
    globalThis.alert(
      `Could not import the workbook JSON: ${error instanceof Error ? error.message : error}`,
    );
  }
  input.value = "";
});

elements.sheetTabs.addEventListener("click", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(event, "button");
  if (!button) {
    return;
  }

  if (button.dataset.action === "add-sheet") {
    event.preventDefault();
    openContextMenu(
      {
        kind: "sheet-create",
      },
      {
        clientX: button.getBoundingClientRect().left,
        clientY: button.getBoundingClientRect().top - 4,
      },
    );
    return;
  }

  const sheetId = button.dataset.sheetId;
  if (!sheetId) {
    return;
  }

  if (ui.suppressNextSheetTabClick) {
    ui.suppressNextSheetTabClick = false;
    return;
  }

  clearPendingHeaderSort();
  service.setActiveSheet(sheetId);
});

elements.sheetTabs.addEventListener("mousedown", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(event, "button[data-sheet-id]");
  if (!button || event.button !== 0) {
    return;
  }

  closeContextMenu();
  ui.pointerAction = {
    kind: "sheet",
    index: Number.parseInt(button.dataset.sheetIndex, 10),
    startX: event.clientX,
    startY: event.clientY,
    shiftKey: false,
  };
  event.preventDefault();
});

elements.sheetTabs.addEventListener("dblclick", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(event, "button[data-sheet-id]");
  if (!button) {
    return;
  }

  const nextName = globalThis.prompt("Rename sheet", button.textContent ?? "");
  if (!nextName) {
    return;
  }

  service.renameSheet(button.dataset.sheetId, nextName);
});

elements.sheetTabs.addEventListener("contextmenu", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(event, "button[data-sheet-id]");
  if (!button || !ui.state) {
    return;
  }

  event.preventDefault();
  openContextMenu(
    {
      kind: "sheet",
      index: Number.parseInt(button.dataset.sheetIndex, 10),
      sheetId: button.dataset.sheetId,
      name: button.textContent?.trim() ?? "",
    },
    event,
  );
});

elements.contextMenu.addEventListener("click", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(event, "button[data-menu-action]");
  if (!button) {
    return;
  }

  runContextMenuAction(button.dataset.menuAction, ui.contextMenu);
  closeContextMenu();
});

document.addEventListener("pointerdown", (event) => {
  if (event.target instanceof HTMLElement) {
    setGridInteractionActive(isGridInteractionContextTarget(event.target));
  }

  if (
    ui.contextMenu &&
    event.target instanceof HTMLElement &&
    !event.target.closest("#grid-context-menu")
  ) {
    closeContextMenu();
  }

  if (
    ui.formatFillPopoverOpen &&
    event.target instanceof HTMLElement &&
    !event.target.closest(".toolbar-popover-wrap")
  ) {
    setFormatFillPopoverOpen(false);
  }

  if (ui.revisionModalOpen && event.target === elements.revisionModalOverlay) {
    setRevisionModalOpen(false);
  }

  if (event.target === elements.shortcutsOverlay) {
    setShortcutsOpen(false);
  }
});

document.addEventListener("focusin", (event) => {
  if (event.target instanceof HTMLElement) {
    setGridInteractionActive(isGridInteractionContextTarget(event.target));
  }
});

document.addEventListener("keydown", (event) => {
  const keyCommand = keyCommandFromEvent(event);
  const editableTarget = isEditableTarget(event.target);

  if (keyCommand.commandPalette) {
    event.preventDefault();
    openCommandPalette();
    return;
  }

  if (elements.commandDialog.open) {
    return;
  }

  if (keyCommand.newWorkbook) {
    event.preventDefault();
    clickButton(elements.newWorkbookButton);
    return;
  }

  if (keyCommand.openLibrary) {
    event.preventDefault();
    void openWorkbookLibrary();
    return;
  }

  if (keyCommand.print) {
    event.preventDefault();
    printActiveSheet();
    return;
  }

  if (keyCommand.showShortcuts && !editableTarget) {
    event.preventDefault();
    setShortcutsOpen(true);
    return;
  }

  if (event.key === "Escape" && ui.contextMenu) {
    closeContextMenu();
  }

  if (event.key === "Escape" && ui.formatFillPopoverOpen) {
    setFormatFillPopoverOpen(false);
  }

  if (event.key === "Escape" && ui.revisionModalOpen) {
    setRevisionModalOpen(false);
  }

  if (event.key === "Escape" && elements.workbookLibraryDialog.open) {
    closeWorkbookLibrary();
  }

  if (event.key === "Escape" && !elements.shortcutsOverlay.hidden) {
    setShortcutsOpen(false);
  }

  if (event.key === "Escape" && elements.commandDialog.open) {
    closeCommandPalette();
  }
});

window.addEventListener("resize", () => {
  closeContextMenu();
  setFormatFillPopoverOpen(false);
  setRevisionModalOpen(false);
});
elements.gridScroll.addEventListener(
  "scroll",
  () => {
    closeContextMenu();
    setFormatFillPopoverOpen(false);
    setRevisionModalOpen(false);
  },
  { passive: true },
);

function handleStructuredSurfaceSubmit(event) {
  const form = event.target;
  if (!(form instanceof HTMLFormElement)) {
    return;
  }

  event.preventDefault();

  if (form.id === "conditional-format-editor" && ui.state?.activeSheet) {
    const operatorInput = form.querySelector('[name="operator"]');
    const valueInput = form.querySelector('[name="value"]');
    const fillInput = form.querySelector('[name="fill"]');
    const bounds = getSelectionBounds(ui.state.selection);
    const operator = operatorInput instanceof HTMLSelectElement ? operatorInput.value : "contains";
    const value = valueInput instanceof HTMLInputElement ? valueInput.value.trim() : "";
    const fill = fillInput instanceof HTMLInputElement ? fillInput.value : DEFAULT_CONDITIONAL_FILL;

    service.addConditionalFormat(bounds, operator, value, {
      fill: fill || DEFAULT_CONDITIONAL_FILL,
    });
    return;
  }

  const state = ui.state;
  const selectedField = getSelectedStructuredField(state);

  if (form.id === "structured-view-editor" && state?.activeSheet) {
    const nameInput = form.querySelector('[name="view_name"]');
    const sortFieldInput = form.querySelector('[name="view_sort_field"]');
    const sortDirectionInput = form.querySelector('[name="view_sort_direction"]');
    const groupFieldInput = form.querySelector('[name="view_group_field"]');

    const nextName = nameInput instanceof HTMLInputElement ? nameInput.value.trim() : "";
    const sortFieldId = sortFieldInput instanceof HTMLSelectElement ? sortFieldInput.value : "";
    const sortDirection: SortDirection =
      sortDirectionInput instanceof HTMLSelectElement && sortDirectionInput.value === "desc"
        ? "desc"
        : "asc";
    const groupFieldId = groupFieldInput instanceof HTMLSelectElement ? groupFieldInput.value : "";

    if (nextName && nextName !== state.activeStructuredView?.name) {
      service.renameActiveStructuredView(nextName);
    }

    if (sortFieldId) {
      service.setStructuredViewSortByField(sortFieldId, sortDirection);
    } else {
      service.clearStructuredSort();
    }

    service.setStructuredViewGroupByField(groupFieldId || null);
    return;
  }

  if (form.id === "structured-field-editor" && selectedField) {
    const nameInput = form.querySelector('[name="field_name"]');
    const typeInput = form.querySelector('[name="field_type"]');
    const optionsStateInput = form.querySelector('[name="field_options_state"]');
    const relatedSheetInput = form.querySelector('[name="field_related_sheet_id"]');
    const lookupFieldInput = form.querySelector('[name="field_lookup_field_id"]');
    const lookupTargetInput = form.querySelector('[name="field_lookup_target_field_id"]');

    const nextName =
      nameInput instanceof HTMLInputElement ? nameInput.value.trim() : selectedField.name;
    const nextType = typeInput instanceof HTMLSelectElement ? typeInput.value : selectedField.type;
    const nextOptions = doesFieldTypeUseChoices(nextType)
      ? parseStructuredFieldOptionsState(optionsStateInput)
      : [];
    const relatedSheetId =
      relatedSheetInput instanceof HTMLSelectElement ? relatedSheetInput.value : null;
    const lookupFieldId =
      lookupFieldInput instanceof HTMLSelectElement ? lookupFieldInput.value : null;
    const lookupTargetFieldId =
      lookupTargetInput instanceof HTMLSelectElement ? lookupTargetInput.value : null;

    service.saveStructuredField(selectedField.col, {
      name: nextName,
      type: nextType,
      options: nextOptions,
      relatedSheetId,
      lookupFieldId,
      lookupTargetFieldId,
    });

    return;
  }
}

function handleStructuredSurfaceChange(event) {
  const target = event.target;
  if (!(target instanceof HTMLElement)) {
    return;
  }

  const form = target.closest("form");
  if (!(form instanceof HTMLFormElement)) {
    return;
  }

  if (target.closest("[data-filter-id]")) {
    const filterRow = target.closest<HTMLElement>("[data-filter-id]");
    const filterId = filterRow?.dataset.filterId;
    const fieldInput = filterRow?.querySelector("[data-filter-field]");
    const operatorInput = filterRow?.querySelector("[data-filter-operator]");
    const valueInput = filterRow?.querySelector("[data-filter-value]");

    if (!filterId) {
      return;
    }

    const operator = operatorInput instanceof HTMLSelectElement ? operatorInput.value : "contains";
    const value = valueInput instanceof HTMLInputElement ? valueInput.value : "";
    service.updateStructuredViewFilter(filterId, {
      fieldId: fieldInput instanceof HTMLSelectElement ? fieldInput.value : "",
      operator,
      value,
    });
    return;
  }

  if (form.id === "structured-field-editor" && target.matches('[name="field_type"]')) {
    syncStructuredFieldEditor(form);
    return;
  }

  if (
    form.id === "structured-field-editor" &&
    (target.matches('[name="field_lookup_field_id"]') ||
      target.matches('[name="field_related_sheet_id"]'))
  ) {
    syncStructuredFieldEditor(form);
    return;
  }

  if (form.id === "conditional-format-editor" && target.matches('[name="operator"]')) {
    syncConditionalFormatEditor(form);
  }
}

function handleStructuredSurfaceKeydown(event) {
  const target = event.target;
  if (!(target instanceof HTMLInputElement)) {
    return;
  }

  const form = target.closest("form#structured-field-editor");
  if (!(form instanceof HTMLFormElement)) {
    return;
  }

  if (target.matches("[data-field-option-entry]") && event.key === "Enter") {
    event.preventDefault();
    const nextOption = target.value.trim();
    if (!nextOption) {
      return;
    }

    const optionsStateInput = form.querySelector('[name="field_options_state"]');
    const currentOptions = parseStructuredFieldOptionsState(optionsStateInput);
    if (!currentOptions.includes(nextOption) && optionsStateInput instanceof HTMLInputElement) {
      optionsStateInput.value = JSON.stringify([...currentOptions, nextOption]);
    }
    target.value = "";
    syncStructuredFieldEditor(form);
  }
}

function handleStructuredSurfaceClick(event) {
  const button = closestFromEvent<HTMLButtonElement>(event, "button[data-action]");
  if (!button || !ui.state) {
    return;
  }

  if (button.dataset.action === "remove-choice") {
    const form = button.closest("form#structured-field-editor");
    const optionsStateInput = form?.querySelector('[name="field_options_state"]');
    if (form instanceof HTMLFormElement && optionsStateInput instanceof HTMLInputElement) {
      const choiceToRemove = button.dataset.choice ?? "";
      const nextOptions = parseStructuredFieldOptionsState(optionsStateInput).filter(
        (choice) => choice !== choiceToRemove,
      );
      optionsStateInput.value = JSON.stringify(nextOptions);
      syncStructuredFieldEditor(form);
    }
    return;
  }

  if (button.dataset.action === "set-conditional-fill") {
    const form = button.closest("form#conditional-format-editor");
    const fillInput = form?.querySelector('[name="fill"]');
    const swatchGroup = button.closest("[data-swatch-group]");
    if (fillInput instanceof HTMLInputElement) {
      fillInput.value = button.dataset.fill || DEFAULT_CONDITIONAL_FILL;
    }
    updateSwatchGroupSelection(swatchGroup, button.dataset.fill || DEFAULT_CONDITIONAL_FILL);
    return;
  }

  if (button.dataset.action === "close-conditional-formatting") {
    ui.conditionalFormattingOpen = false;
    render(ui.state);
    return;
  }

  if (button.dataset.action === "add-view-filter") {
    const fieldId = getOrderedStructuredFields(
      ui.state.activeSheet,
      ui.state.activeStructuredView,
    )[0]?.id;
    if (fieldId) {
      service.addStructuredViewFilter(fieldId, "contains", "");
    }
    return;
  }

  if (button.dataset.action === "remove-view-filter") {
    service.removeStructuredViewFilter(button.dataset.filterId);
    return;
  }

  if (button.dataset.action === "remove-conditional-format") {
    service.removeConditionalFormat(button.dataset.ruleId);
    return;
  }

  const selectedField = getSelectedStructuredField(ui.state);
  if (!selectedField) {
    return;
  }

  if (button.dataset.action === "toggle-hidden") {
    service.toggleStructuredFieldHidden(selectedField.col);
    return;
  }

  if (button.dataset.action === "set-primary-field") {
    service.setStructuredPrimaryField(selectedField.col);
    return;
  }

  if (button.dataset.action === "toggle-group") {
    service.setStructuredGroupByColumn(selectedField.col);
  }
}

elements.structuredSurface.addEventListener("submit", handleStructuredSurfaceSubmit);
elements.structuredFieldSurface.addEventListener("submit", handleStructuredSurfaceSubmit);

elements.structuredSurface.addEventListener("change", handleStructuredSurfaceChange);
elements.structuredFieldSurface.addEventListener("change", handleStructuredSurfaceChange);

elements.structuredSurface.addEventListener("keydown", handleStructuredSurfaceKeydown);
elements.structuredFieldSurface.addEventListener("keydown", handleStructuredSurfaceKeydown);

elements.structuredSurface.addEventListener("click", handleStructuredSurfaceClick);
elements.structuredFieldSurface.addEventListener("click", handleStructuredSurfaceClick);

elements.structuredSurface.addEventListener("dragstart", (event) => {
  if (
    event.target instanceof HTMLElement &&
    event.target.closest('[data-action="remove-conditional-format"]')
  ) {
    event.preventDefault();
    return;
  }

  const card = closestFromEvent<HTMLElement>(event, "[data-conditional-rule-id]");
  if (!(card instanceof HTMLElement) || !ui.conditionalFormattingOpen || !ui.state?.activeSheet) {
    return;
  }

  ui.conditionalRuleDragId = card.dataset.conditionalRuleId ?? null;
  ui.conditionalRuleDrop = null;
  if (event.dataTransfer) {
    event.dataTransfer.effectAllowed = "move";
    event.dataTransfer.setData("text/plain", ui.conditionalRuleDragId ?? "");
  }
});

elements.structuredSurface.addEventListener("dragover", (event) => {
  if (!ui.conditionalRuleDragId || !ui.conditionalFormattingOpen) {
    return;
  }

  const dropTarget = getConditionalRuleDropTarget(event);
  if (!dropTarget || dropTarget.ruleId === ui.conditionalRuleDragId) {
    return;
  }

  event.preventDefault();
  event.dataTransfer.dropEffect = "move";
  if (
    ui.conditionalRuleDrop?.ruleId !== dropTarget.ruleId ||
    ui.conditionalRuleDrop?.edge !== dropTarget.edge
  ) {
    ui.conditionalRuleDrop = dropTarget;
    if (ui.state) {
      render(ui.state);
    }
  }
});

elements.structuredSurface.addEventListener("drop", (event) => {
  if (!ui.conditionalRuleDragId || !ui.conditionalFormattingOpen || !ui.state?.activeSheet) {
    return;
  }

  const rules = service.getConditionalFormats(ui.state.activeSheet.id);
  const dropTarget = getConditionalRuleDropTarget(event) ?? ui.conditionalRuleDrop;
  const destinationIndex = getConditionalRuleDestinationIndex(
    rules,
    ui.conditionalRuleDragId,
    dropTarget,
  );
  if (destinationIndex < 0) {
    resetConditionalRuleDragState(true);
    return;
  }

  event.preventDefault();
  const ruleId = ui.conditionalRuleDragId;
  resetConditionalRuleDragState();
  service.moveConditionalFormat(ruleId, destinationIndex);
});

elements.structuredSurface.addEventListener("dragend", () => {
  resetConditionalRuleDragState(true);
});

elements.recordFields.addEventListener("change", (event) => {
  const target = event.target;
  if (
    !(
      target instanceof HTMLInputElement ||
      target instanceof HTMLTextAreaElement ||
      target instanceof HTMLSelectElement
    )
  ) {
    return;
  }

  updateRecordFieldFromInput(target);
});

elements.formulaInput.addEventListener("focus", () => {
  ui.ignoreFormulaRender = true;
  ui.formulaAutocompleteIndex = 0;
  setGridInteractionActive(true);
  syncFormulaPreview(elements.formulaInput.value);
});

elements.formulaInput.addEventListener("input", () => {
  ui.formulaAutocompleteIndex = 0;
  syncFormulaPreview(elements.formulaInput.value);
});

elements.formulaInput.addEventListener("click", () => {
  renderFormulaAssist();
});

elements.formulaInput.addEventListener("keyup", () => {
  renderFormulaAssist();
});

elements.formulaInput.addEventListener("blur", () => {
  ui.ignoreFormulaRender = false;
  hideFormulaAssist();
  commitFormulaInput(false);
});

elements.formulaInput.addEventListener("keydown", (event) => {
  const autocompleteVisible = !elements.formulaAutocomplete.hidden;

  if (event.key === "ArrowDown" && autocompleteVisible) {
    event.preventDefault();
    const buttons = elements.formulaAutocomplete.querySelectorAll("button[data-function-name]");
    ui.formulaAutocompleteIndex = Math.min(ui.formulaAutocompleteIndex + 1, buttons.length - 1);
    renderFormulaAssist();
    return;
  }

  if (event.key === "ArrowUp" && autocompleteVisible) {
    event.preventDefault();
    ui.formulaAutocompleteIndex = Math.max(ui.formulaAutocompleteIndex - 1, 0);
    renderFormulaAssist();
    return;
  }

  if (event.key === "Tab") {
    event.preventDefault();
    if (autocompleteVisible && applySelectedFormulaAutocomplete()) {
      return;
    }
    ui.ignoreFormulaRender = false;
    blurFormulaControls();
    focusGrid();
    return;
  }

  if (event.key === "Enter") {
    event.preventDefault();
    if (autocompleteVisible && applySelectedFormulaAutocomplete()) {
      return;
    }
    ui.ignoreFormulaRender = false;
    commitFormulaInput(true);
    return;
  }

  if (event.key === "Escape") {
    hideFormulaAssist();
    ui.ignoreFormulaRender = false;
    blurFormulaControls();
  }
});

elements.formulaSelect.addEventListener("focus", () => {
  ui.ignoreFormulaRender = true;
  setGridInteractionActive(true);
});

elements.formulaSelect.addEventListener("change", () => {
  commitFormulaInput(false);
});

elements.formulaSelect.addEventListener("blur", () => {
  ui.ignoreFormulaRender = false;
  commitFormulaInput(false);
});

elements.formulaSelect.addEventListener("keydown", (event) => {
  if (event.key === "Tab") {
    ui.ignoreFormulaRender = false;
    return;
  }

  if (event.key === "Enter") {
    event.preventDefault();
    ui.ignoreFormulaRender = false;
    commitFormulaInput(true);
    focusGrid();
    return;
  }

  if (event.key === "Escape") {
    ui.ignoreFormulaRender = false;
    blurFormulaControls();
  }
});

elements.formulaMultiSelectAdd.addEventListener("focus", () => {
  ui.ignoreFormulaRender = true;
  setGridInteractionActive(true);
});

elements.formulaMultiSelectAdd.addEventListener("change", () => {
  const field = getFormulaField(ui.state);
  const nextChoice = elements.formulaMultiSelectAdd.value;
  if (!field || !nextChoice) {
    return;
  }

  const currentValues = parseStructuredMultiSelectValues(
    service.getStructuredFieldRawValue(ui.state.activeSheet.id, ui.state.selection.row, field.id),
  );
  if (!currentValues.includes(nextChoice)) {
    updateFormulaMultiSelectSelection([...currentValues, nextChoice]);
  }
  elements.formulaMultiSelectAdd.value = "";
});

elements.formulaMultiSelectAdd.addEventListener("blur", () => {
  ui.ignoreFormulaRender = false;
});

elements.formulaMultiSelectAdd.addEventListener("keydown", (event) => {
  if (event.key === "Escape") {
    event.preventDefault();
    ui.ignoreFormulaRender = false;
    blurFormulaControls();
    focusGrid();
  }
});

elements.formulaMultiSelectList.addEventListener("click", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(
    event,
    'button[data-action="remove-formula-multi-select"]',
  );
  const field = getFormulaField(ui.state);
  if (!button || !field || field.type !== "multi_select") {
    return;
  }

  const choiceToRemove = button.dataset.choice ?? "";
  const currentValues = parseStructuredMultiSelectValues(
    service.getStructuredFieldRawValue(ui.state.activeSheet.id, ui.state.selection.row, field.id),
  ).filter((option) => option !== choiceToRemove);

  updateFormulaMultiSelectSelection(currentValues);
});

elements.formulaCheckbox.addEventListener("focus", () => {
  ui.ignoreFormulaRender = true;
  setGridInteractionActive(true);
});

elements.formulaCheckbox.addEventListener("change", () => {
  commitFormulaInput(false);
});

elements.formulaCheckbox.addEventListener("blur", () => {
  ui.ignoreFormulaRender = false;
  commitFormulaInput(false);
});

elements.formulaCheckbox.addEventListener("keydown", (event) => {
  if (event.key === "Tab") {
    ui.ignoreFormulaRender = false;
    return;
  }

  if (event.key === "Enter") {
    event.preventDefault();
    ui.ignoreFormulaRender = false;
    commitFormulaInput(true);
    focusGrid();
    return;
  }

  if (event.key === "Escape") {
    ui.ignoreFormulaRender = false;
    blurFormulaControls();
  }
});

elements.formulaImageUploadButton.addEventListener("click", () => {
  elements.formulaImageFileInput.click();
});

elements.formulaAssist.addEventListener("mousedown", (event) => {
  event.preventDefault();
});

elements.formulaAssist.addEventListener("click", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(
    event,
    'button[data-action="insert-formula-function"]',
  );
  if (!(button instanceof HTMLButtonElement)) {
    return;
  }

  const matches = getFormulaAutocompleteContext(
    elements.formulaInput.value,
    getFormulaInputCursor(),
  )?.matches;
  const nextIndex = matches?.findIndex((entry) => entry.name === button.dataset.functionName) ?? -1;
  if (nextIndex >= 0) {
    ui.formulaAutocompleteIndex = nextIndex;
  }
  applySelectedFormulaAutocomplete();
  elements.formulaInput.focus();
});

elements.formulaImageFileInput.addEventListener("change", async () => {
  const file = elements.formulaImageFileInput.files?.[0];
  if (!file || !ui.state?.activeSheet) {
    return;
  }

  const { row, col } = ui.state.selection;
  try {
    const dataUrl = await readFileAsDataUrl(file);
    service.setCell(row, col, dataUrl);
  } finally {
    elements.formulaImageFileInput.value = "";
  }
});

function isColumnResizeIntent(header, event) {
  const rect = header.getBoundingClientRect();
  return rect.right - event.clientX <= 8;
}

function isRowResizeIntent(label, event) {
  const rect = label.getBoundingClientRect();
  return rect.bottom - event.clientY <= 6;
}

function updateResizeHintFromEvent(event) {
  if (ui.resizing || ui.pointerAction || ui.reorder) {
    return;
  }

  const target = event.target instanceof HTMLElement ? event.target : null;
  const header = target?.closest("th[data-col]");
  if (header) {
    const col = Number.parseInt(header.dataset.col, 10);
    setResizeHint(isColumnResizeIntent(header, event) ? { kind: "col", index: col } : null);
    return;
  }

  const rowLabel = target?.closest("td.row-label");
  if (rowLabel) {
    const row = Number.parseInt(rowLabel.dataset.row, 10);
    setResizeHint(isRowResizeIntent(rowLabel, event) ? { kind: "row", index: row } : null);
    return;
  }

  setResizeHint(null);
}

elements.gridScroll.addEventListener("mousedown", () => {
  clearPendingHeaderSort();
  if (
    document.activeElement === elements.formulaInput ||
    document.activeElement === elements.formulaSelect ||
    document.activeElement === elements.formulaCheckbox
  ) {
    blurFormulaControls();
  }
  focusGrid();
});

elements.table.addEventListener("mousedown", (event) => {
  clearPendingHeaderSort();
  if (event.target instanceof HTMLElement && event.target.closest("[data-cell-editor-control]")) {
    setGridInteractionActive(true);
    return;
  }

  if (event.button !== 0 || event.ctrlKey) {
    return;
  }

  const fillHandle = closestFromEvent<HTMLElement>(event, '[data-fill-handle="true"]');
  if (fillHandle && ui.state?.activeSheet) {
    event.preventDefault();
    focusGrid();
    ui.fillDrag = {
      sourceBounds: getSelectionBounds(ui.state.selection),
      targetBounds: getSelectionBounds(ui.state.selection),
    };
    return;
  }

  if (closestFromEvent<HTMLElement>(event, '[data-action="sort-column"]')) {
    event.preventDefault();
    return;
  }

  const header = closestFromEvent<HTMLElement>(event, "th[data-col]");
  if (header) {
    const col = Number.parseInt(header.dataset.col, 10);
    event.preventDefault();
    focusGrid();

    if (isColumnResizeIntent(header, event)) {
      setResizeHint({ kind: "col", index: col });
      ui.resizing = {
        kind: "col",
        index: col,
        startPointer: event.clientX,
        startSize: header.getBoundingClientRect().width,
        lastSize: header.getBoundingClientRect().width,
      };
      return;
    }

    setResizeHint(null);
    ui.pointerAction = {
      kind: "col",
      index: col,
      overIndex: col,
      dropEdge: "after",
      startX: event.clientX,
      startY: event.clientY,
      shiftKey: event.shiftKey,
    };
    return;
  }

  const rowLabel = closestFromEvent<HTMLElement>(event, "td.row-label");
  if (rowLabel) {
    const row = Number.parseInt(rowLabel.dataset.row, 10);
    event.preventDefault();
    focusGrid();

    if (isRowResizeIntent(rowLabel, event)) {
      setResizeHint({ kind: "row", index: row });
      ui.resizing = {
        kind: "row",
        index: row,
        startPointer: event.clientY,
        startSize: rowLabel.getBoundingClientRect().height,
        lastSize: rowLabel.getBoundingClientRect().height,
      };
      return;
    }

    setResizeHint(null);
    ui.pointerAction = {
      kind: "row",
      index: row,
      overIndex: row,
      dropEdge: "after",
      startX: event.clientX,
      startY: event.clientY,
      shiftKey: event.shiftKey,
    };
    return;
  }

  const cell = closestFromEvent<HTMLElement>(event, "td.cell");
  if (!cell) {
    return;
  }

  const row = Number.parseInt(cell.dataset.row, 10);
  const col = Number.parseInt(cell.dataset.col, 10);

  if (shouldInsertFormulaReference()) {
    event.preventDefault();
    insertFormulaReference(toA1(row, col));
    return;
  }

  if (
    document.activeElement === elements.formulaInput ||
    document.activeElement === elements.formulaSelect ||
    document.activeElement === elements.formulaCheckbox
  ) {
    blurFormulaControls();
  }

  event.preventDefault();
  focusGrid();
  resetHeaderSelectionAnchor();

  if (event.shiftKey && ui.state?.activeSheet) {
    ui.dragging = null;
    ui.persistentRangeSelection = true;
    service.setSelection({
      row: ui.state.selection.row,
      col: ui.state.selection.col,
      rowEnd: row,
      colEnd: col,
    });
    return;
  }

  ui.persistentRangeSelection = false;
  ui.dragging = {
    anchorRow: row,
    anchorCol: col,
    endRow: row,
    endCol: col,
    moved: false,
  };

  service.setSelection({
    row,
    col,
    rowEnd: row,
    colEnd: col,
  });
});

elements.table.addEventListener("mousemove", (event) => {
  updateResizeHintFromEvent(event);

  if (!ui.dragging) {
    return;
  }

  if ((event.buttons & 1) !== 1) {
    ui.dragging = null;
    return;
  }

  const cell = closestFromEvent<HTMLElement>(event, "td.cell");
  if (!cell) {
    return;
  }

  const row = Number.parseInt(cell.dataset.row, 10);
  const col = Number.parseInt(cell.dataset.col, 10);

  if (row === ui.dragging.endRow && col === ui.dragging.endCol) {
    return;
  }

  ui.dragging.endRow = row;
  ui.dragging.endCol = col;
  ui.dragging.moved = true;

  service.setSelection({
    row: ui.dragging.anchorRow,
    col: ui.dragging.anchorCol,
    rowEnd: row,
    colEnd: col,
  });
});

elements.table.addEventListener("mouseleave", () => {
  if (!ui.resizing && !ui.pointerAction && !ui.reorder) {
    setResizeHint(null);
  }
});

globalThis.addEventListener("mousemove", (event) => {
  if (ui.fillDrag) {
    document.body.style.cursor = "crosshair";
    const cell = getGridCellFromPoint(event.clientX, event.clientY);
    if (!cell) {
      return;
    }

    const nextBounds = {
      startRow: Math.min(ui.fillDrag.sourceBounds.startRow, cell.row),
      endRow: Math.max(ui.fillDrag.sourceBounds.endRow, cell.row),
      startCol: Math.min(ui.fillDrag.sourceBounds.startCol, cell.col),
      endCol: Math.max(ui.fillDrag.sourceBounds.endCol, cell.col),
      minRow: Math.min(ui.fillDrag.sourceBounds.startRow, cell.row),
      maxRow: Math.max(ui.fillDrag.sourceBounds.endRow, cell.row),
      minCol: Math.min(ui.fillDrag.sourceBounds.startCol, cell.col),
      maxCol: Math.max(ui.fillDrag.sourceBounds.endCol, cell.col),
    };

    const previous = ui.fillDrag.targetBounds;
    if (
      previous.startRow !== nextBounds.startRow ||
      previous.endRow !== nextBounds.endRow ||
      previous.startCol !== nextBounds.startCol ||
      previous.endCol !== nextBounds.endCol
    ) {
      ui.fillDrag.targetBounds = nextBounds;
      if (ui.state) {
        render(ui.state);
      }
    }
    return;
  }

  if (ui.resizing) {
    if (ui.resizing.kind === "col") {
      document.body.style.cursor = "col-resize";
      const nextSize = Math.max(
        64,
        Math.min(320, ui.resizing.startSize + event.clientX - ui.resizing.startPointer),
      );
      if (nextSize !== ui.resizing.lastSize) {
        ui.resizing.lastSize = nextSize;
        service.resizeColumn(ui.resizing.index, nextSize);
      }
      return;
    }

    document.body.style.cursor = "row-resize";
    const nextSize = Math.max(
      18,
      Math.min(120, ui.resizing.startSize + event.clientY - ui.resizing.startPointer),
    );
    if (nextSize !== ui.resizing.lastSize) {
      ui.resizing.lastSize = nextSize;
      service.resizeRow(ui.resizing.index, nextSize);
    }
    return;
  }

  if (ui.pointerAction || ui.reorder) {
    document.body.style.cursor = "grabbing";
    if (ui.pointerAction && !ui.reorder) {
      const movedX = Math.abs(event.clientX - ui.pointerAction.startX);
      const movedY = Math.abs(event.clientY - ui.pointerAction.startY);
      if (Math.max(movedX, movedY) >= 5) {
        ui.reorder = {
          kind: ui.pointerAction.kind,
          fromIndex: ui.pointerAction.index,
          overIndex: ui.pointerAction.index,
          dropEdge: "after",
          pointerX: event.clientX,
          pointerY: event.clientY,
        };
        render(ui.state);
      }
    }

    if (ui.reorder) {
      const target = resolveReorderTarget(ui.reorder.kind, event);
      const previousOverIndex = ui.reorder.overIndex;
      const previousDropEdge = ui.reorder.dropEdge;
      ui.reorder.pointerX = event.clientX;
      ui.reorder.pointerY = event.clientY;
      if (target) {
        ui.reorder.overIndex = target.index;
        ui.reorder.dropEdge = target.dropEdge;
      }
      updateDragPreview(ui.reorder);
      if (previousOverIndex !== ui.reorder.overIndex || previousDropEdge !== ui.reorder.dropEdge) {
        render(ui.state);
      }
    }
  }
});

globalThis.addEventListener("mouseup", () => {
  if (ui.fillDrag && ui.state?.activeSheet) {
    const source = ui.fillDrag.sourceBounds;
    const target = ui.fillDrag.targetBounds;
    const changed =
      source.startRow !== target.startRow ||
      source.endRow !== target.endRow ||
      source.startCol !== target.startCol ||
      source.endCol !== target.endCol;

    if (changed) {
      service.fillRange(source, target);
      ui.persistentRangeSelection = true;
      service.setSelection({
        row: target.startRow,
        col: target.startCol,
        rowEnd: target.endRow,
        colEnd: target.endCol,
      });
    }
    ui.fillDrag = null;
    document.body.style.cursor = "";
    if (ui.state) {
      render(ui.state);
    }
    return;
  }

  if (ui.resizing?.kind === "col") {
    ui.suppressNextHeaderClick = true;
    globalThis.setTimeout(() => {
      ui.suppressNextHeaderClick = false;
    }, 0);
  }

  if (ui.pointerAction && !ui.reorder) {
    const pointerAction = ui.pointerAction;
    ui.pointerAction = null;
    if (pointerAction.kind === "col") {
      selectColumn(pointerAction.index, pointerAction.shiftKey);
    } else if (pointerAction.kind === "row") {
      selectRow(pointerAction.index, pointerAction.shiftKey);
    }
  }

  if (ui.reorder) {
    const reorder = ui.reorder;
    ui.reorder = null;
    if (reorder.kind === "sheet") {
      ui.suppressNextSheetTabClick = true;
      globalThis.setTimeout(() => {
        ui.suppressNextSheetTabClick = false;
      }, 0);
    } else if (reorder.kind === "col") {
      ui.suppressNextHeaderClick = true;
      globalThis.setTimeout(() => {
        ui.suppressNextHeaderClick = false;
      }, 0);
    }
    const destinationIndex = getReorderDestinationIndex(reorder);
    if (reorder.fromIndex !== destinationIndex) {
      if (reorder.kind === "col") {
        service.moveCol(reorder.fromIndex, destinationIndex);
      } else if (reorder.kind === "row") {
        service.moveRow(reorder.fromIndex, destinationIndex);
      } else {
        service.moveSheet(reorder.fromIndex, destinationIndex);
      }
    } else if (ui.state) {
      render(ui.state);
    }
  }

  ui.pointerAction = null;
  ui.resizing = null;
  document.body.style.cursor = "";
  setResizeHint(null);
  hideDragPreview();

  if (ui.dragging?.moved) {
    ui.persistentRangeSelection = true;
    if (ui.state) {
      render(ui.state);
    }
  }
  ui.dragging = null;
});

elements.table.addEventListener("dblclick", (event) => {
  const header = closestFromEvent<HTMLElement>(event, "th[data-col]");
  if (header && ui.state?.activeSheet && !isStructuredSheet(ui.state.activeSheet)) {
    clearPendingHeaderSort();
    const col = Number.parseInt(header.dataset.col, 10);
    const currentLabel = getColumnDisplayLabel(ui.state.activeSheet, col);
    const nextName = globalThis.prompt(
      "Column heading (leave blank to reset to the default letter)",
      currentLabel,
    );
    if (nextName == null) {
      return;
    }
    service.renameColumnLabel(col, nextName);
    return;
  }

  const cell = closestFromEvent<HTMLElement>(event, "td.cell");
  if (cell && isStructuredSheet(ui.state?.activeSheet)) {
    ui.recordPanelOpen = true;
    renderRecordPanel(ui.state);
  } else if (cell && ui.state?.activeSheet && !isStructuredSheet(ui.state.activeSheet)) {
    ui.ignoreFormulaRender = true;
    focusFormulaEditor({ selectAll: true });
    return;
  }

  ui.persistentRangeSelection = false;
  focusGrid();
});

elements.table.addEventListener("click", (event) => {
  const removeMultiSelectButton = closestFromEvent<HTMLElement>(
    event,
    '[data-action="remove-cell-multi-select"]',
  );
  if (removeMultiSelectButton) {
    const context = getStructuredCellEditorContext(removeMultiSelectButton);
    if (!context || context.field.type !== "multi_select") {
      return;
    }

    const currentValues = parseStructuredMultiSelectValues(
      service.getStructuredFieldRawValue(ui.state.activeSheet.id, context.row, context.field.id),
    ).filter((option) => option !== (removeMultiSelectButton.dataset.choice ?? ""));
    service.setCell(context.row, context.col, currentValues);
    focusGrid();
    return;
  }

  const addRecordButton = closestFromEvent<HTMLButtonElement>(
    event,
    'button[data-action="table-add-record"]',
  );
  if (addRecordButton) {
    addStructuredRecordFromGrid();
    return;
  }

  const sortButton = closestFromEvent<HTMLButtonElement>(
    event,
    'button[data-action="sort-column"]',
  );
  if (sortButton) {
    event.preventDefault();
    event.stopPropagation();
    clearPendingHeaderSort();
    const col = Number.parseInt(sortButton.dataset.col ?? "", 10);
    const direction = sortButton.dataset.direction === "desc" ? "desc" : "asc";
    if (Number.isInteger(col)) {
      sortColumn(col, direction);
    }
    focusGrid();
    return;
  }

  const header = closestFromEvent<HTMLElement>(event, "th[data-col]");
  if (!header || !ui.state || event.shiftKey) {
    return;
  }

  if (ui.resizing || ui.reorder || ui.suppressNextHeaderClick) {
    ui.suppressNextHeaderClick = false;
    return;
  }

  const col = Number.parseInt(header.dataset.col, 10);
  if (!Number.isInteger(col)) {
    return;
  }

  clearPendingHeaderSort();

  if (isStructuredSheet(ui.state.activeSheet)) {
    toggleSortForColumn(col);
    return;
  }

  ui.pendingHeaderSort = globalThis.setTimeout(() => {
    ui.pendingHeaderSort = null;
    toggleSortForColumn(col);
  }, 180);
});

elements.table.addEventListener("change", (event) => {
  const target = event.target;
  if (
    !(
      target instanceof HTMLInputElement ||
      target instanceof HTMLSelectElement ||
      target instanceof HTMLTextAreaElement
    )
  ) {
    return;
  }

  const context = getStructuredCellEditorContext(target);
  if (!context) {
    return;
  }

  if (target.dataset.cellEditorKind === "multi_select_add") {
    const nextChoice = target.value;
    if (!nextChoice) {
      return;
    }

    const currentValues = parseStructuredMultiSelectValues(
      service.getStructuredFieldRawValue(ui.state.activeSheet.id, context.row, context.field.id),
    );
    if (!currentValues.includes(nextChoice)) {
      service.setCell(context.row, context.col, [...currentValues, nextChoice]);
    }
    focusGrid();
    return;
  }

  const value =
    target instanceof HTMLInputElement && target.type === "checkbox"
      ? target.checked
      : target.value;
  commitStructuredGridEditorValue(target, value);
});

elements.table.addEventListener("keydown", (event) => {
  const target = event.target;
  if (!(target instanceof HTMLElement) || !target.closest("[data-cell-editor-control]")) {
    return;
  }

  if (event.key === "Escape") {
    event.preventDefault();
    if (ui.state) {
      render(ui.state);
    }
    focusGrid();
    return;
  }

  if (event.key === "Enter") {
    if (
      target instanceof HTMLSelectElement &&
      target.dataset.cellEditorKind === "multi_select_add"
    ) {
      return;
    }

    event.preventDefault();
    const value =
      target instanceof HTMLInputElement && target.type === "checkbox"
        ? target.checked
        : target instanceof HTMLInputElement ||
            target instanceof HTMLSelectElement ||
            target instanceof HTMLTextAreaElement
          ? target.value
          : "";
    commitStructuredGridEditorValue(target, value, { moveDown: true });
    focusGrid();
    return;
  }

  if (event.key === "Tab") {
    event.preventDefault();
    const context = getStructuredCellEditorContext(target);
    if (!context) {
      return;
    }

    if (
      target instanceof HTMLSelectElement &&
      target.dataset.cellEditorKind === "multi_select_add"
    ) {
      moveSelection(context.row, context.col + (event.shiftKey ? -1 : 1));
      focusGrid();
      return;
    }

    const value =
      target instanceof HTMLInputElement && target.type === "checkbox"
        ? target.checked
        : target instanceof HTMLInputElement ||
            target instanceof HTMLSelectElement ||
            target instanceof HTMLTextAreaElement
          ? target.value
          : "";
    service.setCell(context.row, context.col, value);
    moveSelection(context.row, context.col + (event.shiftKey ? -1 : 1));
    focusGrid();
  }
});

elements.table.addEventListener("contextmenu", (event) => {
  clearPendingHeaderSort();
  event.preventDefault();

  const header = closestFromEvent<HTMLElement>(event, "th[data-col]");
  if (header) {
    openContextMenu(
      {
        kind: "col",
        index: Number.parseInt(header.dataset.col, 10),
      },
      event,
    );
    return;
  }

  const rowLabel = closestFromEvent<HTMLElement>(event, "td.row-label");
  if (rowLabel) {
    openContextMenu(
      {
        kind: "row",
        index: Number.parseInt(rowLabel.dataset.row, 10),
      },
      event,
    );
    return;
  }

  const cell = closestFromEvent<HTMLElement>(event, "td.cell");
  if (cell) {
    openContextMenu(
      {
        kind: "cell",
        row: Number.parseInt(cell.dataset.row, 10),
        col: Number.parseInt(cell.dataset.col, 10),
      },
      event,
    );
    return;
  }

  closeContextMenu();
});

elements.commentsList.addEventListener("click", (event) => {
  const button = closestFromEvent<HTMLButtonElement>(
    event,
    'button[data-action="resolve-comment"]',
  );
  if (!button || !ui.state) {
    return;
  }

  service.resolveComment(ui.state.selection.row, ui.state.selection.col, button.dataset.commentId);
});

async function copySelectionToClipboard() {
  const state = ui.state;
  if (!state) {
    return;
  }

  const matrix = selectionMatrix(state, true);
  const text = serializeTsv(matrix);

  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(text);
    }
  } catch (error) {
    console.error("Could not copy the selection to the clipboard.", error);
  }
}

function pasteTextIntoSelection(text) {
  const state = ui.state;
  if (!state || !text) {
    return;
  }

  const matrix = parseTsv(text);
  if (matrix.length === 0) {
    return;
  }

  const bounds = getSelectionBounds(state.selection);
  const selectionHeight = bounds.maxRow - bounds.minRow + 1;
  const selectionWidth = bounds.maxCol - bounds.minCol + 1;
  const matrixWidth = Math.max(...matrix.map((row) => row.length), 0);
  const shouldTile =
    matrix.length > 0 &&
    matrixWidth > 0 &&
    (selectionHeight > matrix.length || selectionWidth > matrixWidth) &&
    selectionHeight % matrix.length === 0 &&
    selectionWidth % matrixWidth === 0;

  service.pasteMatrix(bounds, matrix);

  const rowEnd = bounds.minRow + (shouldTile ? selectionHeight : matrix.length) - 1;
  const colEnd = bounds.minCol + (shouldTile ? selectionWidth : matrixWidth) - 1;

  ui.persistentRangeSelection = true;
  service.setSelection({
    row: bounds.minRow,
    col: bounds.minCol,
    rowEnd,
    colEnd,
  });
}

document.addEventListener("paste", (event) => {
  if (event.defaultPrevented || !ui.state?.activeSheet) {
    return;
  }

  const target = event.target;
  if (isEditableTarget(target)) {
    return;
  }

  const text = event.clipboardData?.getData("text/plain") ?? "";
  if (!text) {
    return;
  }

  event.preventDefault();
  pasteTextIntoSelection(text);
});

document.addEventListener("keydown", async (event) => {
  if (event.defaultPrevented) {
    return;
  }

  const state = ui.state;
  if (!state?.activeSheet) {
    return;
  }

  const target = event.target;
  const isFormulaInput =
    target instanceof HTMLElement &&
    target.closest(
      "#formula-input, #formula-select, #formula-checkbox, #formula-multi-select-wrap",
    );
  const editableTarget = isEditableTarget(target);

  if (editableTarget && !isFormulaInput) {
    return;
  }

  const keyCommand = keyCommandFromEvent(event);

  if (keyCommand.undo) {
    // Let the formula bar keep its native text-editing undo.
    if (isFormulaInput) {
      return;
    }

    event.preventDefault();
    service.undo();
    return;
  }

  if (keyCommand.redo) {
    if (isFormulaInput) {
      return;
    }

    event.preventDefault();
    service.redo();
    return;
  }

  if (keyCommand.copy && !isFormulaInput) {
    event.preventDefault();
    await copySelectionToClipboard();
    return;
  }

  if (keyCommand.toggleBold && !isFormulaInput) {
    event.preventDefault();
    clickButton(elements.formatBoldButton);
    return;
  }

  if (keyCommand.toggleItalic && !isFormulaInput) {
    event.preventDefault();
    clickButton(elements.formatItalicButton);
    return;
  }

  if (event.key === "Escape" && isFormulaInput) {
    event.preventDefault();
    focusGrid();
    return;
  }

  if (isFormulaInput) {
    return;
  }

  if (!ui.gridInteractionActive) {
    return;
  }

  if (event.key === "Tab" && !event.metaKey && !event.ctrlKey && !event.altKey) {
    event.preventDefault();
    ui.ignoreFormulaRender = true;
    focusFormulaEditor({ selectAll: true });
    return;
  }

  if (keyCommand.moveUp) {
    event.preventDefault();
    moveSelection(state.selection.row - 1, state.selection.col, event.shiftKey);
    return;
  }

  if (keyCommand.moveDown) {
    event.preventDefault();
    moveSelection(state.selection.row + 1, state.selection.col, event.shiftKey);
    return;
  }

  if (keyCommand.moveLeft) {
    event.preventDefault();
    moveSelection(state.selection.row, state.selection.col - 1, event.shiftKey);
    return;
  }

  if (keyCommand.moveRight) {
    event.preventDefault();
    moveSelection(state.selection.row, state.selection.col + 1, event.shiftKey);
    return;
  }

  if (keyCommand.enterEdit) {
    event.preventDefault();
    ui.persistentRangeSelection = false;
    ui.ignoreFormulaRender = true;
    focusFormulaEditor({ selectAll: true });
    return;
  }

  if (keyCommand.clearCell) {
    event.preventDefault();
    const bounds = getSelectionBounds(state.selection);
    const matrix = [];
    for (let row = bounds.minRow; row <= bounds.maxRow; row += 1) {
      matrix.push(Array.from({ length: bounds.maxCol - bounds.minCol + 1 }, () => ""));
    }
    service.setRangeValues(bounds.minRow, bounds.minCol, matrix);
    return;
  }

  if (event.key.length === 1 && !event.metaKey && !event.ctrlKey && !event.altKey) {
    event.preventDefault();
    ui.persistentRangeSelection = false;
    ui.ignoreFormulaRender = true;
    if (getFormulaControlKind(state) !== "input") {
      focusFormulaEditor();
      return;
    }

    focusFormulaEditor({ initialValue: event.key });
  }
});

globalThis.addEventListener("beforeunload", () => {
  service.dispose();
});
