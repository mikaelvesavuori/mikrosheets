import { describe, expect, test } from "vitest";
import { SpreadsheetService } from "../../packages/core/src/application/index.js";

function createMemoryRepository(initialValue = null) {
  let value = initialValue;
  return {
    load() {
      return value;
    },
    save(next) {
      value = next;
    },
    clear() {
      value = null;
    },
  };
}

function getStructuredFieldByName(sheet, name) {
  return sheet.structured.fields.find((field) => field.name === name);
}

describe("spreadsheet service", () => {
  test("undo and redo restore workbook snapshots", async () => {
    const repository = createMemoryRepository();
    const service = new SpreadsheetService({
      persistenceRepository: repository,
    });

    await service.initialize();
    service.setCell(0, 0, "1");
    service.setCell(0, 0, "2");

    expect(service.getCellRawValue(service.getState().activeSheet.id, 0, 0)).toBe("2");

    service.undo();
    expect(service.getCellRawValue(service.getState().activeSheet.id, 0, 0)).toBe("1");

    service.redo();
    expect(service.getCellRawValue(service.getState().activeSheet.id, 0, 0)).toBe("2");
  });

  test("setRangeValues applies matrix in one operation", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [
      ["A", "B"],
      ["C", "D"],
    ]);

    const state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("A");
    expect(service.getCellRawValue(state.activeSheet.id, 1, 1)).toBe("D");
  });

  test("setRangeValues expands the sheet to fit pasted data", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(99, 25, [
      ["A", "B"],
      ["C", "D"],
    ]);

    const state = service.getState();
    expect(state.activeSheet.rowCount).toBe(101);
    expect(state.activeSheet.colCount).toBe(27);
    expect(service.getCellRawValue(state.activeSheet.id, 100, 26)).toBe("D");
  });

  test("pasteMatrix tiles copied values across larger freeform selections", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    const sheetId = service.getState().activeSheet.id;
    service.pasteMatrix(
      {
        startRow: 0,
        endRow: 1,
        startCol: 0,
        endCol: 3,
      },
      [["A", "B"]],
    );

    expect(service.getCellRawValue(sheetId, 0, 0)).toBe("A");
    expect(service.getCellRawValue(sheetId, 0, 3)).toBe("B");
    expect(service.getCellRawValue(sheetId, 1, 0)).toBe("A");
    expect(service.getCellRawValue(sheetId, 1, 2)).toBe("A");
  });

  test("fillRange extrapolates series values and shifts formula references", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    const sheetId = service.getState().activeSheet.id;
    service.setRangeValues(0, 0, [
      ["1", "2026-04-18", "=A1"],
      ["3", "2026-04-19", ""],
    ]);

    service.fillRange(
      {
        startRow: 0,
        endRow: 1,
        startCol: 0,
        endCol: 0,
      },
      {
        startRow: 0,
        endRow: 4,
        startCol: 0,
        endCol: 0,
      },
    );
    service.fillRange(
      {
        startRow: 0,
        endRow: 1,
        startCol: 1,
        endCol: 1,
      },
      {
        startRow: 0,
        endRow: 3,
        startCol: 1,
        endCol: 1,
      },
    );
    service.fillRange(
      {
        startRow: 0,
        endRow: 0,
        startCol: 2,
        endCol: 2,
      },
      {
        startRow: 0,
        endRow: 0,
        startCol: 2,
        endCol: 4,
      },
    );

    expect(Array.from({ length: 5 }, (_, row) => service.getCellRawValue(sheetId, row, 0))).toEqual(
      ["1", "3", "5", "7", "9"],
    );
    expect(Array.from({ length: 4 }, (_, row) => service.getCellRawValue(sheetId, row, 1))).toEqual(
      ["2026-04-18", "2026-04-19", "2026-04-20", "2026-04-21"],
    );
    expect(service.getCellRawValue(sheetId, 0, 2)).toBe("=A1");
    expect(service.getCellRawValue(sheetId, 0, 3)).toBe("=B1");
    expect(service.getCellRawValue(sheetId, 0, 4)).toBe("=C1");
  });

  test("freeform column labels can be renamed and reset", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.renameColumnLabel(0, "Status");
    let state = service.getState();
    expect(state.activeSheet.columnLabels[0]).toBe("Status");

    service.renameColumnLabel(0, "");
    state = service.getState();
    expect(state.activeSheet.columnLabels[0]).toBeUndefined();
  });

  test("deleteCols removes a selected freeform column range in one operation", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [["A", "B", "C", "D"]]);
    service.deleteCols(1, 2);

    const state = service.getState();
    expect(state.activeSheet.colCount).toBe(24);
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("A");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 1)).toBe("D");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 2)).toBe("");
  });

  test("deleteCols keeps at least one freeform column", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.deleteCols(0, 99);

    expect(service.getState().activeSheet.colCount).toBe(1);
  });

  test("deleteRows removes a selected freeform row range in one operation", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [["A"], ["B"], ["C"], ["D"]]);
    service.deleteRows(1, 2);

    const state = service.getState();
    expect(state.activeSheet.rowCount).toBe(98);
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("A");
    expect(service.getCellRawValue(state.activeSheet.id, 1, 0)).toBe("D");
    expect(service.getCellRawValue(state.activeSheet.id, 2, 0)).toBe("");
  });

  test("deleteRows keeps at least one freeform row", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.deleteRows(0, 999);

    expect(service.getState().activeSheet.rowCount).toBe(1);
  });

  test("sortByColumn keeps frozen header rows above sorted data", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [
      ["Acquisition Date", "Artist"],
      ["2023-07-07", "C"],
      ["2022-05-15", "A"],
      ["2024-01-12", "B"],
    ]);
    service.freezePanes(1, 0);

    service.sortByColumn(0, "asc");

    const state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("Acquisition Date");
    expect(service.getCellRawValue(state.activeSheet.id, 1, 0)).toBe("2022-05-15");
    expect(service.getCellRawValue(state.activeSheet.id, 2, 0)).toBe("2023-07-07");
    expect(service.getCellRawValue(state.activeSheet.id, 3, 0)).toBe("2024-01-12");
    expect(service.getCellRawValue(state.activeSheet.id, 1, 1)).toBe("A");
  });

  test("moveSheet reorders workbook sheets", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.addSheet("Second");
    service.addSheet("Third");
    service.moveSheet(0, 2);

    const state = service.getState();
    expect(state.workbook.sheets.map((sheet) => sheet.name)).toEqual([
      "Second",
      "Third",
      "Sheet 1",
    ]);
  });

  test("can create a structured sheet directly", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.addStructuredSheet("Projects");

    const state = service.getState();
    expect(state.activeSheet.name).toBe("Projects");
    expect(state.activeSheet.mode).toBe("structured");
    expect(state.activeSheet.colCount).toBe(5);
    expect(state.activeSheet.structured.fields).toHaveLength(5);
    expect(state.activeSheet.structured.views).toHaveLength(1);
    expect(state.activeStructuredView.name).toBe("Main view");
  });

  test("deleteCols removes structured fields for the selected column range", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.addStructuredSheet("Projects");
    service.renameStructuredField(0, "Name");
    service.renameStructuredField(1, "Status");
    service.renameStructuredField(2, "Owner");
    service.renameStructuredField(3, "Due");
    service.renameStructuredField(4, "Notes");

    service.deleteCols(1, 3);

    const state = service.getState();
    expect(state.activeSheet.colCount).toBe(2);
    expect(state.activeSheet.structured.fields.map((field) => field.name)).toEqual([
      "Name",
      "Notes",
    ]);
    expect(state.activeSheet.structured.fields.map((field) => field.col)).toEqual([0, 1]);
  });

  test("deleteRows removes structured records for the selected row range", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.addStructuredSheet("Projects");
    service.setRangeValues(0, 0, [["A"], ["B"], ["C"], ["D"]]);
    const initialRowCount = service.getState().activeSheet.rowCount;

    service.deleteRows(1, 2);

    const state = service.getState();
    expect(state.activeSheet.rowCount).toBe(initialRowCount - 2);
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("A");
    expect(service.getCellRawValue(state.activeSheet.id, 1, 0)).toBe("D");
    expect(service.getCellRawValue(state.activeSheet.id, 2, 0)).toBe("");
  });

  test("supports richer local structured field types", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.addStructuredSheet("Fields");
    const sheet = service.getState().activeSheet;
    const [currencyField, percentField, ratingField, durationField, autoNumberField] =
      sheet.structured.fields;

    service.updateStructuredFieldType(currencyField.col, "currency");
    service.updateStructuredFieldType(percentField.col, "percent");
    service.updateStructuredFieldType(ratingField.col, "rating");
    service.updateStructuredFieldType(durationField.col, "duration");
    service.updateStructuredFieldType(autoNumberField.col, "auto_number");

    service.setCell(0, currencyField.col, "$12.50");
    service.setCell(0, percentField.col, "25%");
    service.setCell(0, ratingField.col, "4");
    service.setCell(0, durationField.col, "1h 30m");
    service.setCell(0, autoNumberField.col, "99");

    const state = service.getState();
    expect(service.getStructuredFieldRawValue(state.activeSheet.id, 0, currencyField.id)).toBe(
      "12.5",
    );
    expect(service.getStructuredFieldRawValue(state.activeSheet.id, 0, percentField.id)).toBe("25");
    expect(service.getStructuredFieldDisplayValue(state.activeSheet.id, 0, ratingField.id)).toBe(
      "4/5",
    );
    expect(service.getStructuredFieldDisplayValue(state.activeSheet.id, 0, durationField.id)).toBe(
      "1h 30m",
    );
    expect(
      service.getStructuredFieldDisplayValue(state.activeSheet.id, 0, autoNumberField.id),
    ).toBe("1");
  });

  test("legacy structured form view settings are stripped on load", async () => {
    const repository = createMemoryRepository({
      workbook: {
        activeSheetId: "sheet_legacy",
        sheets: [
          {
            id: "sheet_legacy",
            name: "Legacy",
            rowCount: 10,
            colCount: 1,
            cells: {},
            columnLabels: {},
            freeze: { rows: 0, cols: 0 },
            rowHeights: {},
            colWidths: {},
            comments: {},
            mode: "structured",
            structured: {
              fields: [{ id: "field_name", col: 0, name: "Name", type: "text", options: [] }],
              recordIdsByRow: {},
              recordMetaById: {},
              views: [
                {
                  id: "view_main",
                  name: "Main view",
                  kind: "form",
                  filters: [],
                  sort: null,
                  hiddenFieldIds: [],
                  fieldOrder: ["field_name"],
                  groupFieldId: null,
                  formFieldIds: ["field_name"],
                  requiredFieldIds: ["field_name"],
                  fieldHelp: { field_name: "Name help" },
                },
              ],
              activeViewId: "view_main",
            },
          },
        ],
        revisions: [],
        metadata: {
          createdAt: "2026-04-18T08:00:00.000Z",
          updatedAt: "2026-04-18T08:00:00.000Z",
          schemaVersion: 2,
        },
      },
    });
    const service = new SpreadsheetService({
      persistenceRepository: repository,
    });
    await service.initialize();

    const state = service.getState();
    expect(state.activeSheet.structured.views).toHaveLength(1);
    expect(state.activeStructuredView).not.toHaveProperty("kind");
    expect(state.activeStructuredView).not.toHaveProperty("formFieldIds");
    expect(state.activeStructuredView).not.toHaveProperty("requiredFieldIds");
    expect(state.activeStructuredView).not.toHaveProperty("fieldHelp");
  });

  test("structured conversion creates views and supports adding records", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [
      ["Name", "Status"],
      ["Alice", "Open"],
    ]);

    service.convertActiveSheetToStructured();

    let state = service.getState();
    expect(state.activeSheet.mode).toBe("structured");
    expect(state.activeStructuredView.name).toBe("Main view");
    expect(state.activeSheet.structured.views).toHaveLength(1);
    expect(Object.keys(state.activeSheet.structured.recordIdsByRow)).toHaveLength(1);

    const nameField = state.activeSheet.structured.fields.find((field) => field.name === "Name");
    const statusField = state.activeSheet.structured.fields.find(
      (field) => field.name === "Status",
    );

    service.addStructuredRecord({
      [nameField.id]: "Bob",
      [statusField.id]: "Closed",
    });

    state = service.getState();
    expect(Object.keys(state.activeSheet.structured.recordIdsByRow)).toHaveLength(2);
    expect(service.getCellRawValue(state.activeSheet.id, 1, nameField.col)).toBe("Bob");
    expect(service.getCellRawValue(state.activeSheet.id, 1, statusField.col)).toBe("Closed");
  });

  test("structured links resolve by primary field label and lookups follow linked records", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.addStructuredSheet("Projects");
    let state = service.getState();
    const projectsSheetId = state.activeSheet.id;
    service.saveStructuredField(0, { name: "Project", primary: true });
    service.saveStructuredField(1, {
      name: "Status",
      type: "select",
      options: ["Active", "Paused"],
    });

    state = service.getState();
    const projectField = getStructuredFieldByName(state.activeSheet, "Project");
    const projectStatusField = getStructuredFieldByName(state.activeSheet, "Status");
    service.addStructuredRecord({
      [projectField.id]: "Alpha",
      [projectStatusField.id]: "Active",
    });

    state = service.getState();
    const projectRecordId = state.activeSheet.structured.recordIdsByRow[0];
    expect(service.getStructuredPrimaryField(projectsSheetId)?.id).toBe(projectField.id);
    expect(service.getStructuredRecordMeta(projectsSheetId, 0)).toMatchObject({
      createdAt: expect.any(String),
      updatedAt: expect.any(String),
    });

    service.addStructuredSheet("Tasks");
    state = service.getState();
    const tasksSheetId = state.activeSheet.id;
    service.saveStructuredField(0, { name: "Task", primary: true });
    service.saveStructuredField(1, {
      name: "Project",
      type: "link",
      relatedSheetId: projectsSheetId,
    });

    state = service.getState();
    const taskField = getStructuredFieldByName(state.activeSheet, "Task");
    const taskProjectField = getStructuredFieldByName(state.activeSheet, "Project");
    service.saveStructuredField(2, {
      name: "Project Status",
      type: "lookup",
      lookupFieldId: taskProjectField.id,
      lookupTargetFieldId: projectStatusField.id,
    });

    state = service.getState();
    const taskLookupField = getStructuredFieldByName(state.activeSheet, "Project Status");
    service.addStructuredRecord({
      [taskField.id]: "Write docs",
      [taskProjectField.id]: "Alpha",
    });

    expect(service.getStructuredLinkOptions(tasksSheetId, taskProjectField.id)).toEqual([
      {
        label: "Alpha",
        recordId: projectRecordId,
        row: 0,
      },
    ]);
    expect(service.getStructuredFieldRawValue(tasksSheetId, 0, taskProjectField.id)).toBe(
      projectRecordId,
    );
    expect(service.getStructuredFieldDisplayValue(tasksSheetId, 0, taskProjectField.id)).toBe(
      "Alpha",
    );
    expect(service.getStructuredFieldDisplayValue(tasksSheetId, 0, taskLookupField.id)).toBe(
      "Active",
    );

    service.setActiveSheet(projectsSheetId);
    service.setCell(0, projectStatusField.col, "Paused");

    expect(service.getStructuredFieldDisplayValue(tasksSheetId, 0, taskLookupField.id)).toBe(
      "Paused",
    );

    service.deleteStructuredRecord(0);

    expect(service.getStructuredFieldRawValue(tasksSheetId, 0, taskProjectField.id)).toBe("");
    expect(service.getStructuredFieldDisplayValue(tasksSheetId, 0, taskLookupField.id)).toBe("");
    expect(service.getStructuredRecordMeta(projectsSheetId, 0)).toBeNull();
  });

  test("structured grid cells and grid lookups read values from a grid sheet", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [
      ["Artist", "Album", "Acquisition Date"],
      ["Miles Davis", "Kind of Blue", "1959-08-17"],
      ["John Coltrane", "Blue Train", "1958-01-01"],
    ]);
    service.freezePanes(1, 0);
    const gridSheet = service.getState().activeSheet;

    service.addStructuredSheet("Collection");
    service.renameStructuredField(0, "Vinyl");
    service.renameStructuredField(1, "Album");
    let state = service.getState();
    const vinylField = getStructuredFieldByName(state.activeSheet, "Vinyl");
    const albumField = getStructuredFieldByName(state.activeSheet, "Album");

    service.saveStructuredField(vinylField.col, {
      type: "grid_ref",
      relatedSheetId: gridSheet.id,
    });
    state = service.getState();
    const gridRefField = getStructuredFieldByName(state.activeSheet, "Vinyl");
    service.saveStructuredField(albumField.col, {
      type: "grid_lookup",
      lookupFieldId: gridRefField.id,
      lookupTargetFieldId: "2",
    });

    const referenceOptions = service.getStructuredGridReferenceOptions(
      service.getState().activeSheet.id,
      gridRefField.id,
    );
    expect(referenceOptions.map((option) => option.label)).toContain("B2: Kind of Blue");
    expect(referenceOptions.map((option) => option.label)).not.toContain("B1: Album");

    service.setCell(0, gridRefField.col, "B2: Kind of Blue");

    state = service.getState();
    expect(service.getStructuredFieldDisplayValue(state.activeSheet.id, 0, gridRefField.id)).toBe(
      "Kind of Blue",
    );
    expect(service.getStructuredFieldRawValue(state.activeSheet.id, 0, albumField.id)).toBe(
      "1959-08-17",
    );
    expect(service.getStructuredFieldDisplayValue(state.activeSheet.id, 0, albumField.id)).toBe(
      "1959-08-17",
    );

    service.setCell(0, gridRefField.col, `${gridSheet.name}!B2: Kind of Blue`);
    expect(service.getStructuredFieldDisplayValue(state.activeSheet.id, 0, gridRefField.id)).toBe(
      "Kind of Blue",
    );
  });

  test("structured select fields only accept configured options", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [["Status"], ["Open"]]);
    service.convertActiveSheetToStructured();
    service.updateStructuredFieldType(0, "select", ["Open", "Closed"]);

    let state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("Open");

    service.setCell(0, 0, "Bogus");
    state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("Open");
  });

  test("structured multi-select fields keep only configured choices", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [["Tags"]]);
    service.convertActiveSheetToStructured();
    service.updateStructuredFieldType(0, "multi_select", ["Red", "Blue", "Green"]);

    service.setCell(0, 0, ["Red", "Blue"]);

    let state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("Red, Blue");
    expect(
      service.getStructuredFieldDisplayValue(
        state.activeSheet.id,
        0,
        state.activeSheet.structured.fields[0].id,
      ),
    ).toBe("Red, Blue");

    service.setCell(0, 0, "Red, Bogus, Green");
    state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("Red, Green");
  });

  test("structured sheets convert back to freeform using column labels instead of header rows", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [
      ["Name", "Status"],
      ["Alice", "Open"],
    ]);
    service.convertActiveSheetToStructured();
    service.convertActiveSheetToFreeform();

    const state = service.getState();
    expect(state.activeSheet.mode).toBe("freeform");
    expect(state.activeSheet.columnLabels[0]).toBe("Name");
    expect(state.activeSheet.columnLabels[1]).toBe("Status");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("Alice");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 1)).toBe("Open");
  });

  test("structured view settings persist through JSON export and import", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [
      ["Name", "Status"],
      ["Beta", "Open"],
    ]);
    service.convertActiveSheetToStructured();

    let state = service.getState();
    const nameField = getStructuredFieldByName(state.activeSheet, "Name");
    const statusField = getStructuredFieldByName(state.activeSheet, "Status");

    service.renameActiveStructuredView("Board");
    service.setStructuredViewSortByField(statusField.id, "desc");
    service.setStructuredViewGroupByField(statusField.id);
    service.addStructuredViewFilter(nameField.id, "contains", "Be");
    service.moveStructuredFieldInActiveView(statusField.id, -1);
    service.toggleStructuredFieldHidden(nameField.col);

    state = service.getState();
    const filterId = state.activeStructuredView.filters[0].id;
    service.updateStructuredViewFilter(filterId, {
      operator: "starts_with",
      value: "B",
    });
    service.setStructuredPrimaryField(nameField.col);

    const exported = service.exportJson();
    const importedService = new SpreadsheetService({
      persistenceRepository: null,
    });
    importedService.initialize();
    importedService.importJson(exported);

    let importedState = importedService.getState();
    expect(importedState.activeStructuredView.name).toBe("Board");
    expect(importedState.activeStructuredView.sort).toEqual({
      direction: "desc",
      fieldId: statusField.id,
    });
    expect(importedState.activeStructuredView.groupFieldId).toBe(statusField.id);
    expect(importedState.activeStructuredView.filters).toEqual([
      expect.objectContaining({
        fieldId: nameField.id,
        operator: "starts_with",
        value: "B",
      }),
    ]);
    expect(importedState.activeStructuredView.fieldOrder.slice(0, 2)).toEqual([
      statusField.id,
      nameField.id,
    ]);
    expect(importedState.activeStructuredView.hiddenFieldIds).toContain(nameField.id);
    expect(importedService.getStructuredPrimaryField(importedState.activeSheet.id)?.id).toBe(
      nameField.id,
    );

    importedService.removeStructuredViewFilter(importedState.activeStructuredView.filters[0].id);
    importedState = importedService.getState();
    expect(importedState.activeStructuredView.filters).toHaveLength(0);
  });

  test("structured number and date fields reject invalid edits", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [
      ["Amount", "Due"],
      ["12", "2026-04-18"],
    ]);
    service.convertActiveSheetToStructured();
    service.updateStructuredFieldType(0, "number");
    service.updateStructuredFieldType(1, "date");

    let state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("12");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 1)).toBe("2026-04-18");

    service.setCell(0, 0, "not-a-number");
    service.setCell(0, 1, "not-a-date");

    state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("12");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 1)).toBe("2026-04-18");
  });

  test("structured url, email and image fields validate edits", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [["Site", "Contact", "Logo"]]);
    service.convertActiveSheetToStructured();
    service.updateStructuredFieldType(0, "url");
    service.updateStructuredFieldType(1, "email");
    service.updateStructuredFieldType(2, "image");

    service.setCell(0, 0, "https://mikrosheets.local");
    service.setCell(0, 1, "hello@example.com");
    service.setCell(0, 2, "data:image/png;base64,AAAA");

    let state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("https://mikrosheets.local/");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 1)).toBe("hello@example.com");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 2)).toBe("data:image/png;base64,AAAA");

    service.setCell(0, 0, "not-a-url");
    service.setCell(0, 1, "not-an-email");
    service.setCell(0, 2, "not-an-image");

    state = service.getState();
    expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("https://mikrosheets.local/");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 1)).toBe("hello@example.com");
    expect(service.getCellRawValue(state.activeSheet.id, 0, 2)).toBe("data:image/png;base64,AAAA");
  });

  test("freeform formatting persists across clears and affects display formatting", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    const sheetId = service.getState().activeSheet.id;
    service.setCell(0, 0, "0.25");
    service.setCellStyleRange(0, 0, 0, 0, {
      bold: true,
      italic: true,
      fill: "sky",
      align: "center",
      format: "percent",
    });

    expect(service.getCellStyle(sheetId, 0, 0)).toEqual({
      align: "center",
      bold: true,
      fill: "sky",
      format: "percent",
      italic: true,
    });
    expect(service.getCellDisplayValue(sheetId, 0, 0)).toBe("25%");

    service.clearCell(0, 0);

    expect(service.getCellRawValue(sheetId, 0, 0)).toBe("");
    expect(service.getCellStyle(sheetId, 0, 0)).toEqual({
      align: "center",
      bold: true,
      fill: "sky",
      format: "percent",
      italic: true,
    });
  });

  test("freeform CSV export and import round-trip cell content", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setRangeValues(0, 0, [
      ["Name", "Status"],
      ["Alice", "Open"],
    ]);
    const csv = service.exportCsv();

    const importedService = new SpreadsheetService({
      persistenceRepository: null,
    });
    importedService.initialize();
    importedService.importCsv(csv);

    const sheetId = importedService.getState().activeSheet.id;
    expect(importedService.getCellRawValue(sheetId, 0, 0)).toBe("Name");
    expect(importedService.getCellRawValue(sheetId, 1, 1)).toBe("Open");
  });

  test("conditional formatting applies fill styles based on rules", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    const sheetId = service.getState().activeSheet.id;
    service.setCell(0, 0, "18");
    service.setCell(0, 1, "cold");
    service.addConditionalFormat(
      {
        startRow: 0,
        endRow: 1,
        startCol: 0,
        endCol: 0,
      },
      "greater_than",
      "10",
      { fill: "sky" },
    );
    service.addConditionalFormat(
      {
        startRow: 0,
        endRow: 0,
        startCol: 0,
        endCol: 0,
      },
      "greater_than",
      "5",
      { fill: "mint" },
    );
    service.addConditionalFormat(
      {
        startRow: 0,
        endRow: 0,
        startCol: 1,
        endCol: 1,
      },
      "contains",
      "cold",
      { fill: "sky" },
    );

    const initialRules = service.getConditionalFormats(sheetId);
    expect(initialRules).toHaveLength(3);
    expect(service.getEffectiveCellStyle(sheetId, 0, 0)).toEqual({ fill: "sky" });
    expect(service.getEffectiveCellStyle(sheetId, 0, 1)).toEqual({ fill: "sky" });
    expect(service.getEffectiveCellStyle(sheetId, 1, 0)).toEqual({});

    service.moveConditionalFormat(initialRules[1].id, 0);
    expect(service.getEffectiveCellStyle(sheetId, 0, 0)).toEqual({ fill: "mint" });
    expect(service.getConditionalFormats(sheetId).map((rule) => rule.id)).toEqual([
      initialRules[1].id,
      initialRules[0].id,
      initialRules[2].id,
    ]);

    service.removeConditionalFormat(service.getConditionalFormats(sheetId)[0].id);
    expect(service.getConditionalFormats(sheetId)).toHaveLength(2);
  });

  test("conditional formatting supports richer operators", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    const sheetId = service.getState().activeSheet.id;
    service.setRangeValues(0, 0, [["prefix-middle", "Beta", "20", "", "hello", "2026-04-18"]]);

    service.addConditionalFormat(
      {
        startRow: 0,
        endRow: 0,
        startCol: 0,
        endCol: 0,
      },
      "starts_with",
      "prefix",
      { fill: "violet" },
    );
    service.addConditionalFormat(
      {
        startRow: 0,
        endRow: 0,
        startCol: 1,
        endCol: 1,
      },
      "does_not_contain",
      "alpha",
      { fill: "coral" },
    );
    service.addConditionalFormat(
      {
        startRow: 0,
        endRow: 0,
        startCol: 2,
        endCol: 2,
      },
      "greater_or_equal",
      "20",
      { fill: "amber" },
    );
    service.addConditionalFormat(
      {
        startRow: 0,
        endRow: 0,
        startCol: 3,
        endCol: 3,
      },
      "is_empty",
      "",
      { fill: "rose" },
    );
    service.addConditionalFormat(
      {
        startRow: 0,
        endRow: 0,
        startCol: 4,
        endCol: 4,
      },
      "ends_with",
      "lo",
      { fill: "blue" },
    );
    service.addConditionalFormat(
      {
        startRow: 0,
        endRow: 0,
        startCol: 5,
        endCol: 5,
      },
      "less_or_equal",
      "2026-04-18",
      { fill: "teal" },
    );

    expect(service.getEffectiveCellStyle(sheetId, 0, 0)).toEqual({ fill: "violet" });
    expect(service.getEffectiveCellStyle(sheetId, 0, 1)).toEqual({ fill: "coral" });
    expect(service.getEffectiveCellStyle(sheetId, 0, 2)).toEqual({ fill: "amber" });
    expect(service.getEffectiveCellStyle(sheetId, 0, 3)).toEqual({ fill: "rose" });
    expect(service.getEffectiveCellStyle(sheetId, 0, 4)).toEqual({ fill: "blue" });
    expect(service.getEffectiveCellStyle(sheetId, 0, 5)).toEqual({ fill: "teal" });
  });
});

describe("spreadsheet service hardening", () => {
  test("structured commands recalculate cross-sheet references", async () => {
    const service = new SpreadsheetService({ persistenceRepository: null });
    await service.initialize();

    service.setCell(0, 0, "7");
    service.addStructuredSheet("Projects");
    const sheetId = service.getState().activeSheet.id;

    service.setCell(0, 0, "='Sheet 1'!A1*6");
    expect(service.getCellDisplayValue(sheetId, 0, 0)).toBe("42");

    service.applyStructuredWorkbookCommand({
      type: "add_structured_record",
      sheetId,
      recordId: "record_test",
      values: {},
    });

    expect(service.getCellDisplayValue(sheetId, 0, 0)).toBe("42");
  });
});
