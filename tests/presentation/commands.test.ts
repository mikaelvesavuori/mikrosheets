import {
  buildCommands,
  buildDynamicCommand,
  filterCommandActions,
  normalizeCommandText,
  type CommandAction,
} from "../../apps/web/src/presentation/index.js";

function createActions() {
  const noop = () => {};
  return {
    addComment: noop,
    alignCenter: noop,
    alignLeft: noop,
    alignRight: noop,
    clearSort: noop,
    convertSheetMode: noop,
    deleteColumn: noop,
    deleteRow: noop,
    exportCsv: noop,
    exportJson: noop,
    focusFormula: noop,
    focusGrid: noop,
    freezeFirstColumn: noop,
    freezeHeader: noop,
    importCsv: noop,
    importJson: noop,
    insertColumn: noop,
    insertRow: noop,
    newGridSheet: noop,
    newRecord: noop,
    newStructuredView: noop,
    newTableSheet: noop,
    newWorkbook: noop,
    openComments: noop,
    openDetails: noop,
    openLibrary: noop,
    openRevisions: noop,
    openShortcuts: noop,
    print: noop,
    redo: noop,
    saveRevision: noop,
    sortAscending: noop,
    sortDescending: noop,
    toggleBold: noop,
    toggleConditionalFormats: noop,
    toggleItalic: noop,
    toggleTheme: noop,
    undo: noop,
  };
}

describe("command palette", () => {
  test("builds workbook and spreadsheet commands", () => {
    const commands = buildCommands(createActions());
    const ids = commands.map((command) => command.id);

    expect(ids).toContain("new-workbook");
    expect(ids).toContain("library");
    expect(ids).toContain("new-grid-sheet");
    expect(ids).toContain("new-table-sheet");
    expect(ids).toContain("focus-formula");
    expect(ids).toContain("insert-row");
    expect(ids).toContain("bold");
    expect(ids).toContain("export-json");
    expect(commands.find((command) => command.id === "new-workbook")?.shortcut).toBe("Cmd/Ctrl+N");
    expect(commands.find((command) => command.id === "bold")?.shortcut).toBe("Cmd/Ctrl+B");
  });

  test("filters commands by title, detail, keywords, and shortcut", () => {
    const commands: CommandAction[] = [
      {
        detail: "Download the workbook as JSON",
        id: "export-json",
        keywords: "backup",
        run: () => {},
        title: "Export JSON",
      },
      {
        detail: "Add an Airtable-style sheet with fields and records",
        id: "new-table-sheet",
        keywords: "database",
        run: () => {},
        shortcut: "Cmd/Ctrl+T",
        title: "New table sheet",
      },
    ];

    expect(normalizeCommandText("  New    Table  ")).toBe("new table");
    expect(filterCommandActions(commands, "backup").map((command) => command.id)).toEqual([
      "export-json",
    ]);
    expect(filterCommandActions(commands, "database").map((command) => command.id)).toEqual([
      "new-table-sheet",
    ]);
    expect(filterCommandActions(commands, "cmd/ctrl+t").map((command) => command.id)).toEqual([
      "new-table-sheet",
    ]);
  });

  test("builds dynamic named workbook and sheet commands", () => {
    const actions = {
      newGridSheetNamed: vi.fn(),
      newTableSheetNamed: vi.fn(),
      newWorkbookNamed: vi.fn(),
    };

    buildDynamicCommand("new workbook Budget", actions)?.run();
    buildDynamicCommand("new table Clients", actions)?.run();
    buildDynamicCommand("new sheet Q2", actions)?.run();

    expect(actions.newWorkbookNamed).toHaveBeenCalledWith("Budget");
    expect(actions.newTableSheetNamed).toHaveBeenCalledWith("Clients");
    expect(actions.newGridSheetNamed).toHaveBeenCalledWith("Q2");
  });

  test("uses contextual labels and hides unavailable commands", () => {
    const commands = buildCommands(createActions(), {
      canRedo: false,
      canUndo: false,
      conditionalFormattingOpen: true,
      freezeHeader: true,
      hasRevisions: false,
      sheetMode: "grid",
      sortActive: false,
    });
    const ids = commands.map((command) => command.id);

    expect(ids).not.toContain("undo");
    expect(ids).not.toContain("redo");
    expect(ids).not.toContain("restore-revision");
    expect(ids).not.toContain("clear-sort");
    expect(commands.find((command) => command.id === "freeze-header")?.title).toBe(
      "Unfreeze header",
    );
    expect(commands.find((command) => command.id === "conditional-formats")?.title).toBe(
      "Hide conditional formatting",
    );
  });
});
