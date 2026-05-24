import type { CommandAction } from "./command-palette.js";

export type Command = CommandAction;

export type CommandContext = {
  activeTheme?: string;
  canRedo?: boolean;
  canUndo?: boolean;
  commentsOpen?: boolean;
  conditionalFormattingOpen?: boolean;
  detailsOpen?: boolean;
  freezeFirstColumn?: boolean;
  freezeHeader?: boolean;
  hasRevisions?: boolean;
  sheetMode?: "grid" | "table";
  sortActive?: boolean;
};

export interface CommandActions {
  addComment: () => void;
  alignCenter: () => void;
  alignLeft: () => void;
  alignRight: () => void;
  clearSort: () => void;
  convertSheetMode: () => void;
  deleteColumn: () => void;
  deleteRow: () => void;
  exportCsv: () => void;
  exportJson: () => void;
  focusFormula: () => void;
  focusGrid: () => void;
  freezeFirstColumn: () => void;
  freezeHeader: () => void;
  importCsv: () => void;
  importJson: () => void;
  insertColumn: () => void;
  insertRow: () => void;
  newRecord: () => void;
  newGridSheet: () => void;
  newStructuredView: () => void;
  newTableSheet: () => void;
  newWorkbook: () => void | Promise<void>;
  openComments: () => void;
  openDetails: () => void;
  openLibrary: () => void | Promise<void>;
  openRevisions: () => void;
  openShortcuts: () => void;
  print: () => void;
  redo: () => void;
  saveRevision: () => void;
  sortAscending: () => void;
  sortDescending: () => void;
  toggleBold: () => void;
  toggleConditionalFormats: () => void;
  toggleItalic: () => void;
  toggleTheme: () => void;
  undo: () => void;
}

export interface DynamicCommandActions {
  newGridSheetNamed: (name: string) => void;
  newTableSheetNamed: (name: string) => void;
  newWorkbookNamed: (name: string) => void | Promise<void>;
}

export function buildCommands(actions: CommandActions, context: CommandContext = {}): Command[] {
  const tableMode = context.sheetMode === "table";

  return [
    ...workbookCommands(actions),
    ...historyCommands(actions, context),
    ...viewCommands(actions, context),
    ...sheetCommands(actions, context),
    ...formatCommands(actions, context),
    ...tableCommands(actions, tableMode),
    ...fileCommands(actions, context),
  ];
}

export function buildDynamicCommand(input: string, actions: DynamicCommandActions): Command | null {
  const value = input.trim().replace(/\s+/g, " ");
  const workbookName = cleanDynamicName(
    /^(?:new|create)\s+workbook(?:\s+named)?\s+(.+)$/i.exec(value)?.[1] ?? "",
  );
  if (workbookName) {
    return {
      id: "new-workbook",
      title: `New workbook named "${workbookName}"`,
      detail: "Create a local workbook with this name",
      keywords: "file local document create",
      run: () => actions.newWorkbookNamed(workbookName),
    };
  }

  const tableName = cleanDynamicName(
    /^(?:new|create)\s+(?:table\s+sheet|table)(?:\s+named)?\s+(.+)$/i.exec(value)?.[1] ?? "",
  );
  if (tableName) {
    return {
      id: "new-table-sheet",
      title: `New table sheet named "${tableName}"`,
      detail: "Create an Airtable-style sheet with this name",
      keywords: "structured database fields records",
      run: () => actions.newTableSheetNamed(tableName),
    };
  }

  const gridName = cleanDynamicName(
    /^(?:new|create)\s+(?:grid\s+)?sheet(?:\s+named)?\s+(.+)$/i.exec(value)?.[1] ?? "",
  );
  if (gridName) {
    return {
      id: "new-grid-sheet",
      title: `New grid sheet named "${gridName}"`,
      detail: "Create a Numbers-style grid sheet with this name",
      keywords: "spreadsheet tab worksheet",
      run: () => actions.newGridSheetNamed(gridName),
    };
  }

  return null;
}

function workbookCommands(actions: CommandActions): Command[] {
  return [
    {
      id: "new-workbook",
      title: "New workbook",
      detail: "Create a new local workbook",
      keywords: "file document local create",
      shortcut: "Cmd/Ctrl+N",
      run: actions.newWorkbook,
    },
    {
      id: "library",
      title: "Workbook library",
      detail: "Open, rename, duplicate, or delete local workbooks",
      keywords: "files documents browse open",
      shortcut: "Cmd/Ctrl+O",
      run: actions.openLibrary,
    },
  ];
}

function viewCommands(actions: CommandActions, context: CommandContext): Command[] {
  const nextTheme = context.activeTheme === "dark" ? "light" : "dark";

  return [
    {
      id: "focus-formula",
      title: "Edit formula bar",
      detail: "Move focus to the selected cell value",
      keywords: "cell input value edit",
      shortcut: "Tab / Enter",
      run: actions.focusFormula,
    },
    {
      id: "focus-grid",
      title: "Focus grid",
      detail: "Return keyboard focus to the sheet grid",
      keywords: "spreadsheet table cells",
      shortcut: "Esc",
      run: actions.focusGrid,
    },
    {
      id: "comments",
      title: context.commentsOpen ? "Hide comments" : "Comments",
      detail: "Show comments for the selected cell and workbook",
      keywords: "notes discussion annotation",
      run: actions.openComments,
    },
    {
      id: "details",
      title: context.detailsOpen ? "Hide details" : "Details",
      detail: "Show cell and sheet metadata",
      keywords: "inspector metadata information",
      run: actions.openDetails,
    },
    {
      id: "print",
      title: "Print sheet",
      detail: "Open the browser print dialog",
      keywords: "paper pdf output",
      shortcut: "Cmd/Ctrl+P",
      run: actions.print,
    },
    {
      id: "shortcuts",
      title: "Keyboard shortcuts",
      detail: "Show available spreadsheet shortcuts",
      keywords: "help hotkeys",
      shortcut: "?",
      run: actions.openShortcuts,
    },
    {
      id: "theme",
      title: `Switch to ${nextTheme} mode`,
      detail: "Light or dark color mode",
      keywords: "appearance theme light dark",
      run: actions.toggleTheme,
    },
  ];
}

function historyCommands(actions: CommandActions, context: CommandContext): Command[] {
  const commands: Command[] = [];

  if (context.canUndo ?? true) {
    commands.push({
      id: "undo",
      title: "Undo",
      detail: "Reverse the last workbook change",
      keywords: "history",
      shortcut: "Cmd/Ctrl+Z",
      run: actions.undo,
    });
  }

  if (context.canRedo ?? true) {
    commands.push({
      id: "redo",
      title: "Redo",
      detail: "Reapply the last undone workbook change",
      keywords: "history",
      shortcut: "Cmd/Ctrl+Shift+Z",
      run: actions.redo,
    });
  }

  return commands;
}

function sheetCommands(actions: CommandActions, context: CommandContext): Command[] {
  const commands: Command[] = [
    {
      id: "new-grid-sheet",
      title: "New grid sheet",
      detail: "Add a Numbers-style grid sheet",
      keywords: "spreadsheet worksheet tab",
      run: actions.newGridSheet,
    },
    {
      id: "new-table-sheet",
      title: "New table sheet",
      detail: "Add an Airtable-style sheet with fields and records",
      keywords: "database table records fields",
      run: actions.newTableSheet,
    },
    {
      id: "convert-sheet",
      title: context.sheetMode === "table" ? "Turn into grid" : "Turn into table",
      detail: "Switch the active sheet between grid and table modes",
      keywords: "structured airtable numbers database",
      run: actions.convertSheetMode,
    },
    {
      id: "insert-row",
      title: "Insert row",
      detail: "Insert a row at the current selection",
      keywords: "add row record",
      run: actions.insertRow,
    },
    {
      id: "delete-row",
      title: "Delete row",
      detail: "Delete the selected row",
      keywords: "remove row record",
      run: actions.deleteRow,
    },
    {
      id: "insert-column",
      title: "Insert column",
      detail: "Insert a column at the current selection",
      keywords: "add field",
      run: actions.insertColumn,
    },
    {
      id: "delete-column",
      title: "Delete column",
      detail: "Delete the selected column",
      keywords: "remove field",
      run: actions.deleteColumn,
    },
    {
      id: "sort-ascending",
      title: "Sort A-Z",
      detail: "Sort the selected column ascending",
      keywords: "ascending alphabetical",
      run: actions.sortAscending,
    },
    {
      id: "sort-descending",
      title: "Sort Z-A",
      detail: "Sort the selected column descending",
      keywords: "descending alphabetical",
      run: actions.sortDescending,
    },
  ];

  if (context.sortActive ?? true) {
    commands.push({
      id: "clear-sort",
      title: "Clear sort",
      detail: "Remove sorting from the active view",
      keywords: "reset order",
      run: actions.clearSort,
    });
  }

  if (context.sheetMode !== "table") {
    commands.push(
      {
        id: "freeze-header",
        title: context.freezeHeader ? "Unfreeze header" : "Freeze header",
        detail: "Toggle the first row as frozen",
        keywords: "pin top row",
        run: actions.freezeHeader,
      },
      {
        id: "freeze-first-column",
        title: context.freezeFirstColumn ? "Unfreeze first column" : "Freeze first column",
        detail: "Toggle the first column as frozen",
        keywords: "pin left column",
        run: actions.freezeFirstColumn,
      },
    );
  }

  return commands;
}

function formatCommands(actions: CommandActions, context: CommandContext): Command[] {
  if (context.sheetMode === "table") {
    return [];
  }

  return [
    {
      id: "bold",
      title: "Bold",
      detail: "Toggle bold on selected cells",
      keywords: "format strong text",
      shortcut: "Cmd/Ctrl+B",
      run: actions.toggleBold,
    },
    {
      id: "italic",
      title: "Italic",
      detail: "Toggle italic on selected cells",
      keywords: "format emphasis text",
      shortcut: "Cmd/Ctrl+I",
      run: actions.toggleItalic,
    },
    {
      id: "align-left",
      title: "Align left",
      detail: "Left-align selected cells",
      keywords: "format text",
      run: actions.alignLeft,
    },
    {
      id: "align-center",
      title: "Align center",
      detail: "Center-align selected cells",
      keywords: "format text",
      run: actions.alignCenter,
    },
    {
      id: "align-right",
      title: "Align right",
      detail: "Right-align selected cells",
      keywords: "format text",
      run: actions.alignRight,
    },
    {
      id: "conditional-formats",
      title: context.conditionalFormattingOpen
        ? "Hide conditional formatting"
        : "Conditional formatting",
      detail: "Show or hide formatting rules",
      keywords: "rules color highlight",
      run: actions.toggleConditionalFormats,
    },
  ];
}

function tableCommands(actions: CommandActions, tableMode: boolean): Command[] {
  if (!tableMode) {
    return [];
  }

  return [
    {
      id: "new-view",
      title: "New table view",
      detail: "Add a view to the current table sheet",
      keywords: "airtable filter group view",
      run: actions.newStructuredView,
    },
    {
      id: "new-record",
      title: "New table record",
      detail: "Add a record to the current table sheet",
      keywords: "row airtable database",
      run: actions.newRecord,
    },
  ];
}

function fileCommands(actions: CommandActions, context: CommandContext): Command[] {
  const commands: Command[] = [
    {
      id: "save-revision",
      title: "Save revision",
      detail: "Create a named restore point",
      keywords: "history checkpoint version",
      run: actions.saveRevision,
    },
    {
      id: "add-comment",
      title: "Add comment",
      detail: "Attach a comment to the selected cell",
      keywords: "note annotation discussion",
      run: actions.addComment,
    },
    {
      id: "export-csv",
      title: "Export CSV",
      detail: "Download the active sheet as CSV",
      keywords: "download file comma separated",
      run: actions.exportCsv,
    },
    {
      id: "import-csv",
      title: "Import CSV",
      detail: "Load CSV data into the workbook",
      keywords: "upload file comma separated",
      run: actions.importCsv,
    },
    {
      id: "export-json",
      title: "Export JSON",
      detail: "Download the workbook as JSON",
      keywords: "download file backup",
      run: actions.exportJson,
    },
    {
      id: "import-json",
      title: "Import JSON",
      detail: "Load a workbook JSON file",
      keywords: "upload file backup",
      run: actions.importJson,
    },
  ];

  if (context.hasRevisions ?? true) {
    commands.splice(1, 0, {
      id: "restore-revision",
      title: "Restore revision",
      detail: "Open saved workbook revisions",
      keywords: "history checkpoint version",
      run: actions.openRevisions,
    });
  }

  return commands;
}

function cleanDynamicName(name: string) {
  return name
    .trim()
    .replace(/^["']|["']$/g, "")
    .trim();
}
