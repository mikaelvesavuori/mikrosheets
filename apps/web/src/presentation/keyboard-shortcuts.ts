export function keyCommandFromEvent(event) {
  const key = event.key.toLowerCase();
  const modifier = event.metaKey || event.ctrlKey;
  const command = {
    commandPalette: modifier && key === "k",
    newWorkbook: modifier && key === "n",
    openLibrary: modifier && key === "o",
    print: modifier && key === "p",
    toggleBold: modifier && key === "b",
    toggleItalic: modifier && key === "i",
    showShortcuts: key === "?" || (event.shiftKey && key === "/"),
    undo: modifier && key === "z" && !event.shiftKey,
    redo: modifier && (key === "y" || (key === "z" && event.shiftKey)),
    copy: modifier && key === "c",
    paste: modifier && key === "v",
    moveUp: key === "arrowup",
    moveDown: key === "arrowdown",
    moveLeft: key === "arrowleft",
    moveRight: key === "arrowright",
    enterEdit: key === "enter",
    clearCell: key === "backspace" || key === "delete",
  };

  return command;
}
