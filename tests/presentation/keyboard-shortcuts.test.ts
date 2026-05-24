import { keyCommandFromEvent } from "../../apps/web/src/presentation/index.js";

describe("keyboard shortcuts", () => {
  test("maps editing and navigation keys", () => {
    expect(keyCommandFromEvent({ key: "ArrowLeft" }).moveLeft).toBe(true);
    expect(keyCommandFromEvent({ key: "Enter" }).enterEdit).toBe(true);
    expect(keyCommandFromEvent({ key: "Delete" }).clearCell).toBe(true);
  });

  test("maps undo, redo, copy and paste shortcuts", () => {
    expect(
      keyCommandFromEvent({ key: "z", ctrlKey: true, metaKey: false, shiftKey: false }).undo,
    ).toBe(true);
    expect(
      keyCommandFromEvent({ key: "z", ctrlKey: true, metaKey: false, shiftKey: true }).redo,
    ).toBe(true);
    expect(
      keyCommandFromEvent({ key: "c", ctrlKey: false, metaKey: true, shiftKey: false }).copy,
    ).toBe(true);
    expect(
      keyCommandFromEvent({ key: "v", ctrlKey: true, metaKey: false, shiftKey: false }).paste,
    ).toBe(true);
  });

  test("maps app command shortcuts", () => {
    expect(
      keyCommandFromEvent({ key: "k", ctrlKey: false, metaKey: true, shiftKey: false })
        .commandPalette,
    ).toBe(true);
    expect(
      keyCommandFromEvent({ key: "n", ctrlKey: true, metaKey: false, shiftKey: false }).newWorkbook,
    ).toBe(true);
    expect(
      keyCommandFromEvent({ key: "o", ctrlKey: false, metaKey: true, shiftKey: false }).openLibrary,
    ).toBe(true);
    expect(
      keyCommandFromEvent({ key: "p", ctrlKey: true, metaKey: false, shiftKey: false }).print,
    ).toBe(true);
    expect(
      keyCommandFromEvent({ key: "b", ctrlKey: false, metaKey: true, shiftKey: false }).toggleBold,
    ).toBe(true);
    expect(
      keyCommandFromEvent({ key: "/", ctrlKey: false, metaKey: false, shiftKey: true })
        .showShortcuts,
    ).toBe(true);
  });
});
