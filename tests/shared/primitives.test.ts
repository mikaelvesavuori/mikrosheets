import {
  createEmitter,
  createId,
  deepClone,
  nowIso,
} from "../../packages/core/src/shared/index.js";

describe("shared primitives", () => {
  test("creates prefixed ids and ISO timestamps", () => {
    expect(createId("sheet")).toMatch(/^sheet_/);
    expect(nowIso()).toMatch(/^\d{4}-\d{2}-\d{2}T/);
  });

  test("deepClone copies nested objects without sharing references", () => {
    const original = { nested: { value: 1 } };
    const cloned = deepClone(original);

    cloned.nested.value = 2;

    expect(original.nested.value).toBe(1);
    expect(cloned.nested.value).toBe(2);
  });

  test("createEmitter subscribes, emits and unsubscribes", () => {
    const emitter = createEmitter();
    const payloads = [];
    const unsubscribe = emitter.on("change", (payload) => payloads.push(payload));

    emitter.emit("change", { ok: true });
    unsubscribe();
    emitter.emit("change", { ok: false });

    expect(payloads).toEqual([{ ok: true }]);
  });
});
