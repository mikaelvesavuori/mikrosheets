import fs from "node:fs";
import path from "node:path";
import { describe, expect, test } from "vitest";
import { SpreadsheetService } from "../../packages/core/src/application/index.js";

const examplesDir = path.resolve(process.cwd(), "examples");

describe("example workbooks", () => {
  const exampleFiles = fs
    .readdirSync(examplesDir)
    .filter((name) => name.endsWith(".json"))
    .sort();

  test("ships three importable example workbooks", async () => {
    expect(exampleFiles).toEqual([
      "01-quarterly-finance-planner.json",
      "02-launch-tracker.json",
      "03-projects-and-tasks.json",
    ]);
  });

  for (const file of exampleFiles) {
    test(`${file} imports successfully`, async () => {
      const service = new SpreadsheetService({
        persistenceRepository: null,
      });

      await service.initialize();
      const payload = fs.readFileSync(path.join(examplesDir, file), "utf8");

      expect(() => service.importJson(payload)).not.toThrow();

      const state = service.getState();
      expect(state.workbook.sheets.length).toBeGreaterThan(0);
      expect(state.activeSheet).toBeTruthy();

      if (file === "01-quarterly-finance-planner.json") {
        expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("Jan");
        expect(service.getConditionalFormats(state.activeSheet.id)).toHaveLength(2);
      }

      if (file === "02-launch-tracker.json") {
        expect(Object.keys(state.activeSheet.cells)).not.toHaveLength(0);
        expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("Marketing site");
      }

      if (file === "03-projects-and-tasks.json") {
        expect(Object.keys(state.activeSheet.cells)).not.toHaveLength(0);
        expect(service.getCellRawValue(state.activeSheet.id, 0, 0)).toBe("Write launch copy");
        const linkField = state.activeSheet.structured.fields.find(
          (field) => field.name === "Project",
        );
        const lookupField = state.activeSheet.structured.fields.find(
          (field) => field.name === "Project Status",
        );
        expect(service.getStructuredFieldDisplayValue(state.activeSheet.id, 0, linkField.id)).toBe(
          "Project A",
        );
        expect(
          service.getStructuredFieldDisplayValue(state.activeSheet.id, 0, lookupField.id),
        ).toBe("Active");
      }
    });
  }
});
