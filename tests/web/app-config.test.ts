import { afterEach, describe, expect, test, vi } from "vitest";
import { createDefaultAppConfig, loadAppConfig } from "../../apps/web/src/config/app-config.js";

const runtime = globalThis as typeof globalThis & {
  MIKROSHEETS_CONFIG?: Record<string, unknown>;
};

describe("app config", () => {
  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
    delete runtime.MIKROSHEETS_CONFIG;
  });

  test("returns defaults when runtime config is unavailable", async () => {
    const fetchSpy = vi.fn().mockRejectedValue(new Error("offline"));
    vi.stubGlobal("fetch", fetchSpy);

    await expect(loadAppConfig()).resolves.toEqual(createDefaultAppConfig());
  });

  test("falls back to the legacy product-specific config file", async () => {
    const fetchSpy = vi
      .fn()
      .mockResolvedValueOnce({ ok: false, status: 404 })
      .mockResolvedValueOnce({
        json: () =>
          Promise.resolve({
            storage: {
              indexedDb: {
                databaseName: "legacy-config-db",
              },
            },
          }),
        ok: true,
      });
    vi.stubGlobal("fetch", fetchSpy);

    await expect(loadAppConfig()).resolves.toMatchObject({
      storage: {
        indexedDb: {
          databaseName: "legacy-config-db",
          stateKey: "default",
        },
      },
    });
    expect(fetchSpy).toHaveBeenNthCalledWith(1, "config.json", { cache: "no-store" });
    expect(fetchSpy).toHaveBeenNthCalledWith(2, "mikrosheets.config.json", {
      cache: "no-store",
    });
  });

  test("merges injected runtime config over defaults", async () => {
    runtime.MIKROSHEETS_CONFIG = {
      storage: {
        indexedDb: {
          databaseName: "custom-db",
        },
      },
    };

    await expect(loadAppConfig()).resolves.toMatchObject({
      storage: {
        indexedDb: {
          databaseName: "custom-db",
          stateKey: "default",
        },
      },
    });
  });
});
