import { defineConfig } from "vitest/config";

export default defineConfig({
  test: {
    include: ["tests/**/*.test.ts"],
    environment: "node",
    globals: true,
    coverage: {
      provider: "v8",
      reporter: ["text", "html", "json-summary"],
      reportsDirectory: "coverage",
      include: ["apps/**/*.ts", "packages/**/*.ts"],
      exclude: [
        "**/interfaces/*.ts",
        "**/interfaces/**/*.ts",
        "apps/**/index.ts",
        "packages/**/index.ts",
        "apps/web/src/presentation/dom-events.ts",
        "apps/web/src/presentation/main.ts",
      ],
    },
  },
});
