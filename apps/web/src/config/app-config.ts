export function createDefaultAppConfig() {
  return {
    storage: {
      indexedDb: {
        databaseName: "mikrosheets-local",
        stateKey: "default",
        storeName: "workbook_state",
      },
    },
  };
}

function isPlainObject(value) {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

function mergeConfig(baseConfig, overrideConfig) {
  const next = { ...baseConfig };

  for (const [key, value] of Object.entries(overrideConfig ?? {})) {
    if (isPlainObject(value) && isPlainObject(next[key])) {
      next[key] = mergeConfig(next[key], value);
      continue;
    }

    next[key] = value;
  }

  return next;
}

export async function loadAppConfig() {
  const defaults = createDefaultAppConfig();
  const injectedConfig = globalThis.MIKROSHEETS_CONFIG;
  if (isPlainObject(injectedConfig)) {
    return mergeConfig(defaults, injectedConfig);
  }

  try {
    const response = await fetchRuntimeConfig();

    const config = await response.json();
    return isPlainObject(config) ? mergeConfig(defaults, config) : defaults;
  } catch {
    return defaults;
  }
}

async function fetchRuntimeConfig() {
  const preferredResponse = await fetch("config.json", { cache: "no-store" });
  if (preferredResponse.ok) {
    return preferredResponse;
  }

  const legacyResponse = await fetch("mikrosheets.config.json", { cache: "no-store" });
  if (!legacyResponse.ok) {
    throw new Error(`Runtime config returned ${legacyResponse.status}`);
  }

  return legacyResponse;
}
