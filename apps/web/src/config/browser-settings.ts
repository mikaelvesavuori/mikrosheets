export function getBrowserSetting(key, fallbackValue = "") {
  try {
    const value = globalThis.localStorage?.getItem(key);
    return value ?? fallbackValue;
  } catch {
    return fallbackValue;
  }
}

export function setBrowserSetting(key, value) {
  try {
    globalThis.localStorage?.setItem(key, value);
  } catch {}
}
