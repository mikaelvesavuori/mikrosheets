export function escapeHtml(value: unknown) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

const ALLOWED_LINK_SCHEMES = new Set(["http:", "https:", "mailto:", "tel:"]);

function compactForSchemeCheck(text: string) {
  // Browsers strip ASCII whitespace/control characters inside the scheme, so
  // "java\tscript:" would otherwise slip past a naive scheme test.
  // biome-ignore lint/suspicious/noControlCharactersInRegex: intentionally strips control characters
  return text.replace(/[\u0000-\u0020]+/g, "");
}

function schemeOf(text: string) {
  const match = compactForSchemeCheck(text).match(/^([a-zA-Z][a-zA-Z0-9+.-]*):/);
  return match ? `${match[1].toLowerCase()}:` : null;
}

export function sanitizeUrl(value: unknown): string {
  const text = String(value ?? "").trim();
  if (!text) {
    return "";
  }

  const scheme = schemeOf(text);
  if (!scheme) {
    // Relative URL or anchor — no scheme to abuse.
    return text;
  }

  return ALLOWED_LINK_SCHEMES.has(scheme) ? text : "";
}

export function sanitizeImageUrl(value: unknown): string {
  const text = String(value ?? "").trim();
  if (!text) {
    return "";
  }

  const compact = compactForSchemeCheck(text).toLowerCase();
  if (compact.startsWith("data:image/")) {
    return text;
  }

  const scheme = schemeOf(text);
  if (!scheme) {
    return text;
  }

  return scheme === "http:" || scheme === "https:" ? text : "";
}

export function iconUse(name: string) {
  return `<svg class="icon" aria-hidden="true"><use href="#icon-${name}"></use></svg>`;
}
