import { FORMULA_FUNCTION_SPECS } from "../../../../packages/core/src/domain/index.js";
import { escapeHtml } from "./html.js";

export function renderFormulaPreviewMarkup(value: unknown) {
  const text = String(value ?? "");
  if (!text.trim().startsWith("=")) {
    return "";
  }

  const tokens = [];
  const pattern =
    /(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?|[A-Z_][A-Z0-9_]*(?=\()|\d+(?:\.\d+)?|[-+*/^(),:])/g;
  let lastIndex = 0;
  let match = pattern.exec(text);

  while (match) {
    if (match.index > lastIndex) {
      tokens.push(
        `<span class="formula-token-text">${escapeHtml(text.slice(lastIndex, match.index))}</span>`,
      );
    }

    const token = match[0];
    const className = /^(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)$/.test(token)
      ? "formula-token-ref"
      : /^[A-Z_][A-Z0-9_]*$/.test(token)
        ? "formula-token-fn"
        : /^\d/.test(token)
          ? "formula-token-num"
          : "formula-token-op";

    tokens.push(`<span class="${className}">${escapeHtml(token)}</span>`);
    lastIndex = pattern.lastIndex;
    match = pattern.exec(text);
  }

  if (lastIndex < text.length) {
    tokens.push(`<span class="formula-token-text">${escapeHtml(text.slice(lastIndex))}</span>`);
  }

  return tokens.join("");
}

export function getFormulaAutocompleteContext(value: unknown, cursor: number) {
  const text = String(value ?? "");
  if (!text.trimStart().startsWith("=")) {
    return null;
  }

  const prefix = text.slice(0, cursor);
  const match = prefix.match(/(?:^|[=+\-*/,(])\s*([A-Za-z_][A-Za-z0-9_]*)?$/);
  if (!match) {
    return null;
  }

  const query = String(match[1] ?? "").toUpperCase();
  const matches = FORMULA_FUNCTION_SPECS.filter((spec) => spec.name.startsWith(query)).slice(0, 8);
  if (matches.length === 0) {
    return null;
  }

  return {
    query,
    start: cursor - query.length,
    end: cursor,
    matches,
  };
}

export function getFormulaArgumentHintContext(value: unknown, cursor: number) {
  const text = String(value ?? "").slice(0, cursor);
  const stack: Array<{ name: string; argIndex: number }> = [];
  let token = "";
  let inString = false;

  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];

    if (char === '"') {
      inString = !inString;
      token = "";
      continue;
    }

    if (inString) {
      continue;
    }

    if (/[A-Za-z0-9_]/.test(char)) {
      token += char;
      continue;
    }

    if (char === "(") {
      if (token) {
        stack.push({
          name: token.toUpperCase(),
          argIndex: 0,
        });
      }
      token = "";
      continue;
    }

    if (char === "," && stack.length > 0) {
      stack[stack.length - 1].argIndex += 1;
      token = "";
      continue;
    }

    if (char === ")" && stack.length > 0) {
      stack.pop();
      token = "";
      continue;
    }

    token = "";
  }

  const currentCall = stack.at(-1) ?? null;
  if (!currentCall) {
    return null;
  }

  const spec = FORMULA_FUNCTION_SPECS.find((entry) => entry.name === currentCall.name) ?? null;
  if (!spec) {
    return null;
  }

  return {
    ...spec,
    argIndex: currentCall.argIndex,
  };
}
