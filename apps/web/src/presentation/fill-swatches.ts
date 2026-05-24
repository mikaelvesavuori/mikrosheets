import type { FillSwatchRenderOptions } from "../interfaces/Ui.js";
import { escapeHtml } from "./html.js";
import { GRID_FILL_OPTIONS } from "./ui-constants.js";

export function renderFillSwatchesMarkup({
  selectedFill = "",
  action = "",
  includeClear = false,
  compact = false,
  disabled = false,
}: FillSwatchRenderOptions = {}) {
  const clearMarkup = includeClear
    ? `<button class="color-swatch-btn is-clear${selectedFill ? "" : " is-active"}${
        compact ? " is-compact" : ""
      }" type="button" data-action="${escapeHtml(action)}" data-fill="" aria-label="No fill" title="No fill"${
        disabled ? " disabled" : ""
      }></button>`
    : "";
  const swatchMarkup = GRID_FILL_OPTIONS.map((option) => {
    const classes = ["color-swatch-btn"];
    if (compact) {
      classes.push("is-compact");
    }
    if (option.id === selectedFill) {
      classes.push("is-active");
    }

    return `<button class="${classes.join(" ")}" type="button" data-action="${escapeHtml(action)}" data-fill="${escapeHtml(option.id)}" aria-label="${escapeHtml(option.label)} fill" title="${escapeHtml(option.label)}" style="--swatch-color:${option.color}"${
      disabled ? " disabled" : ""
    }></button>`;
  }).join("");

  return clearMarkup + swatchMarkup;
}

export function updateSwatchGroupSelection(group, selectedFill) {
  if (!(group instanceof HTMLElement)) {
    return;
  }

  for (const button of group.querySelectorAll("button[data-fill]")) {
    if (!(button instanceof HTMLButtonElement)) {
      continue;
    }
    button.classList.toggle("is-active", (button.dataset.fill ?? "") === selectedFill);
  }
}
