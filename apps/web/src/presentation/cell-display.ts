import { GRID_FILL_COLORS } from "./ui-constants.js";

export function getCellDisplayValue(cell) {
  if (!cell) {
    return "";
  }
  if (cell.error) {
    return cell.error;
  }
  if (cell.value == null) {
    return "";
  }
  return formatFreeformDisplayValue(cell.value, cell.style?.format);
}

export function formatFreeformDate(value, options) {
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) {
    return String(value);
  }

  return date.toLocaleString(undefined, options);
}

export function formatFreeformDisplayValue(value, format) {
  if (value == null || value === "") {
    return "";
  }

  if (!format) {
    return String(value);
  }

  if (format === "number" || format === "percent") {
    const numeric = Number(value);
    if (!Number.isFinite(numeric)) {
      return String(value);
    }

    return new Intl.NumberFormat(undefined, {
      style: format === "percent" ? "percent" : "decimal",
      maximumFractionDigits: 2,
    }).format(numeric);
  }

  if (format === "date") {
    return formatFreeformDate(value, {
      year: "numeric",
      month: "short",
      day: "numeric",
    });
  }

  if (format === "datetime") {
    return formatFreeformDate(value, {
      year: "numeric",
      month: "short",
      day: "numeric",
      hour: "2-digit",
      minute: "2-digit",
    });
  }

  return String(value);
}

export function getFreeformCellStyle(cell) {
  return cell?.style ?? {};
}

export function getFreeformCellAlignment(cellOrStyle) {
  const style =
    cellOrStyle && typeof cellOrStyle === "object" && "style" in cellOrStyle
      ? getFreeformCellStyle(cellOrStyle)
      : (cellOrStyle ?? {});
  if (style.align) {
    return style.align;
  }

  return style.format === "number" || style.format === "percent" ? "right" : "left";
}

export function getGridFillColor(fill) {
  return GRID_FILL_COLORS[fill] ?? "";
}

function hexToRgb(hex) {
  const value = String(hex ?? "")
    .trim()
    .replace("#", "");
  if (!/^[0-9a-f]{6}$/i.test(value)) {
    return null;
  }

  return {
    r: Number.parseInt(value.slice(0, 2), 16),
    g: Number.parseInt(value.slice(2, 4), 16),
    b: Number.parseInt(value.slice(4, 6), 16),
  };
}

function srgbToLinear(channel) {
  const normalized = channel / 255;
  return normalized <= 0.04045 ? normalized / 12.92 : ((normalized + 0.055) / 1.055) ** 2.4;
}

function getContrastRatio(leftHex, rightHex) {
  const left = hexToRgb(leftHex);
  const right = hexToRgb(rightHex);
  if (!left || !right) {
    return 1;
  }

  const leftLuminance =
    0.2126 * srgbToLinear(left.r) + 0.7152 * srgbToLinear(left.g) + 0.0722 * srgbToLinear(left.b);
  const rightLuminance =
    0.2126 * srgbToLinear(right.r) +
    0.7152 * srgbToLinear(right.g) +
    0.0722 * srgbToLinear(right.b);

  const lighter = Math.max(leftLuminance, rightLuminance);
  const darker = Math.min(leftLuminance, rightLuminance);
  return (lighter + 0.05) / (darker + 0.05);
}

export function getGridFillForeground(fill) {
  const fillColor = getGridFillColor(fill);
  if (!fillColor) {
    return "";
  }

  const darkText = "#0f172a";
  const lightText = "#f8fafc";
  return getContrastRatio(fillColor, darkText) >= getContrastRatio(fillColor, lightText)
    ? darkText
    : lightText;
}
