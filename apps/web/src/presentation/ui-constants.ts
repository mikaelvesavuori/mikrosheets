export const clientNameKey = "mikrosheets_client_name";
export const themeKey = "mikrosheets_theme";

export const STRUCTURED_FIELD_TYPES = [
  "text",
  "long_text",
  "number",
  "currency",
  "percent",
  "rating",
  "duration",
  "phone",
  "checkbox",
  "select",
  "multi_select",
  "date",
  "url",
  "email",
  "image",
  "link",
  "lookup",
  "grid_ref",
  "grid_lookup",
  "formula",
  "auto_number",
  "created_time",
  "updated_time",
];

export const CONDITIONAL_FORMAT_OPERATORS = [
  "contains",
  "does_not_contain",
  "equals",
  "not_equals",
  "starts_with",
  "ends_with",
  "greater_than",
  "greater_or_equal",
  "less_than",
  "less_or_equal",
  "is_empty",
  "is_not_empty",
];

export const GRID_FILL_OPTIONS = [
  { id: "sky", label: "Sky", color: "#bae6fd" },
  { id: "blue", label: "Blue", color: "#bfdbfe" },
  { id: "indigo", label: "Indigo", color: "#c7d2fe" },
  { id: "violet", label: "Violet", color: "#ddd6fe" },
  { id: "pink", label: "Pink", color: "#fbcfe8" },
  { id: "rose", label: "Rose", color: "#fecdd3" },
  { id: "coral", label: "Coral", color: "#fdba74" },
  { id: "amber", label: "Amber", color: "#fde68a" },
  { id: "lime", label: "Lime", color: "#d9f99d" },
  { id: "mint", label: "Mint", color: "#bbf7d0" },
  { id: "teal", label: "Teal", color: "#99f6e4" },
  { id: "slate", label: "Slate", color: "#e2e8f0" },
];

export const GRID_FILL_COLORS = Object.fromEntries(
  GRID_FILL_OPTIONS.map((option) => [option.id, option.color]),
);

export const DEFAULT_CONDITIONAL_FILL = GRID_FILL_OPTIONS[0].id;
