export type StructuredWorkbookSelection = {
  sheetId: string;
  row: number;
  col: number;
  rowEnd: number;
  colEnd: number;
  [key: string]: unknown;
};

export type StructuredFieldDescriptor = {
  type?: unknown;
  name?: unknown;
  options?: unknown[];
  relatedSheetId?: unknown;
  lookupFieldId?: unknown;
  lookupTargetFieldId?: unknown;
  primary?: boolean;
};

export type StructuredViewFilterPatch = {
  fieldId?: unknown;
  operator?: unknown;
  value?: unknown;
};

export type StructuredViewSortDirection = "asc" | "desc";
export type StructuredSheetMode = "freeform" | "structured";

export type StructuredWorkbookCommand =
  | {
      type: "convert_sheet_mode";
      sheetId: string;
      mode: StructuredSheetMode;
    }
  | {
      type: "add_structured_view";
      sheetId: string;
      viewId: string;
      name?: string;
      copyFromViewId?: string | null;
    }
  | {
      type: "set_active_structured_view";
      sheetId: string;
      viewId: string;
    }
  | {
      type: "toggle_structured_field_hidden";
      sheetId: string;
      viewId: string;
      fieldId: string;
    }
  | {
      type: "move_structured_field_in_view";
      sheetId: string;
      viewId: string;
      fieldId: string;
      delta: number;
    }
  | {
      type: "rename_structured_view";
      sheetId: string;
      viewId: string;
      name: string;
    }
  | {
      type: "set_structured_view_sort";
      sheetId: string;
      viewId: string;
      fieldId: string | null;
      direction?: StructuredViewSortDirection;
    }
  | {
      type: "set_structured_view_group";
      sheetId: string;
      viewId: string;
      fieldId: string | null;
    }
  | {
      type: "add_structured_view_filter";
      sheetId: string;
      viewId: string;
      filterId: string;
      fieldId: string;
      operator: string;
      value: unknown;
    }
  | {
      type: "update_structured_view_filter";
      sheetId: string;
      viewId: string;
      filterId: string;
      patch: StructuredViewFilterPatch;
    }
  | {
      type: "remove_structured_view_filter";
      sheetId: string;
      viewId: string;
      filterId: string;
    }
  | {
      type: "set_structured_primary_field";
      sheetId: string;
      fieldId: string;
    }
  | {
      type: "save_structured_field";
      sheetId: string;
      fieldId: string;
      descriptor: StructuredFieldDescriptor;
    }
  | {
      type: "add_structured_record";
      sheetId: string;
      recordId: string;
      values: Record<string, unknown>;
    }
  | {
      type: "upsert_structured_record";
      sheetId: string;
      recordId: string;
      values: Record<string, unknown>;
    }
  | {
      type: "delete_structured_record";
      sheetId: string;
      recordId: string;
    };
