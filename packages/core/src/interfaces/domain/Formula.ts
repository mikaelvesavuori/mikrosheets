export type FormulaToken =
  | { type: "string"; value: string; start?: number; end?: number }
  | { type: "number"; value: number; start?: number; end?: number }
  | { type: "operator"; value: string; start?: number; end?: number }
  | { type: "identifier"; value: string; start?: number; end?: number }
  | { type: "sheet_name"; value: string; start?: number; end?: number }
  | { type: "error"; value: string; start?: number; end?: number };

export type FormulaLiteralValue = string | number | boolean | null;
export type FormulaValue = FormulaLiteralValue | FormulaValue[];

export type LiteralFormulaNode = {
  type: "literal";
  value: Exclude<FormulaLiteralValue, null>;
};

export type RefFormulaNode = {
  type: "ref";
  ref: string;
  sheetName?: string | null;
};

export type RangeFormulaNode = {
  type: "range";
  startRef: string;
  endRef: string;
  sheetName?: string | null;
  endSheetName?: string | null;
};

export type UnaryFormulaNode = {
  type: "unary";
  operator: string;
  argument: FormulaAstNode;
};

export type BinaryFormulaNode = {
  type: "binary";
  operator: string;
  left: FormulaAstNode;
  right: FormulaAstNode;
};

export type CallFormulaNode = {
  type: "call";
  callee: string;
  args: FormulaAstNode[];
};

export type ErrorFormulaNode = {
  type: "error";
  message: string;
};

export type FormulaAstNode =
  | LiteralFormulaNode
  | RefFormulaNode
  | RangeFormulaNode
  | UnaryFormulaNode
  | BinaryFormulaNode
  | CallFormulaNode
  | ErrorFormulaNode;

export type FormulaContext = {
  getRefValue: (ref: string, sheetName?: string | null) => FormulaValue;
  getRangeValues: (
    startRef: string,
    endRef: string,
    sheetName?: string | null,
    endSheetName?: string | null,
  ) => FormulaValue[];
};

export type FormulaComputation = {
  value: FormulaValue;
  error: string | null;
};

export type FormulaFunctionSpec = {
  name: string;
  signature: string;
  summary: string;
};
