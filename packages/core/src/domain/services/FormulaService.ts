import type {
  FormulaAstNode,
  FormulaComputation,
  FormulaContext,
  FormulaFunctionSpec,
  FormulaToken,
  FormulaValue,
  RangeFormulaNode,
  RefFormulaNode,
} from "../../interfaces/domain/Formula.js";
import type { WorkbookCell, Workbook, Worksheet } from "../../interfaces/domain/Workbook.js";
import {
  columnIndexToLabel,
  columnLabelToIndex,
  isCellRef,
  parseA1Ref,
  toCellKey,
} from "../valueObjects/CellAddress.js";

export const FORMULA_FUNCTION_SPECS: FormulaFunctionSpec[] = [
  { name: "SUM", signature: "SUM(value1, value2, ...)", summary: "Adds numbers and ranges." },
  {
    name: "AVERAGE",
    signature: "AVERAGE(value1, value2, ...)",
    summary: "Returns the arithmetic mean.",
  },
  { name: "MIN", signature: "MIN(value1, value2, ...)", summary: "Returns the smallest value." },
  { name: "MAX", signature: "MAX(value1, value2, ...)", summary: "Returns the largest value." },
  { name: "COUNT", signature: "COUNT(value1, value2, ...)", summary: "Counts numeric values." },
  { name: "COUNTA", signature: "COUNTA(value1, value2, ...)", summary: "Counts non-empty values." },
  {
    name: "SUMIF",
    signature: "SUMIF(range, criterion, sum_range)",
    summary: "Sums matching values.",
  },
  {
    name: "COUNTIF",
    signature: "COUNTIF(range, criterion)",
    summary: "Counts values matching a criterion.",
  },
  {
    name: "AVERAGEIF",
    signature: "AVERAGEIF(range, criterion, average_range)",
    summary: "Averages matching values.",
  },
  {
    name: "IF",
    signature: "IF(condition, when_true, when_false)",
    summary: "Chooses between two values.",
  },
  {
    name: "IFERROR",
    signature: "IFERROR(value, fallback)",
    summary: "Returns a fallback when a formula errors.",
  },
  { name: "ABS", signature: "ABS(number)", summary: "Returns the absolute value." },
  { name: "ROUND", signature: "ROUND(number, digits)", summary: "Rounds to the nearest value." },
  { name: "ROUNDUP", signature: "ROUNDUP(number, digits)", summary: "Rounds away from zero." },
  { name: "ROUNDDOWN", signature: "ROUNDDOWN(number, digits)", summary: "Rounds toward zero." },
  { name: "INT", signature: "INT(number)", summary: "Rounds down to an integer." },
  { name: "MOD", signature: "MOD(dividend, divisor)", summary: "Returns the remainder." },
  {
    name: "MEDIAN",
    signature: "MEDIAN(value1, value2, ...)",
    summary: "Returns the middle value.",
  },
  { name: "AND", signature: "AND(value1, value2, ...)", summary: "True when all values are true." },
  { name: "OR", signature: "OR(value1, value2, ...)", summary: "True when any value is true." },
  { name: "NOT", signature: "NOT(value)", summary: "Reverses a logical value." },
  { name: "CONCAT", signature: "CONCAT(text1, text2, ...)", summary: "Joins text values." },
  {
    name: "CONCATENATE",
    signature: "CONCATENATE(text1, text2, ...)",
    summary: "Joins text values.",
  },
  { name: "LEN", signature: "LEN(text)", summary: "Counts characters in text." },
  { name: "LOWER", signature: "LOWER(text)", summary: "Converts text to lowercase." },
  { name: "UPPER", signature: "UPPER(text)", summary: "Converts text to uppercase." },
  { name: "TRIM", signature: "TRIM(text)", summary: "Collapses surrounding and repeated spaces." },
  { name: "LEFT", signature: "LEFT(text, count)", summary: "Takes characters from the left." },
  { name: "RIGHT", signature: "RIGHT(text, count)", summary: "Takes characters from the right." },
  {
    name: "SUBSTITUTE",
    signature: "SUBSTITUTE(text, search, replacement, instance)",
    summary: "Replaces matching text.",
  },
  {
    name: "TEXTJOIN",
    signature: "TEXTJOIN(delimiter, ignore_empty, value1, ...)",
    summary: "Joins text with a delimiter.",
  },
  { name: "SPLIT", signature: "SPLIT(text, delimiter)", summary: "Splits text into an array." },
  { name: "MID", signature: "MID(text, start, count)", summary: "Takes text from the middle." },
  { name: "FIND", signature: "FIND(search, text, start)", summary: "Finds case-sensitive text." },
  {
    name: "SEARCH",
    signature: "SEARCH(search, text, start)",
    summary: "Finds text without case sensitivity.",
  },
  { name: "VALUE", signature: "VALUE(text)", summary: "Converts text to a number." },
  {
    name: "XLOOKUP",
    signature: "XLOOKUP(lookup_value, lookup_array, return_array, if_not_found)",
    summary: "Looks up an exact match and returns a paired value.",
  },
  { name: "UNIQUE", signature: "UNIQUE(values)", summary: "Returns unique values." },
  { name: "SORT", signature: "SORT(values, direction)", summary: "Sorts values." },
  { name: "FILTER", signature: "FILTER(values, include, if_empty)", summary: "Filters values." },
  { name: "TODAY", signature: "TODAY()", summary: "Returns today's local date." },
  { name: "NOW", signature: "NOW()", summary: "Returns the current local date and time." },
  { name: "DATE", signature: "DATE(year, month, day)", summary: "Builds a date value." },
  { name: "YEAR", signature: "YEAR(date)", summary: "Returns the year from a date." },
  { name: "MONTH", signature: "MONTH(date)", summary: "Returns the month from a date." },
  { name: "DAY", signature: "DAY(date)", summary: "Returns the day from a date." },
  { name: "DAYS", signature: "DAYS(end_date, start_date)", summary: "Counts days between dates." },
  { name: "HOUR", signature: "HOUR(date_time)", summary: "Returns the hour from a date-time." },
  {
    name: "MINUTE",
    signature: "MINUTE(date_time)",
    summary: "Returns the minute from a date-time.",
  },
  {
    name: "SECOND",
    signature: "SECOND(date_time)",
    summary: "Returns the second from a date-time.",
  },
];

class FormulaError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "FormulaError";
  }
}

const FORMULA_ERROR_LITERALS = /^#(REF!|DIV\/0!|VALUE!|NUM!|N\/A|NULL!|CYCLE!|ERROR!)/;

function tokenize(input: string): FormulaToken[] {
  const tokens: FormulaToken[] = [];
  let cursor = 0;

  const push = (token: FormulaToken, start: number) => {
    tokens.push({ ...token, start, end: cursor });
  };

  while (cursor < input.length) {
    const char = input[cursor];

    if (/\s/.test(char)) {
      cursor += 1;
      continue;
    }

    if (char === "#") {
      const start = cursor;
      const match = input.slice(cursor).match(FORMULA_ERROR_LITERALS);
      if (!match) {
        throw new FormulaError(`Unexpected token: ${char}`);
      }
      cursor += match[0].length;
      push({ type: "error", value: match[0] }, start);
      continue;
    }

    if (char === '"') {
      const start = cursor;
      let value = "";
      cursor += 1;
      while (cursor < input.length && input[cursor] !== '"') {
        value += input[cursor];
        cursor += 1;
      }
      if (input[cursor] !== '"') {
        throw new FormulaError("Unterminated string literal");
      }
      cursor += 1;
      push({ type: "string", value }, start);
      continue;
    }

    if (char === "'") {
      const start = cursor;
      let value = "";
      cursor += 1;
      while (cursor < input.length) {
        if (input[cursor] === "'" && input[cursor + 1] === "'") {
          value += "'";
          cursor += 2;
          continue;
        }
        if (input[cursor] === "'") {
          break;
        }
        value += input[cursor];
        cursor += 1;
      }
      if (input[cursor] !== "'") {
        throw new FormulaError("Unterminated sheet name");
      }
      cursor += 1;
      push({ type: "sheet_name", value }, start);
      continue;
    }

    if (/[0-9]/.test(char) || (char === "." && /[0-9]/.test(input[cursor + 1] ?? ""))) {
      const start = cursor;
      let numberText = char;
      cursor += 1;
      while (cursor < input.length && /[0-9.]/.test(input[cursor])) {
        numberText += input[cursor];
        cursor += 1;
      }
      if ((numberText.match(/\./g) ?? []).length > 1) {
        throw new FormulaError(`Invalid number: ${numberText}`);
      }
      push({ type: "number", value: Number.parseFloat(numberText) }, start);
      continue;
    }

    const twoCharOperator = input.slice(cursor, cursor + 2);
    if (["<=", ">=", "<>"].includes(twoCharOperator)) {
      push({ type: "operator", value: twoCharOperator }, cursor);
      cursor += 2;
      continue;
    }

    if ("+-*/()=,:<>!".includes(char)) {
      push({ type: "operator", value: char }, cursor);
      cursor += 1;
      continue;
    }

    if (/[A-Za-z_$]/.test(char)) {
      const start = cursor;
      let identifier = char;
      cursor += 1;
      while (cursor < input.length && /[A-Za-z0-9_.$]/.test(input[cursor])) {
        identifier += input[cursor];
        cursor += 1;
      }
      push({ type: "identifier", value: identifier.toUpperCase() }, start);
      continue;
    }

    throw new FormulaError(`Unexpected token: ${char}`);
  }

  return tokens;
}

function createParser(tokens: FormulaToken[]): FormulaAstNode {
  let position = 0;

  function current(): FormulaToken | null {
    return tokens[position] ?? null;
  }

  function consume(): FormulaToken | null {
    const token = current();
    position += 1;
    return token;
  }

  function expectOperator(value: string): FormulaToken | null {
    const token = current();
    if (!token || token.type !== "operator" || token.value !== value) {
      throw new FormulaError(`Expected '${value}'`);
    }
    return consume();
  }

  function parseExpression(): FormulaAstNode {
    return parseComparison();
  }

  function parseComparison(): FormulaAstNode {
    let node = parseAdditive();
    while (true) {
      const token = current();
      if (!token || token.type !== "operator") {
        break;
      }
      if (!["=", "<>", "<", ">", "<=", ">="].includes(token.value)) {
        break;
      }
      consume();
      node = {
        type: "binary",
        operator: token.value,
        left: node,
        right: parseAdditive(),
      };
    }
    return node;
  }

  function parseAdditive(): FormulaAstNode {
    let node = parseMultiplicative();
    while (true) {
      const token = current();
      if (!token || token.type !== "operator" || !["+", "-"].includes(token.value)) {
        break;
      }
      consume();
      node = {
        type: "binary",
        operator: token.value,
        left: node,
        right: parseMultiplicative(),
      };
    }
    return node;
  }

  function parseMultiplicative(): FormulaAstNode {
    let node = parseUnary();
    while (true) {
      const token = current();
      if (!token || token.type !== "operator" || !["*", "/"].includes(token.value)) {
        break;
      }
      consume();
      node = {
        type: "binary",
        operator: token.value,
        left: node,
        right: parseUnary(),
      };
    }
    return node;
  }

  function parseUnary(): FormulaAstNode {
    const token = current();
    if (token?.type === "operator" && (token.value === "+" || token.value === "-")) {
      consume();
      return {
        type: "unary",
        operator: token.value,
        argument: parseUnary(),
      };
    }
    return parsePrimary();
  }

  function parseReferenceFromToken(token: FormulaToken) {
    if (token.type !== "identifier" && token.type !== "sheet_name") {
      return null;
    }

    const tokenValue = String(token.value);
    if (current()?.type === "operator" && current().value === "!") {
      consume();
      const refToken = consume();
      if (!refToken || refToken.type !== "identifier" || !isCellRef(refToken.value)) {
        throw new FormulaError("Sheet reference must be followed by a cell reference");
      }
      return {
        sheetName: tokenValue,
        ref: refToken.value,
      };
    }

    if (token.type === "identifier" && isCellRef(token.value)) {
      return {
        sheetName: null,
        ref: token.value,
      };
    }

    return null;
  }

  function parseMaybeRange(start: { sheetName: string | null; ref: string }) {
    if (!(current()?.type === "operator" && current().value === ":")) {
      return {
        type: "ref",
        ref: start.ref,
        sheetName: start.sheetName,
      } satisfies RefFormulaNode;
    }

    consume();
    const endToken = consume();
    if (!endToken) {
      throw new FormulaError("Range end must be a cell reference");
    }

    const end = parseReferenceFromToken(endToken);
    if (!end) {
      throw new FormulaError("Range end must be a cell reference");
    }

    return {
      type: "range",
      startRef: start.ref,
      endRef: end.ref,
      sheetName: start.sheetName,
      endSheetName: end.sheetName,
    } satisfies RangeFormulaNode;
  }

  function parsePrimary(): FormulaAstNode {
    const token = current();
    if (!token) {
      throw new FormulaError("Unexpected end of formula");
    }

    if (token.type === "number") {
      consume();
      return { type: "literal", value: token.value };
    }

    if (token.type === "string") {
      consume();
      return { type: "literal", value: token.value };
    }

    if (token.type === "error") {
      consume();
      return { type: "error", message: String(token.value) };
    }

    if (token.type === "identifier") {
      consume();
      const identifier = token.value;

      if (identifier === "TRUE" || identifier === "FALSE") {
        return { type: "literal", value: identifier === "TRUE" };
      }

      if (current()?.type === "operator" && current().value === "(") {
        consume();
        const args: FormulaAstNode[] = [];
        if (!(current()?.type === "operator" && current().value === ")")) {
          while (true) {
            args.push(parseExpression());
            if (current()?.type === "operator" && current().value === ",") {
              consume();
              continue;
            }
            break;
          }
        }
        expectOperator(")");
        return {
          type: "call",
          callee: identifier,
          args,
        };
      }

      const reference = parseReferenceFromToken(token);
      if (reference) {
        return parseMaybeRange(reference);
      }

      throw new FormulaError(`Unknown identifier '${identifier}'`);
    }

    if (token.type === "sheet_name") {
      consume();
      const sheetReference = parseReferenceFromToken(token);
      if (sheetReference) {
        return parseMaybeRange(sheetReference);
      }
      throw new FormulaError("Quoted sheet names must be followed by a cell reference");
    }

    if (token.type === "operator" && token.value === "(") {
      consume();
      const node = parseExpression();
      expectOperator(")");
      return node;
    }

    throw new FormulaError(`Unexpected token ${token.value}`);
  }

  const ast = parseExpression();
  if (position < tokens.length) {
    throw new FormulaError(`Unexpected token '${tokens[position].value}'`);
  }
  return ast;
}

function toNumber(value: FormulaValue) {
  if (typeof value === "number" && Number.isFinite(value)) {
    return value;
  }
  if (typeof value === "boolean") {
    return value ? 1 : 0;
  }
  if (typeof value === "string") {
    const trimmed = value.trim();
    if (trimmed.length === 0) {
      return 0;
    }
    const parsed = Number.parseFloat(trimmed);
    return Number.isFinite(parsed) ? parsed : 0;
  }
  return 0;
}

function flattenValues(values: FormulaValue[]): FormulaValue[] {
  const result: FormulaValue[] = [];
  for (const value of values) {
    if (Array.isArray(value)) {
      result.push(...flattenValues(value));
      continue;
    }
    result.push(value);
  }
  return result;
}

function countNumbers(values: FormulaValue[]) {
  let count = 0;
  for (const value of values) {
    if (typeof value === "number" && Number.isFinite(value)) {
      count += 1;
      continue;
    }
    if (typeof value === "string" && value.trim() !== "" && Number.isFinite(Number(value))) {
      count += 1;
    }
  }
  return count;
}

function countNonEmptyValues(values: FormulaValue[]) {
  let count = 0;
  for (const value of values) {
    if (value !== "" && value != null) {
      count += 1;
    }
  }
  return count;
}

function numericValues(values: FormulaValue[]) {
  const result: number[] = [];
  for (const item of values) {
    if (item === "" || item == null) {
      // Blank cells and empty strings are ignored by aggregate functions, not counted as 0.
      continue;
    }

    const parsed =
      typeof item === "number"
        ? item
        : typeof item === "boolean"
          ? item
            ? 1
            : 0
          : typeof item === "string" && item.trim() !== ""
            ? Number(item)
            : Number.NaN;

    if (Number.isFinite(parsed)) {
      result.push(parsed);
    }
  }

  return result;
}

function toText(value: FormulaValue) {
  if (value == null) {
    return "";
  }
  if (typeof value === "boolean") {
    return value ? "TRUE" : "FALSE";
  }
  return String(value);
}

function toArithmeticNumber(value: FormulaValue) {
  if (typeof value === "number") {
    if (!Number.isFinite(value)) {
      throw new FormulaError("#NUM!");
    }
    return value;
  }

  if (typeof value === "boolean") {
    return value ? 1 : 0;
  }

  if (typeof value === "string") {
    const trimmed = value.trim();
    // An empty cell acts as 0 in arithmetic, but non-numeric text is an error —
    // silently treating it as 0 (or parseFloat-ing "2026-12-18" into 2026) hides bugs.
    if (trimmed === "") {
      return 0;
    }

    const parsed = Number(trimmed);
    if (!Number.isFinite(parsed)) {
      throw new FormulaError("#VALUE!");
    }

    return parsed;
  }

  if (Array.isArray(value)) {
    if (value.length === 1) {
      return toArithmeticNumber(value[0]);
    }
    throw new FormulaError("#VALUE!");
  }

  return 0;
}

function scalarToComparableNumber(value: FormulaValue): number | null {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : null;
  }

  if (typeof value === "boolean") {
    return value ? 1 : 0;
  }

  if (typeof value === "string") {
    const trimmed = value.trim();
    if (trimmed === "") {
      return 0;
    }

    const parsed = Number(trimmed);
    return Number.isFinite(parsed) ? parsed : null;
  }

  return null;
}

function compareScalar(left: FormulaValue, right: FormulaValue): number {
  const leftNumber = scalarToComparableNumber(left);
  const rightNumber = scalarToComparableNumber(right);

  if (leftNumber != null && rightNumber != null) {
    if (leftNumber === rightNumber) {
      return 0;
    }
    return leftNumber < rightNumber ? -1 : 1;
  }

  // In Excel, numbers sort before text; text compares case-insensitively. ISO date
  // strings compare correctly with plain codepoint ordering.
  if (leftNumber != null) {
    return -1;
  }
  if (rightNumber != null) {
    return 1;
  }

  const leftText = toText(left).toLowerCase();
  const rightText = toText(right).toLowerCase();
  if (leftText === rightText) {
    return 0;
  }
  return leftText < rightText ? -1 : 1;
}

function toBoolean(value: FormulaValue) {
  if (typeof value === "boolean") {
    return value;
  }
  if (typeof value === "number") {
    return value !== 0;
  }
  if (typeof value === "string") {
    const trimmed = value.trim();
    if (trimmed.length === 0) {
      return false;
    }
    if (trimmed.toUpperCase() === "TRUE") {
      return true;
    }
    if (trimmed.toUpperCase() === "FALSE") {
      return false;
    }
    if (Number.isFinite(Number(trimmed))) {
      return Number(trimmed) !== 0;
    }
    return true;
  }
  return Boolean(value);
}

function requireArgCount(
  name: string,
  args: { length: number },
  minimum: number,
  maximum = minimum,
) {
  if (args.length < minimum || args.length > maximum) {
    if (minimum === maximum) {
      throw new FormulaError(`${name} expects ${minimum} argument${minimum === 1 ? "" : "s"}`);
    }
    if (maximum === Number.POSITIVE_INFINITY) {
      throw new FormulaError(`${name} expects at least ${minimum} arguments`);
    }
    throw new FormulaError(`${name} expects between ${minimum} and ${maximum} arguments`);
  }
}

function toInteger(value: FormulaValue) {
  const numeric = toNumber(value);
  return numeric < 0 ? Math.ceil(numeric) : Math.floor(numeric);
}

function roundHalfAwayFromZero(value: number) {
  return value < 0 ? -Math.round(Math.abs(value)) : Math.round(value);
}

function roundByMode(value: number, precisionValue: FormulaValue, mode = "nearest") {
  const precision = toInteger(precisionValue);
  const factor = 10 ** Math.abs(precision);
  const scaled = precision >= 0 ? value * factor : value / factor;

  let rounded = scaled;
  if (mode === "nearest") {
    rounded = roundHalfAwayFromZero(scaled);
  } else if (mode === "up") {
    rounded = scaled < 0 ? Math.floor(scaled) : Math.ceil(scaled);
  } else if (mode === "down") {
    rounded = scaled < 0 ? Math.ceil(scaled) : Math.floor(scaled);
  }

  return precision >= 0 ? rounded / factor : rounded * factor;
}

function padDatePart(value: number) {
  return String(value).padStart(2, "0");
}

function formatLocalIsoDate(date: Date) {
  return `${date.getFullYear()}-${padDatePart(date.getMonth() + 1)}-${padDatePart(date.getDate())}`;
}

function formatLocalIsoDateTime(date: Date) {
  return `${formatLocalIsoDate(date)}T${padDatePart(date.getHours())}:${padDatePart(date.getMinutes())}:${padDatePart(date.getSeconds())}`;
}

function toDate(value: FormulaValue) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return new Date(value.getTime());
  }

  if (typeof value === "string") {
    const trimmed = value.trim();
    if (trimmed.length === 0) {
      throw new FormulaError("Expected a date value");
    }
    const parsed = new Date(trimmed);
    if (!Number.isNaN(parsed.getTime())) {
      return parsed;
    }
  }

  if (typeof value === "number" && Number.isFinite(value)) {
    const parsed = new Date(value);
    if (!Number.isNaN(parsed.getTime())) {
      return parsed;
    }
  }

  throw new FormulaError("Expected a date value");
}

function replaceNthOccurrence(
  text: string,
  search: string,
  replacement: string,
  instanceNumber: number,
) {
  if (!search || instanceNumber < 1) {
    return text;
  }

  let occurrence = 0;
  let cursor = 0;
  while (cursor <= text.length) {
    const index = text.indexOf(search, cursor);
    if (index === -1) {
      return text;
    }

    occurrence += 1;
    if (occurrence === instanceNumber) {
      return `${text.slice(0, index)}${replacement}${text.slice(index + search.length)}`;
    }

    cursor = index + search.length;
  }

  return text;
}

function compareFormulaSortValues(left: FormulaValue, right: FormulaValue) {
  const leftNumber = Number(left);
  const rightNumber = Number(right);
  if (Number.isFinite(leftNumber) && Number.isFinite(rightNumber)) {
    return leftNumber - rightNumber;
  }
  return toText(left).localeCompare(toText(right), undefined, {
    numeric: true,
    sensitivity: "base",
  });
}

function formulaValueKey(value: FormulaValue) {
  if (Array.isArray(value)) {
    return JSON.stringify(value);
  }
  return `${typeof value}:${toText(value).toLowerCase()}`;
}

function matchesCriterion(value: FormulaValue, criterion: FormulaValue) {
  const text = toText(criterion).trim();
  const match = text.match(/^(<=|>=|<>|=|<|>)(.*)$/);
  const operator = match?.[1] ?? "=";
  const expected = match ? match[2].trim() : text;
  const leftNumber = Number(value);
  const rightNumber = Number(expected);
  const numeric = Number.isFinite(leftNumber) && Number.isFinite(rightNumber);

  if (numeric) {
    switch (operator) {
      case "<":
        return leftNumber < rightNumber;
      case ">":
        return leftNumber > rightNumber;
      case "<=":
        return leftNumber <= rightNumber;
      case ">=":
        return leftNumber >= rightNumber;
      case "<>":
        return leftNumber !== rightNumber;
      default:
        return leftNumber === rightNumber;
    }
  }

  const leftText = toText(value).toLowerCase();
  const rightText = expected.toLowerCase();
  if (operator === "<>") {
    return leftText !== rightText;
  }
  if (operator === "=" && rightText.includes("*")) {
    const pattern = new RegExp(
      `^${rightText
        .split("*")
        .map((part) => part.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"))
        .join(".*")}$`,
      "i",
    );
    return pattern.test(leftText);
  }
  return operator === "=" ? leftText === rightText : false;
}

function pairedRangeValues(primary: FormulaValue[], fallback: FormulaValue[]) {
  return fallback.length > 0 ? fallback : primary;
}

function callFunction(name: string, args: FormulaValue[]): FormulaValue {
  const flat = flattenValues(args);

  if (name === "SUM") {
    return flat.reduce((sum: number, item) => sum + toNumber(item), 0);
  }

  if (name === "AVERAGE") {
    const numeric = numericValues(flat);
    if (numeric.length === 0) {
      throw new FormulaError("#DIV/0!");
    }
    return numeric.reduce((sum, item) => sum + item, 0) / numeric.length;
  }

  if (name === "MIN") {
    const numeric = numericValues(flat);
    if (numeric.length === 0) {
      return 0;
    }
    let minimum = Number.POSITIVE_INFINITY;
    for (const item of numeric) {
      if (item < minimum) {
        minimum = item;
      }
    }
    return minimum;
  }

  if (name === "MAX") {
    const numeric = numericValues(flat);
    if (numeric.length === 0) {
      return 0;
    }
    let maximum = Number.NEGATIVE_INFINITY;
    for (const item of numeric) {
      if (item > maximum) {
        maximum = item;
      }
    }
    return maximum;
  }

  if (name === "COUNT") {
    return countNumbers(flat);
  }

  if (name === "COUNTA") {
    return countNonEmptyValues(flat);
  }

  if (name === "SUMIF") {
    requireArgCount(name, args, 2, 3);
    const criteriaRange = flattenValues([args[0]]);
    const sumRange = pairedRangeValues(
      criteriaRange,
      flattenValues(args[2] == null ? [] : [args[2]]),
    );
    return criteriaRange.reduce((sum: number, item, index) => {
      if (!matchesCriterion(item, args[1])) {
        return sum;
      }
      return sum + toNumber(sumRange[index] ?? "");
    }, 0);
  }

  if (name === "COUNTIF") {
    requireArgCount(name, args, 2);
    return flattenValues([args[0]]).filter((item) => matchesCriterion(item, args[1])).length;
  }

  if (name === "AVERAGEIF") {
    requireArgCount(name, args, 2, 3);
    const criteriaRange = flattenValues([args[0]]);
    const averageRange = pairedRangeValues(
      criteriaRange,
      flattenValues(args[2] == null ? [] : [args[2]]),
    );
    const values: number[] = [];
    for (const [index, item] of criteriaRange.entries()) {
      if (!matchesCriterion(item, args[1])) {
        continue;
      }

      const candidate = averageRange[index];
      if (candidate === "" || candidate == null) {
        // Missing average_range cells are skipped, not counted as 0.
        continue;
      }

      const parsed = toNumber(candidate);
      if (Number.isFinite(parsed)) {
        values.push(parsed);
      }
    }

    if (values.length === 0) {
      throw new FormulaError("#DIV/0!");
    }
    return values.reduce((sum, item) => sum + item, 0) / values.length;
  }

  if (name === "IF") {
    const [condition, whenTrue, whenFalse = false] = args;
    return condition ? whenTrue : whenFalse;
  }

  if (name === "ABS") {
    requireArgCount(name, args, 1);
    return Math.abs(toNumber(args[0]));
  }

  if (name === "ROUND") {
    requireArgCount(name, args, 1, 2);
    const [value, precision = 0] = args;
    return roundByMode(toNumber(value), precision, "nearest");
  }

  if (name === "ROUNDUP") {
    requireArgCount(name, args, 1, 2);
    const [value, precision = 0] = args;
    return roundByMode(toNumber(value), precision, "up");
  }

  if (name === "ROUNDDOWN") {
    requireArgCount(name, args, 1, 2);
    const [value, precision = 0] = args;
    return roundByMode(toNumber(value), precision, "down");
  }

  if (name === "INT") {
    requireArgCount(name, args, 1);
    return Math.floor(toNumber(args[0]));
  }

  if (name === "MOD") {
    requireArgCount(name, args, 2);
    const dividend = toNumber(args[0]);
    const divisor = toNumber(args[1]);
    if (divisor === 0) {
      throw new FormulaError("#DIV/0!");
    }
    return dividend - divisor * Math.floor(dividend / divisor);
  }

  if (name === "MEDIAN") {
    const numeric = numericValues(flat).sort((left, right) => left - right);
    if (numeric.length === 0) {
      throw new FormulaError("#NUM!");
    }
    const middle = Math.floor(numeric.length / 2);
    if (numeric.length % 2 === 0) {
      return (numeric[middle - 1] + numeric[middle]) / 2;
    }
    return numeric[middle];
  }

  if (name === "AND") {
    requireArgCount(name, args, 1, Number.POSITIVE_INFINITY);
    return flat.every((value) => toBoolean(value));
  }

  if (name === "OR") {
    requireArgCount(name, args, 1, Number.POSITIVE_INFINITY);
    return flat.some((value) => toBoolean(value));
  }

  if (name === "NOT") {
    requireArgCount(name, args, 1);
    return !toBoolean(args[0]);
  }

  if (name === "CONCAT" || name === "CONCATENATE") {
    return flat.map((value) => toText(value)).join("");
  }

  if (name === "LEN") {
    requireArgCount(name, args, 1);
    return toText(args[0]).length;
  }

  if (name === "LOWER") {
    requireArgCount(name, args, 1);
    return toText(args[0]).toLowerCase();
  }

  if (name === "UPPER") {
    requireArgCount(name, args, 1);
    return toText(args[0]).toUpperCase();
  }

  if (name === "TRIM") {
    requireArgCount(name, args, 1);
    return toText(args[0]).trim().replace(/\s+/g, " ");
  }

  if (name === "LEFT") {
    requireArgCount(name, args, 1, 2);
    const [value, count = 1] = args;
    return toText(value).slice(0, Math.max(0, toInteger(count)));
  }

  if (name === "RIGHT") {
    requireArgCount(name, args, 1, 2);
    const [value, count = 1] = args;
    const length = Math.max(0, toInteger(count));
    if (length === 0) {
      return "";
    }
    return toText(value).slice(-length);
  }

  if (name === "SUBSTITUTE") {
    requireArgCount(name, args, 3, 4);
    const [text, search, replacement, instanceNumber] = args;
    const sourceText = toText(text);
    const searchText = toText(search);
    const replacementText = toText(replacement);

    if (!searchText) {
      return sourceText;
    }

    if (instanceNumber == null) {
      return sourceText.split(searchText).join(replacementText);
    }

    return replaceNthOccurrence(
      sourceText,
      searchText,
      replacementText,
      Math.max(1, toInteger(instanceNumber)),
    );
  }

  if (name === "TEXTJOIN") {
    requireArgCount(name, args, 3, Number.POSITIVE_INFINITY);
    const delimiter = toText(args[0]);
    const ignoreEmpty = toBoolean(args[1]);
    const values = flattenValues(args.slice(2))
      .map((value) => toText(value))
      .filter((value) => !(ignoreEmpty && value === ""));
    return values.join(delimiter);
  }

  if (name === "SPLIT") {
    requireArgCount(name, args, 2);
    const [text, delimiter] = args;
    const sourceText = toText(text);
    const delimiterText = toText(delimiter);
    if (delimiterText === "") {
      return Array.from(sourceText);
    }
    return sourceText.split(delimiterText);
  }

  if (name === "MID") {
    requireArgCount(name, args, 3);
    const [text, start, count] = args;
    return toText(text).slice(
      Math.max(0, toInteger(start) - 1),
      Math.max(0, toInteger(start) - 1) + Math.max(0, toInteger(count)),
    );
  }

  if (name === "FIND" || name === "SEARCH") {
    requireArgCount(name, args, 2, 3);
    const [search, text, start = 1] = args;
    const offset = Math.max(0, toInteger(start) - 1);
    const sourceText = toText(text);
    const searchText = toText(search);
    const haystack = name === "SEARCH" ? sourceText.toLowerCase() : sourceText;
    const needle = name === "SEARCH" ? searchText.toLowerCase() : searchText;
    const index = haystack.indexOf(needle, offset);
    if (index === -1) {
      throw new FormulaError("#VALUE!");
    }
    return index + 1;
  }

  if (name === "VALUE") {
    requireArgCount(name, args, 1);
    const value = Number(toText(args[0]).trim());
    if (!Number.isFinite(value)) {
      throw new FormulaError("#VALUE!");
    }
    return value;
  }

  if (name === "XLOOKUP") {
    requireArgCount(name, args, 3, 4);
    const lookupValue = args[0];
    const lookupArray = flattenValues([args[1]]);
    const returnArray = flattenValues([args[2]]);
    const lookupKey = formulaValueKey(lookupValue);
    const index = lookupArray.findIndex((item) => formulaValueKey(item) === lookupKey);
    if (index === -1) {
      return args[3] ?? "#N/A";
    }
    return returnArray[index] ?? "";
  }

  if (name === "UNIQUE") {
    requireArgCount(name, args, 1, Number.POSITIVE_INFINITY);
    const seen = new Set<string>();
    const values: FormulaValue[] = [];
    for (const value of flat) {
      const key = formulaValueKey(value);
      if (seen.has(key)) {
        continue;
      }
      seen.add(key);
      values.push(value);
    }
    return values;
  }

  if (name === "SORT") {
    requireArgCount(name, args, 1, 2);
    const direction =
      String(args[1] ?? "asc").toLowerCase() === "desc" || toNumber(args[1] ?? 1) < 0
        ? "desc"
        : "asc";
    const values = flattenValues([args[0]]).sort(compareFormulaSortValues);
    return direction === "desc" ? values.reverse() : values;
  }

  if (name === "FILTER") {
    requireArgCount(name, args, 2, 3);
    const values = flattenValues([args[0]]);
    const include = flattenValues([args[1]]);
    const filtered = values.filter((_, index) => toBoolean(include[index] ?? false));
    if (filtered.length === 0) {
      return args[2] ?? [];
    }
    return filtered;
  }

  if (name === "TODAY") {
    requireArgCount(name, args, 0);
    return formatLocalIsoDate(new Date());
  }

  if (name === "NOW") {
    requireArgCount(name, args, 0);
    return formatLocalIsoDateTime(new Date());
  }

  if (name === "DATE") {
    requireArgCount(name, args, 3);
    const [year, month, day] = args;
    const date = new Date(toInteger(year), toInteger(month) - 1, toInteger(day));
    return formatLocalIsoDate(date);
  }

  if (name === "YEAR") {
    requireArgCount(name, args, 1);
    return toDate(args[0]).getFullYear();
  }

  if (name === "MONTH") {
    requireArgCount(name, args, 1);
    return toDate(args[0]).getMonth() + 1;
  }

  if (name === "DAY") {
    requireArgCount(name, args, 1);
    return toDate(args[0]).getDate();
  }

  if (name === "DAYS") {
    requireArgCount(name, args, 2);
    const end = toDate(args[0]).getTime();
    const start = toDate(args[1]).getTime();
    return Math.round((end - start) / (24 * 60 * 60 * 1000));
  }

  if (name === "HOUR") {
    requireArgCount(name, args, 1);
    return toDate(args[0]).getHours();
  }

  if (name === "MINUTE") {
    requireArgCount(name, args, 1);
    return toDate(args[0]).getMinutes();
  }

  if (name === "SECOND") {
    requireArgCount(name, args, 1);
    return toDate(args[0]).getSeconds();
  }

  throw new FormulaError(`Unsupported function '${name}'`);
}

function compareValues(left: FormulaValue, right: FormulaValue, operator: string) {
  if (Array.isArray(left) || Array.isArray(right)) {
    const leftValues = Array.isArray(left) ? left : [left];
    const rightValues = Array.isArray(right) ? right : [right];
    const length = Math.max(leftValues.length, rightValues.length);
    return Array.from({ length }, (_, index) =>
      compareValues(
        leftValues[index % leftValues.length],
        rightValues[index % rightValues.length],
        operator,
      ),
    );
  }

  const order = compareScalar(left, right);

  switch (operator) {
    case "=":
      return order === 0;
    case "<>":
      return order !== 0;
    case "<":
      return order < 0;
    case ">":
      return order > 0;
    case "<=":
      return order <= 0;
    case ">=":
      return order >= 0;
    default:
      throw new FormulaError(`Unsupported comparison '${operator}'`);
  }
}

function evaluateAst(ast: FormulaAstNode, context: FormulaContext): FormulaValue {
  if (ast.type === "literal") {
    return ast.value;
  }

  if (ast.type === "error") {
    throw new FormulaError(ast.message);
  }

  if (ast.type === "ref") {
    return context.getRefValue(ast.ref, ast.sheetName);
  }

  if (ast.type === "range") {
    return context.getRangeValues(ast.startRef, ast.endRef, ast.sheetName, ast.endSheetName);
  }

  if (ast.type === "unary") {
    const value = evaluateAst(ast.argument, context);
    if (ast.operator === "+") {
      return toArithmeticNumber(value);
    }
    if (ast.operator === "-") {
      return -toArithmeticNumber(value);
    }
    throw new FormulaError(`Unsupported unary operator '${ast.operator}'`);
  }

  if (ast.type === "binary") {
    if (["=", "<>", "<", ">", "<=", ">="].includes(ast.operator)) {
      const left = evaluateAst(ast.left, context);
      const right = evaluateAst(ast.right, context);
      return compareValues(left, right, ast.operator);
    }

    const left = toArithmeticNumber(evaluateAst(ast.left, context));
    const right = toArithmeticNumber(evaluateAst(ast.right, context));

    if (ast.operator === "+") {
      return left + right;
    }
    if (ast.operator === "-") {
      return left - right;
    }
    if (ast.operator === "*") {
      return left * right;
    }
    if (ast.operator === "/") {
      if (right === 0) {
        throw new FormulaError("#DIV/0!");
      }
      return left / right;
    }

    throw new FormulaError(`Unsupported binary operator '${ast.operator}'`);
  }

  if (ast.type === "call") {
    if (ast.callee === "IF") {
      requireArgCount(ast.callee, ast.args, 2, 3);
      const condition = evaluateAst(ast.args[0], context);
      if (toBoolean(condition)) {
        return evaluateAst(ast.args[1], context);
      }
      if (ast.args[2]) {
        return evaluateAst(ast.args[2], context);
      }
      return false;
    }

    if (ast.callee === "IFERROR") {
      requireArgCount(ast.callee, ast.args, 1, 2);
      try {
        return evaluateAst(ast.args[0], context);
      } catch (error) {
        if (!(error instanceof FormulaError)) {
          throw error;
        }
        if (ast.args[1]) {
          return evaluateAst(ast.args[1], context);
        }
        return "";
      }
    }

    const args = ast.args.map((arg) => evaluateAst(arg, context));
    return callFunction(ast.callee, args);
  }

  throw new FormulaError("Unknown AST node");
}

function parseFormulaExpression(formulaText: string): FormulaAstNode {
  const source = formulaText.trim();
  const expression = source.startsWith("=") ? source.slice(1) : source;
  if (expression.length === 0) {
    throw new FormulaError("Formula cannot be empty");
  }

  const tokens = tokenize(expression);
  return createParser(tokens);
}

function normalizeLiteral(raw: unknown): FormulaValue {
  if (raw == null || raw === "") {
    return "";
  }

  if (typeof raw === "number") {
    return raw;
  }

  const text = String(raw);
  if (text.startsWith("'")) {
    return text.slice(1);
  }

  const trimmed = text.trim();
  if (trimmed.length > 0 && Number.isFinite(Number(trimmed))) {
    return Number(trimmed);
  }

  if (trimmed.toUpperCase() === "TRUE") {
    return true;
  }

  if (trimmed.toUpperCase() === "FALSE") {
    return false;
  }

  return text;
}

function valueForMissingCell() {
  return "";
}

const MAX_RANGE_CELLS = 100_000;

function collectRangeRefs(startRef: string, endRef: string) {
  const start = parseA1Ref(startRef);
  const end = parseA1Ref(endRef);
  if (!start || !end) {
    return [];
  }

  const startRow = Math.min(start.row, end.row);
  const endRow = Math.max(start.row, end.row);
  const startCol = Math.min(start.col, end.col);
  const endCol = Math.max(start.col, end.col);

  const cellCount = (endRow - startRow + 1) * (endCol - startCol + 1);
  if (!Number.isFinite(cellCount) || cellCount > MAX_RANGE_CELLS) {
    // Materializing millions of coordinate objects freezes the tab; treat oversized
    // ranges as a formula error instead of a denial of service.
    throw new FormulaError("#REF! Range too large");
  }

  const refs = [];
  for (let row = startRow; row <= endRow; row += 1) {
    for (let col = startCol; col <= endCol; col += 1) {
      refs.push({ row, col });
    }
  }

  return refs;
}

function createFormulaWorkbook(sheet: Worksheet): Workbook {
  return {
    id: "formula-workbook",
    name: "Formula Workbook",
    activeSheetId: sheet.id,
    sheets: [sheet],
    revisions: [],
    metadata: {
      createdAt: "",
      updatedAt: "",
      schemaVersion: 2,
    },
  };
}

function findReferencedSheet(
  workbook: Workbook,
  currentSheet: Worksheet,
  sheetName?: string | null,
) {
  if (!sheetName) {
    return currentSheet;
  }

  const normalized = sheetName.trim().toLowerCase();
  return (
    workbook.sheets.find(
      (sheet) => sheet.id.toLowerCase() === normalized || sheet.name.toLowerCase() === normalized,
    ) ?? null
  );
}

function cellCacheKey(sheet: Worksheet, key: string) {
  return `${sheet.id}!${key}`;
}

function recalculateWorkbookState(workbook: Workbook): Workbook {
  const computedCache = new Map<string, FormulaComputation>();
  const formulaCache = new Map<string, FormulaAstNode>();

  function evaluateCellByRef(
    currentSheet: Worksheet,
    ref: string,
    sheetName: string | null | undefined,
    trail: string[],
  ): FormulaComputation {
    const targetSheet = findReferencedSheet(workbook, currentSheet, sheetName);
    if (!targetSheet) {
      throw new FormulaError(`#REF! Unknown sheet '${sheetName}'`);
    }

    const pos = parseA1Ref(ref);
    if (!pos) {
      throw new FormulaError(`Invalid reference '${ref}'`);
    }

    const key = toCellKey(pos.row, pos.col);
    return evaluateCellByKey(targetSheet, key, trail);
  }

  function evaluateCellByKey(
    sheet: Worksheet,
    key: string,
    trail: string[] = [],
  ): FormulaComputation {
    const cacheKey = cellCacheKey(sheet, key);
    if (computedCache.has(cacheKey)) {
      return computedCache.get(cacheKey);
    }

    if (trail.includes(cacheKey)) {
      const cycle = {
        value: null,
        error: "#CYCLE!",
      };
      computedCache.set(cacheKey, cycle);
      return cycle;
    }

    const cell = sheet.cells[key];
    if (!cell) {
      const missing = {
        value: valueForMissingCell(),
        error: null,
      };
      computedCache.set(cacheKey, missing);
      return missing;
    }

    const raw = cell.raw ?? "";
    if (typeof raw === "string" && raw.startsWith("=")) {
      try {
        let ast = formulaCache.get(raw);
        if (!ast) {
          ast = parseFormulaExpression(raw);
          formulaCache.set(raw, ast);
        }

        const context: FormulaContext = {
          getRefValue(ref, sheetName) {
            const result = evaluateCellByRef(sheet, ref, sheetName, [...trail, cacheKey]);
            if (result.error) {
              throw new FormulaError(result.error);
            }
            return result.value;
          },
          getRangeValues(startRef, endRef, sheetName, endSheetName) {
            const targetSheet = findReferencedSheet(workbook, sheet, sheetName);
            const resolvedEndSheetName = endSheetName ?? sheetName;
            const targetEndSheet = findReferencedSheet(workbook, sheet, resolvedEndSheetName);
            if (!targetSheet || !targetEndSheet) {
              throw new FormulaError("#REF!");
            }
            if (targetSheet.id !== targetEndSheet.id) {
              throw new FormulaError("Ranges cannot span multiple sheets");
            }

            return collectRangeRefs(startRef, endRef).map(({ row, col }) => {
              const value = evaluateCellByKey(targetSheet, toCellKey(row, col), [
                ...trail,
                cacheKey,
              ]);
              if (value.error) {
                throw new FormulaError(value.error);
              }
              return value.value;
            });
          },
        };

        const value = evaluateAst(ast, context);
        const output = { value, error: null };
        computedCache.set(cacheKey, output);
        return output;
      } catch (error) {
        const output = {
          value: null,
          error: error instanceof FormulaError ? error.message : "#ERROR!",
        };
        computedCache.set(cacheKey, output);
        return output;
      }
    }

    const output = {
      value: normalizeLiteral(raw),
      error: null,
    };
    computedCache.set(cacheKey, output);
    return output;
  }

  const nextWorkbook: Workbook = {
    ...workbook,
    sheets: workbook.sheets.map((sheet) => ({
      ...sheet,
      cells: { ...sheet.cells },
    })),
  };

  for (const sheet of nextWorkbook.sheets) {
    for (const [key, cell] of Object.entries(sheet.cells) as Array<[string, WorkbookCell]>) {
      const computed = evaluateCellByKey(sheet, key);
      sheet.cells[key] = {
        ...cell,
        value: computed.value,
        error: computed.error,
      };
    }
  }

  return nextWorkbook;
}

function recalculateWorksheet(sheet: Worksheet): Worksheet {
  return recalculateWorkbookState(createFormulaWorkbook(sheet)).sheets[0] ?? sheet;
}

export class FormulaService {
  public parse(formulaText: string) {
    return parseFormulaExpression(formulaText);
  }

  public recalculate(sheet: Worksheet) {
    return recalculateWorksheet(sheet);
  }

  public recalculateWorkbook(workbook: Workbook) {
    return recalculateWorkbookState(workbook);
  }
}

const FORMULA_REF_TOKEN_REGEX = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)$/;

function splitRefToken(value: unknown) {
  const match = String(value).match(FORMULA_REF_TOKEN_REGEX);
  if (!match) {
    return null;
  }

  const row = Number.parseInt(match[4], 10) - 1;
  if (!Number.isInteger(row) || row < 0) {
    return null;
  }

  return {
    colFixed: match[1],
    col: columnLabelToIndex(match[2].toUpperCase()),
    rowFixed: match[3],
    row,
  };
}

export type FormulaRefPosition = {
  row: number;
  col: number;
  colFixed: boolean;
  rowFixed: boolean;
};

export function mapFormulaReferences(
  formula: string,
  mapRef: (
    position: FormulaRefPosition,
    sheetName: string | null,
  ) => { row: number; col: number } | null,
): string {
  const source = String(formula ?? "");
  const trimmed = source.trim();
  if (!trimmed.startsWith("=")) {
    return source;
  }

  const expression = trimmed.slice(1);
  let tokens: FormulaToken[];
  try {
    tokens = tokenize(expression);
  } catch {
    // Unparseable formulas are returned untouched rather than corrupted.
    return source;
  }

  let out = "=";
  let cursor = 0;
  const copyThrough = (position: number) => {
    out += expression.slice(cursor, position);
    cursor = position;
  };

  const isRefToken = (token?: FormulaToken | null) =>
    !!token && token.type === "identifier" && splitRefToken(token.value) != null;
  const isQualifierToken = (token?: FormulaToken | null) =>
    !!token && (token.type === "identifier" || token.type === "sheet_name");

  // When a range starts with a sheet qualifier ("Sheet1!A1:B2"), the trailing ref
  // inherits the same sheet.
  const inheritedSheetByTokenIndex = new Map<number, string | null>();

  for (let index = 0; index < tokens.length; index += 1) {
    const token = tokens[index];
    let refIndex = -1;
    let sheetName: string | null = null;

    const sheetQualified =
      isQualifierToken(token) &&
      tokens[index + 1]?.type === "operator" &&
      tokens[index + 1]?.value === "!" &&
      isRefToken(tokens[index + 2]);

    if (sheetQualified) {
      sheetName = String(token.value);
      refIndex = index + 2;
    } else if (isRefToken(token)) {
      refIndex = index;
      sheetName = inheritedSheetByTokenIndex.get(index) ?? null;
    }

    if (refIndex === -1) {
      continue;
    }

    const refToken = tokens[refIndex];
    const parts = splitRefToken(refToken?.value);
    if (!parts) {
      continue;
    }

    const mapped = mapRef(
      {
        row: parts.row,
        col: parts.col,
        colFixed: parts.colFixed === "$",
        rowFixed: parts.rowFixed === "$",
      },
      sheetName,
    );
    const replacement = mapped
      ? `${parts.colFixed}${columnIndexToLabel(mapped.col)}${parts.rowFixed}${mapped.row + 1}`
      : "#REF!";

    const start = typeof refToken.start === "number" ? refToken.start : cursor;
    const end = typeof refToken.end === "number" ? refToken.end : start;
    copyThrough(start);
    out += replacement;
    cursor = end;
    index = refIndex;

    if (
      tokens[refIndex + 1]?.type === "operator" &&
      tokens[refIndex + 1]?.value === ":" &&
      isRefToken(tokens[refIndex + 2])
    ) {
      inheritedSheetByTokenIndex.set(refIndex + 2, sheetName);
    }
  }

  copyThrough(expression.length);
  return out;
}

export function remapFormulaReferencesInWorkbook(
  workbook: Workbook,
  sheetId: string,
  axis: "row" | "col",
  mapIndex: (index: number) => number | null,
): void {
  const sheets = Array.isArray(workbook?.sheets) ? workbook.sheets : [];
  for (const sheet of sheets) {
    for (const [key, cell] of Object.entries(sheet.cells ?? {})) {
      const raw = cell?.raw;
      if (typeof raw !== "string" || !raw.trim().startsWith("=")) {
        continue;
      }

      const next = mapFormulaReferences(raw, (position, sheetName) => {
        const target = findReferencedSheet(workbook, sheet, sheetName ?? null);
        if (!target || target.id !== sheetId) {
          return position;
        }

        if (axis === "row") {
          const row = mapIndex(position.row);
          return row == null ? null : { row, col: position.col };
        }

        const col = mapIndex(position.col);
        return col == null ? null : { row: position.row, col };
      });

      if (next !== raw) {
        sheet.cells[key] = { ...cell, raw: next };
      }
    }
  }
}

const formulaService = new FormulaService();

export function parseFormula(formulaText: string) {
  return formulaService.parse(formulaText);
}

export function recalculateSheet(sheet: Worksheet) {
  return formulaService.recalculate(sheet);
}

export function recalculateWorkbook(workbook: Workbook) {
  return formulaService.recalculateWorkbook(workbook);
}
