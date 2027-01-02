import { ToolError } from "./tool-common";

export const MAX_SHEET_CELLS = 1_000;
export const MAX_SHEET_BYTES = 1_000_000;

export type Cell = string | number | boolean | null;

function columnNumber(column: string): number {
  let value = 0;
  for (const char of column.toUpperCase()) value = value * 26 + char.charCodeAt(0) - 64;
  return value;
}

/** Require a finite rectangle so limits can be checked before contacting a provider. */
export function rectangle(address: string): { rows: number; columns: number; cells: number } {
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*):\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(address);
  if (!match) throw new ToolError("Range must be a finite A1 rectangle, for example A1:B2");
  const firstColumn = columnNumber(match[1]);
  const lastColumn = columnNumber(match[3]);
  const firstRow = Number(match[2]);
  const lastRow = Number(match[4]);
  if (!Number.isSafeInteger(firstRow) || !Number.isSafeInteger(lastRow) || lastRow < firstRow || lastColumn < firstColumn) {
    throw new ToolError("Range boundaries are invalid");
  }
  const rows = lastRow - firstRow + 1;
  const columns = lastColumn - firstColumn + 1;
  return { rows, columns, cells: rows * columns };
}

export function validateWrite(address: string, values: Cell[][]): { rows: number; columns: number; cells: number } {
  const size = rectangle(address);
  if (size.cells > MAX_SHEET_CELLS) throw new ToolError(`Range exceeds the ${MAX_SHEET_CELLS.toLocaleString("en-US")}-cell limit`);
  if (values.length !== size.rows || values.some((row) => row.length !== size.columns)) {
    throw new ToolError("Values must fill exactly the specified rectangle");
  }
  if (values.some((row) => row.some((cell) => typeof cell === "number" && !Number.isFinite(cell)))) {
    throw new ToolError("Cell numbers must be finite");
  }
  if (new TextEncoder().encode(JSON.stringify(values)).byteLength > MAX_SHEET_BYTES) throw new ToolError("Values exceed the byte limit");
  return size;
}

function columnName(number: number): string {
  let name = "";
  while (number > 0) {
    number--;
    name = String.fromCharCode(65 + number % 26) + name;
    number = Math.floor(number / 26);
  }
  return name;
}

/** Return a bounded rectangle anchored at the requested top-left cell. */
export function boundedRead(address: string): { range: string; rows: number; columns: number; truncated: boolean } {
  const size = rectangle(address);
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*):\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(address)!;
  const startColumn = columnNumber(match[1]);
  const startRow = Number(match[2]);
  const columns = Math.min(size.columns, MAX_SHEET_CELLS);
  const rows = Math.min(size.rows, Math.floor(MAX_SHEET_CELLS / columns));
  return {
    range: `${columnName(startColumn)}${startRow}:${columnName(startColumn + columns - 1)}${startRow + rows - 1}`,
    rows,
    columns,
    truncated: rows !== size.rows || columns !== size.columns,
  };
}

/** Limit provider values by both rectangle dimensions and encoded response size. */
export function boundedValues(values: Cell[][], rows: number, columns: number): { values: Cell[][]; truncated: boolean } {
  const result: Cell[][] = [];
  const encoder = new TextEncoder();
  let bytes = 2; // Outer array brackets.
  let truncated = values.length > rows;
  for (let i = 0; i < rows; i++) {
    const source = values[i] ?? [];
    const row: Cell[] = Array.from({ length: columns }, (_, column) => source[column] ?? "");
    if (source.length > columns) truncated = true;
    bytes += encoder.encode(JSON.stringify(row)).byteLength + (i ? 1 : 0);
    if (bytes > MAX_SHEET_BYTES) {
      truncated = true;
      break;
    }
    result.push(row);
  }
  return { values: result, truncated };
}

/** An empty string means no complete row fit in the output byte limit. */
export function coveredRange(address: string, rows: number): string {
  if (rows === 0) return "";
  const size = rectangle(address);
  if (!Number.isInteger(rows) || rows < 0 || rows > size.rows) throw new ToolError("Invalid covered row count");
  const match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*):\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/.exec(address)!;
  return `${match[1].toUpperCase()}${match[2]}:${match[3].toUpperCase()}${Number(match[2]) + rows - 1}`;
}
