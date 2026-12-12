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
