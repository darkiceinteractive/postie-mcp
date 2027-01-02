import { ToolError } from "./tool-common";
import { MAX_SHEET_BYTES, MAX_SHEET_CELLS, type Cell } from "./sheets-range";

export class SheetBudget {
  // Reserve one of the default 36 subrequests for token refresh. No provider request is retried.
  private remaining = 35;
  take() { if (this.remaining-- <= 0) throw new ToolError("Sheets request budget exceeded."); }
}

export async function readBytes(response: Response, limit = MAX_SHEET_BYTES) {
  const reader = response.body?.getReader();
  const chunks: Uint8Array[] = [];
  let size = 0, truncated = false;
  if (reader) for (;;) {
    const part = await reader.read();
    if (part.done) break;
    const n = Math.min(part.value.length, limit - size);
    chunks.push(part.value.subarray(0, n)); size += n;
    if (n < part.value.length) { truncated = true; await reader.cancel(); break; }
  }
  const data = new Uint8Array(size);
  let offset = 0;
  for (const chunk of chunks) { data.set(chunk, offset); offset += chunk.length; }
  return { data, truncated };
}

export async function checked(response: Response, provider: string) {
  if (!response.ok) { await response.body?.cancel(); throw new ToolError(`${provider} Sheets request failed (${response.status}).`); }
  return response;
}

export async function json(response: Response, provider: string): Promise<any> {
  const { data, truncated } = await readBytes(await checked(response, provider), 4_000_000);
  if (truncated) throw new ToolError("Provider response exceeds the byte limit.");
  try { return JSON.parse(new TextDecoder().decode(data)); } catch { throw new ToolError(`${provider} returned an invalid response.`); }
}

export function base64(data: Uint8Array) {
  let text = "";
  for (let i = 0; i < data.length; i += 8192) text += String.fromCharCode(...data.subarray(i, i + 8192));
  return btoa(text);
}

export function validateRows(values: Cell[][]) {
  if (!values.length || !values[0].length || values.some(row => row.length !== values[0].length)) throw new ToolError("Rows must form a nonempty rectangle.");
  if (values.length * values[0].length > MAX_SHEET_CELLS || new TextEncoder().encode(JSON.stringify(values)).length > MAX_SHEET_BYTES) throw new ToolError("Rows exceed the Sheets limit.");
  if (values.some(row => row.some(v => typeof v === "number" && !Number.isFinite(v)))) throw new ToolError("Cell numbers must be finite.");
}

export function scalars(input: unknown): Cell[][] {
  if (!Array.isArray(input) || input.some(row => !Array.isArray(row) || row.some((v: unknown) => v !== null && typeof v !== "string" && typeof v !== "boolean" && (typeof v !== "number" || !Number.isFinite(v))))) throw new ToolError("Provider returned invalid cell values.");
  return input as Cell[][];
}

export function excelValues(values: Cell[][], formulas: boolean): Cell[][] {
  // Graph may interpret leading formula characters even in its values property.
  return values.map(row => row.map(value => !formulas && typeof value === "string" && /^[=+\-@]/.test(value) ? `'${value}` : value === null ? "" : value));
}
