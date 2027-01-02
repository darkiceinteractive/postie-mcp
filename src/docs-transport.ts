import { ToolError } from "./tool-common";

export const CONTENT_LIMIT = 1_000_000;
export const JSON_LIMIT = 8_000_000;

export class TooLargeError extends ToolError {}

export class Budget {
  private used = 1;
  constructor(private limit = 36) {}
  take() {
    if (++this.used > this.limit) throw new ToolError("Document request budget exceeded.");
  }
}

export async function bytes(response: Response, limit: number): Promise<{ data: Uint8Array; truncated: boolean }> {
  const reader = response.body?.getReader();
  if (!reader) return { data: new Uint8Array(), truncated: false };
  const chunks: Uint8Array[] = [];
  let length = 0;
  let truncated = false;
  for (;;) {
    const part = await reader.read();
    if (part.done) break;
    const keep = Math.min(part.value.length, limit - length);
    chunks.push(part.value.subarray(0, keep));
    length += keep;
    if (keep < part.value.length) { truncated = true; await reader.cancel(); break; }
  }
  const data = new Uint8Array(length);
  let offset = 0;
  for (const chunk of chunks) { data.set(chunk, offset); offset += chunk.length; }
  return { data, truncated };
}

export async function checked(response: Response, provider: string): Promise<Response> {
  if (response.ok) return response;
  await response.body?.cancel();
  throw new ToolError(`${provider} document request failed (${response.status}).`);
}

export async function json(response: Response, provider: string): Promise<any> {
  const data = await bytes(await checked(response, provider), JSON_LIMIT);
  if (data.truncated) throw new TooLargeError("Document is too large to process safely.");
  try { return JSON.parse(new TextDecoder().decode(data.data)); }
  catch { throw new ToolError(`${provider} returned an invalid document response.`); }
}

export function encoded(data: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < data.length; i += 8192) binary += String.fromCharCode(...data.subarray(i, i + 8192));
  return btoa(binary);
}
