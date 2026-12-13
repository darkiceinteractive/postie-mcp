import { MAX_ATTACHMENT_BYTES } from "./tool-common";

export async function boundedBytes(res: Response): Promise<{ bytes: number; base64: string; truncated?: boolean; note?: string }> {
  const reader = res.body?.getReader();
  if (!reader) return { bytes: 0, base64: "" };
  const chunks: Uint8Array[] = [];
  let size = 0;
  let truncated = false;
  for (;;) {
    const next = await reader.read();
    if (next.done) break;
    const room = MAX_ATTACHMENT_BYTES - size;
    if (next.value.length > room) truncated = true;
    const part = next.value.subarray(0, room);
    chunks.push(part);
    size += part.length;
    if (truncated) { await reader.cancel(); break; }
  }
  let binary = "";
  for (const chunk of chunks) for (let i = 0; i < chunk.length; i += 8192) binary += String.fromCharCode(...chunk.subarray(i, i + 8192));
  return { bytes: size, base64: btoa(binary), ...(truncated ? { truncated: true, note: "Export was cut short at the byte limit." } : {}) };
}
