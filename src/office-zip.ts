import { ToolError } from "./tool-common";
import { bytes } from "./docs-transport";

type Entry = { offset: number; compressed: number; size: number; crc: number; method: number; flags: number };
const fail = (): never => { throw new ToolError("Office file is invalid or uses an unsupported ZIP format."); };
const limit = 1_000_000;

export class OfficeZip {
  private entries = new Map<string, Entry>();
  private view: DataView;
  private expanded = 0;
  constructor(private data: Uint8Array) {
    this.view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    let end = data.length - 22;
    while (end >= Math.max(0, data.length - 65557) && this.u32(end) !== 0x06054b50) end--;
    if (end < 0 || end + 22 + this.u16(end + 20) !== data.length || this.u16(end + 4) || this.u16(end + 6)) fail();
    const count = this.u16(end + 10), start = this.u32(end + 16), length = this.u32(end + 12);
    if (count > 1000 || count !== this.u16(end + 8) || start + length !== end) fail();
    let pos = start;
    const decoder = new TextDecoder("utf-8", { fatal: true, ignoreBOM: false });
    for (let i = 0; i < count; i++) {
      if (pos + 46 > end || this.u32(pos) !== 0x02014b50) fail();
      const flags = this.u16(pos + 8), method = this.u16(pos + 10), compressed = this.u32(pos + 20), size = this.u32(pos + 24);
      const n = this.u16(pos + 28), extra = this.u16(pos + 30), comment = this.u16(pos + 32), next = pos + 46 + n + extra + comment;
      if (next > end || (flags & 1) || (method !== 0 && method !== 8) || this.u16(pos + 34) || size === 0xffffffff || compressed === 0xffffffff) fail();
      let name: string;
      try { name = decoder.decode(data.subarray(pos + 46, pos + 46 + n)); } catch { return fail(); }
      if (!name || name.startsWith("/") || name.includes("\\") || name.split("/").some(x => x === "..") || this.entries.has(name)) fail();
      this.entries.set(name, { offset: this.u32(pos + 42), compressed, size, crc: this.u32(pos + 16), method, flags });
      pos = next;
    }
    if (pos !== end) fail();
  }
  private u16(offset: number) { if (offset < 0 || offset + 2 > this.data.length) return fail(); return this.view.getUint16(offset, true); }
  private u32(offset: number) { if (offset < 0 || offset + 4 > this.data.length) return fail(); return this.view.getUint32(offset, true); }
  has(name: string) { return this.entries.has(name); }
  async text(name: string): Promise<string> {
    const entry = this.entries.get(name); if (!entry || entry.size > limit || entry.compressed > limit) return fail();
    this.expanded += entry.size;
    if (this.expanded > 4_000_000) throw new ToolError("Office file exceeds the expanded text limit.");
    const p = entry.offset;
    if (p + 30 > this.data.length || this.u32(p) !== 0x04034b50 || this.u16(p + 6) !== entry.flags || this.u16(p + 8) !== entry.method) return fail();
    const n = this.u16(p + 26), extra = this.u16(p + 28), begin = p + 30 + n + extra;
    if (begin + entry.compressed > this.data.length) return fail();
    let localName: string;
    try { localName = new TextDecoder("utf-8", { fatal: true, ignoreBOM: false }).decode(this.data.subarray(p + 30, p + 30 + n)); } catch { return fail(); }
    if (localName !== name) return fail();
    let raw = this.data.subarray(begin, begin + entry.compressed);
    if (entry.method === 8) {
      try {
        const stream = new Blob([raw]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
        const result = await bytes(new Response(stream), limit);
        if (result.truncated) return fail();
        raw = result.data;
      } catch { return fail(); }
    }
    if (raw.length !== entry.size) return fail();
    let crc = 0xffffffff;
    for (const byte of raw) { crc ^= byte; for (let i = 0; i < 8; i++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1)); }
    if (((crc ^ 0xffffffff) >>> 0) !== entry.crc) return fail();
    try { return new TextDecoder("utf-8", { fatal: true, ignoreBOM: false }).decode(raw); } catch { return fail(); }
  }
}

export async function downloadedZip(ctx: { graph?: any; callBudget?: number }, id: string): Promise<OfficeZip> {
  if (!ctx.graph) throw new ToolError("Microsoft files are unavailable for this account.");
  const result = await ctx.graph.download(`drive/items/${encodeURIComponent(id)}/content`, (ctx.callBudget ?? 36) - 2);
  if (result.truncated) throw new ToolError("Office file exceeds the download limit.");
  let binary: string;
  try { binary = atob(result.base64); } catch { return fail(); }
  return new OfficeZip(Uint8Array.from(binary, c => c.charCodeAt(0)));
}
