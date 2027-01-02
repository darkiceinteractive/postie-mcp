import { ToolError } from "./tool-common";
import { bytes } from "./docs-transport";

type Entry = { offset: number; compressed: number; size: number; crc: number; method: number; flags: number; central: number; centralEnd: number };
const fail = (): never => { throw new ToolError("Office file is invalid or uses an unsupported ZIP format."); };
const limit = 1_000_000;
const encoder = new TextEncoder();
function crc32(raw: Uint8Array) {
  let crc = 0xffffffff;
  for (const byte of raw) { crc ^= byte; for (let i = 0; i < 8; i++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1)); }
  return (crc ^ 0xffffffff) >>> 0;
}
function safeName(name: string) {
  return !!name && name.normalize("NFC") === name && !/[\x00-\x1f\x7f\\%:?#]/.test(name) && !name.startsWith("/") &&
    name.split("/").every((part, i, parts) => part !== "." && part !== ".." && (part !== "" || i === parts.length - 1));
}
function unsafePart(name: string) {
  return /(^|\/)\_xmlsignatures(\/|$)|(^|\/)origin\.sigs$|\.bin$/i.test(name);
}

export class OfficeZip {
  private entries = new Map<string, Entry>();
  private view: DataView;
  private expanded = 0;
  private verified = new Set<string>();
  private directoryStart = 0;
  private end = 0;
  constructor(private data: Uint8Array) {
    this.view = new DataView(data.buffer, data.byteOffset, data.byteLength);
    let end = data.length - 22;
    while (end >= Math.max(0, data.length - 65557) && this.u32(end) !== 0x06054b50) end--;
    if (end < 0 || end + 22 + this.u16(end + 20) !== data.length || this.u16(end + 4) || this.u16(end + 6)) fail();
    const count = this.u16(end + 10), start = this.u32(end + 16), length = this.u32(end + 12);
    this.directoryStart = start; this.end = end;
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
      this.entries.set(name, { offset: this.u32(pos + 42), compressed, size, crc: this.u32(pos + 16), method, flags, central: pos, centralEnd: next });
      pos = next;
    }
    if (pos !== end) fail();
  }
  private u16(offset: number) { if (offset < 0 || offset + 2 > this.data.length) return fail(); return this.view.getUint16(offset, true); }
  private u32(offset: number) { if (offset < 0 || offset + 4 > this.data.length) return fail(); return this.view.getUint32(offset, true); }
  has(name: string) { return this.entries.has(name); }
  names() { return [...this.entries.keys()]; }
  rewrite(changes: Map<string, string>): Uint8Array {
    if (this.data.length > limit || this.entries.size + changes.size > 2000) return fail();
    const folded = new Set<string>();
    let totalSize = 0;
    for (const [name, entry] of this.entries) {
      totalSize += entry.size;
      if (!safeName(name) || unsafePart(name) || folded.has(name.toLowerCase()) || entry.size > limit || entry.compressed > limit ||
          totalSize > 4_000_000 || (entry.flags & ~0x080e) || (entry.method === 0 && (entry.flags & 6)) || (!(entry.flags & 0x800) && /[^\x00-\x7f]/.test(name))) return fail();
      folded.add(name.toLowerCase());
    }
    for (const [name, content] of changes) {
      if (!safeName(name) || unsafePart(name) || !/\.(xml|rels)$/i.test(name) || name.endsWith("/") ||
          ((name === "[Content_Types].xml" || name.endsWith(".rels")) && /macroEnabled|vbaProject|digital-signature/i.test(content)) || new TextDecoder().decode(encoder.encode(content)) !== content ||
          (this.entries.has(name) && !this.verified.has(name)) || (!this.entries.has(name) && folded.has(name.toLowerCase()))) return fail();
      folded.add(name.toLowerCase());
    }
    if (this.entries.size + [...changes.keys()].filter(n => !this.entries.has(n)).length > 1000) return fail();
    const extrasSafe = (start: number, length: number) => {
      const end = start + length;
      for (let p = start; p < end;) {
        if (p + 4 > end) return false;
        const id = this.u16(p), size = this.u16(p + 2); p += 4;
        if (p + size > end || id === 1 || id === 0x9901 || id === 0x7075) return false;
        p += size;
      }
      return true;
    };
    const records = [...this.entries].sort((a, b) => a[1].offset - b[1].offset);
    const localEnds = new Map<string, number>();
    let cursor = 0;
    for (const [name, e] of records) {
      const p = e.offset, c = e.central;
      if (p !== cursor || p + 30 > this.directoryStart || this.u32(p) !== 0x04034b50 || this.u16(p + 4) !== this.u16(c + 6) || this.u16(p + 6) !== e.flags || this.u16(p + 8) !== e.method || this.u32(p + 10) !== this.u32(c + 12) || ((this.u32(c + 38) >>> 16) & 0xf000) === 0xa000) return fail();
      const n = this.u16(p + 26), extra = this.u16(p + 28), begin = p + 30 + n + extra;
      const cn = this.u16(c + 28), ce = this.u16(c + 30);
      if (begin + e.compressed > this.directoryStart || !extrasSafe(p + 30 + n, extra) || !extrasSafe(c + 46 + cn, ce)) return fail();
      const expectedName = this.data.subarray(c + 46, c + 46 + cn), localName = this.data.subarray(p + 30, p + 30 + n);
      if (n !== cn || localName.some((b, i) => b !== expectedName[i])) return fail();
      let end = begin + e.compressed;
      if (e.flags & 8) {
        if (this.u32(p + 14) !== 0 || this.u32(p + 18) !== 0 || this.u32(p + 22) !== 0) return fail();
        if (end + 4 <= this.directoryStart && this.u32(end) === 0x08074b50) end += 4;
        if (end + 12 > this.directoryStart || this.u32(end) !== e.crc || this.u32(end + 4) !== e.compressed || this.u32(end + 8) !== e.size) return fail();
        end += 12;
      } else if (this.u32(p + 14) !== e.crc || this.u32(p + 18) !== e.compressed || this.u32(p + 22) !== e.size) return fail();
      cursor = end; localEnds.set(name, end);
    }
    if (cursor !== this.directoryStart) return fail();
    const chunks: Uint8Array[] = [], central: Uint8Array[] = [];
    let offset = 0;
    const append = (chunk: Uint8Array) => { offset += chunk.length; if (offset > limit) return fail(); chunks.push(chunk); };
    const add = (name: string, content: string) => {
      const filename = encoder.encode(name), raw = encoder.encode(content), crc = crc32(raw);
      if (filename.length > 0xffff || raw.length > limit) return fail();
      const local = new Uint8Array(30 + filename.length), lv = new DataView(local.buffer);
      lv.setUint32(0, 0x04034b50, true); lv.setUint16(4, 20, true); lv.setUint16(6, 0x800, true);
      lv.setUint32(14, crc, true); lv.setUint32(18, raw.length, true); lv.setUint32(22, raw.length, true); lv.setUint16(26, filename.length, true); local.set(filename, 30);
      const cd = new Uint8Array(46 + filename.length), dv = new DataView(cd.buffer);
      dv.setUint32(0, 0x02014b50, true); dv.setUint16(4, 20, true); dv.setUint16(6, 20, true); dv.setUint16(8, 0x800, true);
      dv.setUint32(16, crc, true); dv.setUint32(20, raw.length, true); dv.setUint32(24, raw.length, true); dv.setUint16(28, filename.length, true); dv.setUint32(42, offset, true); cd.set(filename, 46);
      central.push(cd); append(local); append(raw);
    };
    for (const [name, e] of records) {
      if (changes.has(name)) { add(name, changes.get(name)!); continue; }
      const cd = this.data.slice(e.central, e.centralEnd); new DataView(cd.buffer).setUint32(42, offset, true); central.push(cd);
      append(this.data.subarray(e.offset, localEnds.get(name)!));
    }
    for (const [name, content] of changes) if (!this.entries.has(name)) add(name, content);
    const start = offset;
    for (const cd of central) append(cd);
    const end = this.data.slice(this.end), ev = new DataView(end.buffer);
    ev.setUint16(8, central.length, true); ev.setUint16(10, central.length, true); ev.setUint32(12, offset - start, true); ev.setUint32(16, start, true); append(end);
    const result = new Uint8Array(offset); let p = 0;
    for (const chunk of chunks) { result.set(chunk, p); p += chunk.length; }
    return result;
  }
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
    if (crc32(raw) !== entry.crc) return fail();
    try { const text = new TextDecoder("utf-8", { fatal: true, ignoreBOM: false }).decode(raw); this.verified.add(name); return text; } catch { return fail(); }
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
