import { deflateRawSync } from "node:zlib";
import { describe, expect, it } from "vitest";
import { OfficeZip } from "../src/office-zip";

const encode = (s: string) => new TextEncoder().encode(s);
function crc32(raw: Uint8Array) {
  let crc = 0xffffffff;
  for (const b of raw) { crc ^= b; for (let i = 0; i < 8; i++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1)); }
  return (crc ^ 0xffffffff) >>> 0;
}
function fixture(parts: { name: string; body: string; deflate?: boolean }[]) {
  const locals: Uint8Array[] = [], directories: Uint8Array[] = [];
  let offset = 0;
  for (const part of parts) {
    const name = encode(part.name), raw = encode(part.body), content = part.deflate ? deflateRawSync(raw) : raw;
    const local = new Uint8Array(30 + name.length + 4 + content.length), lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04034b50, true); lv.setUint16(4, 20, true); lv.setUint16(8, part.deflate ? 8 : 0, true);
    lv.setUint32(14, crc32(raw), true); lv.setUint32(18, content.length, true); lv.setUint32(22, raw.length, true);
    lv.setUint16(26, name.length, true); lv.setUint16(28, 4, true); local.set(name, 30); lv.setUint16(30 + name.length, 0x5455, true); local.set(content, 34 + name.length);
    const cd = new Uint8Array(46 + name.length + 4), cv = new DataView(cd.buffer);
    cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true); cv.setUint16(10, part.deflate ? 8 : 0, true);
    cv.setUint32(16, crc32(raw), true); cv.setUint32(20, content.length, true); cv.setUint32(24, raw.length, true);
    cv.setUint16(28, name.length, true); cv.setUint16(30, 4, true); cv.setUint32(42, offset, true); cd.set(name, 46); cv.setUint16(46 + name.length, 0x5455, true);
    locals.push(local); directories.push(cd); offset += local.length;
  }
  const directorySize = directories.reduce((n, a) => n + a.length, 0), end = new Uint8Array(22), ev = new DataView(end.buffer);
  ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, parts.length, true); ev.setUint16(10, parts.length, true); ev.setUint32(12, directorySize, true); ev.setUint32(16, offset, true);
  const output = new Uint8Array(offset + directorySize + end.length); let p = 0;
  for (const chunk of [...locals, ...directories, end]) { output.set(chunk, p); p += chunk.length; }
  return output;
}

describe("Office ZIP editing", () => {
  it("replaces compressed XML, preserves media and relationships, and adds XML", async () => {
    const data = fixture([
      { name: "word/document.xml", body: "old secret content", deflate: true },
      { name: "word/media/image.png", body: "image bytes", deflate: true },
      { name: "word/_rels/document.xml.rels", body: "<Relationships/>", deflate: true },
    ]);
    const zip = new OfficeZip(data);
    await zip.text("word/document.xml");
    const originalMediaOffset = new DataView(data.buffer).getUint16(26, true) + 34 + new DataView(data.buffer).getUint32(18, true);
    const mediaEnd = originalMediaOffset + 34 + encode("word/media/image.png").length + new DataView(data.buffer).getUint32(originalMediaOffset + 18, true);
    const result = zip.rewrite(new Map([["word/document.xml", "<new/>"], ["word/new.xml", "<added/>"]]));
    const updated = new OfficeZip(result);
    expect(updated.names()).toEqual(["word/document.xml", "word/media/image.png", "word/_rels/document.xml.rels", "word/new.xml"]);
    expect(await updated.text("word/document.xml")).toBe("<new/>");
    expect(await updated.text("word/media/image.png")).toBe("image bytes");
    expect(await updated.text("word/_rels/document.xml.rels")).toBe("<Relationships/>");
    expect(await updated.text("word/new.xml")).toBe("<added/>");
    const newMediaOffset = 30 + encode("word/document.xml").length + encode("<new/>").length;
    expect(result.slice(newMediaOffset, newMediaOffset + mediaEnd - originalMediaOffset)).toEqual(data.slice(originalMediaOffset, mediaEnd));
    const oldCompressed = data.slice(34 + encode("word/document.xml").length, originalMediaOffset);
    expect(result.some((_, i) => oldCompressed.every((b, j) => result[i + j] === b))).toBe(false);
  });

  it("requires the old edited entry to pass CRC validation", async () => {
    const data = fixture([{ name: "word/document.xml", body: "old" }]);
    data[30 + encode("word/document.xml").length + 4] ^= 1;
    const zip = new OfficeZip(data);
    await expect(zip.text("word/document.xml")).rejects.toThrow();
    expect(() => zip.rewrite(new Map([["word/document.xml", "new"]]))).toThrow();
  });

  it("rejects unsafe, signed, macro, and ambiguous packages", () => {
    for (const name of ["../x.xml", "word/./x.xml", "_xmlsignatures/sig1.xml", "word/vbaProject.bin"]) {
      expect(() => new OfficeZip(fixture([{ name, body: "x" }])).rewrite(new Map())).toThrow();
    }
    const zip = new OfficeZip(fixture([{ name: "Word/x.xml", body: "x" }, { name: "word/x.xml", body: "y" }]));
    expect(() => zip.rewrite(new Map())).toThrow();
    expect(() => new OfficeZip(fixture([])).rewrite(new Map([["[Content_Types].xml", "macroEnabled"]]))).toThrow();
    expect(() => new OfficeZip(fixture([])).rewrite(new Map([["word/new.xml", "<t>digital-signature macroEnabled</t>"]]))).not.toThrow();
  });

  it("rejects noncanonical local records and oversized output", () => {
    const data = fixture([{ name: "word/a.xml", body: "a" }]);
    data[30] ^= 1;
    expect(() => new OfficeZip(data).rewrite(new Map())).toThrow();
    expect(() => new OfficeZip(fixture([])).rewrite(new Map([["word/new.xml", "x".repeat(1_000_000)]]))).toThrow();
  });
});
