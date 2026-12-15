import { ToolError } from "./tool-common";

type Tag = { uri: string; local: string; attrs: Record<string, string>; name: string; start: number; end: number; selfClosing: boolean };
const bad = (): never => { throw new ToolError("Office file contains invalid or unsupported XML."); };
function decode(value: string) {
  if (/&(?!(?:amp|lt|gt|quot|apos|#x[0-9a-fA-F]+|#\d+);)/.test(value)) return bad();
  return value.replace(/&([^;]*);/g, (_all, entity: string) => {
    const fixed: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
    if (fixed[entity]) return fixed[entity];
    const match = /^#(?:x([0-9a-fA-F]+)|(\d+))$/.exec(entity);
    if (!match) return bad();
    const n = parseInt(match[1] ?? match[2], match[1] ? 16 : 10);
    if (!n || n > 0x10ffff || (n >= 0xd800 && n <= 0xdfff)) return bad();
    return String.fromCodePoint(n);
  });
}

export function parseOfficeXml(xml: string, open: (tag: Tag) => void, text: (value: string, start: number, end: number, cdata: boolean) => void, close: (tag: Tag, start: number, end: number) => void) {
  if (/<!DOCTYPE|<!ENTITY/i.test(xml)) return bad();
  const tokens = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(?:(?:"[^"]*"|'[^']*'|[^'">])*)>|[^<]+/g;
  const stack: { name: string; tag: Tag; ns: Record<string, string> }[] = [];
  let cursor = 0, roots = 0;
  for (const match of xml.matchAll(tokens)) {
    if (match.index !== cursor) return bad();
    const token = match[0]; cursor += token.length;
    if (!token.startsWith("<")) { if (stack.length) text(decode(token), match.index, cursor, false); else if (token.trim()) return bad(); continue; }
    if (/^<\?xml\s[^?]*\?>$/.test(token) && cursor === token.length) continue;
    if (/^<!--[\s\S]*-->$/.test(token)) { if (token.slice(4, -3).includes("--")) return bad(); continue; }
    if (/^<\?([a-z_][\w.:-]*)[\s\S]*\?>$/i.test(token) && !/^<\?xml\b/i.test(token)) continue;
    if (token.startsWith("<![CDATA[") && token.endsWith("]]>") && stack.length) { text(token.slice(9, -3), match.index, cursor, true); continue; }
    if (token.startsWith("<!") || token.startsWith("<?")) return bad();
    if (token.startsWith("</")) {
      const name = token.slice(2, -1).trim(), current = stack.pop();
      if (!current || current.name !== name) return bad();
      close(current.tag, match.index, cursor); continue;
    }
    const self = /\/\s*>$/.test(token), inner = token.slice(1, self ? token.lastIndexOf("/") : -1);
    const head = /^([A-Za-z_][\w.:-]*)(?=\s|$)/.exec(inner); if (!head) return bad();
    if (stack.length >= 128) return bad();
    const ns = { xml: "http://www.w3.org/XML/1998/namespace", ...(stack.at(-1)?.ns ?? {}) } as Record<string, string>, raw: [string, string][] = [];
    const attrs = /\s+([A-Za-z_][\w.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/gy;
    attrs.lastIndex = head[0].length;
    let attribute: RegExpExecArray | null, lastEnd = head[0].length;
    while ((attribute = attrs.exec(inner))) {
      if (raw.length >= 128 || raw.some(([name]) => name === attribute![1])) return bad();
      const value = decode(attribute[2] ?? attribute[3]); raw.push([attribute[1], value]);
      lastEnd = attrs.lastIndex;
      if (attribute[1] === "xmlns") ns[""] = value;
      else if (attribute[1].startsWith("xmlns:")) ns[attribute[1].slice(6)] = value;
    }
    if (inner.slice(lastEnd).trim()) return bad();
    const qualified = (name: string, attr = false) => {
      const parts = name.split(":"); if (parts.length > 2) return bad();
      const prefix = parts.length === 2 ? parts[0] : "", uri = prefix ? ns[prefix] : attr ? "" : ns[""] ?? "";
      if (prefix && !uri) return bad();
      return { uri, local: parts.at(-1)! };
    };
    const tag: Tag = { ...qualified(head[1]), attrs: {}, name: head[1], start: match.index, end: cursor, selfClosing: self };
    for (const [name, value] of raw) if (name !== "xmlns" && !name.startsWith("xmlns:")) { const q = qualified(name, true); const key = `${q.uri}|${q.local}`; if (key in tag.attrs) return bad(); tag.attrs[key] = value; }
    if (!stack.length && ++roots > 1) return bad();
    open(tag);
    if (self) close(tag, cursor, cursor); else stack.push({ name: head[1], tag, ns });
  }
  if (cursor !== xml.length || stack.length || roots !== 1) return bad();
}
