import { parseOfficeXml } from "./office-xml";
import { ToolError } from "./tool-common";

const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
const presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
const compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const xmlNs = "http://www.w3.org/XML/1998/namespace";
const MAX_XML_BYTES = 1_000_000;
const MAX_MATCHES = 10_000;
const unsupported = (): never => { throw new ToolError("Office text contains unsupported content or an ambiguous edit."); };
const tooLarge = (): never => { throw new ToolError("Office text edit exceeds the supported output or match limit."); };
const escape = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/\r/g, "&#13;");

function validText(s: string) {
  for (const c of s) {
    const n = c.codePointAt(0)!;
    if (!(n === 9 || n === 10 || n === 13 || (n >= 32 && n <= 0xd7ff) || (n >= 0xe000 && n <= 0xfffd) || (n >= 0x10000 && n <= 0x10ffff))) unsupported();
  }
}

function byteLength(s: string, escaped = false) {
  let size = 0;
  for (const c of s) {
    const n = c.codePointAt(0)!;
    size += escaped && (c === "&" || c === "\r") ? 5 : escaped && (c === "<" || c === ">") ? 4 : n < 0x80 ? 1 : n < 0x800 ? 2 : n < 0x10000 ? 3 : 4;
  }
  return size;
}

function inputSize(xml: string) {
  if (xml.length > MAX_XML_BYTES) return tooLarge();
  validText(xml);
  const size = byteLength(xml);
  if (size > MAX_XML_BYTES) return tooLarge();
  return size;
}

type TextNode = { start: number; end: number; value: string; openStart: number; openEnd: number; space: string | undefined; group: Group; offset: number };
type Group = { chunks: string[]; length: number; nodes: TextNode[] };
type Edit = { start: number; end: number; value: string };

function apply(xml: string, edits: Edit[]) {
  const parts: string[] = [];
  let cursor = 0;
  for (const edit of edits.sort((a, b) => a.start - b.start)) {
    parts.push(xml.slice(cursor, edit.start), edit.value);
    cursor = edit.end;
  }
  parts.push(xml.slice(cursor));
  return parts.join("");
}

export function replaceOfficeText(xml: string, kind: "word" | "slide", find: string, replacement: string): { xml: string; count: number } {
  let outputBytes = inputSize(xml);
  if (find.length > MAX_XML_BYTES || replacement.length > MAX_XML_BYTES) return tooLarge();
  validText(find); validText(replacement);
  if (!find || /[\r\n\t]/.test(find) || /[\r\n\t]/.test(replacement)) return unsupported();
  const findBytes = byteLength(find, true), replacementBytes = byteLength(replacement, true);
  const ns = kind === "word" ? word : drawing;
  const groups: Group[] = [], stack: { uri: string; local: string }[] = [];
  let group: Group | undefined, active: { start: number; end: number; space: string | undefined; pieces: { value: string; start: number; end: number; cdata: boolean }[] } | undefined;
  let root = false;
  parseOfficeXml(xml, tag => {
    if (!stack.length) root = kind === "word" ? tag.uri === word && tag.local === "document" : tag.uri === presentation && tag.local === "sld";
    if (tag.uri === compatibility && tag.local === "AlternateContent") unsupported();
    if (tag.uri === word && ["ins", "del", "moveFrom", "moveTo", "fldChar", "instrText", "delText", "fldSimple", "vanish", "webHidden", "specVanish"].includes(tag.local)) unsupported();
    if (tag.uri === drawing && tag.local === "fld") unsupported();
    if (tag.uri === presentation && tag.local === "cNvPr" && ["1", "true"].includes(tag.attrs["|hidden"] ?? "")) unsupported();
    if (active) unsupported();
    if (tag.uri === ns && tag.local === "p") { if (group) unsupported(); group = { chunks: [], length: 0, nodes: [] }; groups.push(group); }
    if (group && tag.uri === ns && ["tab", "br", "cr"].includes(tag.local)) { group.chunks.push("\u0000"); group.length++; }
    if (tag.uri === ns && tag.local === "t") {
      if (!group || tag.selfClosing) { if (!group) unsupported(); }
      else active = { start: tag.start, end: tag.end, space: tag.attrs[`${xmlNs}|space`], pieces: [] };
    }
    stack.push(tag);
  }, (value, start, end, cdata) => {
    validText(value);
    if (active) {
      if (xml.slice(start, end).includes("\r")) unsupported();
      active.pieces.push({ value, start, end, cdata });
    }
  }, (tag, closeStart) => {
    if (tag.uri === ns && tag.local === "t" && active) {
      if (active.pieces.length > 1 || active.pieces[0]?.cdata) unsupported();
      const piece = active.pieces[0] ?? { start: closeStart, end: closeStart, value: "" }, node = { start: piece.start, end: piece.end, value: piece.value, openStart: active.start, openEnd: active.end, space: active.space, group: group!, offset: group!.length };
      group!.nodes.push(node); group!.chunks.push(piece.value); group!.length += piece.value.length; active = undefined;
    }
    if (tag.uri === ns && tag.local === "p") group = undefined;
    stack.pop();
  });
  if (!root) return unsupported();
  let count = 0;
  const edits: Edit[] = [];
  for (const paragraph of groups) {
    const value = paragraph.chunks.join("");
    const changes = new Map<TextNode, { start: number; end: number }[]>();
    let nodeIndex = 0;
    for (let at = value.indexOf(find); at !== -1; at = value.indexOf(find, at + find.length)) {
      while (nodeIndex < paragraph.nodes.length && paragraph.nodes[nodeIndex].offset + paragraph.nodes[nodeIndex].value.length <= at) nodeIndex++;
      const node = paragraph.nodes[nodeIndex];
      if (!node || at < node.offset || at + find.length > node.offset + node.value.length) return unsupported();
      if (++count > MAX_MATCHES) return tooLarge();
      const list = changes.get(node) ?? []; list.push({ start: at - node.offset, end: at - node.offset + find.length }); changes.set(node, list);
    }
    for (const [node, matches] of changes) {
      const resultBytes = byteLength(node.value, true) + matches.length * (replacementBytes - findBytes);
      outputBytes += resultBytes - byteLength(xml.slice(node.start, node.end));
      if (outputBytes > MAX_XML_BYTES) return tooLarge();
      const segments: string[] = [];
      let cursor = 0;
      for (const match of matches) { segments.push(node.value.slice(cursor, match.start), replacement); cursor = match.end; }
      segments.push(node.value.slice(cursor));
      const updated = segments.join("");
      edits.push({ start: node.start, end: node.end, value: escape(updated) });
      if (/^\s|\s$/.test(updated) && node.space !== "preserve") {
        let opening = xml.slice(node.openStart, node.openEnd);
        if (node.space !== undefined) opening = opening.replace(/\s+xml:space\s*=\s*(?:"[^"]*"|'[^']*')/, ' xml:space="preserve"');
        else opening = opening.slice(0, -1) + ' xml:space="preserve">';
        outputBytes += byteLength(opening) - byteLength(xml.slice(node.openStart, node.openEnd));
        if (outputBytes > MAX_XML_BYTES) return tooLarge();
        edits.push({ start: node.openStart, end: node.openEnd, value: opening });
      }
    }
  }
  return { xml: apply(xml, edits), count };
}

export function appendWordText(xml: string, text: string): string {
  let outputBytes = inputSize(xml);
  if (text.length > MAX_XML_BYTES) return tooLarge();
  validText(text);
  let depth = 0, root = false, bodyDepth = -1, bodies = 0, insertion = -1, prefix = "", section = false;
  parseOfficeXml(xml, tag => {
    if (depth === 0) root = tag.uri === word && tag.local === "document";
    if (tag.uri === word && tag.local === "body" && depth === 1) {
      if (++bodies !== 1 || tag.selfClosing) unsupported();
      bodyDepth = depth; prefix = tag.name.includes(":") ? tag.name.split(":")[0] + ":" : "";
    } else if (bodyDepth >= 0 && depth === bodyDepth + 1) {
      if (section) unsupported();
      if (tag.uri === word && tag.local === "sectPr") { section = true; insertion = tag.start; }
    }
    depth++;
  }, value => validText(value), (tag, start) => {
    depth--;
    if (tag.uri === word && tag.local === "body" && depth === bodyDepth) { if (!section) insertion = start; bodyDepth = -1; }
  });
  if (!root || bodies !== 1 || insertion < 0) return unsupported();
  const parts: string[] = [];
  const add = (s: string, escaped = false) => {
    outputBytes += byteLength(s, escaped);
    if (outputBytes > MAX_XML_BYTES) return tooLarge();
    parts.push(escaped ? escape(s) : s);
  };
  const paragraphOpen = `<${prefix}p>`, paragraphClose = `</${prefix}p>`;
  const runOpen = `<${prefix}r><${prefix}t xml:space="preserve">`, runClose = `</${prefix}t></${prefix}r>`;
  const tab = `<${prefix}r><${prefix}tab/></${prefix}r>`;
  add(paragraphOpen); add(runOpen);
  let start = 0, breaks = 0;
  for (let i = 0; i < text.length; i++) {
    if (text[i] !== "\r" && text[i] !== "\n" && text[i] !== "\t") continue;
    if (++breaks > MAX_MATCHES) return tooLarge();
    add(text.slice(start, i), true); add(runClose);
    if (text[i] === "\t") add(tab);
    else { add(paragraphClose); add(paragraphOpen); if (text[i] === "\r" && text[i + 1] === "\n") i++; }
    add(runOpen); start = i + 1;
  }
  add(text.slice(start), true); add(runClose); add(paragraphClose);
  return [xml.slice(0, insertion), ...parts, xml.slice(insertion)].join("");
}
