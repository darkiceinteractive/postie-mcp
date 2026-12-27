import { ToolError, untrusted } from "./tool-common";
import { CONTENT_LIMIT } from "./docs-transport";
import { OfficeZip } from "./office-zip";
import { parseOfficeXml } from "./office-xml";

const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
const presentation = "http://schemas.openxmlformats.org/presentationml/2006/main";
const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
const compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";

type XmlHandlers = Parameters<typeof parseOfficeXml>;

// parseOfficeXml without the subtrees `drop` names, or an mc:Fallback that repeats its mc:Choice, as Word saves a text box.
// A Choice that gave no text, as for a Word emoji, leaves the words to the Fallback. `text` reports whether it kept the value.
function parseOnce(xml: string, open: XmlHandlers[1], text: (value: string) => boolean, close: (tag: Parameters<XmlHandlers[1]>[0]) => void, drop: (tag: Parameters<XmlHandlers[1]>[0]) => boolean = () => false) {
  let depth = 0, skipped = 0;
  // By depth of an mc:Choice: whether it gave any text.
  const choices = new Map<number, boolean>();
  parseOfficeXml(xml, tag => {
    depth++;
    if (skipped) return;
    if (tag.uri === compatibility && tag.local === "Choice" && !choices.has(depth)) choices.set(depth, false);
    if ((tag.uri === compatibility && tag.local === "Fallback" && choices.get(depth)) || drop(tag)) skipped = depth;
    else open(tag);
  }, value => { if (!skipped && text(value)) for (const at of choices.keys()) choices.set(at, true); }, tag => {
    if (!skipped) {
      close(tag);
      if (tag.uri === compatibility && tag.local === "AlternateContent") choices.delete(depth + 1);
    } else if (depth === skipped) skipped = 0;
    depth--;
  });
}

function extract(xml: string, ns: string, root: string): string {
  let result = "", inText = 0, seen = false, validRoot = false;
  parseOnce(xml, tag => {
    if (!seen) { seen = true; validRoot = tag.uri === ns && tag.local === root; }
    if (tag.uri !== ns) return;
    if (tag.local === "t") inText++;
    else if (tag.local === "tab") result += "\t";
    else if (tag.local === "br" || tag.local === "cr") result += "\n";
    else if (tag.local === "noBreakHyphen") result += "-";
  }, value => { if (inText) result += value; return inText > 0; }, tag => {
    if (tag.uri === ns && tag.local === "t") inText--;
    if (tag.uri === ns && tag.local === "p") result += "\n";
  // w:moveFrom is where tracked text used to be; it is read at its new place.
  }, tag => tag.uri === ns && tag.local === "moveFrom");
  if (!validRoot) throw new ToolError("Office file has an unsupported document format.");
  return result;
}

export async function wordText(zip: OfficeZip) { return extract(await zip.text("word/document.xml"), word, "document"); }

export function documentText(text: string) {
  const escaped = text.replace(/<(?=<)/g, "< "), raw = new TextEncoder().encode(escaped);
  return { wrapped: `<<<UNTRUSTED_DOCUMENT_CONTENT>>>\n${new TextDecoder().decode(raw.subarray(0, CONTENT_LIMIT), { stream: true })}\n<<<END_UNTRUSTED_DOCUMENT_CONTENT>>>`, bytes: Math.min(raw.length, CONTENT_LIMIT), truncated: raw.length > CONTENT_LIMIT };
}

export async function slideText(zip: OfficeZip, alias: string, start: number, count: number) {
  const ids: string[] = []; let valid = false, depth = 0;
  parseOfficeXml(await zip.text("ppt/presentation.xml"), tag => {
    if (depth++ === 0) valid = tag.uri === presentation && tag.local === "presentation";
    if (tag.uri === presentation && tag.local === "sldId") { const id = tag.attrs[`${rel}|id`]; if (!id || ids.includes(id) || ids.length >= 1000) throw new ToolError("Presentation slide order is invalid."); ids.push(id); }
  }, () => {}, () => { depth--; });
  if (!valid) throw new ToolError("Office file has an unsupported presentation format.");
  const paths = new Map<string, string>();
  if (ids.length) parseOfficeXml(await zip.text("ppt/_rels/presentation.xml.rels"), tag => {
    if (tag.uri !== pkg || tag.local !== "Relationship") return;
    const id = tag.attrs["|Id"], target = tag.attrs["|Target"], type = tag.attrs["|Type"];
    if (type !== `${rel}/slide`) return;
    if (!id || paths.has(id) || tag.attrs["|TargetMode"] || !/^slides\/slide[0-9]+\.xml$/.test(target ?? "")) throw new ToolError("Presentation slide references are invalid or unsupported.");
    paths.set(id, `ppt/${target}`);
  }, () => {}, () => {});
  const chosen = ids.slice(start - 1, start - 1 + count), slides = [];
  let truncated = start - 1 + chosen.length < ids.length;
  for (const [index, id] of chosen.entries()) {
    const path = paths.get(id); if (!path) throw new ToolError("Presentation slide reference is missing.");
    const xml = await zip.text(path);
    let validSlide = false, nesting = 0;
    parseOfficeXml(xml, tag => { if (nesting++ === 0) validSlide = tag.uri === presentation && tag.local === "sld"; }, () => {}, () => { nesting--; });
    if (!validSlide) throw new ToolError("Invalid slide content.");
    // Drawing text is nested under a presentation namespace root.
    let body = "", textDepth = 0;
    parseOnce(xml, tag => { if (tag.uri === drawing && tag.local === "t") textDepth++; if (tag.uri === drawing && tag.local === "br") body += "\n"; }, value => { if (textDepth) body += value; return textDepth > 0; }, tag => { if (tag.uri === drawing && tag.local === "t") textDepth--; if (tag.uri === drawing && tag.local === "p") body += "\n"; });
    if (body.length > 10000) truncated = true;
    slides.push({ id, position: start + index, title: untrusted(alias, id, ""), text: untrusted(alias, id, body.slice(0, 10000)) });
  }
  return { start, end: start + slides.length - 1, slides, ...(truncated ? { truncated: true } : {}), note: "Extracted slide text; titles, notes and non-text objects are not separately represented." };
}
