import { OfficeZip } from "./office-zip";
import { parseOfficeXml } from "./office-xml";
import { ToolError } from "./tool-common";

const p = "http://schemas.openxmlformats.org/presentationml/2006/main";
const a = "http://schemas.openxmlformats.org/drawingml/2006/main";
const r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
const ct = "http://schemas.openxmlformats.org/package/2006/content-types";
const fail = (): never => { throw new ToolError("Presentation has ambiguous or unsupported structure."); };
type Node = { uri: string; local: string; attrs: Record<string, string>; name: string; start: number; closeStart: number; end: number; self: boolean; children: Node[] };

function tree(xml: string): Node {
  let root: Node | undefined;
  const stack: Node[] = [];
  parseOfficeXml(xml, tag => {
    const node: Node = { ...tag, closeStart: tag.end, self: tag.selfClosing, children: [] };
    if (stack.length) stack[stack.length - 1].children.push(node); else root = node;
    stack.push(node);
  }, () => {}, (_tag, start, end) => {
    const node = stack.pop(); if (!node) return fail();
    node.closeStart = start; node.end = end;
  });
  if (!root) return fail();
  return root;
}
function requireRoot(node: Node, uri: string, local: string) { if (node.uri !== uri || node.local !== local || node.self) fail(); }
function children(node: Node, uri: string, local: string) { return node.children.filter(n => n.uri === uri && n.local === local); }
function one<T>(nodes: T[]): T { if (nodes.length !== 1) return fail(); return nodes[0]; }
function insert(xml: string, offset: number, value: string) { return xml.slice(0, offset) + value + xml.slice(offset); }
function escape(value: string) {
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(value) || /[\ud800-\udfff]/u.test(value)) return fail();
  return value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
type Relationship = { id: string; type: string; target: string; external: boolean };
function relationships(xml: string): Relationship[] {
  const root = tree(xml); requireRoot(root, pkg, "Relationships");
  const result: Relationship[] = [], seen = new Set<string>();
  for (const node of root.children) {
    if (node.uri !== pkg || node.local !== "Relationship") return fail();
    const id = node.attrs["|Id"], type = node.attrs["|Type"], target = node.attrs["|Target"];
    if (!id || !type || !target || seen.has(id) || seen.size >= 2000) return fail();
    seen.add(id);
    result.push({ id, type, target, external: !!node.attrs["|TargetMode"] });
  }
  return result;
}
function slideIds(root: Node): { id: string; numeric: number }[] {
  const lists = children(root, p, "sldIdLst"); if (lists.length > 1) return fail();
  const result: { id: string; numeric: number }[] = [];
  for (const node of lists[0]?.children ?? []) {
    if (node.uri !== p || node.local !== "sldId") return fail();
    const id = node.attrs[`${r}|id`], raw = node.attrs["|id"], numeric = Number(raw);
    if (!id || !/^[0-9]+$/.test(raw ?? "") || !Number.isSafeInteger(numeric) || numeric < 256 || numeric > 2147483647 || result.some(x => x.id === id || x.numeric === numeric) || result.length >= 1000) return fail();
    result.push({ id, numeric });
  }
  return result;
}
function slidePath(rels: Relationship[], id: string): string {
  const found = rels.filter(x => x.id === id && x.type === `${r}/slide`);
  if (found.length !== 1 || found[0].external || !/^slides\/slide[0-9]+\.xml$/.test(found[0].target)) return fail();
  return `ppt/${found[0].target}`;
}
export async function officeSlidePath(zip: OfficeZip, slideId: string): Promise<string> {
  const root = tree(await zip.text("ppt/presentation.xml")); requireRoot(root, p, "presentation");
  const ids = slideIds(root), index = ids.findIndex(x => x.id === slideId);
  if (index < 0) return fail();
  const rels = relationships(await zip.text("ppt/_rels/presentation.xml.rels"));
  const paths = ids.map(x => slidePath(rels, x.id));
  if (new Set(paths).size !== paths.length || paths.some(path => !zip.has(path))) return fail();
  return paths[index];
}
export async function appendOfficeSlide(zip: OfficeZip, title: string, text: string): Promise<{ changes: Map<string, string>; slideId: string }> {
  const presentation = await zip.text("ppt/presentation.xml"), presentationRels = await zip.text("ppt/_rels/presentation.xml.rels"), types = await zip.text("[Content_Types].xml");
  const root = tree(presentation), relRoot = tree(presentationRels), typeRoot = tree(types);
  requireRoot(root, p, "presentation"); requireRoot(relRoot, pkg, "Relationships"); requireRoot(typeRoot, ct, "Types");
  const ids = slideIds(root), rels = relationships(presentationRels);
  const size = one(children(root, p, "sldSz")), width = Number(size.attrs["|cx"]), height = Number(size.attrs["|cy"]);
  if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width < 1000 || height < 1000 || width > 100000000 || height > 100000000) return fail();
  const paths = ids.map(x => slidePath(rels, x.id));
  if (new Set(paths).size !== paths.length || paths.some(path => !zip.has(path))) return fail();
  let layout: string;
  if (paths.length) {
    const path = paths[0], filename = path.slice("ppt/slides/".length);
    const slideRoot = tree(await zip.text(path)); requireRoot(slideRoot, p, "sld");
    const entries = relationships(await zip.text(`ppt/slides/_rels/${filename}.rels`)).filter(x => x.type === `${r}/slideLayout`);
    const entry = one(entries); if (entry.external || !/^\.\.\/slideLayouts\/slideLayout[0-9]+\.xml$/.test(entry.target)) return fail();
    layout = entry.target.slice(3);
  } else {
    const masterId = one(children(one(children(root, p, "sldMasterIdLst")), p, "sldMasterId")).attrs[`${r}|id`];
    const master = one(rels.filter(x => x.id === masterId && x.type === `${r}/slideMaster`));
    if (master.external || !/^slideMasters\/slideMaster[0-9]+\.xml$/.test(master.target)) return fail();
    const filename = master.target.slice("slideMasters/".length);
    const masterRoot = tree(await zip.text(`ppt/${master.target}`)); requireRoot(masterRoot, p, "sldMaster");
    const layoutId = one(children(one(children(masterRoot, p, "sldLayoutIdLst")), p, "sldLayoutId")).attrs[`${r}|id`];
    const entry = one(relationships(await zip.text(`ppt/slideMasters/_rels/${filename}.rels`)).filter(x => x.id === layoutId && x.type === `${r}/slideLayout`));
    if (entry.external || !/^\.\.\/slideLayouts\/slideLayout[0-9]+\.xml$/.test(entry.target)) return fail();
    layout = entry.target.slice(3);
  }
  const layoutRoot = tree(await zip.text(`ppt/${layout}`)); requireRoot(layoutRoot, p, "sldLayout");
  const names = new Set(zip.names()); let n = 1;
  while (names.has(`ppt/slides/slide${n}.xml`) || names.has(`ppt/slides/_rels/slide${n}.xml.rels`)) n++;
  const path = `ppt/slides/slide${n}.xml`, relPath = `ppt/slides/_rels/slide${n}.xml.rels`;
  if (typeRoot.children.some(x => x.uri === ct && x.local === "Override" && x.attrs["|PartName"] === `/${path}`)) return fail();
  let rid = 1; while (rels.some(x => x.id === `rId${rid}`)) rid++;
  const slideId = `rId${rid}`, numeric = Math.max(255, ...ids.map(x => x.numeric)) + 1;
  if (numeric > 2147483647 || ids.length >= 1000) return fail();
  const sldId = `<p:sldId xmlns:p="${p}" xmlns:r="${r}" id="${numeric}" r:id="${slideId}"/>`;
  const list = children(root, p, "sldIdLst")[0];
  const updated = list ? (list.self ? presentation.slice(0, list.start) + presentation.slice(list.start, list.end).replace(/\/\s*>$/, ">") + sldId + `</${list.name}>` + presentation.slice(list.end) : insert(presentation, list.closeStart, sldId)) : insert(presentation, size.start, `<p:sldIdLst xmlns:p="${p}">${sldId}</p:sldIdLst>`);
  const x = Math.round(width * .08), shapeWidth = width - 2 * x, titleY = Math.round(height * .08), titleHeight = Math.round(height * .17), bodyY = Math.round(height * .29), bodyHeight = Math.round(height * .63);
  const shape = (id: number, name: string, value: string, y: number, h: number) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${shapeWidth}" cy="${h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${value.split(/\r\n|\r|\n/).map(line => `<a:p><a:r><a:t xml:space="preserve">${escape(line)}</a:t></a:r></a:p>`).join("")}</p:txBody></p:sp>`;
  const slide = `<p:sld xmlns:p="${p}" xmlns:a="${a}" xmlns:r="${r}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm/></p:grpSpPr>${shape(2, "Title", title, titleY, titleHeight)}${shape(3, "Body", text, bodyY, bodyHeight)}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  return { slideId, changes: new Map([
    ["ppt/presentation.xml", updated],
    ["ppt/_rels/presentation.xml.rels", insert(presentationRels, relRoot.closeStart, `<Relationship xmlns="${pkg}" Id="${slideId}" Type="${r}/slide" Target="slides/slide${n}.xml"/>`)],
    ["[Content_Types].xml", insert(types, typeRoot.closeStart, `<Override xmlns="${ct}" PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`)],
    [path, slide], [relPath, `<Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${r}/slideLayout" Target="../${layout}"/></Relationships>`],
  ]) };
}
