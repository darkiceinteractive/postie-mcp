import type { ToolCtx } from "./tools";
import { ToolError } from "./tool-common";
import { json } from "./docs-transport";
import { downloadedZip, type OfficeZip } from "./office-zip";
import { parseOfficeXml } from "./office-xml";
import { uploadOfficeFile } from "./office-create";

const formats = {
  word: { suffix: ".docx", main: "/word/document.xml", type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
  presentation: { suffix: ".pptx", main: "/ppt/presentation.xml", type: "application/vnd.openxmlformats-officedocument.presentationml.presentation" },
};
const validRevision = (v: unknown): v is string => typeof v === "string" && /^"[^"\x00-\x20\x7f]{1,510}"$/.test(v);

export async function editOfficeFile<T extends object>(
  ctx: ToolCtx, id: string, kind: keyof typeof formats, revision: string | undefined,
  edit: (zip: OfficeZip) => Promise<{ changes: Map<string, string>; result: T }>,
) {
  if (!ctx.graph) throw new ToolError("Microsoft files are unavailable for this account.");
  if ((ctx.callBudget ?? 36) < 6) throw new ToolError("Office edit request budget exceeded.");
  const path = `drive/items/${encodeURIComponent(id)}`, format = formats[kind];
  const meta = await json(await ctx.graph.graphFetch(path + "?$select=id,name,eTag,webUrl,file"), "Microsoft");
  if (meta?.id !== id || typeof meta.name !== "string" || !meta.name.toLowerCase().endsWith(format.suffix) ||
      typeof meta.file?.mimeType !== "string" || meta.file.mimeType.toLowerCase() !== format.type) {
    throw new ToolError(`Editing requires a matching ${format.suffix} file.`);
  }
  if (!validRevision(meta.eTag) || (revision !== undefined && meta.eTag !== revision)) throw new ToolError("File revision changed or unavailable. Read it again.");
  const zip = await downloadedZip(ctx, id);
  let root = 0;
  parseOfficeXml(await zip.text("_rels/.rels"), tag => {
    if (tag.uri !== "http://schemas.openxmlformats.org/package/2006/relationships") throw new ToolError("Invalid Office package relationships.");
    if (tag.local === "Relationship" && tag.attrs["|Type"] === "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument") {
      const target = tag.attrs["|Target"];
      if (tag.attrs["|TargetMode"] || (target !== format.main && "/" + target !== format.main)) throw new ToolError("Unsupported Office document location.");
      root++;
    }
  }, () => {}, () => {});
  if (root !== 1) throw new ToolError("Missing or ambiguous Office document relationship.");
  let main = 0;
  parseOfficeXml(await zip.text("[Content_Types].xml"), tag => {
    if (tag.uri !== "http://schemas.openxmlformats.org/package/2006/content-types") throw new ToolError("Invalid Office content types.");
    const type = tag.attrs["|ContentType"] ?? "";
    if (/macroenabled|vbaproject|digital-signature/i.test(type)) throw new ToolError("Signed or macro-enabled files cannot be edited.");
    if (tag.local === "Override" && tag.attrs["|PartName"] === format.main) {
      if (type !== format.type + ".main+xml") throw new ToolError("Office file type mismatch.");
      main++;
    }
  }, () => {}, () => {});
  if (main !== 1) throw new ToolError("Missing or ambiguous Office content type.");
  const { changes, result } = await edit(zip);
  if (!changes.size) return { ...result, revision: meta.eTag as string };
  // Bind the upload session to the version we read. Never retry a write on an uncertain result.
  const saved = await uploadOfficeFile(ctx, path, zip.rewrite(changes), meta.eTag);
  if (saved.id !== id || !validRevision(saved.revision) || saved.revision === meta.eTag) {
    throw new ToolError("Microsoft did not confirm the edited file and new revision. Read it before retrying.");
  }
  return { ...result, revision: saved.revision };
}
