import { z } from "zod";
import type { Area } from "./areas";
import type { ToolCtx, ToolDef } from "./tools";
import { ToolError } from "./tool-common";
import * as show from "./zoho-show";
import { appendSlide, replaceSlideText, createPresentation, exportPresentation, getPresentation, readPresentation } from "./outlook-slides";

export const SLIDES_SCOPES = {
  read: "https://www.googleapis.com/auth/presentations.readonly",
  edit: "https://www.googleapis.com/auth/presentations",
  drive: "https://www.googleapis.com/auth/drive.readonly",
} as const;
const account = z.string().min(1);
const id = z.string().regex(/^[A-Za-z0-9_+=!/-]{1,512}$/);
const common = { account, presentation_id: id };
const google = (ctx: ToolCtx) => { if (!ctx.slides) throw new ToolError("Google account required"); return ctx.slides; };
const budget = (ctx: ToolCtx) => ctx.callBudget ?? 0;
const result = async (ctx: ToolCtx, p: Promise<object>) => ({ account: ctx.alias, ...await p });

export const SLIDES_TOOLS: ToolDef[] = [
  { name: "get_presentation", title: "Get presentation", group: "slides", scope: SLIDES_SCOPES.read, msScope: "Files.Read", description: "Read presentation details.", input: z.object(common), readOnly: true,
    handler: (c, a) => result(c, google(c).get(a.presentation_id, budget(c), c.alias)), outlook: (c, a) => result(c, getPresentation(c, a.presentation_id)), zohoScope: "ZohoShow.showdocslist.READ", zoho: show.getPresentation },
  { name: "read_slides", title: "Read slides", group: "slides", scope: SLIDES_SCOPES.read, description: "Read slide text in order.", input: z.object({ ...common, start: z.number().int().min(1).default(1), count: z.number().int().min(1).max(20).default(20) }), readOnly: true,
    handler: (c, a) => result(c, google(c).read(a.presentation_id, a.start, a.count, budget(c), c.alias)), msScope: "Files.Read", outlook: (c, a) => result(c, readPresentation(c, a.presentation_id, a.start, a.count)), zohoScope: "ZohoShow.showdocslist.READ", zoho: show.readPresentation },
  { name: "create_presentation", title: "Create presentation", group: "slides_edit", scope: SLIDES_SCOPES.edit, msScope: "Files.ReadWrite", description: "Create a blank presentation.", input: z.object({ account, title: z.string().min(1).max(1024) }),
    handler: (c, a) => result(c, google(c).create(a.title, budget(c))), outlook: (c, a) => result(c, createPresentation(c, a.title)), zohoScope: "ZohoShow.showdocslist.CREATE", zoho: show.createPresentation },
  { name: "append_slide", title: "Append slide", group: "slides_edit", scope: SLIDES_SCOPES.edit, description: "Append a slide with a title and text.", input: z.object({ ...common, title: z.string().max(2000), text: z.string().max(10000) }),
    handler: (c, a) => result(c, google(c).append(a.presentation_id, a.title, a.text, budget(c))), zohoScope: "ZohoShow.showdocslist.CREATE", msScope: "Files.ReadWrite", outlook: (c, a) => result(c, appendSlide(c, a)), zoho: show.appendSlide },
  { name: "replace_slide_text", destructive: true, title: "Replace slide text", group: "slides_replace", scope: SLIDES_SCOPES.edit, description: "Replace text on one slide at a known revision.", input: z.object({ ...common, slide_id: id, find: z.string().min(1).max(2000), replace: z.string().max(10000), revision: z.string().min(1).max(512) }),
    handler: (c, a) => result(c, google(c).replace(a.presentation_id, a.slide_id, a.find, a.replace, a.revision, budget(c))), msScope: "Files.ReadWrite", outlook: (c, a) => result(c, replaceSlideText(c, a)) },
  { name: "export_presentation", title: "Export presentation", group: "slides", scope: SLIDES_SCOPES.drive, msScope: "Files.Read", description: "Export a presentation as PDF or PowerPoint.", input: z.object({ ...common, format: z.enum(["pdf", "original"]).default("pdf") }), readOnly: true,
    handler: (c, a) => result(c, google(c).export(a.presentation_id, a.format, budget(c))), outlook: (c, a) => result(c, exportPresentation(c, a.presentation_id, a.format)) },
];

export const slides: Area = {
  id: "slides", label: "Slides", description: "Read and edit presentations",
  scopes: { google: [SLIDES_SCOPES.read, SLIDES_SCOPES.drive, SLIDES_SCOPES.edit], microsoft: ["Files.Read"], zoho: ["ZohoShow.showdocslist.READ"] },
  services: {
    slides_changes: { label: "Presentation changes", description: "Create and append slides in PowerPoint and Zoho Show. Replace text in supported PPTX files. Microsoft grants write access to OneDrive files.", scopes: { google: [], microsoft: ["Files.ReadWrite"], zoho: ["ZohoShow.showdocslist.CREATE"] } },
  },
  groups: [
    { id: "slides", label: "Slides", description: "Read and export presentations", defaultOn: true },
    { id: "slides_edit", label: "Slide changes", description: "Create presentations and append slides", defaultOn: true },
    { id: "slides_replace", label: "Replace slide text", description: "Replace text on a selected slide", defaultOn: false },
  ],
  tools: SLIDES_TOOLS,
};
