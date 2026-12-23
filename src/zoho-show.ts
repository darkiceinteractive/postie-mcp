import type { ToolCtx } from "./tools";
import { ToolError, untrusted } from "./tool-common";

const client = (ctx: ToolCtx) => { if (!ctx.zoho) throw new ToolError("Zoho Show is unavailable for this account."); return ctx.zoho; };
const path = (id: string) => {
  if (!/^[A-Za-z0-9_-]{1,256}$/.test(id)) throw new ToolError("Invalid Zoho presentation ID.");
  return `/presentation/${id}`;
};
const data = (response: any) => {
  if (!response || response.status !== "success" || !response.data || typeof response.data !== "object") throw new ToolError("Zoho Show returned an invalid response.");
  return response.data;
};
// /meta lists ids only, and /slides returns a slide's objects only when the id is asked for by name.
const slideIds = (info: any): string[] => {
  if (!Array.isArray(info.slide_ids) || info.slide_ids.some((id: unknown) => typeof id !== "string" || !id)) throw new ToolError("Zoho Show returned invalid presentation metadata.");
  return info.slide_ids;
};
const budget = (ctx: ToolCtx) => { if (ctx.callBudget !== undefined && ctx.callBudget < 2) throw new ToolError("Request budget exceeded."); };

export async function getPresentation(ctx: ToolCtx, a: { presentation_id: string }) {
  budget(ctx);
  const info = data(await client(ctx).request("show", "GET", `${path(a.presentation_id)}/meta`));
  const ids = slideIds(info);
  if (!info.meta || typeof info.meta !== "object") throw new ToolError("Zoho Show returned invalid presentation metadata.");
  const title = typeof info.meta.name === "string" ? info.meta.name : "";
  return { account: ctx.alias, presentation_id: a.presentation_id, title: untrusted(ctx.alias, a.presentation_id, title.slice(0, 2000)), slide_count: ids.length, ...(title.length > 2000 ? { truncated: true } : {}) };
}

function shapeText(objects: unknown): { value: string; partial: boolean } {
  if (!Array.isArray(objects)) return { value: "", partial: objects !== undefined };
  let result = "", visited = 0, partial = false;
  const walk = (items: unknown[], depth: number) => {
    if (depth > 12) { partial = true; return; }
    for (const item of items) {
      if (++visited > 5000 || result.length > 10000) { partial = true; return; }
      if (!item || typeof item !== "object") { partial = true; continue; }
      const object = item as any;
      if (object.group_shape) { if (Array.isArray(object.group_shape.objects)) walk(object.group_shape.objects, depth + 1); else partial = true; }
      else if (object.shape) {
        const t = object.shape.text;
        if (t === undefined) continue;
        if (!Array.isArray(t?.paragraphs)) { partial = true; continue; }
        for (const paragraph of t.paragraphs) {
          if (!Array.isArray(paragraph?.portions)) { partial = true; continue; }
          for (const portion of paragraph.portions) if (typeof portion?.text === "string") result += portion.text;
          result += "\n";
          if (result.length > 10000) { partial = true; return; }
        }
      } else partial = true;
    }
  };
  walk(objects, 0);
  return { value: result.slice(0, 10000), partial };
}

export async function readPresentation(ctx: ToolCtx, a: { presentation_id: string; start: number; count: number }) {
  budget(ctx);
  if (!Number.isInteger(a.start) || a.start < 1 || !Number.isInteger(a.count) || a.count < 1 || a.count > 20) throw new ToolError("Invalid slide interval.");
  const ids = slideIds(data(await client(ctx).request("show", "GET", `${path(a.presentation_id)}/meta`)));
  const wanted = ids.slice(a.start - 1, a.start - 1 + a.count);
  const result = wanted.length ? data(await client(ctx).request("show", "GET", `${path(a.presentation_id)}/slides`, { query: { ids: wanted.join(",") } })) : { slides: [] };
  if (!Array.isArray(result.slides)) throw new ToolError("Zoho Show returned an invalid slide list.");
  let truncated = ids.length > a.start - 1 + a.count;
  const slides = wanted.map((id, i) => {
    const slide = result.slides.find((s: any) => s?.slide_id === id);
    if (!slide || !slide.content || typeof slide.content !== "object") throw new ToolError("Zoho Show returned an invalid slide.");
    const extracted = shapeText(slide.content.graphic_objects);
    truncated ||= extracted.partial;
    return { id: slide.slide_id, position: a.start + i, title: untrusted(ctx.alias, slide.slide_id, ""), text: untrusted(ctx.alias, slide.slide_id, extracted.value) };
  });
  return { account: ctx.alias, presentation_id: a.presentation_id, start: a.start, end: a.start + slides.length - 1, slides, ...(truncated ? { truncated: true } : {}), note: "Text is from shapes; slide titles, notes and other objects are not separately represented." };
}

export async function createPresentation(ctx: ToolCtx, a: { title: string }) {
  budget(ctx);
  if (!a.title.trim() || a.title.length > 255) throw new ToolError("Zoho presentation titles must contain 1 to 255 characters.");
  const response = await client(ctx).request<any>("show", "POST", "/presentation", { body: { file_name: a.title }, once: true });
  if (response?.status !== "success" || typeof response?.data?.doc_info?.resource_id !== "string" || !response.data.doc_info.resource_id) throw new ToolError("Zoho did not confirm presentation creation. Check the destination before retrying.");
  return { account: ctx.alias, presentation_id: response.data.doc_info.resource_id, count: 1 };
}

export async function appendSlide(ctx: ToolCtx, a: { presentation_id: string; title: string; text: string }) {
  budget(ctx);
  if (/[<>&]/.test(a.title + a.text)) throw new ToolError("Zoho Show may alter markup or entities; use plain text without <, > or &.");
  const shape = (text: string, top: number, height: number) => ({ shape: { basic: { type: "RECTANGLE" }, text: { paragraphs: [{ portions: [{ text }] }] }, properties: { layout: { left: 60, top, width: 600, height } } } });
  const graphic_objects = [...(a.title ? [shape(a.title, 40, 80)] : []), ...(a.text ? [shape(a.text, 140, 300)] : [])];
  const response = await client(ctx).request<any>("show", "POST", `${path(a.presentation_id)}/slides`, { body: { slides: [{ orientation: "LANDSCAPE", ...(graphic_objects.length ? { graphic_objects } : {}) }] }, once: true });
  const result = response?.data, ids = result?.results?.[0]?.slide_ids;
  if (response?.status !== "success" || Number(result?.success_count) !== 1 || Number(result?.failure_count) !== 0 || !Array.isArray(ids) || ids.length !== 1 || typeof ids[0] !== "string" || !ids[0]) throw new ToolError("Zoho did not confirm slide creation. Check the presentation before retrying.");
  return { account: ctx.alias, presentation_id: a.presentation_id, slide_id: ids[0], count: 1 };
}
