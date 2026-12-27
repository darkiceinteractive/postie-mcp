import { providerFetch } from "./provider-fetch";
import type { Env } from "./env";
import type { Tokens } from "./gmail";
import { ToolError, untrusted } from "./tool-common";
import { boundedBytes } from "./slides-bytes";
import { readCapped } from "./events";

type Text = { textElements?: { textRun?: { content?: string } }[] };
type Element = {
  shape?: { placeholder?: { type?: string }; text?: Text };
  elementGroup?: { children?: Element[] };
  table?: { tableRows?: { tableCells?: { text?: Text }[] }[] };
  wordArt?: { renderedText?: string };
  image?: object; video?: object; sheetsChart?: object;
};
type Page = { objectId: string; pageElements?: Element[] };
type Deck = { presentationId: string; title?: string; revisionId?: string; slides?: Page[] };
const enc = encodeURIComponent;
const path = (id: string) => `/v1/presentations/${enc(id)}`;
const textOf = (text?: Text) => (text?.textElements ?? []).map((t) => t.textRun?.content ?? "").join("");

export class GoogleSlidesClient {
  constructor(private env: Env, private tokens: Tokens) {}

  private async request(method: string, url: string, budget: number, body?: unknown): Promise<Response> {
    if (budget < 1) throw new ToolError("Request budget exceeded");
    const token = await this.tokens.get();
    const res = await providerFetch(this.env, url, { method, redirect: "manual", headers: { authorization: `Bearer ${token.token}`, ...(body === undefined ? {} : { "content-type": "application/json" }) }, ...(body === undefined ? {} : { body: JSON.stringify(body) }) });
    if (!res.ok) {
      await res.body?.cancel();
      throw new ToolError(`Google API error ${res.status}: Request failed`);
    }
    return res;
  }

  private base() { return (this.env.GOOGLE_API_BASE || "https://slides.googleapis.com").replace(/\/$/, ""); }
  private driveBase() { return (this.env.GOOGLE_API_BASE || "https://www.googleapis.com").replace(/\/$/, ""); }
  private async json<T>(method: string, url: string, budget: number, body?: unknown): Promise<T> {
    const response = await this.request(method, url, budget, body);
    const data = await readCapped(response.body, 1_000_000);
    if (data.over) throw new ToolError("Presentation response is too large to process safely.");
    try { return JSON.parse(data.text) as T; } catch { throw new ToolError("Google returned an invalid presentation response."); }
  }

  async get(id: string, budget: number, alias: string) {
    const d = await this.json<Deck>("GET", `${this.base()}${path(id)}?fields=presentationId,title,revisionId,slides(objectId)`, budget);
    return { presentation_id: d.presentationId, ...(d.title !== undefined && { title: untrusted(alias, id, d.title.slice(0, 2000)), ...(d.title.length > 2000 && { truncated: true }) }), ...(d.revisionId && { revision: d.revisionId }), slide_count: d.slides?.length ?? 0, web_link: `https://docs.google.com/presentation/d/${enc(id)}/edit` };
  }

  async read(id: string, start: number, count: number, budget: number, alias: string) {
    if (budget < 2) throw new ToolError("Request budget exceeded");
    const d = await this.json<Deck>("GET", `${this.base()}${path(id)}?fields=presentationId,slides(objectId)`, budget);
    let cut = false;
    let partial = false;
    const chosen = (d.slides ?? []).slice(start - 1, start - 1 + Math.min(count, 20, budget - 1));
    const slides: { id: string; position: number; title: string; text: string }[] = [];
    for (const selected of chosen) {
      const page = await this.json<Page>("GET", `${this.base()}${path(id)}/pages/${enc(selected.objectId)}?fields=objectId,pageElements`, budget - 1 - slides.length);
      let title = ""; let body = "";
      const walk = (elements: Element[]) => { for (const el of elements) {
        const value = textOf(el.shape?.text);
        if (el.shape?.placeholder?.type === "TITLE" || el.shape?.placeholder?.type === "CENTERED_TITLE") title += value;
        else body += value;
        for (const row of el.table?.tableRows ?? []) body += `${(row.tableCells ?? []).map((cell) => textOf(cell.text).replace(/\n$/, "")).join("\t")}\n`;
        if (el.wordArt?.renderedText) body += `${el.wordArt.renderedText}\n`;
        if (el.image || el.video || el.sheetsChart) partial = true;
        walk(el.elementGroup?.children ?? []);
      } };
      walk(page.pageElements ?? []);
      if (title.length > 2000 || body.length > 10000) cut = true;
      slides.push({ id: page.objectId, position: start + slides.length, title: untrusted(alias, page.objectId, title.slice(0, 2000)), text: untrusted(alias, page.objectId, body.slice(0, 10000)) });
    }
    if (start - 1 + slides.length < (d.slides?.length ?? 0)) cut = true;
    const note = [cut && "Slide interval or text was cut short.", partial && "Images, videos and charts on these slides are not read."].filter(Boolean).join(" ");
    return { presentation_id: id, start, end: start + slides.length - 1, slides, ...(cut ? { truncated: true } : {}), ...(partial ? { partial: true } : {}), ...(note ? { note } : {}) };
  }

  async create(title: string, budget: number) {
    const d = await this.json<Deck>("POST", `${this.base()}/v1/presentations`, budget, { title });
    return { presentation_id: d.presentationId, count: 1 };
  }

  async append(id: string, title: string, text: string, budget: number) {
    const suffix = crypto.randomUUID().replaceAll("-", "");
    const slide = `slide_${suffix}`, heading = `title_${suffix}`, content = `body_${suffix}`;
    await this.json("POST", `${this.base()}${path(id)}:batchUpdate`, budget, { requests: [
      { createSlide: { objectId: slide, slideLayoutReference: { predefinedLayout: "TITLE_AND_BODY" }, placeholderIdMappings: [{ layoutPlaceholder: { type: "TITLE", index: 0 }, objectId: heading }, { layoutPlaceholder: { type: "BODY", index: 0 }, objectId: content }] } },
      ...(title ? [{ insertText: { objectId: heading, text: title } }] : []), ...(text ? [{ insertText: { objectId: content, text } }] : []),
    ] });
    return { presentation_id: id, slide_id: slide, count: 1 };
  }

  async replace(id: string, slide: string, find: string, replace: string, revision: string, budget: number) {
    if (budget < 3) throw new ToolError("Request budget exceeded");
    const deck = await this.json<Deck>("GET", `${this.base()}${path(id)}?fields=revisionId,slides(objectId)`, budget);
    if (deck.revisionId !== revision) throw new ToolError("Presentation revision changed");
    if (!deck.slides?.some((p) => p.objectId === slide)) throw new ToolError("Slide not found");
    const result = await this.json<{ replies?: { replaceAllText?: { occurrencesChanged?: number } }[] }>("POST", `${this.base()}${path(id)}:batchUpdate`, budget - 1, { writeControl: { requiredRevisionId: revision }, requests: [{ replaceAllText: { containsText: { text: find, matchCase: true }, replaceText: replace, pageObjectIds: [slide] } }] });
    return { presentation_id: id, slide_id: slide, count: result.replies?.[0]?.replaceAllText?.occurrencesChanged ?? 0 };
  }

  async export(id: string, format: "pdf" | "original", budget: number) {
    if (budget < 2) throw new ToolError("Request budget exceeded");
    const meta = await this.json<{ mimeType?: string }>("GET", `${this.driveBase()}/drive/v3/files/${enc(id)}?fields=mimeType&supportsAllDrives=true`, budget);
    if (meta.mimeType !== "application/vnd.google-apps.presentation") throw new ToolError("The selected file is not a Google presentation.");
    const mime = format === "pdf" ? "application/pdf" : "application/vnd.openxmlformats-officedocument.presentationml.presentation";
    const res = await this.request("GET", `${this.driveBase()}/drive/v3/files/${enc(id)}/export?mimeType=${enc(mime)}`, budget - 1);
    return { presentation_id: id, format, ...await boundedBytes(res) };
  }
}
