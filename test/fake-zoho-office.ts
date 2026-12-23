import { http, HttpResponse } from "msw";
import { useHandlers } from "./fake-google";

const firstSlide = () => ({ slide_id: "slide1", content: { graphic_objects: [{ shape: { text: { paragraphs: [{ portions: [{ text: "First slide" }] }] } } }] } });

export const officeFake = {
  calls: [] as { host: string; method: string; path: string; query: Record<string, string>; body?: unknown }[],
  cells: [["sample", "3"]] as string[][],
  slides: [firstSlide()] as any[],
  messages: [{ id: "1_1", time: 1700000000000, sender: { name: "Sam" }, content: { text: "First message" }, thread_information: { chat_id: "CT_1-T-1" } }] as any[],
  replies: [] as any[],
  reset() {
    this.calls.length = 0;
    this.cells = [["sample", "3"]];
    this.slides = [firstSlide()];
    this.messages = [{ id: "1_1", time: 1700000000000, sender: { name: "Sam" }, content: { text: "First message" }, thread_information: { chat_id: "CT_1-T-1" } }];
    this.replies = [];
  },
};

const route = http.all(/^https:\/\/(?:www\.zohoapis\.com\.au\/writer\/api\/v1|(?:sheet|show|cliq)\.zoho\.com\.au\/api\/v[12])\//, async ({ request }) => {
  const url = new URL(request.url), host = url.host, method = request.method;
  const query = Object.fromEntries(url.searchParams), path = url.pathname;
  const authorization = request.headers.get("authorization") ?? "";
  if (!authorization.startsWith(host.startsWith("cliq.") ? "Bearer zat-" : "Zoho-oauthtoken zat-")) return HttpResponse.json({ error: "invalid token" }, { status: 401 });
  const contentType = request.headers.get("content-type") ?? "";
  let body: any;
  if (method !== "GET") {
    if (contentType.includes("application/json")) body = await request.json();
    else if (contentType.includes("application/x-www-form-urlencoded")) body = Object.fromEntries(new URLSearchParams(await request.text()));
    else if (contentType.includes("multipart/form-data")) body = Object.fromEntries((await request.formData()).entries());
  }
  officeFake.calls.push({ host, method, path, query, body });
  const json = (value: any) => HttpResponse.json(value);
  if (host === "www.zohoapis.com.au") {
    if (path.endsWith("/documents") && method === "POST") return json({ document_id: "newdoc", document_name: body?.filename, type: "document" });
    if (path.endsWith("/documents/doc")) return json({ document_id: "doc", document_name: "Example", type: "document" });
    if (path.endsWith("/download/doc")) return new HttpResponse(query.format === "pdf" ? "%PDF-1.7" : "Example text", { headers: { "content-type": query.format === "pdf" ? "application/pdf" : "text/plain" } });
  }
  if (host === "sheet.zoho.com.au") {
    if (path.endsWith("/download/book")) return new HttpResponse("%PDF-1.7", { headers: { "content-type": "application/pdf" } });
    const action = query.method;
    const ok = (data: object = {}) => json({ method: action, status: "success", ...data });
    if (action === "worksheet.list") return ok({ worksheet_names: [{ worksheet_id: "0", worksheet_name: "Sheet1" }] });
    if (action === "range.content.get") return ok({ range_details: officeFake.cells.map((row, i) => ({ row_index: i + 1, row_details: row.map((content, j) => ({ column_index: j + 1, content })) })) });
    if (action === "workbook.create") return ok({ resource_id: "newbook", workbook_name: body.workbook_name });
    if (action === "worksheet.csvdata.append") { officeFake.cells.push(["next", "4"]); return ok({ sheet_name: "Sheet1", start_row: 2, end_row: 2, start_column: 1, end_column: 2 }); }
    if (action === "worksheet.csvdata.set") { officeFake.cells[0] = ["changed", "5"]; return ok(); }
  }
  if (host === "show.zoho.com.au") {
    const ok = (data: object) => json({ status: "success", data });
    if (path.endsWith("/presentation") && method === "POST") return ok({ doc_info: { resource_id: "newdeck" } });
    if (path.endsWith("/presentation/deck/meta")) return ok({ meta: { name: "Deck" }, slide_ids: officeFake.slides.map((s) => s.slide_id) });
    if (path.endsWith("/presentation/deck/slides") && method === "GET") {
      const ids = query.ids?.split(",");
      return ok({ slides: officeFake.slides.filter((s) => !ids || ids.includes(s.slide_id)).map((s) => (ids ? s : { slide_id: s.slide_id, content: {} })) });
    }
    if (path.endsWith("/presentation/deck/slides") && method === "POST") {
      officeFake.slides.push({ slide_id: "slide2", content: { graphic_objects: body.slides[0].graphic_objects } });
      return ok({ success_count: "1", failure_count: "0", results: [{ slide_ids: ["slide2"] }] });
    }
  }
  if (host === "cliq.zoho.com.au") {
    if (path.endsWith("/chats") && method === "GET") {
      // As the real service does: a `guests` type answers under another key, and channels appear only with `joined` or by id.
      if (query.type?.split(",").includes("guests")) return json({ list: [] });
      const chats = [{ chat_id: "CT_1", chat_type: "dm", name: "Example" }, { chat_id: "CT_2", chat_type: "channel", name: "#example" }];
      return json({ chats: chats.filter((c) => (query.chat_ids ? c.chat_id === query.chat_ids : c.chat_type !== "channel" || query.joined === "true")) });
    }
    if (path.endsWith("/chats/CT_2/messages") && method === "GET") return json({ data: [] });
    if (path.endsWith("/chats/CT_1/messages") && method === "GET") return json({ data: officeFake.messages });
    if (path.endsWith("/chats/CT_1/messages/1_1")) return json(officeFake.messages[0]);
    if (path.endsWith("/threads/CT_1-T-1/messages/main") && method === "GET") return json(officeFake.messages[0]);
    if (path.endsWith("/chats/CT_1-T-1/message") && method === "POST") { officeFake.replies.push({ id: "1_3", content: body.text }); return json({ message_id: "1_3" }); }
    if (path.endsWith("/chats/CT_1/message") && method === "POST") { officeFake.messages.push({ id: "1_2", time: 1700000000001, sender: { name: "Owner" }, content: body.text }); return json({ message_id: "1_2" }); }
  }
  return json({ error: "unhandled fake office route" });
});

useHandlers(route);
