// Providers for the local runs: the test fakes, plus the state the live cases need and the shared fakes do not keep (Gmail drafts and search,
// office files made through the API, mail passing between accounts). No network. All values are fake.
import { http, HttpResponse } from "msw";
import { fake, fakeResponse, gmailMessage, registerGoogleArea } from "../fake-google";
import { FOLDER_IDS, MS_CLIENT_ID, MS_CLIENT_SECRET, msFake, msMessage } from "../fake-microsoft";
import { ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_FOLDER_IDS, zohoFake, zohoMessage, zohoResource } from "../fake-zoho";
import { officeFake } from "../fake-zoho-office";

export { fake, msFake, zohoFake, gmailMessage, msMessage, zohoMessage, MS_CLIENT_ID, MS_CLIENT_SECRET, ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET };

/** Set by local.mjs to prove that the runner notices a provider that does not do what it says. */
export const faults = { ignoreEventChanges: false, watch: (_request: Request): void => {} };

const TOKEN_HOSTS = new Set(["oauth.test", "mslogin.test", "zohoaccounts.test"]);
/** Every request the Worker sent to a provider, with the mailbox its access token belongs to. matrix.mjs counts these. */
export const requests: { host: string; method: string; token: boolean; mailbox: string }[] = [];

type Grid = unknown[][];
let seq = 0;
const nextId = (kind: string) => `${kind}${++seq}`;
const googleMailbox = (r: Request) => (r.headers.get("authorization") ?? "").replace("Bearer at-rt-", "");
const microsoftMailbox = (r: Request) => (r.headers.get("authorization") ?? "").replace("Bearer msat-msrt-", "");
const zohoMailbox = (r: Request) => (r.headers.get("authorization") ?? "").replace("Zoho-oauthtoken zat-zrt-", "");
const missing = () => HttpResponse.json({ error: { message: "not found" } }, { status: 404 });

function patch(grid: Grid, top: number, values: Grid) {
  values.forEach((row, r) => { grid[top + r] = [...row]; });
}

// ---- Gmail: drafts, search, labels and trash

const drafts = new Map<string, { mailbox: string; threadId: string }>();
const mailboxOf = (email: string) => (fake.mailboxes[email] ??= []);
/** The labels a trashed message had, to give back when it is restored. */
const beforeTrash = new Map<string, string[]>();

function parseRaw(raw: string) {
  const text = atob(raw.replace(/-/g, "+").replace(/_/g, "/"));
  const at = text.indexOf("\r\n\r\n");
  const header = (name: string) => new RegExp(`^${name}: (.*)$`, "im").exec(text.slice(0, at))?.[1] ?? "";
  return { to: header("To"), subject: header("Subject"), body: atob(text.slice(at).replace(/\s/g, "")) };
}

function putThread(email: string, m: { threadId?: string; from: string; to: string; subject: string; body: string; label: string }) {
  const id = nextId("m"), threadId = m.threadId ?? nextId("t");
  const thread = [gmailMessage({ id, threadId, from: m.from, to: m.to, subject: m.subject, body: m.body, messageId: `<${id}@example.test>`, labels: [m.label], date: new Date().toUTCString() })];
  // The shared fake gives every message a PDF; a draft written here has none.
  if (m.label === "DRAFT") thread[0].payload.parts.length = 1;
  const box = mailboxOf(email), i = box.findIndex((t) => t[0].threadId === threadId);
  if (i < 0) box.push(thread); else box[i] = thread;
  return { id, threadId };
}

function deliver(from: string, to: string, subject: string, body: string) {
  if (msFake.users[to]) (msFake.mailboxes[to] ??= []).push({ ...msMessage({ id: nextId("ms"), conv: nextId("conv"), from, to, subject, body }), receivedDateTime: new Date().toISOString() });
  else if (zohoFake.mailboxes[to]) zohoFake.mailboxes[to].messages.push(zohoMessage({ id: String(8_000_000_000_000 + ++seq), from, to, subject, body, date: new Date().toISOString() }));
  else putThread(to, { from, to, subject, body, label: "INBOX" });
}

const subjectOf = (t: ReturnType<typeof gmailMessage>[]) => t[0].payload.headers.find((h) => h.name === "Subject")!.value;

const gmail = http.all(/^https:\/\/gmail\.test\/gmail\/v1\/users\/me\/(?:drafts|threads)/, async ({ request }) => {
  const url = new URL(request.url), email = googleMailbox(request as unknown as Request);
  const path = url.pathname.replace("/gmail/v1/users/me/", ""), box = mailboxOf(email);
  if (fake.invalidGrant.has(`rt-${email}`)) return;
  if (path === "threads") {
    const q = url.searchParams.get("q") ?? "";
    const label = { drafts: "DRAFT", sent: "SENT", inbox: "INBOX" }[/in:(\w+)/.exec(q)?.[1] ?? ""];
    const subject = /subject:"([^"]*)"/.exec(q)?.[1] ?? "";
    const hits = box.filter((t) => !t[0].labelIds.includes("TRASH") && (!label || t[0].labelIds.includes(label)) && subjectOf(t).includes(subject));
    return HttpResponse.json({ threads: hits.slice(0, Number(url.searchParams.get("maxResults"))).map((t) => ({ id: t[0].threadId })) });
  }
  const change = /^threads\/([^/]+)\/(trash|untrash|modify)$/.exec(path);
  if (change) {
    const thread = box.find((t) => t[0].threadId === change[1]);
    if (!thread) return missing();
    const labels = change[2] === "modify" ? await request.json() as { addLabelIds?: string[]; removeLabelIds?: string[] } : {};
    for (const m of thread) {
      if (change[2] === "trash") { beforeTrash.set(m.id, m.labelIds); m.labelIds = ["TRASH"]; }
      else if (change[2] === "untrash") m.labelIds = beforeTrash.get(m.id) ?? m.labelIds;
      else m.labelIds = [...new Set([...m.labelIds, ...(labels.addLabelIds ?? [])])].filter((l) => !labels.removeLabelIds?.includes(l));
    }
    return HttpResponse.json({ id: change[1] });
  }
  if (!path.startsWith("drafts")) return;
  const body = ["POST", "PUT"].includes(request.method) ? await request.json() as { id?: string; message?: { raw: string } } : undefined;
  if (path === "drafts/send") {
    const draft = drafts.get(body!.id!);
    if (draft?.mailbox !== email) return missing();
    const thread = box.find((t) => t[0].threadId === draft.threadId)!;
    thread[0].labelIds = ["SENT"];
    drafts.delete(body!.id!);
    const to = thread[0].payload.headers.find((h) => h.name === "To")!.value;
    deliver(email, to, subjectOf(thread), atob(thread[0].payload.parts[0].body.data!.replace(/-/g, "+").replace(/_/g, "/")));
    return HttpResponse.json({ id: thread[0].id, threadId: draft.threadId });
  }
  if (path === "drafts") {
    const id = nextId("d"), message = putThread(email, { from: email, ...parseRaw(body!.message!.raw), label: "DRAFT" });
    drafts.set(id, { mailbox: email, threadId: message.threadId });
    return HttpResponse.json({ id, message });
  }
  const id = path.split("/")[1], draft = drafts.get(id);
  if (draft?.mailbox !== email) return missing();
  if (request.method === "PUT") return HttpResponse.json({ id, message: putThread(email, { threadId: draft.threadId, from: email, ...parseRaw(body!.message!.raw), label: "DRAFT" }) });
  const at = box.findIndex((t) => t[0].threadId === draft.threadId);
  if (request.method === "GET") return HttpResponse.json({ id, message: box[at][0] });
  box.splice(at, 1);
  drafts.delete(id);
  return HttpResponse.json({});
});

// ---- Google Docs, Sheets, Slides and Chat

// The first bytes a real export has, which is all the live cases look at.
const PDF = "%PDF-1.7 fake";
const XLSX = "PK\u0003\u0004fake";

const googleExport = http.get(/^https:\/\/gapi\.test\/drive\/v3\/files\/(?:doc|book|deck)\d+\/export/, ({ request }) => {
  const url = new URL(request.url), id = url.pathname.split("/")[4], type = url.searchParams.get("mimeType") ?? "";
  const body = type === "application/pdf" ? PDF : id.startsWith("book") ? XLSX : texts.get(id)?.text ?? "";
  return new HttpResponse(body, { headers: { "content-type": type } });
});

const texts = new Map<string, { title: string; text: string; revision: number }>();
const books = new Map<string, { title: string; grid: Grid }>();
const decks = new Map<string, { title: string; slides: { id: string; title: string; text: string }[] }>();
const driveFile = (email: string, id: string, name: string, kind: string) =>
  (fake.drive[email] ??= []).push({ id, name, mimeType: `application/vnd.google-apps.${kind}`, parents: ["root"] });

const googleDocs = http.all(/^https:\/\/gapi\.test\/v1\/documents/, async ({ request }) => {
  const parts = new URL(request.url).pathname.split("/")[3]?.split(":") ?? [];
  if (!parts[0]) {
    const { title } = await request.json() as { title: string };
    const id = nextId("doc");
    texts.set(id, { title, text: "\n", revision: 1 });
    driveFile(googleMailbox(request as unknown as Request), id, title, "document");
    return HttpResponse.json({ documentId: id, title, revisionId: "r1" });
  }
  const doc = texts.get(parts[0]);
  if (!doc) return missing();
  if (parts[1]) {
    const { requests } = await request.json() as { requests: { insertText: { text: string } }[] };
    doc.text = `${doc.text.slice(0, -1)}${requests[0].insertText.text}\n`;
    return HttpResponse.json({ writeControl: { requiredRevisionId: `r${++doc.revision}` } });
  }
  return HttpResponse.json({ documentId: parts[0], title: doc.title, revisionId: `r${doc.revision}`, tabs: [{ tabProperties: { tabId: "tab" }, documentTab: { body: { content: [{ paragraph: { elements: [{ textRun: { content: doc.text } }] } }] } } }] });
});

const googleSheets = http.all(/^https:\/\/gapi\.test\/v4\/spreadsheets/, async ({ request }) => {
  const [id, , range = ""] = new URL(request.url).pathname.split("/").slice(3);
  const body = request.method === "GET" ? undefined : await request.json() as { values: Grid; properties?: { title: string } };
  if (!id) {
    const made = nextId("book"), title = body!.properties!.title;
    books.set(made, { title, grid: [] });
    driveFile(googleMailbox(request as unknown as Request), made, title, "spreadsheet");
    return HttpResponse.json({ spreadsheetId: made, properties: { title } });
  }
  const book = books.get(id);
  if (!book) return missing();
  if (!range) return HttpResponse.json({ spreadsheetId: id, properties: { title: book.title }, sheets: [{ properties: { sheetId: 0, title: "Sheet1" } }] });
  if (!body) return HttpResponse.json({ values: book.grid });
  patch(book.grid, request.method === "POST" ? book.grid.length : 0, body.values);
  return HttpResponse.json(request.method === "POST" ? { updates: { updatedRows: body.values.length } } : { updatedCells: body.values.flat().length });
});

const googleSlides = http.all(/^https:\/\/gapi\.test\/v1\/presentations/, async ({ request }) => {
  const [head, , page] = new URL(request.url).pathname.split("/").slice(3);
  const [id, action] = (head ?? "").split(":");
  if (!id) {
    const { title } = await request.json() as { title: string };
    const made = nextId("deck");
    decks.set(made, { title, slides: [{ id: "first", title: "", text: "" }] });
    driveFile(googleMailbox(request as unknown as Request), made, title, "presentation");
    return HttpResponse.json({ presentationId: made });
  }
  const deck = decks.get(id);
  if (!deck) return missing();
  if (action) {
    const { requests } = await request.json() as { requests: { createSlide?: { objectId: string }; insertText?: { objectId: string; text: string } }[] };
    const text = (kind: string) => requests.find((r) => r.insertText?.objectId.startsWith(kind))?.insertText?.text ?? "";
    deck.slides.push({ id: requests[0].createSlide!.objectId, title: text("title_"), text: text("body_") });
    return HttpResponse.json({ replies: [] });
  }
  const shape = (type: string, content: string) => ({ shape: { placeholder: { type }, text: { textElements: [{ textRun: { content } }] } } });
  if (page) {
    const slide = deck.slides.find((s) => s.id === page);
    return slide ? HttpResponse.json({ objectId: page, pageElements: [shape("TITLE", slide.title), shape("BODY", slide.text)] }) : missing();
  }
  return HttpResponse.json({ presentationId: id, title: deck.title, revisionId: "r1", slides: deck.slides.map((s) => ({ objectId: s.id })) });
});

const posts: { name: string; text: string }[] = [];
const space = { name: "spaces/test", displayName: "postie-live test space", spaceType: "SPACE", spaceThreadingState: "THREADED_MESSAGES" };
const googleChat = http.all(/^https:\/\/chat\.test\/v1\//, async ({ request }) => {
  const path = new URL(request.url).pathname.slice("/v1/".length);
  if (request.method === "POST") {
    const post = { name: `spaces/test/messages/${nextId("p")}`, text: (await request.json() as { text: string }).text };
    posts.push(post);
    return HttpResponse.json(post);
  }
  if (path === "spaces") return HttpResponse.json({ spaces: [space] });
  if (path === space.name) return HttpResponse.json(space);
  if (path === `${space.name}/messages`) return HttpResponse.json({ messages: posts });
  const post = posts.find((p) => p.name === path);
  return post ? HttpResponse.json(post) : missing();
});

// ---- Microsoft workbooks and chat. Files themselves are kept by the shared fake.

const grids = new Map<string, Grid>();
const microsoftDrive = http.get("https://graph.test/v1.0/me/drive", () => HttpResponse.json({ driveType: "business" }));
const microsoftSheets = http.all(/^https:\/\/graph\.test\/v1\.0\/me\/drive\/items\/[^/]+\/workbook\//, async ({ request }) => {
  const path = decodeURIComponent(new URL(request.url).pathname), id = path.split("/")[5];
  const item = msFake.drives[microsoftMailbox(request as unknown as Request)]?.find((i) => i.id === id && !i.trashed);
  if (!item) return missing();
  if (path.endsWith("/worksheets")) return HttpResponse.json({ value: [{ id: "sheet", name: "Sheet1" }] });
  const grid = grids.get(id) ?? [];
  grids.set(id, grid);
  if (request.method === "PATCH") patch(grid, 0, (await request.json() as { values: Grid }).values);
  return HttpResponse.json({ values: grid });
});
const chatMessage = { id: "1", from: { user: { displayName: "Test" } }, body: { contentType: "text", content: "A test chat message" }, createdDateTime: "2026-01-01T00:00:00Z" };
const microsoftChat = http.all(/^https:\/\/graph\.test\/v1\.0\/(?:me\/)?chats/, ({ request }) => {
  const [id, messages, message] = new URL(request.url).pathname.replace("/me/", "/").split("/").slice(3);
  const chat = { id: "chat", topic: "Test chat" };
  if (!id) return HttpResponse.json({ value: [chat] });
  if (!messages) return HttpResponse.json(chat);
  return HttpResponse.json(message ? chatMessage : { value: [chatMessage] });
});

// ---- Zoho office files, WorkDrive content

// The shared fake lists only the folders it starts with.
const zohoFolder = http.get(/^https:\/\/www\.zohoapis\.com\.au\/workdrive\/api\/v1\/files\/folder\d+\/files/, ({ request }) => {
  const id = new URL(request.url).pathname.split("/").at(-2);
  return HttpResponse.json({ data: (zohoFake.workdriveFiles[zohoMailbox(request as unknown as Request)] ?? []).filter((f) => { const a = f.attributes as { parent_id?: string; status?: unknown }; return a.parent_id === id && Number(a.status) !== 51; }) });
});

const contents = new Map<string, ArrayBuffer>();
const shares = new Map<string, { email_id: string; role_id: string }[]>();
const workdrive = (email: string, id: string, name: string) =>
  (zohoFake.workdriveFiles[email] ??= []).push(zohoResource(zohoFake.mailboxes[email].zuid, id, { name }));

const zohoWriter = http.all(/^https:\/\/www\.zohoapis\.com\.au\/writer\/api\/v1\//, async ({ request }) => {
  const url = new URL(request.url), [kind, id] = url.pathname.split("/").slice(4);
  if (request.method === "POST") {
    const form = await request.formData(), made = nextId("writer"), title = String(form.get("filename"));
    texts.set(made, { title, text: String(form.get("text") ?? ""), revision: 1 });
    workdrive(zohoMailbox(request as unknown as Request), made, title);
    return HttpResponse.json({ document_id: made, document_name: title, type: "document" });
  }
  const doc = texts.get(id);
  if (!doc) return missing();
  return kind === "download" ? new HttpResponse(doc.text, { headers: { "content-type": "text/plain" } }) : HttpResponse.json({ document_id: id, document_name: doc.title, type: "document" });
});

const zohoSheet = http.all(/^https:\/\/sheet\.zoho\.com\.au\/api\/v2\//, async ({ request }) => {
  const url = new URL(request.url), id = url.pathname.split("/")[3], method = url.searchParams.get("method");
  const form = request.method === "POST" ? Object.fromEntries(new URLSearchParams(await request.text())) : {};
  const ok = (data: object) => HttpResponse.json({ method, status: "success", ...data });
  if (method === "workbook.download") return books.has(url.pathname.split("/")[4]) ? new HttpResponse(XLSX) : missing();
  if (method === "workbook.create") {
    const made = nextId("sheet");
    books.set(made, { title: form.workbook_name, grid: [] });
    workdrive(zohoMailbox(request as unknown as Request), made, form.workbook_name);
    return ok({ resource_id: made, workbook_name: form.workbook_name });
  }
  const book = books.get(id);
  if (!book) return missing();
  if (method === "worksheet.list") return ok({ worksheet_names: [{ worksheet_id: "0", worksheet_name: "Sheet1" }] });
  if (method === "range.content.get") {
    const [fromRow, fromColumn, toRow, toColumn] = ["start_row", "start_column", "end_row", "end_column"].map((key) => Number(url.searchParams.get(key)));
    return ok({ range_details: book.grid.slice(fromRow - 1, toRow).map((row, i) => ({ row_index: fromRow + i, row_details: row.slice(fromColumn - 1, toColumn).map((content, j) => ({ column_index: fromColumn + j, content: String(content) })) })) });
  }
  const rows = form.data.split("\r\n").map((row) => row.split(",").map((c) => c.replace(/^"|"$/g, "")));
  // Appending to an empty sheet leaves row 1 blank.
  if (method === "worksheet.csvdata.append" && !book.grid.length) book.grid.push([]);
  const top = method === "worksheet.csvdata.append" ? book.grid.length : 0;
  patch(book.grid, top, rows);
  return ok({ sheet_name: "Sheet1", start_row: top + 1, end_row: top + rows.length, start_column: 1, end_column: rows[0].length });
});

const zohoShow = http.all(/^https:\/\/show\.zoho\.com\.au\/api\/v1\/presentation/, async ({ request }) => {
  const [id, part] = new URL(request.url).pathname.split("/").slice(4);
  const ok = (data: object) => HttpResponse.json({ status: "success", data });
  if (!id) {
    const made = nextId("show"), title = (await request.json() as { file_name: string }).file_name;
    decks.set(made, { title, slides: [] });
    workdrive(zohoMailbox(request as unknown as Request), made, title);
    return ok({ doc_info: { resource_id: made } });
  }
  const deck = decks.get(id);
  if (!deck) return missing();
  if (request.method === "POST") {
    const { slides } = await request.json() as { slides: { graphic_objects: { shape: { text: { paragraphs: { portions: { text: string }[] }[] } } }[] }[] };
    const slide = { id: nextId("slide"), title: "", text: slides[0].graphic_objects.map((o) => o.shape.text.paragraphs[0].portions[0].text).join("\n") };
    deck.slides.push(slide);
    return ok({ success_count: 1, failure_count: 0, results: [{ slide_ids: [slide.id] }] });
  }
  if (part === "meta") return ok({ meta: { name: deck.title }, slide_ids: deck.slides.map((s) => s.id) });
  const ids = new URL(request.url).searchParams.get("ids")?.split(",");
  return ok({ slides: deck.slides.filter((s) => !ids || ids.includes(s.id)).map((s) => ({ slide_id: s.id, content: ids ? { graphic_objects: [{ shape: { text: { paragraphs: [{ portions: [{ text: s.text }] }] } } }] } : {} })) });
});

const zohoShares = http.get(/^https:\/\/www\.zohoapis\.com\.au\/workdrive\/api\/v1\/files\/[^/]+\/permissions$/, ({ request }) => {
  const made = shares.get(request.url.split("/").at(-2)!);
  // With nothing shared here, the shared fake answers, with the user's own entry for My Folders.
  return made && HttpResponse.json({ data: made.map((a) => ({ id: nextId("share"), type: "permissions", attributes: { ...a, shared_type: "personal" } })) });
});

const zohoDownload = http.get(/^https:\/\/download\.zoho\.com\.au\/v1\/workdrive\/download\//, ({ request }) => {
  const bytes = contents.get(new URL(request.url).pathname.split("/").at(-1)!);
  return bytes ? new HttpResponse(bytes, { headers: { "content-type": "text/plain" } }) : missing();
});

registerGoogleArea(gmail, googleExport, googleDocs, googleSheets, googleSlides, googleChat, microsoftDrive, microsoftSheets, microsoftChat, zohoWriter, zohoSheet, zohoShow, zohoShares, zohoDownload, zohoFolder);

export function reset() {
  for (const f of [fake, msFake, zohoFake, officeFake]) f.reset();
  for (const kept of [beforeTrash, drafts, texts, books, decks, grids, contents, shares]) kept.clear();
  posts.length = 0;
  requests.length = 0;
  faults.ignoreEventChanges = false;
  faults.watch = () => {};
}

/** Answers one provider request, then does what a real provider would do on the side. */
export async function respond(request: Request): Promise<Response> {
  faults.watch(request);
  const { hostname, pathname } = new URL(request.url);
  requests.push({ host: hostname, method: request.method, token: TOKEN_HOSTS.has(hostname), mailbox: /(?:at-rt-|msat-msrt-|zat-zrt-)(.+)$/.exec(request.headers.get("authorization") ?? "")?.[1] ?? "" });
  if (faults.ignoreEventChanges && hostname === "graph.test" && request.method === "PATCH" && pathname.includes("/events/")) {
    return fakeResponse(new Request(request.url, { headers: request.headers }));
  }
  if (pathname === "/api/v1/calendars/freebusy") {
    const events = zohoFake.calendarEvents[zohoMailbox(request)] ?? [];
    const answered = await fakeResponse(request);
    return answered.ok ? Response.json({ freebusy: events.map((e) => ({ startTime: e.dateandtime?.start, endTime: e.dateandtime?.end, fbtype: "busy" })) }) : answered;
  }
  // The shared fake hands a PDF conversion back as the file it was made from.
  const converted = hostname === "graph.test" && new URL(request.url).searchParams.get("format") === "pdf";
  const share = pathname === "/workdrive/api/v1/permissions" ? request.clone() : null;
  const upload = pathname === "/workdrive/api/v1/upload" ? request.clone() : null;
  const sending = hostname === "graph.test" ? /\/messages\/([^/]+)\/send$/.exec(pathname) : null;
  const zohoSent = zohoFake.sent.length;
  const response = await fakeResponse(request);
  if (converted && response.ok) return new Response(PDF, { headers: { "content-type": "application/pdf" } });

  if (upload && response.ok) {
    const { data } = await response.clone().json() as { data: { attributes: { resource_id: string } }[] };
    contents.set(data[0].attributes.resource_id, await ((await upload.formData()).get("content") as unknown as Blob).arrayBuffer());
  }
  if (share && response.ok) {
    const { attributes: a } = (await share.json() as { data: { attributes: { resource_id: string; email_id: string; role_id: string } } }).data;
    shares.set(a.resource_id, [...(shares.get(a.resource_id) ?? []), a]);
  }
  if (sending && response.ok) {
    const from = microsoftMailbox(request);
    const sent = msFake.mailboxes[from].find((m) => m.id === decodeURIComponent(sending[1]))!;
    for (const to of sent.toRecipients ?? []) deliver(from, to.emailAddress.address, sent.subject, sent.body.content);
  }
  for (const mail of zohoFake.sent.slice(zohoSent)) if (mail.toAddress !== mail.fromAddress) deliver(mail.fromAddress, mail.toAddress, mail.subject, mail.content);
  for (const item of Object.values(msFake.drives).flat()) if (/\.xlsx$/.test(item.name)) item.mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  return response;
}

/** Everything the runner made that is still visible, by provider. Read straight from the fakes, not through the server. */
export function remaining(prefix: string): string[] {
  const starts = (s: unknown) => String(s ?? "").startsWith(prefix);
  return [
    ...Object.values(fake.mailboxes).flat().filter((t) => !t[0].labelIds.includes("TRASH") && starts(subjectOf(t))).map(() => "google mail"),
    ...Object.values(fake.calendars).flat().flatMap((c) => c.events).filter((e) => starts(e.summary)).map(() => "google calendar"),
    ...Object.values(fake.drive).flat().filter((f) => !f.trashed && starts(f.name)).map(() => "google files"),
    ...Object.values(fake.contacts).flat().filter((p) => starts((p.names as { displayName: string }[])?.[0]?.displayName)).map(() => "google contacts"),
    ...Object.values(fake.tasks).flatMap((lists) => Object.values(lists).flat()).filter((t) => !t.deleted && starts(t.title)).map(() => "google tasks"),
    ...Object.values(fake.taskLists).flat().filter((l) => starts(l.title)).map(() => "google task lists"),
    ...Object.values(msFake.todoLists).flat().filter((l) => starts(l.displayName)).map(() => "microsoft task lists"),
    ...Object.values(msFake.mailboxes).flat().filter((m) => m.parentFolderId !== FOLDER_IDS.deleteditems && starts(m.subject)).map(() => "microsoft mail"),
    ...Object.values(msFake.events).flat().filter((e) => starts(e.subject)).map(() => "microsoft calendar"),
    ...Object.values(msFake.drives).flat().filter((i) => !i.trashed && starts(i.name)).map(() => "microsoft files"),
    ...Object.values(msFake.contacts).flat().filter((c) => starts(c.givenName)).map(() => "microsoft contacts"),
    ...Object.values(msFake.todoTasks).flat().filter((t) => starts(t.title)).map(() => "microsoft tasks"),
    ...Object.values(zohoFake.mailboxes).flatMap((b) => b.messages).filter((m) => m.folderId !== ZOHO_FOLDER_IDS.trash && starts(m.subject)).map(() => "zoho mail"),
    ...Object.values(zohoFake.calendarEvents).flat().filter((e) => starts(e.title)).map(() => "zoho calendar"),
    ...Object.values(zohoFake.workdriveFiles).flat().filter((f) => Number(f.attributes.status) !== 51 && starts(f.attributes.name)).map(() => "zoho files"),
    ...Object.values(zohoFake.contactRows).flat().filter((c) => starts(c.first_name)).map(() => "zoho contacts"),
    ...Object.values(zohoFake.taskRows).flat().filter((t) => starts(t.title)).map(() => "zoho tasks"),
  ];
}
