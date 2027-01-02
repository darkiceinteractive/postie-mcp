// In-memory stand-in for the accounts page API, for previews and browser tests. Node built-ins only.
// Usage: node test/ui/stub-server.mjs [port]   (default 8799)
//
// Pick a scenario with a path prefix (/s/three/) or ?scenario=three. It is remembered in a cookie.
//   signedout  signed out, secrets set
//   missing    signed out, secrets missing (setup checklist)
//   zero       signed in, no accounts
//   three      signed in, 3 accounts: working default, needs permissions, sign in again
//   requests   signed in, 4 google accounts for the strip and request dialog: nothing to request, an area allowed but switched off, an add-on whose area needs permission, an add-on whose area is allowed
//   twelve     signed in, 12 accounts with long addresses (one recovers on Check, one fails Check)
//   expiring   signed in, 1 Microsoft account, and the Microsoft app secret expires soon
//   expired    the same with the secret expired: Check fails until a new secret is saved
//   error      signed in is unknown: /api/state answers 500
//   setup      first run with SETUP_CODE set: setup page; a good POST /api/setup turns it ready
//   setupshort first run with a SETUP_CODE under 12 characters
// Server-rendered sample pages (same markup as src/session.ts page()): /page/consent, /page/forbidden, /page/error
// Extra: /google/start adds a stub account and redirects with ?linked=..., /google/start?fail=1 redirects with ?link_error=...
// Start routes also take services=<id>,<id> (settings=1 means services=settings) and account=<sub>, which grants the services to that account instead of adding one; wrong=1 answers link_error=wrong_account.
// The stub services show that the page draws whatever the server lists.
// Microsoft and Zoho app setup and start routes are available.
// Reset all state: /__reset

import { createServer } from "node:http";
import { readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { dirname, extname, join, normalize } from "node:path";

const root = join(dirname(fileURLToPath(import.meta.url)), "..", "..", "public");
export const requests = []; // account API calls received, for tests to assert on
export const starts = []; // /google/start and /microsoft/start requests received: { path, services, account }
const DEFAULT_SCENARIO = "three";
const SCENARIOS = ["chat", "providers", "requests", "sheets", "signedout", "missing", "zero", "three", "twelve", "expiring", "expired", "error", "setup", "setupshort"];

// Fake values for the setup scenario. The right code saves; two others stand in for server refusals.
export const STUB_SETUP_CODE = "stub-setup-code-0001";
export const STUB_TOO_MANY = "stub-too-many-0001";
export const STUB_SIGN_IN = "stub-sign-in-0001";
export const STUB_ZOHO_CLIENT_ID = "1000.FAKECLIENTID0000000000001";
export const STUB_MS_CLIENT_ID = "11111111-2222-3333-4444-555555555555";
const MS_SCOPES = { required: ["openid", "email", "offline_access", "User.Read", "Mail.ReadWrite", "Mail.Send", "MailboxSettings.Read"], optional: ["MailboxSettings.ReadWrite", "Calendars.Read", "Calendars.ReadWrite", "Files.ReadWrite", "Contacts.ReadWrite", "People.Read", "Tasks.ReadWrite"] };
const ZOHO_SCOPES = ["ZohoMail.accounts.READ", "ZohoMail.folders.READ", "ZohoMail.tags.READ", "ZohoMail.tags.CREATE", "ZohoMail.messages.READ", "ZohoMail.messages.UPDATE", "ZohoMail.messages.CREATE", "ZohoMail.messages.DELETE"];
const SERVICES = [
  { id: "settings", label: "Mail settings", description: "Filters or inbox rules, send-as addresses" },
  { id: "calendar", label: "Calendar", description: "Read and change calendar events" },
  { id: "files", label: "Files", description: "Find, read and organise files" },
  { id: "contacts", label: "Contacts", description: "Search and change contacts" },
  { id: "tasks", label: "Tasks", description: "List and change tasks" },
].map((service) => ({ ...service, providers: ["google", "microsoft", ...(["calendar", "contacts"].includes(service.id) ? ["zoho"] : [])] }));
const SETUP_REQUIRED_SCOPES = ["openid", "email", "https://www.googleapis.com/auth/gmail.readonly", "https://www.googleapis.com/auth/gmail.modify", "https://www.googleapis.com/auth/gmail.compose"];
const SETUP_OPTIONAL_SCOPES = ["https://www.googleapis.com/auth/gmail.settings.basic", "https://www.googleapis.com/auth/calendar.readonly", "https://www.googleapis.com/auth/calendar.events", "https://www.googleapis.com/auth/drive", "https://www.googleapis.com/auth/contacts", "https://www.googleapis.com/auth/contacts.other.readonly", "https://www.googleapis.com/auth/tasks"];

const CSP = "default-src 'none'; script-src 'self'; style-src 'self'; connect-src 'self'; img-src 'self' data:; base-uri 'none'; form-action 'self'; frame-ancestors 'none'";
const CONSENT_CSP = "default-src 'none'; style-src 'self'; base-uri 'none'; frame-ancestors 'none'";
const TYPES = { ".html": "text/html; charset=utf-8", ".css": "text/css; charset=utf-8", ".js": "text/javascript; charset=utf-8", ".svg": "image/svg+xml", ".png": "image/png", ".ico": "image/x-icon" };

const GROUPS = [
  { id: "read", label: "Read", defaultOn: true },
  { id: "organise", label: "Organise", defaultOn: true },
  { id: "draft", label: "Draft", defaultOn: true },
  { id: "send", label: "Send", defaultOn: false },
  { id: "settings", label: "Settings", defaultOn: false },
  { id: "calendar", label: "Calendar", defaultOn: true },
  { id: "calendar_edit", label: "Calendar changes", defaultOn: false },
  { id: "invite", label: "Invites", defaultOn: false },
  { id: "files", label: "Files", defaultOn: true },
  { id: "files_edit", label: "File changes", defaultOn: true },
  { id: "share", label: "Share", defaultOn: false },
  { id: "contacts", label: "Contacts", defaultOn: true },
  { id: "contacts_edit", label: "Contact changes", defaultOn: true },
  { id: "contacts_delete", label: "Delete contacts", defaultOn: false },
  { id: "tasks", label: "Tasks", defaultOn: true },
  { id: "tasks_edit", label: "Task changes", defaultOn: true },
  { id: "tasks_delete", label: "Delete tasks", defaultOn: false },
  { id: "accounts", label: "Accounts", defaultOn: true },
];
const TOOLS = [
  ["list_accounts", "read", "List the linked Gmail accounts with alias, address, default flag and status."],
  ["search", "read", "Search threads with Gmail query syntax."],
  ["check_new_mail", "read", "Check for mail that arrived, or was sent, since the last check."],
  ["get_thread", "read", "Read a thread."],
  ["get_attachment", "read", "Fetch an attachment."],
  ["list_labels", "read", "List labels for an account."],
  ["archive", "organise", "Archive a thread (remove it from the inbox)."],
  ["mark_read", "organise", "Mark a thread read, or unread with read=false."],
  ["star", "organise", "Star a thread, or unstar with starred=false."],
  ["modify_labels", "organise", "Add and remove labels on a thread by label name or id."],
  ["create_label", "organise", "Create a label."],
  ["trash", "organise", "Move a thread to the trash."],
  ["untrash", "organise", "Restore a thread from the trash."],
  ["create_draft", "draft", "Create a draft. It is not sent."],
  ["reply_draft", "draft", "Create a reply draft in an existing thread."],
  ["forward_draft", "draft", "Create a draft forwarding a message inline."],
  ["update_draft", "draft", "Replace a draft's body, and optionally its recipients or subject."],
  ["delete_draft", "draft", "Delete a draft."],
  ["send_draft", "send", "Send an existing draft. Off by default."],
  ["list_filters", "settings", "List Gmail filters."],
  ["create_filter", "settings", "Create a Gmail filter."],
  ["list_send_as", "settings", "List send-as addresses."],
  ["list_calendars", "calendar", "List calendars."],
  ["list_events", "calendar", "List events in a time range."],
  ["get_event", "calendar", "Read one event."],
  ["find_free_time", "calendar", "Find free time."],
  ["create_event", "calendar_edit", "Create an event with no guests."],
  ["update_event", "calendar_edit", "Change an event."],
  ["delete_event", "calendar_edit", "Delete an event."],
  ["respond_event", "invite", "Accept, decline or tentatively accept an invitation."],
  ["search_files", "files", "Search files by name or content."],
  ["read_file", "files", "Read a file."],
  ["upload_file", "files_edit", "Upload a file."],
  ["trash_file", "files_edit", "Move a file to the trash."],
  ["share_file", "share", "Share a file with named people."],
  ["search_contacts", "contacts", "Search saved contacts."],
  ["get_contact", "contacts", "Read a contact."],
  ["list_contact_groups", "contacts", "List contact groups."],
  ["create_contact", "contacts_edit", "Create a contact."],
  ["delete_contact", "contacts_delete", "Delete a contact."],
  ["list_tasks", "tasks", "List tasks."],
  ["create_task", "tasks_edit", "Create a task."],
  ["delete_task", "tasks_delete", "Delete a task."],
  ["add_account", "accounts", "Return the link where the owner adds another Google account."],
].map(([name, group, description]) => ({ name, group, scope: group === "accounts" ? null : "https://example.test/scope/" + group, description, providers: ["read", "organise", "draft", "send", "accounts", "calendar", "contacts"].includes(group) && name !== "find_free_time" ? ["google", "microsoft", "zoho"] : ["google", "microsoft"] }));

const AREAS = [
  { id: "mail", label: "Mail", description: "Read, organise and draft mail", included: true, groups: GROUPS.filter((g) => !["calendar", "calendar_edit", "invite", "files", "files_edit", "share", "contacts", "contacts_edit", "contacts_delete", "tasks", "tasks_edit", "tasks_delete"].includes(g.id)).map((g) => ({ ...g, description: g.label, hidden: g.id === "accounts" })), tools: TOOLS.filter((t) => !["calendar", "calendar_edit", "invite", "files", "files_edit", "share", "contacts", "contacts_edit", "contacts_delete", "tasks", "tasks_edit", "tasks_delete"].includes(t.group)).map((t) => t.name), providers: ["google", "microsoft", "zoho"] },
  { id: "calendar", label: "Calendar", description: "Read and change calendar events", groups: GROUPS.filter((g) => ["calendar", "calendar_edit", "invite"].includes(g.id)).map((g) => ({ ...g, description: g.id === "invite" ? "events with guests, and replies to invitations" : g.label })), tools: TOOLS.filter((t) => ["calendar", "calendar_edit", "invite"].includes(t.group)).map((t) => t.name), providers: ["google", "microsoft", "zoho"] },
  { id: "files", label: "Files", description: "Find, read and organise files", groups: GROUPS.filter((g) => ["files", "files_edit", "share"].includes(g.id)).map((g) => ({ ...g, description: g.id === "share" ? "Share files and folders with other people" : g.label })), tools: TOOLS.filter((t) => ["files", "files_edit", "share"].includes(t.group)).map((t) => t.name), providers: ["google", "microsoft"] },
  { id: "contacts", label: "Contacts", description: "Search and change contacts", groups: GROUPS.filter((g) => ["contacts", "contacts_edit", "contacts_delete"].includes(g.id)).map((g) => ({ ...g, description: g.label })), tools: TOOLS.filter((t) => ["contacts", "contacts_edit", "contacts_delete"].includes(t.group)).map((t) => t.name), providers: ["google", "microsoft", "zoho"] },
  { id: "tasks", label: "Tasks", description: "List and change tasks", groups: GROUPS.filter((g) => ["tasks", "tasks_edit", "tasks_delete"].includes(g.id)).map((g) => ({ ...g, description: g.label })), tools: TOOLS.filter((t) => ["tasks", "tasks_edit", "tasks_delete"].includes(t.group)).map((t) => t.name), providers: ["google", "microsoft"] },
];

const OWNER = "owner@example.test";
const ALIAS_RE = /^[a-z0-9][a-z0-9._-]{0,31}$/i;

function makeAccount(n, email, alias, status, extra = {}) {
  const groups = { read: true, organise: true, draft: true, send: false, settings: false, calendar: true, calendar_edit: false, invite: false, files: true, files_edit: true, share: false, contacts: true, contacts_edit: true, contacts_delete: false, tasks: true, tasks_edit: true, tasks_delete: false, accounts: true, ...(extra.groups || {}) };
  const services = Object.fromEntries(SERVICES.map((s) => [s.id, !!extra.services?.includes(s.id)]));
  return { sub: `10000000000000000${String(n).padStart(4, "0")}`, email, alias, status, provider: extra.provider || "google", isDefault: !!extra.isDefault, groups, services, areas: [{ id: "mail", state: "on" }, ...["calendar", "files", "contacts", "tasks"].map((id) => ({ id, state: extra.provider === "zoho" && (extra.unsupportedRegion || !["calendar", "contacts"].includes(id)) ? "unavailable" : services[id] ? "on" : "needs_permission" }))], tools: Object.fromEntries(TOOLS.map((t) => [t.name, extra.off?.includes(t.name) ? false : true])) };
}

const MS_SECRET_WARNINGS = {
  expiring: { state: "expiring", text: "The Microsoft app secret expires on 2027-01-20 (in 12 days). Create a new client secret." },
  expired: { state: "expired", text: "The Microsoft app secret expired on 2027-01-20. Create a new client secret." },
};

function fixtures(name) {
  if (name in MS_SECRET_WARNINGS) return [makeAccount(1, "pat@contoso.example.test", "outlook", "ok", { isDefault: true, provider: "microsoft" })];
  if (name === "sheets") {
    const account = makeAccount(1, "tables@example.test", "tables", "ok");
    return [{ ...account, groups: { read: false, sheets: true }, tools: { list_accounts: false, get_workbook: true },
      services: { sheets: true }, areas: [{ id: "sheets", state: "on" }] }];
  }
  if (name === "providers") {
    return ["google", "microsoft", "zoho"].map((provider, i) =>
      makeAccount(i + 1, provider + "@example.test", provider, "ok", { provider, services: ["calendar"] }));
  }
  if (name === "requests") {
    const ready = makeAccount(1, "ready@example.test", "ready", "ok", { isDefault: true, services: ["settings", "calendar", "files", "contacts", "tasks"] });
    ready.services.calendar_invites = true;
    return [
      ready,
      makeAccount(2, "dimmed@example.test", "dimmed", "ok", { services: ["calendar", "files", "contacts", "tasks"], groups: { calendar: false, calendar_edit: false, invite: false } }),
      makeAccount(3, "fresh@example.test", "fresh", "ok"),
      makeAccount(4, "partial@example.test", "partial", "ok", { services: ["calendar"] }),
    ];
  }
  if (name === "three" || name === "chat") {
    return [
      makeAccount(1, "morgan.reyes@example.test", "personal", "ok", { isDefault: true, services: ["settings"] }),
      makeAccount(2, "morgan@studio-harbour.example.test", "studio", "needs_scopes", { groups: { send: true } }),
      makeAccount(3, "m.reyes@northwind.example.test", "work", "reauth_needed", { off: ["trash", "untrash"] }),
    ];
  }
  if (name === "twelve") {
    const longs = [
      ["very.long.first-name.and.surname.of.a.person@a-rather-long-subdomain.department.example.test", "client-acme-international"],
      ["accounts-payable-and-receivable@northwind-logistics-holdings.example.test", "ap-ar"],
      ["morgan@example.test", "me"],
      ["a.b@example.test", "a"],
      ["support+escalations.tier2@helpdesk.harbour-and-marine-services.example.test", "support"],
      ["newsletter.subscriptions.archive@example.test", "news"],
      ["thisisanextremelylongunbrokenlocalpartwithnospacesoranything@example.test", "flaky"],
      ["board@community-sailing-association.example.test", "sailing"],
      ["morgan.reyes.consulting@example.test", "consulting"],
      ["billing@studio-harbour.example.test", "billing"],
      ["hr.confidential@northwind.example.test", "hr"],
      ["old.address@example.test", "stubborn"],
    ];
    return longs.map(([email, alias], i) =>
      makeAccount(i + 1, email, alias, i === 4 ? "reauth_needed" : i === 2 || i === 9 ? "needs_scopes" : "ok", {
        isDefault: i === 2,
        groups: i % 4 === 1 ? { send: true, settings: i === 5 } : {},
      }),
    );
  }
  return [];
}

// Webhooks the accounts page can list: one that works, one that waits, and one with the longest filter an app may set.
const webhooks = () => [
  { id: "sub_00000000000000000000000a", name: "email.received", arguments: { account: "work", from: "bank" }, accountEmail: "m.reyes@northwind.example.test", host: "hooks.example.test", createdAt: "2026-12-01T09:00:00.000Z", refreshBefore: null, active: true, lastDeliveryAt: null, lastError: "http_4xx" },
  { id: "sub_00000000000000000000000b", name: "calendar.changed", arguments: { account: "personal", calendar_id: "team-calendar-with-a-long-identifier@group.calendar.example.test", start: "2026-12-14T00:00:00Z", end: "2026-12-20T00:00:00Z" }, accountEmail: "morgan.reyes@example.test", host: "a-long-receiver-name.notifications.example.test", createdAt: "2026-12-02T09:00:00.000Z", refreshBefore: "2026-12-09T09:00:00.000Z", active: true, lastDeliveryAt: null, lastError: "Paused: Calendar is not enabled on this server." },
  { id: "sub_00000000000000000000000c", name: "email.sent", arguments: { account: "all", from: "W".repeat(200), to: "W".repeat(200), subject_contains: "W".repeat(200) }, accountEmail: null, host: "hooks.example.test", createdAt: "2026-12-03T09:00:00.000Z", refreshBefore: null, active: true, lastDeliveryAt: null, lastError: null },
];

const stores = new Map();
const store = (name) => {
  if (!stores.has(name)) stores.set(name, { accounts: fixtures(name), webhooks: name === "three" ? webhooks() : [], added: 0, checks: new Map(), msClientId: name === "three" || name in MS_SECRET_WARNINGS ? STUB_MS_CLIENT_ID : "", msSecretWarning: MS_SECRET_WARNINGS[name], zohoClientId: name === "three" ? STUB_ZOHO_CLIENT_ID : "" });
  return stores.get(name);
};

const cookies = (req) => Object.fromEntries((req.headers.cookie || "").split(/;\s*/).filter(Boolean).map((p) => [p.slice(0, p.indexOf("=")), p.slice(p.indexOf("=") + 1)]));
const scenarioOf = (req) => {
  const c = cookies(req).scenario;
  return SCENARIOS.includes(c) ? c : DEFAULT_SCENARIO;
};
const signedIn = (name) => !["signedout", "missing", "setup", "setupshort"].includes(name);

function send(res, status, body, headers = {}) {
  res.writeHead(status, { "cache-control": "no-store", "content-security-policy": CSP, "x-content-type-options": "nosniff", "referrer-policy": "no-referrer", "x-frame-options": "DENY", ...headers });
  res.end(body);
}
const json = (res, data, status = 200) => send(res, status, JSON.stringify(data), { "content-type": "application/json" });
const redirect = (res, location, extra = {}) => send(res, 302, "", { location, ...extra });
const setScenario = (name) => ({ "set-cookie": `scenario=${name}; Path=/; SameSite=Lax` });

const esc = (s) => s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
const page = (title, body, status = 200, csp = CSP) =>
  [status, `<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>${esc(title)}</title><link rel="stylesheet" href="/style.css">${csp === CSP ? '<script src="/prefs.js"></script>' : ""}<main class="narrow"><h1>${esc(title)}</h1>${body}</main></html>`, { "content-type": "text/html; charset=utf-8", "content-security-policy": csp }];

const SAMPLES = {
  consent: () =>
    page(
      "Allow access",
      `<p><strong>Example Assistant</strong> wants access to Postie.</p>
<p><strong>Currently installed</strong> Mail, Calendar, Files, Contacts, Tasks, Docs, Sheets, Slides, Chat</p>
<p>Approval applies to all connector addresses on this server. The app can read and change data across linked accounts as allowed by their permissions and switches, including access you enable later.</p>
<p>The app can also subscribe to notifications by webhook for permitted accounts.</p>
<p>Published by <strong>assistant.example.test</strong>. Access will be sent to <strong>assistant.example.test</strong>.</p>
<p>Next you will sign in with Google to prove you are the owner. Nothing is shared with the app until you do.</p>
<form method="post"><input type="hidden" name="handle" value="stub">
<button name="decision" value="approve">Allow</button> <button name="decision" value="deny" class="secondary">Deny</button></form>`,
      200,
      CONSENT_CSP,
    ),
  forbidden: () => page("Not allowed", "<p>This Google account is not an owner of this server.</p>", 403),
  error: () => page("Cannot continue", "<p>This app could not be verified.</p>", 400),
};

async function readBody(req) {
  const chunks = [];
  for await (const c of req) chunks.push(c);
  try { return JSON.parse(Buffer.concat(chunks).toString() || "{}"); } catch { return {}; }
}

// Mirrors POST /api/setup in src/api.ts and src/hub.ts: code first, then the fields.
function setupAnswer(body) {
  const str = (v) => (typeof v === "string" ? v : "");
  const code = str(body.code);
  if (code === STUB_TOO_MANY) return [429, { error: "too_many_attempts" }];
  if (code === STUB_SIGN_IN) return [401, { error: "sign_in_required" }];
  if (code !== STUB_SETUP_CODE) return [403, { error: "bad_code" }];
  const owners = str(body.ownerEmail).split(",").map((e) => e.trim()).filter(Boolean);
  if (!owners.length || owners.some((e) => !/^[a-z0-9._+'-]+@[a-z0-9.-]+\.[a-z]{2,}$/i.test(e))) return [400, { error: "bad_owner_email" }];
  if (!/^[0-9]+-[a-z0-9]+\.apps\.googleusercontent\.com$/.test(str(body.clientId).trim())) return [400, { error: "bad_client_id" }];
  if (!/^[\x21-\x7e]{10,200}$/.test(str(body.clientSecret).trim())) return [400, { error: "bad_client_secret" }];
  return [200, { ok: true }];
}

async function api(req, res, url, name) {
  const path = url.pathname;
  if (path === "/api/setup" && req.method === "GET") {
    const origin = `http://${req.headers.host}`;
    const base = { redirectUris: [`${origin}/login/callback`, `${origin}/google/callback`], mcpUrl: `${origin}/mcp` };
    if (name === "setup" || name === "setupshort") {
      const ready = name === "setup" && store(name).saved;
      return json(res, {
        ...base,
        missing: ready ? [] : ["OWNER_EMAILS", "TOKEN_KEY", "GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET"],
        setup: ready ? "ready" : name === "setup" ? "open" : "off",
        ...(name === "setupshort" ? { setupCodeTooShort: true } : {}),
        origin,
        homeUrl: origin,
        privacyUrl: `${origin}/privacy`,
        authorizedDomain: "127.0.0.1",
        scopes: { required: SETUP_REQUIRED_SCOPES, optional: SETUP_OPTIONAL_SCOPES },
      });
    }
    const missing = name === "missing" ? ["GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET", "TOKEN_KEY"] : [];
    return json(res, { ...base, missing, setup: missing.length ? "off" : "ready" });
  }
  if (path === "/api/setup" && req.method === "POST") {
    const body = await readBody(req);
    requests.push({ method: "POST", path, body });
    if (name !== "setup") return json(res, { error: "setup_unavailable" }, 404);
    const [status, answer] = setupAnswer(body);
    if (status === 200) store(name).saved = true;
    return json(res, answer, status);
  }
  if (!signedIn(name)) return json(res, { error: "sign_in_required" }, 401);
  const st = store(name);
  if (path === "/api/state" && req.method === "GET") {
    if (name === "error") return json(res, { error: "boom" }, 500);
    const microsoft = { configured: !!st.msClientId, fromEnv: false, clientId: st.msClientId, secretWarning: st.msSecretWarning, redirectUri: `http://${req.headers.host}/microsoft/callback`, scopes: MS_SCOPES };
    const areas = AREAS.map((area) => ({ ...area, enabled: area.id === "mail", toolCount: area.id === "mail" ? 18 : 1, estimatedTokens: area.id === "mail" ? 3400 : 75, mcpUrl: `http://${req.headers.host}/mcp/${area.id}` }));
    const zoho = { configured: !!st.zohoClientId, fromEnv: false, clientId: st.zohoClientId, redirectUri: `http://${req.headers.host}/zoho/callback`, scopes: ZOHO_SCOPES };
    if (name === "sheets") {
      const providers = ["google", "microsoft", "zoho"];
      const sheets = { id: "sheets", label: "Sheets", description: "Read and export workbooks", defaultOn: true };
      const area = { id: "sheets", label: "Sheets", description: "Read and edit spreadsheets", groups: [sheets],
        tools: ["get_workbook"], providers, enabled: true, toolCount: 2, mcpUrl: `http://${req.headers.host}/mcp/sheets` };
      const lookup = { name: "list_accounts", group: "read", description: "List accounts with lookup enabled", providers };
      const workbook = { name: "get_workbook", group: "sheets", description: "Get workbook details", providers };
      return json(res, { owner: OWNER, version: "9.8.7", mcpUrl: `http://${req.headers.host}/mcp`, microsoft, zoho, accounts: st.accounts,
        areas: [area], services: [{ id: "sheets", label: "Sheets", description: area.description, providers, areaId: "sheets" }],
        groups: [GROUPS.find(g => g.id === "read"), sheets], tools: [lookup, workbook] });
    }
    if (name === "providers") {
      const services = [...SERVICES, { id: "calendar_zoho_create", areaId: "calendar", label: "Zoho event creation", description: "Create Zoho calendar events", providers: ["zoho"] }];
      return json(res, { owner: OWNER, version: "9.8.7", mcpUrl: `http://${req.headers.host}/mcp`, microsoft, zoho, services, accounts: st.accounts, areas, groups: GROUPS, tools: TOOLS });
    }
    if (name === "requests") {
      const services = [...SERVICES, { id: "calendar_invites", areaId: "calendar", label: "Calendar invites", description: "Reply to invitations", providers: ["google", "microsoft"] }];
      return json(res, { owner: OWNER, version: "9.8.7", mcpUrl: `http://${req.headers.host}/mcp`, microsoft, zoho, services, accounts: st.accounts, areas, groups: GROUPS, tools: TOOLS });
    }
    if (name === "chat") {
      const groups = [{ id: "chat_send", label: "Chat send", description: "Send a message", defaultOn: false }];
      const tool = { name: "send_chat_message", group: "chat_send", description: "Send", providers: ["google", "microsoft"] };
      areas.push({ id: "chat", label: "Chat", groups, tools: [tool.name], providers: tool.providers });
      const accounts = st.accounts.map((a, index) => ({ ...a, groups: { ...a.groups, chat_send: true },
        areas: [...a.areas, { id: "chat", state: index === 0 ? "unavailable" : "on" }] }));
      return json(res, { owner: OWNER, version: "9.8.7", mcpUrl: `http://${req.headers.host}/mcp`, microsoft, zoho, services: SERVICES, accounts, areas, groups: [...GROUPS, ...groups], tools: [...TOOLS, tool] });
    }
    return json(res, { owner: OWNER, version: "9.8.7", mcpUrl: `http://${req.headers.host}/mcp`, microsoft, zoho, services: SERVICES, accounts: st.accounts, webhooks: st.webhooks, areas, groups: GROUPS, tools: TOOLS });
  }
  if (path === "/api/microsoft" && req.method === "POST") {
    const body = await readBody(req);
    requests.push({ method: "POST", path, body: { clientId: body.clientId, secretExpires: body.secretExpires } });
    if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(String(body.clientId || "").trim())) return json(res, { error: "bad_client_id" }, 400);
    if (String(body.clientSecret || "").trim().length < 10) return json(res, { error: "bad_client_secret" }, 400);
    if (body.secretExpires && Date.parse(body.secretExpires) < Date.now()) return json(res, { error: "bad_secret_expires" }, 400);
    st.msClientId = String(body.clientId).trim();
    st.msSecretWarning = undefined;
    return json(res, { ok: true });
  }
  if (path === "/api/zoho" && req.method === "POST") {
    const body = await readBody(req);
    requests.push({ method: "POST", path, body: { clientId: body.clientId } });
    if (!/^1000\.[A-Z0-9]{20,}$/i.test(String(body.clientId || "").trim())) return json(res, { error: "bad_client_id" }, 400);
    if (String(body.clientSecret || "").trim().length < 10) return json(res, { error: "bad_client_secret" }, 400);
    st.zohoClientId = String(body.clientId).trim();
    return json(res, { ok: true });
  }
  const webhook = /^\/api\/webhooks\/([^/]+)$/.exec(path);
  if (webhook && req.method === "DELETE") {
    requests.push({ method: "DELETE", path });
    const left = st.webhooks.filter((w) => w.id !== webhook[1]);
    if (left.length === st.webhooks.length) return json(res, { error: "not_found" }, 404);
    st.webhooks = left;
    return json(res, { ok: true });
  }
  const m = /^\/api\/accounts\/([^/]+)(?:\/(alias|default|switch|check|photo))?$/.exec(path);
  if (!m) return json(res, { error: "not_found" }, 404);
  const sub = decodeURIComponent(m[1]);
  const a = st.accounts.find((x) => x.sub === sub);
  if (!a) return json(res, { error: "not_found" }, 404);
  // Mirrors GET /api/accounts/:sub/photo: the first account has a picture, the rest answer 204 (none).
  if (req.method === "GET" && m[2] === "photo") {
    if (st.accounts.indexOf(a) !== 0) return send(res, 204, "");
    const svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 96 96"><rect width="96" height="96" fill="#7c3aed"/><circle cx="48" cy="38" r="18" fill="#ede9fe"/><rect x="18" y="62" width="60" height="40" rx="20" fill="#ede9fe"/></svg>';
    return send(res, 200, svg, { "content-type": "image/svg+xml" });
  }
  let body = {};
  if (req.method === "POST") {
    const chunks = [];
    for await (const c of req) chunks.push(c);
    try { body = JSON.parse(Buffer.concat(chunks).toString() || "{}"); } catch { body = {}; }
  }
  const action = m[2];
  requests.push({ method: req.method, path, alias: a.alias, body });
  if (req.method === "DELETE" && !action) {
    st.accounts = st.accounts.filter((x) => x !== a);
    if (a.isDefault && st.accounts[0]) st.accounts[0].isDefault = true;
    return json(res, { revoked: a.provider !== "microsoft" && a.alias !== "stubborn" });
  }
  if (action === "alias") {
    const v = String(body.alias ?? "");
    if (!ALIAS_RE.test(v) || ["all", "default"].includes(v.toLowerCase())) return json(res, { error: "Alias must be 1-32 letters, digits, dots, dashes or underscores, and not 'all' or 'default'" }, 400);
    if (st.accounts.some((x) => x !== a && x.alias.toLowerCase() === v.toLowerCase())) return json(res, { error: "That short name is already used" }, 400);
    a.alias = v;
    return json(res, a);
  }
  if (action === "default") {
    for (const x of st.accounts) x.isDefault = x === a;
    return json(res, { ok: true });
  }
  if (action === "switch") {
    if (typeof body.group === "string" && body.group in a.groups) a.groups[body.group] = body.on === true;
    else if (typeof body.tool === "string" && body.tool in a.tools) a.tools[body.tool] = body.on === true;
    else return json(res, { error: "Unknown switch" }, 400);
    return json(res, a);
  }
  if (action === "check") {
    if (a.provider === "microsoft" && st.msSecretWarning?.state === "expired") return json(res, { status: a.status, error: "Microsoft refused the app secret (invalid_client)." });
    if (a.alias === "flaky") return json(res, { status: a.status, error: "Could not reach Google" });
    if (a.status === "reauth_needed" && st.accounts.length === 12 && a.email.startsWith("support")) a.status = "ok";
    return json(res, { status: a.status });
  }
  return json(res, { error: "not_found" }, 404);
}

async function serveFile(res, rel, extra = {}) {
  const file = normalize(join(root, rel === "/" ? "index.html" : rel));
  if (!file.startsWith(root)) return send(res, 403, "Forbidden");
  try {
    const data = await readFile(file);
    send(res, 200, data, { "content-type": TYPES[extname(file)] || "application/octet-stream", ...extra });
  } catch {
    send(res, 404, "Not found");
  }
}

const server = createServer(async (req, res) => {
  const url = new URL(req.url, `http://${req.headers.host}`);
  let name = scenarioOf(req);
  const q = url.searchParams.get("scenario");
  if (q && SCENARIOS.includes(q)) name = q;
  let path = url.pathname;
  const prefix = /^\/s\/([a-z]+)(\/.*)?$/.exec(path);
  if (prefix && SCENARIOS.includes(prefix[1])) {
    name = prefix[1];
    path = prefix[2] || "/";
  }
  const fresh = q || prefix ? setScenario(name) : {};
  try {
    if (path === "/__reset") {
      stores.clear();
      return redirect(res, "/", setScenario(DEFAULT_SCENARIO));
    }
    if (path.startsWith("/api/")) return await api(req, res, url, name);
    const sample = /^\/page\/([a-z]+)$/.exec(path);
    if (sample && SAMPLES[sample[1]]) {
      const [status, html, headers] = SAMPLES[sample[1]]();
      return send(res, status, html, headers);
    }
    if (path === "/login") return redirect(res, "/", setScenario("three"));
    if (path === "/logout" && req.method === "POST") return redirect(res, "/", setScenario("signedout"));
    if (path === "/google/start" || path === "/microsoft/start" || path === "/zoho/start") {
      const microsoft = path === "/microsoft/start";
      const zoho = path === "/zoho/start";
      const st = store(name);
      if (url.searchParams.get("fail")) return redirect(res, "/?link_error=access_denied");
      if (microsoft && !st.msClientId) return redirect(res, "/?link_error=microsoft_not_set_up");
      if (zoho && !st.zohoClientId) return redirect(res, "/?link_error=zoho_not_set_up");
      const asked = (url.searchParams.get("services") || "").split(",").filter(Boolean);
      if (url.searchParams.get("settings") === "1") asked.push("settings");
      const services = SERVICES.filter((s) => s.providers.includes(zoho ? "zoho" : microsoft ? "microsoft" : "google") && asked.includes(s.id)).map((s) => s.id);
      const account = url.searchParams.get("account");
      starts.push({ path, services, account });
      if (account) {
        const target = st.accounts.find((x) => x.sub === account);
        if (!target) return redirect(res, "/?link_error=account_not_found");
        if (url.searchParams.get("wrong")) return redirect(res, "/?link_error=wrong_account");
        for (const id of services) {
          target.services[id] = true;
          const area = target.areas.find((entry) => entry.id === id);
          if (area && area.state !== "unavailable") area.state = "on";
        }
        return redirect(res, `/?linked=${target.alias}`);
      }
      st.added += 1;
      const alias = microsoft ? `outlook-${st.added}` : zoho ? `zoho-${st.added}` : `added-${st.added}`;
      const email = microsoft ? `${alias}@contoso.example.test` : zoho ? `${alias}@zoho.example.test` : `${alias}@example.test`;
      st.accounts.push(makeAccount(900 + st.added, email, alias, "ok", { ...(microsoft ? { provider: "microsoft" } : zoho ? { provider: "zoho", unsupportedRegion: url.searchParams.get("region") === "unsupported" } : {}), services }));
      return redirect(res, `/?linked=${alias}`);
    }
    if (req.method !== "GET" && req.method !== "HEAD") return send(res, 404, "Not found");
    return await serveFile(res, path, fresh);
  } catch (e) {
    send(res, 500, String(e && e.message));
  }
});

// Port 0 picks a free port. Resolves with the port actually bound.
export function start(port = 0) {
  return new Promise((resolve, reject) => {
    server.once("error", reject);
    server.listen(port, "127.0.0.1", () => resolve(server.address().port));
  });
}

export const stop = () => new Promise((resolve) => server.close(resolve));

if (process.argv[1] && fileURLToPath(import.meta.url) === process.argv[1]) {
  const port = await start(Number(process.argv[2]) || 8799);
  console.log(`stub server on http://127.0.0.1:${port}/  scenarios: ${SCENARIOS.join(", ")}`);
}
