// The account page. It loads /api/setup and /api/state, then draws one view: first-run setup, signed out, setup code too short, or the signed-in board.
// It runs under a strict Content Security Policy (script and style from this origin only), so no inline script or style and no eval.
// Markup is built with el() and text nodes, never innerHTML, so account data cannot inject HTML.
// The page only shows state and sends requests. The server decides what is allowed.
"use strict";

// ---- Page elements and state kept between redraws ----
const $ = (id) => document.getElementById(id);
const app = $("app");
const who = $("who");
const notice = $("notice");
const titleEl = $("title");
const tally = $("tally");
const sr = $("sr");
const main = $("main");

const open = new Set(); // accounts whose tool list is expanded
const openAreas = new Set();
const selectedAreas = new Map();
let showAllSwitches = false;
try { showAllSwitches = sessionStorage.getItem("postie-show-all") === "true"; } catch {}
const openPerms = new Set(); // accounts whose permissions panel is expanded
const drafts = new Map(); // unsaved short names
const checks = new Map(); // last live check per account
const rowMsgs = new Map(); // inline message per account
// Counts loads, so a slow older response cannot overwrite a newer one.
let seq = 0;
// True once a view has been drawn. After that a failed load shows a notice instead of replacing the page.
let rendered = false;
// The add-account wizard: null when closed, else { step, provider, setupIndex, picked }. Kept in memory only, so a reload starts clean.
let wizard = null;
// The last signed-in data, so the wizard can move between steps without a request.
let lastView = null;

// ---- Wording ----
const STATUS_TEXT = { ok: "Working", needs_scopes: "Needs permissions", reauth_needed: "Sign in again", unreadable: "Cannot be read" };

// Keep in step with the prompts in src/mcp.ts.
const COMMANDS = [
  ["accounts", "List linked accounts and the link to this page"],
  ["inbox", "Unread mail across every account"],
  ["find", "Search every account at once"],
  ["add-account", "Get the link to add another account"],
];

// ---- DOM helpers ----
// el(tag, props, ...kids): props starting with `on` become listeners, `class` sets className, true sets an empty attribute, false and null are skipped.
// Kids are flattened; strings become text nodes, and false, null and empty strings are dropped.
function el(tag, props, ...kids) {
  const node = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (k === "class") node.className = v;
    else if (k.startsWith("on")) node.addEventListener(k.slice(2), v);
    else if (k === "value" || k === "checked") node[k] = v;
    else if (v === true) node.setAttribute(k, "");
    else if (v !== false && v != null) node.setAttribute(k, v);
  }
  for (const kid of kids.flat(Infinity)) {
    if (kid === false || kid == null || kid === "") continue;
    node.append(kid instanceof Node ? kid : document.createTextNode(String(kid)));
  }
  return node;
}

const PROVIDER_NAMES = { google: "Google", microsoft: "Microsoft", zoho: "Zoho" };
const providerName = (p) => PROVIDER_NAMES[p] || "Google";
const vh = (text) => el("span", { class: "vh" }, text);
const brand = (name) => el("img", { class: "brand-icon", src: `/icons/${name}.svg`, alt: "", width: 16, height: 16 });

// Simple stroke glyphs on a 24 by 24 grid, one per known area. Any other area id gets the generic one.
const SVG_NS = "http://www.w3.org/2000/svg";
const AREA_ICONS = {
  mail: "M5 5h14a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2z M3 7l9 6 9-6",
  calendar: "M5 5h14a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2z M3 10h18 M8 3v4 M16 3v4",
  files: "M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z",
  contacts: "M12 4a4 4 0 1 0 0 8 4 4 0 0 0 0-8z M4 20c0-4 3.6-6 8-6s8 2 8 6",
  tasks: "M5 4h14a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1z M8 12l3 3 5-6",
  docs: "M6 3h8l4 4v14H6z M14 3v4h4 M9 12h6 M9 16h6",
  sheets: "M4 4h16v16H4z M4 10h16 M4 15h16 M10 4v16",
  slides: "M3 4h18v12H3z M12 16v4 M8 20h8",
  chat: "M4 5h16v11h-9l-4 4v-4H4z",
  generic: "M12 3l8 4.5v9L12 21l-8-4.5v-9z M12 12l8-4.5 M12 12v9 M12 12L4 7.5",
};
function areaIcon(id) {
  const svg = document.createElementNS(SVG_NS, "svg");
  const attrs = { class: "area-icon", viewBox: "0 0 24 24", width: "16", height: "16", fill: "none", stroke: "currentColor", "stroke-width": "1.75", "stroke-linecap": "round", "stroke-linejoin": "round", "aria-hidden": "true", focusable: "false" };
  for (const [k, v] of Object.entries(attrs)) svg.setAttribute(k, v);
  const path = document.createElementNS(SVG_NS, "path");
  path.setAttribute("d", AREA_ICONS[Object.hasOwn(AREA_ICONS, id) ? id : "generic"]);
  svg.append(path);
  return svg;
}

// Text nodes and <wbr> only: lets long addresses wrap at separators before falling back to mid-word.
const breakable = (text) => String(text).split(/([@.\-+_])/).flatMap((p) => (/^[@.\-+_]$/.test(p) ? [p, document.createElement("wbr")] : [p]));
const acct = (sub, tail) => `/api/accounts/${encodeURIComponent(sub)}${tail || ""}`;

// ---- Notices and screen reader announcements ----
function announce(text) {
  sr.textContent = "";
  setTimeout(() => (sr.textContent = text), 40);
}

// The page notice below the title. kind is "error", "warn" or empty. An empty `content` hides it.
function say(content, kind) {
  notice.hidden = !content;
  notice.className = `notice${kind ? ` ${kind}` : ""}`;
  if (!content) return void notice.replaceChildren();
  const dismiss = el("button", { class: "quiet", type: "button", onclick: () => say("") }, "Dismiss");
  notice.replaceChildren(el("span", { class: "msg" }, content), dismiss);
  if (kind) notice.scrollIntoView({ block: "nearest" });
}

// ---- Requests to the server ----
// JSON in, JSON out. Throws Error with the server's error code, or "Request failed". A 401 reloads the page state, which draws the signed-out view, then throws "Signed out" for callers to ignore.
async function call(method, path, body) {
  const res = await fetch(path, {
    method,
    headers: body ? { "content-type": "application/json" } : {},
    body: body ? JSON.stringify(body) : undefined,
  });
  const data = await res.json().catch(() => ({}));
  if (res.status === 401) {
    await load().catch(() => {});
    throw new Error("Signed out");
  }
  if (!res.ok) throw new Error(data.error || "Request failed");
  return data;
}

// ---- Inline messages on an account row ----
// An action error wins over the last live check. `sub` is the account's id.
function rowMessage(sub) {
  const m = rowMsgs.get(sub);
  if (m) return m;
  const c = checks.get(sub);
  if (!c) return null;
  if (c.error) return { text: c.error, kind: "bad" };
  const mins = Math.floor((Date.now() - c.at) / 60000);
  const ago = mins < 1 ? "just now" : mins === 1 ? "1 minute ago" : `${mins} minutes ago`;
  return { text: `${STATUS_TEXT[c.status] || c.status}, checked ${ago}`, kind: c.status === "ok" ? "good" : "" };
}

function fillMsg(node, sub) {
  const m = rowMessage(sub);
  node.textContent = m ? m.text : "";
  node.className = `row-msg${m && m.kind ? ` ${m.kind}` : ""}`;
}

function updateRowMsg(sub) {
  for (const n of app.querySelectorAll("[data-msg]")) if (n.getAttribute("data-msg") === sub) fillMsg(n, sub);
}

// Runs a change, then redraws from the server. A failure with an account shows on that row, without one as a page notice.
// opts.keep: leave the page as it is on failure (used for the short name, where the draft must survive)
async function act(fn, sub, opts) {
  say("");
  if (sub) rowMsgs.delete(sub);
  try {
    await fn();
    await load();
  } catch (e) {
    if (e.message === "Signed out") return;
    if (!sub) return say(e.message, "error");
    rowMsgs.set(sub, { text: e.message, kind: "bad" });
    if (opts && opts.keep) updateRowMsg(sub);
    else await load().catch(() => {});
  }
}

// ---- Keeping focus across redraws ----
// A redraw replaces every node, so the focused control is noted by its data-fk key (and caret) and found again afterwards.
function focusKey() {
  const a = document.activeElement;
  if (!a || !app.contains(a)) return null;
  const key = a.getAttribute("data-fk");
  return key ? { key, start: a.selectionStart, end: a.selectionEnd } : null;
}

function restoreFocus(saved) {
  if (!saved) return;
  for (const n of app.querySelectorAll("[data-fk]")) {
    if (n.getAttribute("data-fk") !== saved.key) continue;
    n.focus({ preventScroll: true });
    if (saved.start != null && n.setSelectionRange) n.setSelectionRange(saved.start, saved.end);
    return;
  }
}

// ---- Loading state and choosing a view ----
// A 401 is passed through, because load() reads it as signed out. Any other failure throws.
async function getJson(path) {
  const res = await fetch(path);
  if (!res.ok && res.status !== 401) throw new Error(`Could not load ${path.replace("/api/", "")} (${res.status})`);
  return res;
}

async function load() {
  const mine = ++seq;
  const saved = focusKey();
  const [setupRes, stateRes] = await Promise.all([getJson("/api/setup"), getJson("/api/state")]);
  const setup = await setupRes.json();
  const state = stateRes.status === 401 ? null : await stateRes.json();
  if (mine !== seq) return;
  // Signed in shows the board. Otherwise: first-run form while the server is open for setup, a notice if the setup code is too short, else the sign-in page.
  if (state) renderSignedIn(setup, state);
  else if (setup.setup === "open") renderSetup(setup);
  else if (setup.setupCodeTooShort) renderSetupCodeTooShort();
  else renderSignedOut(setup);
  rendered = true;
  restoreFocus(saved);
}

function showLoadError(e) {
  if (rendered) return say(e.message, "error");
  who.replaceChildren();
  tally.textContent = "";
  app.replaceChildren(
    el(
      "div",
      { class: "errorblock", role: "alert" },
      el("h2", {}, "Could not load this page"),
      el("p", {}, e.message || "The server did not answer."),
      el("button", { class: "secondary", type: "button", onclick: () => load().catch(showLoadError) }, "Try again"),
    ),
  );
}

// ---- Setup guidance: copy fields and checklists ----
// A read-only value with a Copy button. If the clipboard is refused it selects the text so it can be copied by hand.
function copyField(text, label, connector = false) {
  const btn = el("button", { class: "secondary small", type: "button", "aria-label": `Copy ${label.toLowerCase()}` }, "Copy");
  const cut = connector ? text.indexOf("/mcp") : -1;
  const code = el("code", {}, cut < 0 ? text : [text.slice(0, cut), el("wbr", {}), text.slice(cut)]);
  const status = el("span", { class: "vh", role: "status" });
  let timer;
  btn.addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText(text);
      btn.textContent = "Copied";
      status.textContent = `${label} copied`;
    } catch {
      getSelection().selectAllChildren(code);
      btn.textContent = "Select and copy";
    }
    clearTimeout(timer);
    timer = setTimeout(() => {
      btn.textContent = "Copy";
      status.textContent = "";
    }, 1800);
  });
  return el("div", { class: "field" }, el("p", { class: connector ? "vh" : "field-label" }, label), el("div", { class: "copy" }, code, btn, status));
}

function setupChecklist(setup, hasAccounts, withHeading = true) {
  const steps = [];
  if (setup.missing.length) {
    steps.push(
      el("li", {}, el("div", {}, "Set these secrets on the server, then reload:", el("div", { class: "secrets" }, setup.missing.map((m) => el("code", {}, m))))),
    );
  }
  steps.push(
    el("li", {}, el("div", {}, "In your Google Cloud project, create a Web application OAuth client with these redirect URIs:", setup.redirectUris.map((u) => copyField(u, "Redirect URI")))),
    el("li", {}, el("div", {}, "Set the consent screen to External and publish it (In production), so sign-ins do not expire after 7 days.")),
    el("li", {}, el("div", {}, "Add this connector address in your client.", copyField(setup.mcpUrl, "Connector address"))),
  );
  if (!hasAccounts) steps.push(el("li", {}, el("div", {}, "Choose Add an account to link your first mailbox.")));
  const list = el("ol", { class: "steps" }, steps);
  if (!withHeading) return el("section", { class: "checklist", "aria-label": "Setup steps" }, list);
  return el("section", { class: "checklist", "aria-labelledby": "setup-h" }, el("h2", { id: "setup-h" }, "Finish setting up"), list);
}

// ---- Provider apps: Microsoft and Zoho ----
// Each provider needs an app the owner registers once. Both save through the same form shape: POST <endpoint> { clientId, clientSecret }.
// Error codes from the endpoint are mapped to [field, text]. A null field means a message for the whole form.
const MS_APP = {
  prefix: "ms",
  name: "Microsoft",
  endpoint: "/api/microsoft",
  errors: {
    bad_client_id: ["clientId", "This does not look like an application (client) ID. Copy it again from the app's Overview page."],
    bad_client_secret: ["clientSecret", "This does not look like a client secret. Copy the Value column, not the Secret ID."],
    bad_secret_expires: ["secretExpires", "Enter a full date that is today or later, or leave this empty."],
    set_in_env: [null, "The Microsoft app is set by server secrets, so it cannot be changed here."],
  },
  fields: [
    { name: "clientId", label: "Application (client) ID", hint: "On the app's Overview page.", type: "text" },
    { name: "clientSecret", label: "Client secret value", hint: "The Value column, shown once when you create the secret.", type: "password" },
    { name: "secretExpires", label: "Secret expiry date (optional)", hint: "The Expires column next to the Value. Postie warns you from 30 days before.", type: "date", optional: true },
  ],
};
const ZOHO_APP = {
  prefix: "zoho",
  name: "Zoho",
  endpoint: "/api/zoho",
  errors: {
    bad_client_id: ["clientId", "This does not look like a Zoho client ID. Copy it again from the Client Secret tab of the client."],
    bad_client_secret: ["clientSecret", "This does not look like a client secret. Copy it again from the Client Secret tab of the client."],
    set_in_env: [null, "The Zoho client is set by server secrets, so it cannot be changed here."],
  },
  fields: [
    { name: "clientId", label: "Client ID", hint: "On the Client Secret tab of the client.", type: "text" },
    { name: "clientSecret", label: "Client secret", hint: "On the same tab. Keep it private.", type: "password" },
  ],
};

// onSaved, when given, runs after a good save in place of the page reload and notice (the wizard moves on instead).
function clientForm(app, replacing, onSaved) {
  const fields = app.fields;
  const inputs = {};
  const errors = {};
  const rows = fields.map((f) => {
    const id = `${app.prefix}-${f.name}`;
    const input = el("input", { id, name: f.name, type: f.type, autocomplete: "off", spellcheck: "false", autocapitalize: "off", required: !f.optional, "aria-describedby": `${id}-hint ${id}-error` });
    const error = el("p", { class: "field-error", id: `${id}-error`, hidden: true });
    inputs[f.name] = input;
    errors[f.name] = error;
    input.addEventListener("input", () => {
      input.removeAttribute("aria-invalid");
      error.hidden = true;
    });
    return el("div", { class: "form-field" }, el("label", { for: id }, f.label), el("p", { class: "hint", id: `${id}-hint` }, f.hint), input, error);
  });
  const formError = el("p", { class: "form-error", hidden: true });
  const submit = el("button", { type: "submit" }, replacing ? "Save new details" : "Save");
  const form = el("form", { class: "setup-form", novalidate: true, "aria-label": `${app.name} app details` }, rows, formError, el("div", {}, submit));
  form.addEventListener("submit", async (e) => {
    e.preventDefault();
    formError.hidden = true;
    for (const name of Object.keys(inputs)) {
      inputs[name].removeAttribute("aria-invalid");
      errors[name].hidden = true;
    }
    const body = Object.fromEntries(fields.map((f) => [f.name, inputs[f.name].value]));
    const empty = fields.filter((f) => !f.optional && !body[f.name].trim());
    if (empty.length) {
      for (const f of empty) {
        inputs[f.name].setAttribute("aria-invalid", "true");
        errors[f.name].textContent = "Fill in this field.";
        errors[f.name].hidden = false;
      }
      inputs[empty[0].name].focus();
      return announce("Fill in every field.");
    }
    submit.disabled = true;
    try {
      // A half typed date reads as empty and would be saved as no date.
      if (inputs.secretExpires?.validity.badInput) throw new Error("bad_secret_expires");
      await call("POST", app.endpoint, body);
      // A failed check may have been about the old details.
      checks.clear();
      if (onSaved) return await onSaved();
      await load();
      say(`${app.name} app saved. You can now add ${app.name} accounts.`);
    } catch (err) {
      if (err.message === "Signed out") return;
      const [field, text] = app.errors[err.message] || [null, "Could not save. Reload the page and try again."];
      if (field) {
        inputs[field].setAttribute("aria-invalid", "true");
        errors[field].textContent = text;
        errors[field].hidden = false;
        inputs[field].focus();
      } else {
        formError.textContent = text;
        formError.hidden = false;
      }
      announce(text);
    } finally {
      submit.disabled = false;
    }
  });
  return form;
}

// Each step is [title, ...content]. The wizard shows one at a time; the Provider apps card lists them all.
function microsoftStepDefs(ms) {
  return [
    [
      "Sign in to the Microsoft Entra admin center, open Entra ID, then App registrations, and choose New registration.",
      copyField("https://entra.microsoft.com", "Entra admin center"),
      stepNote("You need a Microsoft Entra tenant. Any work account has one, and a free Azure account creates one for a personal Microsoft account."),
    ],
    [
      "Enter any plain name. Under Supported account types choose Accounts in any organizational directory and personal Microsoft accounts. Under Redirect URI pick Web and paste this address, then Register.",
      copyField(ms.redirectUri, "Redirect URI"),
    ],
    ["On the app's Overview page, find the Application (client) ID. You will paste it at the end."],
    [
      "Open Certificates and secrets, choose New client secret, and copy its Value. You will paste it at the end.",
      stepNote("Microsoft shows the value only once, and secrets expire (24 months at most). Note the Expires date too, so that Postie can warn you from 30 days before. Then come back to Provider apps with a new one."),
    ],
    [
      "Open API permissions, choose Add a permission, Microsoft Graph, Delegated permissions, and add these.",
      copyField(ms.scopes.required.join(" "), "Permissions"),
      ...ms.scopes.optional.map((scope) => copyField(scope, "Optional permission for services")),
      stepNote("Personal accounts need no admin approval. A work organisation may require its administrator to approve the app first."),
    ],
  ];
}

// state.zoho.scopes may be a list or { required, optional }.
const zohoScopes = (z) => (Array.isArray(z.scopes) ? z.scopes : z.scopes?.required || []);

function zohoStepDefs(z) {
  return [
    [
      "Sign in to the Zoho API Console with the Zoho account that will own the app, and choose Add Client.",
      copyField("https://api-console.zoho.com", "API Console"),
      stepNote("Zoho keeps each region separate. If your mail is in another region, use that region's console instead, for example api-console.zoho.eu or api-console.zoho.com.au."),
    ],
    ["Choose Server-based Applications, then enter any plain client name, for example Postie."],
    [
      "Paste this address as the Homepage URL, and this one as the Authorized Redirect URI, then create the client.",
      copyField(location.origin, "Homepage URL"),
      copyField(z.redirectUri, "Authorized Redirect URI"),
    ],
    ["Open the client's Client Secret tab. Its Client ID and Client secret are pasted at the end."],
    [
      "Open the client's Settings tab and tick Use the same OAuth credentials for all data centers. Turn on the US data centre (zoho.com) and any region where your mailboxes live.",
      stepNote("Sign-in always starts at zoho.com, which then sends you to your own region."),
    ],
    ["This server asks for these permissions when you add an account. There is nothing to enter for them in Zoho.", copyField(zohoScopes(z).join(" "), "Permissions")],
  ];
}

const stepList = (defs) => el("ol", { class: "steps" }, defs.map((d) => setupStep(...d)));

// Change details for a provider app that is already saved, or a note when it is set by server secrets or not set up yet.
function providerAppsSection(state) {
  const rows = [];
  for (const [info, form, name, word, defs] of [
    [state.microsoft, MS_APP, "Microsoft", "app", microsoftStepDefs],
    [state.zoho, ZOHO_APP, "Zoho", "client", zohoStepDefs],
  ]) {
    if (!info) continue;
    rows.push(el("h3", {}, el("span", { class: "provider-tag" }, brand(name.toLowerCase()), name)));
    if (info.fromEnv) rows.push(el("p", { class: "aside" }, `The ${name} ${word} is set by server secrets.`));
    else if (!info.configured) rows.push(el("p", { class: "aside" }, `Not set up yet. Choose Add an account, then ${name}, and the wizard walks you through it.`));
    else
      rows.push(el("details", { class: "ms-change" },
        el("summary", {}, `Change the ${name} ${word} or its secret`),
        stepNote(`A new secret for the same ${word} keeps every ${name} account working. A different client ID does not: each ${name} account must then be added again.`),
        stepList(defs(info)),
        clientForm(form, true)));
  }
  if (!rows.length) return null;
  return el("section", { class: "section", "aria-labelledby": "apps-h" }, el("h2", { id: "apps-h" }, "Provider apps"), el("p", { class: "aside" }, "Microsoft and Zoho need an app you register once. Google uses the client set up with this server."), rows);
}

// ---- Connecting a client ----
function connectSection(mcpUrl, areas) {
  return el(
    "section",
    { class: "section", "aria-labelledby": "connect-h" },
    el("div", {}, el("h2", { id: "connect-h" }, "Connector addresses"), el("p", { class: "aside" }, "Use the first address for all tools, or choose an area below. Each address includes your linked accounts. Listed tools stay the same; switch changes apply on the next call without reconnecting. Provider permissions are still required.")),
    el(
      "div",
      {},
      copyField(mcpUrl, "Connector address", true),
      el("h3", {}, "Smart connector"),
      el("p", { class: "aside muted" }, "Three tools: list accounts, check connections and find a person. Use an area or the combined connector for other tasks."),
      copyField(`${mcpUrl}/smart`, "Smart connector address", true),
      areas.filter((area) => area.enabled).map((area) => el("div", {},
        el("h3", {}, `${area.label} connector`),
        el("p", { class: "aside muted" }, `${area.toolCount} ${area.toolCount === 1 ? "tool" : "tools"}${typeof area.estimatedTokens === "number" ? ` · about ${area.estimatedTokens.toLocaleString()} tokens (estimate, varies by client)` : ""}`),
        copyField(area.mcpUrl, `${area.label} connector address`, true))),
      el("h3", {}, "Quick commands"),
      el("p", { class: "aside muted" }, "These show up as prompts or slash commands in clients that support them."),
      el("dl", { class: "commands" }, COMMANDS.map(([name, text]) => el("div", {}, el("dt", {}, el("code", {}, name)), el("dd", {}, text)))),
    ),
  );
}

// ---- Page layout and the signed-out and setup views ----
// kind is "solo", "setup" or "app". The classes set on the body and main choose the width in style.css.
function setLayout(kind) {
  document.body.classList.toggle("solo", kind === "solo");
  document.body.classList.toggle("setup", kind === "setup");
  main.classList.toggle("narrow", kind === "solo");
  main.classList.toggle("setup", kind === "setup");
  main.classList.toggle("wide", kind === "app");
}

function renderSignedOut(setup) {
  const missing = setup.missing.length > 0;
  setLayout(missing ? "setup" : "solo");
  who.replaceChildren();
  tally.textContent = "";
  titleEl.textContent = missing ? "Finish setting up" : "Your accounts, one connector";
  const signin = el(
    "div",
    { class: "signin" },
    missing ? el("h2", {}, "Then sign in") : "",
    el("p", { class: "muted" }, "Sign in with the Google account that owns this server to manage linked accounts and permissions."),
    el("a", { class: "button", href: "/login" }, brand("google"), "Sign in with Google"),
    missing
      ? ""
      : el("ul", { class: "points" }, ["Link personal and work accounts in one place.", "Give each a short name you can say.", "Choose what the assistant may do, account by account."].map((t) => el("li", {}, t))),
    el("p", { class: "foot" }, el("a", { href: "/privacy.html" }, "How this server handles your data")),
  );
  app.replaceChildren(...(missing ? [setupChecklist(setup, false, false), signin] : [signin]));
}

// ---- First-run setup form ----
const SETUP_FIELDS = [
  { name: "ownerEmail", label: "Owner Google address", hint: "The address allowed to sign in here. Separate more than one with commas.", type: "text", inputmode: "email", autocomplete: "email" },
  { name: "clientId", label: "Client ID", hint: "Ends in .apps.googleusercontent.com.", type: "text", autocomplete: "off" },
  { name: "clientSecret", label: "Client secret", hint: "Shown by Google when you created the client.", type: "password", autocomplete: "off" },
  { name: "code", label: "Setup code", hint: "The setup code you chose when you deployed.", type: "password", autocomplete: "off" },
];

// Error codes from POST /api/setup as [field, text]. A null field means a message for the whole form.
const SETUP_ERRORS = {
  bad_owner_email: ["ownerEmail", "Enter one or more Google addresses, separated by commas."],
  bad_client_id: ["clientId", "This does not look like a client ID. Copy it again from the Clients page."],
  bad_client_secret: ["clientSecret", "This does not look like a client secret. Copy it again from the Clients page."],
  bad_code: ["code", "That setup code is not right."],
  too_many_attempts: [null, "Too many wrong setup codes. Wait an hour, then try again."],
  owner_not_listed: ["ownerEmail", "Keep the address you are signed in with in this list, so you are not locked out."],
  sign_in_required: [null, "This server is already set up. Sign in as the owner, then try again."],
};

function setupStep(title, ...rest) {
  return el("li", {}, el("div", {}, el("p", { class: "step-title" }, title), rest));
}

const stepNote = (text) => el("p", { class: "step-note" }, text);

function setupForm() {
  const inputs = {};
  const errors = {};
  const fields = SETUP_FIELDS.map((f) => {
    const id = `setup-${f.name}`;
    const input = el("input", { id, name: f.name, type: f.type, inputmode: f.inputmode, autocomplete: f.autocomplete, spellcheck: "false", autocapitalize: "off", required: true, "aria-describedby": `${id}-hint ${id}-error` });
    const error = el("p", { class: "field-error", id: `${id}-error`, hidden: true });
    inputs[f.name] = input;
    errors[f.name] = error;
    input.addEventListener("input", () => {
      input.removeAttribute("aria-invalid");
      error.hidden = true;
      error.textContent = "";
    });
    return el("div", { class: "form-field" }, el("label", { for: id }, f.label), el("p", { class: "hint", id: `${id}-hint` }, f.hint), input, error);
  });
  const formError = el("p", { class: "form-error", hidden: true });
  const submit = el("button", { type: "submit" }, "Save and continue");
  const form = el("form", { class: "setup-form", novalidate: true, "aria-labelledby": "setup-form-h" }, el("h2", { id: "setup-form-h" }, "Enter the client details"), fields, formError, el("div", {}, submit));

  const clear = () => {
    formError.hidden = true;
    formError.replaceChildren();
    for (const name of Object.keys(inputs)) {
      inputs[name].removeAttribute("aria-invalid");
      errors[name].hidden = true;
      errors[name].textContent = "";
    }
  };
  const fieldError = (name, text) => {
    inputs[name].setAttribute("aria-invalid", "true");
    errors[name].textContent = text;
    errors[name].hidden = false;
  };
  const show = (code) => {
    const [field, text] = SETUP_ERRORS[code] || [null, "Could not save the setup. Reload the page and try again."];
    if (field) {
      fieldError(field, text);
      inputs[field].focus();
    } else {
      formError.replaceChildren(text, ...(code === "sign_in_required" ? [" ", el("a", { href: "/login" }, "Sign in")] : []));
      formError.hidden = false;
    }
    announce(text);
  };

  form.addEventListener("submit", async (e) => {
    e.preventDefault();
    clear();
    const body = Object.fromEntries(Object.entries(inputs).map(([k, i]) => [k, i.value]));
    const empty = SETUP_FIELDS.filter((f) => !body[f.name].trim());
    if (empty.length) {
      for (const f of empty) fieldError(f.name, "Fill in this field.");
      inputs[empty[0].name].focus();
      announce("Fill in every field.");
      return;
    }
    submit.disabled = true;
    try {
      const res = await fetch("/api/setup", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify(body) });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !data.ok) return show(data.error);
      await load();
      say("Setup saved. Sign in with the owner address to continue.");
      announce("Setup saved. Sign in with the owner address to continue.");
    } catch {
      show(null);
    } finally {
      submit.disabled = false;
    }
  });
  return form;
}

function renderSetup(setup) {
  setLayout("setup");
  who.replaceChildren();
  tally.textContent = "";
  titleEl.textContent = "Finish setup";
  const scopes = setup.scopes || { required: [], optional: [] };
  const steps = el(
    "ol",
    { class: "steps" },
    setupStep("Create a project in the Google Cloud console. In APIs and Services, open Library and enable the APIs for the selected areas. Enable the Gmail API if you chose Mail."),
    setupStep("Open Google Auth Platform and choose Get started. Enter any plain app name and your email for support and contact. Choose Audience External."),
    setupStep(
      "Open Branding and enter these values, then Save.",
      copyField(setup.homeUrl, "Application home page"),
      copyField(setup.privacyUrl, "Privacy policy link"),
      copyField(setup.authorizedDomain, "Authorised domain"),
    ),
    setupStep("Open Audience, choose Publish app and confirm. The status must read In production.", stepNote("In Testing, Google expires sign-ins after 7 days.")),
    setupStep(
      "Open Data Access and add these scopes.",
      copyField(scopes.required.join(", "), "Scopes"),
      scopes.optional.length ? copyField(scopes.optional.join(", "), "Optional scopes for services") : "",
    ),
    setupStep(
      "Open Clients, choose Create client and pick Web application. Add these 2 authorised redirect URIs.",
      setup.redirectUris.map((u, i) => copyField(u, `Redirect URI ${i + 1}`)),
      stepNote("Google shows the client secret only once. Keep the page open until you have pasted it below."),
    ),
  );
  app.replaceChildren(
    el("p", { class: "lede" }, "This takes about 20 minutes, most of it in the Google Cloud console."),
    el("section", { class: "checklist", "aria-label": "Google Cloud steps" }, steps),
    setupForm(),
  );
}

function renderSetupCodeTooShort() {
  setLayout("setup");
  who.replaceChildren();
  tally.textContent = "";
  titleEl.textContent = "Finish setup";
  app.replaceChildren(
    el(
      "div",
      { class: "errorblock", role: "alert" },
      el("h2", {}, "The setup code is too short"),
      el("p", {}, "The SETUP_CODE secret must be at least 12 characters, and your own: an example value or one repeated character is refused. Change it in the Cloudflare dashboard (Worker, Settings, Variables and Secrets), then reload this page."),
    ),
  );
}

// ---- The board: one table body (a "berth") per account ----
// Each berth holds a main row, a note row when the account needs attention, and a tools row that starts hidden.
const role = (r, node) => (node.setAttribute("role", r), node);

function quiet(text, hidden, fk, onclick, extra) {
  return el("button", { class: `quiet ${extra || ""}`, type: "button", "data-fk": fk, onclick }, text, hidden ? vh(` ${hidden}`) : "");
}

// Tags the last visible row of a berth with `last`. The tools row can be hidden, so it is recomputed when it opens or closes.
function markLast(tbody) {
  const rows = [...tbody.children];
  for (const r of rows) r.classList.remove("last");
  const visible = rows.filter((r) => !r.hidden);
  if (visible.length) visible[visible.length - 1].classList.add("last");
}

function lamp(status) {
  return el("span", { class: `lamp ${status === "unreadable" ? "reauth_needed" : status}` }, STATUS_TEXT[status] || status);
}

// The short name field. Enter or Save sends it and Escape restores the saved name. Unsaved text is kept in `drafts`, so a redraw does not lose it.
function berthCell(a, i) {
  const id = `alias-${i}`;
  const input = el("input", { class: "berth-input", id, type: "text", value: drafts.get(a.sub) ?? a.alias, maxlength: "32", spellcheck: "false", autocomplete: "off", autocapitalize: "off", "data-fk": `${a.sub}|alias` });
  const save = el("button", { class: "quiet save", type: "button", "data-fk": `${a.sub}|save` }, "Save", vh(` short name for ${a.email}`));
  const dirty = () => input.value.trim() !== a.alias;
  save.hidden = !dirty();
  const commit = () => {
    if (!dirty()) return;
    input.removeAttribute("aria-invalid");
    return act(async () => {
      await call("POST", acct(a.sub, "/alias"), { alias: input.value.trim() });
      drafts.delete(a.sub);
    }, a.sub, { keep: true }).then(() => rowMsgs.has(a.sub) && input.setAttribute("aria-invalid", "true"));
  };
  input.addEventListener("input", () => {
    if (dirty()) drafts.set(a.sub, input.value);
    else drafts.delete(a.sub);
    save.hidden = !dirty();
    input.removeAttribute("aria-invalid");
  });
  input.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      commit();
    } else if (e.key === "Escape" && dirty()) {
      input.value = a.alias;
      drafts.delete(a.sub);
      save.hidden = true;
    }
  });
  save.addEventListener("click", commit);
  return role("cell", el("td", { class: "berth-cell" }, el("div", { class: "berth-box" }, el("label", { class: "lbl-m", for: id }, "Short name", vh(` for ${a.email}`)), input, save)));
}

// The account's picture where the provider has one, over its initials, which show until it loads or if there is none.
function avatar(a) {
  const local = a.email.split("@")[0].replace(/[^a-z0-9]+/gi, " ").trim().split(" ");
  const initials = ((local[0] || "?")[0] + (local[1] ? local[1][0] : "")).toUpperCase();
  const box = el("span", { class: "avatar", "aria-hidden": "true" }, initials);
  const img = el("img", { src: acct(a.sub, "/photo"), alt: "", width: 36, height: 36, loading: "lazy", decoding: "async" });
  img.addEventListener("error", () => img.remove());
  box.append(img);
  return box;
}

// "on", "unavailable" or "needs_permission". Anything the server has not said is on or unavailable counts as needing permission.
function areaStatus(a, id) {
  const s = a.areas.find((entry) => entry.id === id)?.state;
  return s === "on" || s === "unavailable" ? s : "needs_permission";
}

// True when at least one tool in the area is switched on for this account.
const areaHasEnabledTool = (state, account, area) =>
  area.groups.some((g) => account.groups[g.id] && state.tools.some((t) => t.group === g.id && (!t.providers || t.providers.includes(account.provider)) && account.tools[t.name] !== false));

// One fixed slot per area, in server order, so an area sits in the same place on every row. State shows in the border and fill as well as the colour.
function areaStrip(state, a) {
  const slots = state.areas.map((area) => {
    const status = areaStatus(a, area.id);
    const [cls, name] =
      status === "unavailable" ? ["na", `${area.label}: not available for this account`] :
      status === "needs_permission" ? ["needs", `${area.label}: needs permission`] :
      areaHasEnabledTool(state, a, area) ? ["on", `${area.label}: on`] : ["off", `${area.label}: allowed, switched off`];
    return el("li", { class: `area-slot ${cls}`, title: name }, areaIcon(area.id), vh(name));
  });
  return el("ul", { class: "area-strip", "aria-label": `Areas for ${a.alias}` }, slots);
}

// Everything this account could be asked for, and the rest shown for context. Item ids are service ids.
function requestPlan(state, a) {
  const ask = [];
  const rest = [];
  const NA = "Not available for this account";
  const seen = new Set();
  for (const area of state.areas.filter((x) => x.included)) {
    const status = areaStatus(a, area.id);
    seen.add(area.id);
    rest.push({ id: area.id, icon: area.id, label: area.label, note: status === "unavailable" ? NA : status === "needs_permission" ? "Asked for again" : "Included" });
  }
  const includedNeeds = state.areas.some((x) => x.included && areaStatus(a, x.id) === "needs_permission");
  for (const s of state.services) {
    const area = state.areas.find((x) => x.id === s.id);
    if (area?.included) continue;
    const isArea = !!area && (s.areaId ?? s.id) === s.id;
    if (!isArea && s.providers && !s.providers.includes(a.provider)) continue;
    const parent = isArea ? area : state.areas.find((x) => x.id === (s.areaId ?? (s.id === "settings" ? "mail" : s.id)));
    const parentStatus = parent ? areaStatus(a, parent.id) : null;
    if (isArea) seen.add(area.id);
    const unavailable = parentStatus === "unavailable" || (isArea && s.providers && !s.providers.includes(a.provider));
    const granted = isArea ? parentStatus === "on" : a.services[s.id] === true;
    const areaTools = isArea ? state.tools.filter((t) => area.groups.some((g) => g.id === t.group)) : [];
    const applicable = areaTools.filter((t) => !t.providers || t.providers.includes(a.provider));
    const description = s.id === "docs" && a.provider === "zoho" ? serviceDescription(s, a.provider)
      : applicable.length && applicable.length < areaTools.length ? applicable.map((t) => t.name).join(", ") : s.description;
    const item = { id: s.id, icon: parent?.id ?? s.id, label: s.label, description, parent: isArea ? null : parent?.id ?? null };
    if (unavailable) rest.push({ ...item, note: NA });
    else if (granted) rest.push({ ...item, note: "Allowed" });
    else ask.push({ ...item, checked: isArea });
  }
  for (const area of state.areas) {
    if (!seen.has(area.id) && areaStatus(a, area.id) === "unavailable") rest.push({ id: area.id, icon: area.id, label: area.label, note: NA });
  }
  return { ask, rest, includedNeeds };
}

// The dialog lives on <body>, outside #app, so a redraw does not remove it. The page's own redraws replace the opener, so focus goes back to it by its data-fk.
function openRequestDialog(state, a, fk) {
  document.querySelector("dialog.request-dialog")?.close();
  const { ask, rest, includedNeeds } = requestPlan(state, a);
  const provider = Object.hasOwn(PROVIDER_NAMES, a.provider) ? a.provider : "google";
  const pname = providerName(a.provider);
  const picked = new Set(ask.filter((i) => i.checked).map((i) => i.id));
  const go = el("a", { class: "button", "data-fk": `${a.sub}|req-go` }, brand(provider), `Continue to ${pname}`);
  const sync = () => {
    const ids = ask.filter((i) => picked.has(i.id)).map((i) => encodeURIComponent(i.id));
    if (ids.length || includedNeeds) {
      go.href = `/${provider}/start?account=${encodeURIComponent(a.sub)}${ids.length ? `&services=${ids.join(",")}` : ""}`;
      go.removeAttribute("aria-disabled");
    } else {
      go.removeAttribute("href");
      go.setAttribute("aria-disabled", "true");
    }
  };
  go.addEventListener("click", (e) => {
    if (go.getAttribute("aria-disabled") === "true") return e.preventDefault();
    try { sessionStorage.setItem("postie-requested", a.alias); } catch {}
  });
  const inputs = new Map();
  const parentOf = (item) => (item.parent && ask.some((i) => i.id === item.parent) ? item.parent : null);
  const setPicked = (id, on) => {
    if (on) picked.add(id); else picked.delete(id);
    inputs.get(id).checked = on;
  };
  const boxes = ask.map((item) => {
    const box = el("input", { type: "checkbox", checked: picked.has(item.id), "data-fk": `${a.sub}|req:${item.id}` });
    inputs.set(item.id, box);
    box.addEventListener("change", () => {
      setPicked(item.id, box.checked);
      const parent = parentOf(item);
      if (box.checked && parent) setPicked(parent, true);
      if (!box.checked) for (const child of ask) if (parentOf(child) === item.id) setPicked(child.id, false);
      sync();
    });
    return el("label", { class: "opt-card", title: item.label }, box, el("span", { class: "opt-icon" }, areaIcon(item.icon)), el("span", {}, el("span", { class: "opt-name" }, item.label), el("small", {}, item.description)));
  });
  const setAll = (on) => {
    for (const item of ask) on ? picked.add(item.id) : picked.delete(item.id);
    for (const box of boxes) box.querySelector("input").checked = on;
    sync();
  };
  const hid = "req-h";
  const cancel = el("button", { class: "secondary", type: "button", "data-fk": `${a.sub}|req-cancel`, onclick: () => dlg.close() }, "Cancel");
  const dlg = el("dialog", { class: "request-dialog", "aria-labelledby": hid },
    el("div", { class: "req-box" },
      el("h2", { id: hid }, `Request permissions for ${a.alias}`),
      el("p", { class: "req-who" }, el("span", { class: "address" }, breakable(a.email)), el("span", { class: "provider-tag" }, brand(provider), pname)),
      el("p", { class: "lede" }, `Tick what Postie may use for this account. ${pname} then asks you to approve it. Nothing already allowed is removed.`),
      ask.length
        ? [el("div", { class: "opt-tools" },
            el("button", { class: "quiet", type: "button", "data-fk": `${a.sub}|req-all`, onclick: () => setAll(true) }, "Select all"),
            el("button", { class: "quiet", type: "button", "data-fk": `${a.sub}|req-none`, onclick: () => setAll(false) }, "Clear")),
          el("div", { class: "opt-grid", role: "group", "aria-label": `Permissions to request for ${a.alias}` }, boxes)]
        : el("p", { class: "aside" }, `Nothing else can be added. Continue to ask ${pname} for mail access again.`),
      rest.length ? [el("h3", { class: "req-rest-h" }, "Other areas"),
        el("ul", { class: "perms req-rest", "aria-label": "Areas that cannot be selected" }, rest.map((r) =>
          el("li", {}, el("div", {}, el("span", { class: "perm-name" }, areaIcon(r.icon), r.label)), el("span", { class: "perm-state" }, r.note))))] : null,
      el("p", { class: "perm-note" }, `You can leave things out on ${pname}'s own screen too. To withdraw a permission later, revoke it with the provider.`),
      el("div", { class: "req-foot" }, cancel, go)));
  // Close only when the press began on the backdrop too, so a text selection dragged out of the box does not close it.
  let downOnBackdrop = false;
  dlg.addEventListener("pointerdown", (e) => { downOnBackdrop = e.target === dlg; });
  dlg.addEventListener("click", (e) => { if (e.target === dlg && downOnBackdrop) dlg.close(); });
  dlg.addEventListener("close", () => {
    dlg.remove();
    [...document.querySelectorAll("[data-fk]")].find((n) => n.dataset.fk === fk)?.focus();
  });
  sync();
  document.body.append(dlg);
  dlg.showModal();
}

// A quiet button that opens the dialog, with the number of areas still waiting for permission. Nothing in the local demo, which cannot sign in.
function requestButton(state, a) {
  if (state.demo) return null;
  const { ask, includedNeeds } = requestPlan(state, a);
  if (!ask.length && !includedNeeds) return null;
  const waiting = state.areas.filter((x) => areaStatus(a, x.id) === "needs_permission").length;
  const fk = `${a.sub}|request`;
  return el("button", { class: "quiet request-btn", type: "button", "data-fk": fk, onclick: () => openRequestDialog(state, a, fk) },
    "Request permissions", vh(` for ${a.alias}`),
    waiting ? el("span", { class: "count-chip" }, vh(", "), String(waiting), vh(waiting === 1 ? " area needs permission" : " areas need permission")) : null);
}

function accountCell(state, a) {
  const msg = el("span", { class: "row-msg", "data-msg": a.sub });
  fillMsg(msg, a.sub);
  return role(
    "rowheader",
    el(
      "th",
      { class: "acct", scope: "row" },
      el(
        "div",
        { class: "acct-id" },
        avatar(a),
        el(
          "div",
          { class: "acct-text" },
          el("span", { class: "address" }, breakable(a.email)),
          el(
            "div",
            { class: "status-line" },
            lamp(a.status),
            el("span", { class: "provider-tag" }, brand(Object.hasOwn(PROVIDER_NAMES, a.provider) ? a.provider : "google"), providerName(a.provider)),
            a.isDefault ? el("span", { class: "default-tag" }, "Default") : quiet("Make default", `for ${a.alias}`, `${a.sub}|default`, () => act(() => call("POST", acct(a.sub, "/default"), {}), a.sub)),
          ),
          el("div", { class: "acct-areas" }, areaStrip(state, a), requestButton(state, a)),
          msg,
        ),
      ),
    ),
  );
}

// The service this group needs, when the account has not been given it. Null when none is needed or it is granted.
function missingService(state, a, g) {
  if (!groupAvailable(state, a, g.id)) return null;
  const area = state.areas.find((entry) => !entry.included && entry.groups.some((group) => group.id === g.id));
  if (!area || a.areas.find((entry) => entry.id === area.id)?.state !== "needs_permission") return null;
  return state.services.find((s) => s.id === area.id) || null;
}

const allowHref = (a, id) => `/${a.provider}/start?account=${encodeURIComponent(a.sub)}&services=${encodeURIComponent(id)}`;
function toolAvailable(state, account, tool) {
  if (tool.providers && !tool.providers.includes(account.provider)) return false;
  const area = state.areas.find((entry) => entry.groups.some((group) => group.id === tool.group));
  return !area || account.areas.find((entry) => entry.id === area.id)?.state !== "unavailable";
}
const groupAvailable = (state, a, group) => state.tools.some((tool) => tool.group === group && toolAvailable(state, a, tool));

// One group switch. Send, Settings and Invites get the "careful" (amber) style.
function switchCell(state, a, i, g) {
  return role("cell", el("td", { class: "sw" }, switchControl(state, a, i, g)));
}

function switchControl(state, a, i, g) {
  const hintId = `hint-${i}-${g.id}`;
  const available = groupAvailable(state, a, g.id);
  const input = el("input", { type: "checkbox", checked: a.groups[g.id] && available, disabled: !available, "aria-label": `${g.label} for ${a.alias}`, "aria-describedby": hintId, "data-fk": `${a.sub}|g:${g.id}` });
  input.addEventListener("change", () => act(() => call("POST", acct(a.sub, "/switch"), { group: g.id, on: input.checked }), a.sub));
  const careful = !g.defaultOn;
  const missing = missingService(state, a, g);
  const hint = !available ? `${g.description}. Not available for this account.` : missing ? `${g.description}. Additional permissions are needed for full access to ${missing.label}.` : g.description;
  return el("label", { class: `switch${careful ? " careful" : ""}${missing ? " not-granted" : ""}` }, input, el("span", { class: "track", "aria-hidden": "true" }), el("span", { class: "sw-text" }, g.label, el("small", { id: hintId }, hint)));
}

// The per-tool checkboxes, grouped. A tool counts as on unless the server says false. Groups whose switch is off are labelled as switched off.
function toolGroups(state, a, focused = false) {
  return state.groups.filter((g) => state.tools.some((t) => t.group === g.id && (!t.providers || t.providers.includes(a.provider)))).map((g) => {
    const on = a.groups[g.id];
    const list = state.tools
      .filter((t) => t.group === g.id && (!t.providers || t.providers.includes(a.provider)))
      .map((t) => {
        const available = toolAvailable(state, a, t);
        const input = el("input", { type: "checkbox", checked: available && a.tools[t.name] !== false, disabled: !available, "data-fk": `${a.sub}|t:${t.name}` });
        input.addEventListener("change", () => act(() => call("POST", acct(a.sub, "/switch"), { tool: t.name, on: input.checked }), a.sub));
        return el("li", {}, el("label", { class: "tool", title: t.description }, input, el("span", { class: "tool-name" }, t.name)));
      });
    const missing = missingService(state, a, g);
    const again = !focused && missing && el("a", { class: "not-granted-link", href: allowHref(a, missing.id), "data-fk": `${a.sub}|again:${g.id}` }, `Allow ${missing.label}`, vh(` for ${a.alias}`));
    return el(
      "div",
      { class: `tool-group${on ? "" : " is-off"}${missing ? " not-granted" : ""}` },
      el("h3", {}, g.label, on ? "" : el("span", { class: "off" }, " (switched off)"), missing ? el("span", { class: "off" }, " (permissions needed)") : ""),
      again ? el("p", { class: "perm-note" }, `For full access to ${missing.label}, `, again, ".") : "",
      el("ul", {}, list),
    );
  });
}

function toolsRow(state, a, i, span) {
  const groups = toolGroups(state, a);
  const row = role("row", el("tr", { class: "tools-row", id: `tools-${i}`, hidden: !open.has(a.sub) }, role("cell", el("td", { colspan: span }, el("div", { class: "tools-panel" }, el("div", { class: "tool-groups" }, groups))))));
  return row;
}

function serviceDescription(service, provider) {
  if (service.id === "docs" && provider === "zoho") return "Writer requires full document editor and WorkDrive file, organisation and workspace access, even to read. Use the switches to restrict creation.";
  return service.description;
}

// What this account may be asked for beyond mail. Allow goes back through the provider's sign-in for this same account, asking for what it already holds plus the service.
function permissionsPanel(state, a) {
  // Keep unavailable areas visible, but omit add-on permissions for other providers.
  const services = state.services.filter((s) => !s.areaId || s.areaId === s.id || !s.providers || s.providers.includes(a.provider));
  const items = [
    ...state.areas.filter((area) => area.included).map((area) => {
      const status = a.areas.find((entry) => entry.id === area.id)?.state;
      return el("li", {}, el("div", {}, el("span", { class: "perm-name" }, area.label), el("span", { class: "perm-desc" }, area.description)),
        status === "unavailable" ? el("span", { class: "perm-state" }, "Unavailable") :
        status === "on" ? el("span", { class: "perm-state" }, "Included") :
        el("span", { class: "perm-state" }, "Needs permission; sign in again"));
    }),
    ...services.map((s) => {
      const area = state.areas.find((entry) => entry.id === (s.areaId ?? s.id));
      const status = s.providers && !s.providers.includes(a.provider) ? "unavailable" : area && a.areas.find((entry) => entry.id === area.id)?.state;
      const granted = area?.id === s.id ? status === "on" : a.services[s.id] === true;
      const href = allowHref(a, s.id);
      const areaTools = area?.id === s.id ? state.tools.filter((t) => area.groups.some((g) => g.id === t.group)) : [];
      const applicable = areaTools.filter((t) => !t.providers || t.providers.includes(a.provider));
      const description = s.id === "docs" && a.provider === "zoho" ? serviceDescription(s, a.provider)
        : applicable.length && applicable.length < areaTools.length ? applicable.map((t) => t.name).join(", ") : s.description;
      return el(
        "li",
        {},
        el("div", {}, el("span", { class: "perm-name" }, s.label), el("span", { class: "perm-desc" }, description)),
        status === "unavailable" ? el("span", { class: "perm-state" }, "Unavailable") :
        granted ? el("span", { class: "perm-state on" }, "Allowed") : el("a", { class: "button secondary small perm-allow", href, "data-fk": `${a.sub}|allow:${s.id}` }, "Allow", vh(` ${s.label} for ${a.alias}`)),
      );
    }),
  ];
  const panel = el(
    "div",
    { class: "tools-panel" },
    el("ul", { class: "perms", "aria-label": `Permissions for ${a.alias}` }, items),
    el("p", { class: "perm-note" }, "Switches control access in Postie. To withdraw a permission, revoke it with the provider."),
  );
  return panel;
}

function permsRow(state, a, i, span) {
  const panel = permissionsPanel(state, a);
  return role("row", el("tr", { class: "tools-row perms-row", id: `perms-${i}`, hidden: !openPerms.has(a.sub) }, role("cell", el("td", { colspan: span }, panel))));
}

// Keep the same server permissions and write handlers in both views.
function accountAreas(state, account, index) {
  const body = el("div", { class: "tools-panel area-browser" });
  const detail = el("div", { class: "area-detail", id: `area-detail-${index}` });
  const picker = el("div", { class: "area-picker", role: "group", "aria-label": `Areas for ${account.alias}` });
  function choose(area) {
    selectedAreas.set(account.sub, area.id);
    for (const button of picker.children) button.setAttribute("aria-pressed", String(button.dataset.area === area.id));
    const services = state.services.filter((s) => (s.areaId ?? (s.id === "settings" ? "mail" : s.id)) === area.id);
    const filtered = { ...state, areas: [area], groups: area.groups, services };
    const groups = area.groups.filter((g) => !g.hidden && state.tools.some((t) => t.group === g.id && (!t.providers || t.providers.includes(account.provider))));
    detail.replaceChildren(
      el("h3", {}, `${area.label} for ${account.alias}`),
      permissionsPanel(filtered, account),
      el("div", { class: "area-switches" }, groups.map((g) => switchControl(filtered, account, index, g))),
      el("div", { class: "tool-groups" }, toolGroups(filtered, account, true)),
    );
  }
  let active, first;
  for (const area of state.areas) {
    const status = account.areas.find((entry) => entry.id === area.id)?.state;
    const unavailable = status === "unavailable";
    const hasEnabledTool = areaHasEnabledTool(state, account, area);
    if (!unavailable) {
      first ??= area;
      if (selectedAreas.get(account.sub) === area.id) active = area;
    }
    picker.append(el("button", {
      type: "button", "data-area": area.id, "data-fk": `${account.sub}|area:${area.id}`,
      "aria-controls": detail.id, disabled: unavailable, onclick: () => choose(area),
    }, area.label, el("small", {}, unavailable ? "Unavailable" : status === "on" ? (hasEnabledTool ? "Allowed" : "Allowed, switches off") : "Needs permission")));
  }
  if (active || first) choose(active ?? first);
  if (state.lookupGroup) {
    body.append(el("div", { class: "area-detail" },
      el("h3", {}, `Account lookup for ${account.alias}`),
      el("div", { class: "area-switches" }, switchControl(state, account, index, state.lookupGroup)),
      el("div", { class: "tool-groups" }, toolGroups({ ...state, groups: [state.lookupGroup] }, account, true))));
  }
  body.append(el("p", { class: "perm-note" }, "Choose an installed area to review permissions and switches. Allowed means provider access was granted; individual switches can still be off. Use Allow where offered to review additional permissions."), picker, detail);
  return body;
}

function installedAreasSection(areas) {
  const known = [["mail", "Mail"], ["calendar", "Calendar"], ["files", "Files"], ["contacts", "Contacts"], ["tasks", "Tasks"], ["docs", "Documents"], ["sheets", "Sheets"], ["slides", "Slides"], ["chat", "Chat"]];
  const ids = new Set(areas.map((area) => area.id));
  const missing = known.filter(([id]) => !ids.has(id)).map(([, label]) => label);
  return el("section", { class: "section", "aria-labelledby": "features-h" },
    el("h2", { id: "features-h" }, "Installed areas"),
    el("p", {}, areas.length ? areas.map((area) => area.label).join(", ") : "No areas installed."),
    missing.length ? el("p", { class: "aside" }, `Not installed: ${missing.join(", ")}. To add areas, ask the server owner to run setup again, select the desired areas and review the target before deploying.`) : "",
    el("p", { class: "aside" }, "For each linked account, open Areas to check provider availability, grant permissions and manage switches."));
}

// ---- Event webhooks ----
const WEBHOOK_NAMES = { "email.received": "New mail", "email.sent": "Sent mail", "calendar.changed": "Calendar changes" };
// The delivery codes in src/events.ts, in words. Any other last error is already a sentence.
const WEBHOOK_ERRORS = {
  connection_refused: "the receiver could not be reached", timeout: "the receiver did not answer in time", tls_error: "the receiver's certificate was not accepted",
  http_3xx: "the receiver sent a redirect, which is not followed", http_4xx: "the receiver refused a message", http_5xx: "the receiver had a fault",
};
const dateTime = (iso) => new Date(iso).toLocaleString(undefined, { dateStyle: "medium", timeStyle: "short" });

function webhookItem(w) {
  const args = w.arguments;
  const account = args.account.toLowerCase() === "all" ? "all accounts" : w.accountEmail && w.accountEmail !== args.account ? `${args.account} (${w.accountEmail})` : args.account;
  const watches = `${WEBHOOK_NAMES[w.name] || w.name}, ${account}`;
  const only = [args.from && `from "${args.from}"`, args.to && `to "${args.to}"`, args.subject_contains && `with "${args.subject_contains}" in the subject`].filter(Boolean);
  const paused = w.active && !!w.lastError && w.lastError.startsWith("Paused: ");
  const state = !w.active ? "Stopped until its app subscribes again" : paused ? w.lastError : "Active";
  return el("li", {},
    el("div", {},
      el("span", { class: "perm-name" }, breakable(watches)),
      only.length ? el("span", { class: "perm-desc" }, `Only mail ${only.join(" and ")}`) : null,
      args.calendar_id ? el("span", { class: "perm-desc" }, "Calendar ", breakable(args.calendar_id), `, ${dateTime(args.start)} to ${dateTime(args.end)}`) : null,
      el("span", { class: "perm-desc" }, "Sends to ", breakable(w.host)),
      el("span", { class: "perm-desc" }, `Set up ${dateTime(w.createdAt)}. ${w.refreshBefore ? `Expires ${dateTime(w.refreshBefore)}` : "Does not expire"}.`),
      el("span", { class: `perm-state${w.active && !paused ? " on" : ""}` }, state),
      w.lastError && !paused ? el("span", { class: "perm-desc" }, `Last error: ${Object.hasOwn(WEBHOOK_ERRORS, w.lastError) ? WEBHOOK_ERRORS[w.lastError] : w.lastError}`) : null),
    quiet("Remove", `the webhook to ${w.host} for ${watches}`, `${w.id}|remove`, () => removeWebhook(w, watches), "danger"));
}

function webhooksSection(webhooks) {
  return el("section", { class: "section", "aria-labelledby": "webhooks-h" },
    el("h2", { id: "webhooks-h" }, "Webhooks"),
    el("p", { class: "aside" }, "Connected apps asked for these notices. Mail notices carry sender, recipients and subject. A webhook ends when its app's access ends. One set up on 0.2 does so only once its app has renewed it."),
    el("ul", { class: "perms" }, webhooks.map(webhookItem)));
}

async function removeWebhook(w, watches) {
  if (!confirm(`Stop sending notices to ${w.host} (${watches})? An app that still has access can set it up again.`)) return;
  say("");
  try {
    await call("DELETE", `/api/webhooks/${w.id}`).catch((e) => {
      // It ended by itself while the page was open.
      if (e.message !== "not_found") throw e;
    });
    await load();
    titleEl.focus();
    announce("Webhook removed");
  } catch (e) {
    if (e.message !== "Signed out") say(e.message, "error");
  }
}

function accountsPanel(state, cols) {
  const section = el("section", { class: "panel", "aria-labelledby": "board-h" });
  const content = el("div", {});
  const view = el("button", { class: "button secondary small", type: "button", id: "account-view", "data-fk": "account-view" });
  const intro = el("p", { class: "lede" });
  function draw() {
    view.textContent = showAllSwitches ? "View by account" : "Show all switches";
    if (state.accounts.length) intro.textContent = showAllSwitches ? "Compare switches across accounts. Amber marks sensitive actions." :
      "Choose Areas on an account to manage permissions, switches and individual tools.";
    content.replaceChildren(el("div", { class: "board-wrap" }, board(state, showAllSwitches ? cols : [])));
    if (showAllSwitches) content.append(legend(cols));
  }
  view.addEventListener("click", () => {
    showAllSwitches = !showAllSwitches;
    try { sessionStorage.setItem("postie-show-all", String(showAllSwitches)); } catch {}
    draw();
  });
  const add = state.demo ? null : el("button", { type: "button", class: "add-account", "data-fk": "add-account", onclick: () => openWizard() }, el("span", { "aria-hidden": "true" }, "+"), "Add an account");
  if (!state.accounts.length) intro.textContent = state.demo ? "" : "Add a Google, Microsoft or Zoho account to get started. It takes a minute once the provider is set up.";
  section.append(el("div", { class: "panel-head" }, el("div", { class: "account-heading" },
    el("h2", { id: "board-h" }, "Linked accounts"), el("div", { class: "account-tools" }, state.accounts.length ? view : null, add)), intro), content);
  draw();
  return section;
}

function berthBody(state, a, i, cols) {
  const span = cols.length + 3;
  const tools = showAllSwitches ? toolsRow(state, a, i, span) : null;
  const perms = showAllSwitches ? permsRow(state, a, i, span) : null;
  const details = role("row", el("tr", { class: "tools-row areas-row", hidden: !openAreas.has(a.sub), id: `areas-${i}` }));
  function drawAreas() {
    details.replaceChildren(role("cell", el("td", { colspan: span }, accountAreas(state, a, i))));
  }
  if (!showAllSwitches && !details.hidden) drawAreas();
  const areas = el("button", { class: "quiet", type: "button", "aria-expanded": String(!details.hidden),
    "aria-controls": details.id, "data-fk": `${a.sub}|areas` }, "Areas", vh(` for ${a.alias}`));
  areas.addEventListener("click", () => {
    details.hidden = !details.hidden;
    if (details.hidden) openAreas.delete(a.sub);
    else {
      openAreas.add(a.sub);
      if (!details.firstChild) drawAreas();
    }
    areas.setAttribute("aria-expanded", String(!details.hidden));
    markLast(tbody);
  });
  const tbody = role("rowgroup", el("tbody", { class: `berth ${a.status}` }));
  const toggle = el("button", { class: "quiet", type: "button", "aria-expanded": String(open.has(a.sub)), "aria-controls": tools?.id, "data-fk": `${a.sub}|tools` }, "Tools", vh(` for ${a.alias}`));
  toggle.addEventListener("click", () => {
    const now = !open.has(a.sub);
    if (now) open.add(a.sub);
    else open.delete(a.sub);
    toggle.setAttribute("aria-expanded", String(now));
    tools.hidden = !now;
    markLast(tbody);
  });
  const permsToggle = el("button", { class: "quiet", type: "button", "aria-expanded": String(openPerms.has(a.sub)), "aria-controls": perms?.id, "data-fk": `${a.sub}|perms` }, "Permissions", vh(` for ${a.alias}`));
  permsToggle.addEventListener("click", () => {
    const now = !openPerms.has(a.sub);
    if (now) openPerms.add(a.sub);
    else openPerms.delete(a.sub);
    permsToggle.setAttribute("aria-expanded", String(now));
    perms.hidden = !now;
    markLast(tbody);
  });
  const check = el("button", { class: "quiet", type: "button", "data-fk": `${a.sub}|check` }, "Check", vh(` ${a.alias}`));
  check.addEventListener("click", () => runCheck(a, check));
  const actions = role("cell", el("td", { class: "act" }, el("div", { class: "acts" }, showAllSwitches ? [toggle, permsToggle] : areas, check, quiet("Remove", a.email, `${a.sub}|remove`, () => removeAccount(a), "danger"))));
  const main = role("row", el("tr", { class: "main" }, berthCell(a, i), accountCell(state, a), cols.map((g) => switchCell(state, a, i, g)), actions));
  const rows = [main];
  if (a.status !== "ok") {
    const again = el("a", { href: `/${Object.hasOwn(PROVIDER_NAMES, a.provider) ? a.provider : "google"}/start` }, "Add it again");
    const sentence =
      a.status === "reauth_needed"
        ? [`${providerName(a.provider)} stopped accepting this account's access. `, again, " to restore it."]
        : a.status === "unreadable"
        ? ["The saved sign-in cannot be read with the current TOKEN_KEY. Restore the previous key. ", again, " if you no longer have it."]
        : ["Some permissions were not granted. ", again, " and allow every permission."];
    rows.push(role("row", el("tr", { class: "note" }, role("cell", el("td", { colspan: span }, el("p", { class: "note-text" }, sentence))))));
  }
  if (showAllSwitches) rows.push(tools, perms);
  else rows.push(details);
  tbody.append(...rows);
  markLast(tbody);
  return tbody;
}

// ---- Actions on one account ----
// Asks the server to check the account now. A second click while it runs is ignored.
async function runCheck(a, btn) {
  if (btn.getAttribute("aria-disabled") === "true") return;
  btn.setAttribute("aria-disabled", "true");
  btn.firstChild.textContent = "Checking";
  rowMsgs.delete(a.sub);
  try {
    const r = await call("POST", acct(a.sub, "/check"));
    checks.set(a.sub, { status: r.status, error: r.error, at: Date.now() });
    const m = rowMessage(a.sub);
    announce(`${a.alias}: ${m.text}`);
    if (r.status !== a.status) await load();
    else updateRowMsg(a.sub);
  } catch (e) {
    if (e.message === "Signed out") return;
    rowMsgs.set(a.sub, { text: e.message, kind: "bad" });
    updateRowMsg(a.sub);
  } finally {
    btn.removeAttribute("aria-disabled");
    btn.firstChild.textContent = "Check";
  }
}

// Google and Zoho access is revoked by the server. Microsoft gives the server no way to revoke, so the person is told where to remove the app themselves.
// The row that had focus is gone, so focus moves to the page heading.
async function removeAccount(a) {
  const ms = a.provider === "microsoft";
  const zoho = a.provider === "zoho";
  if (!confirm(ms ? `Remove ${a.email} from this server?` : `Remove ${a.email} and revoke its access at ${providerName(a.provider)}?`)) return;
  say("");
  try {
    const revoked = (await call("DELETE", acct(a.sub))).revoked !== false;
    for (const m of [open, openPerms, openAreas, selectedAreas, drafts, checks, rowMsgs]) m.delete(a.sub);
    await load();
    titleEl.focus();
    if (ms) say(`${a.email} was removed here. Microsoft does not let this server revoke its own access, so also remove the app at account.microsoft.com/privacy/app-access (personal account) or myapps.microsoft.com (work or school account).`, "warn");
    else if (!revoked && zoho) say(`${a.email} was removed here, but Zoho did not confirm the revoke. Remove the app under Connected Apps in the Zoho account's security settings (accounts.zoho.com, or your region's accounts address).`, "warn");
    else if (!revoked) say(`${a.email} was removed here, but Google did not confirm the revoke. Remove access at myaccount.google.com/permissions.`, "warn");
  } catch (e) {
    if (e.message !== "Signed out") say(e.message, "error");
  }
}

// ---- The signed-in view ----
// The table of accounts. With no accounts it shows one row saying so.
function board(state, cols) {
  const heads = [
    role("columnheader", el("th", { class: "l c-berth", scope: "col" }, "Short name")),
    role("columnheader", el("th", { class: "l", scope: "col" }, "Account")),
    ...cols.map((g) => role("columnheader", el("th", { class: `c-sw${!g.defaultOn ? " hot" : ""}`, scope: "col" }, g.label))),
    role("columnheader", el("th", { class: "c-act", scope: "col" }, vh("Actions"))),
  ];
  const thead = role("rowgroup", el("thead", {}, role("row", el("tr", {}, heads))));
  const bodies = state.accounts.map((a, i) => berthBody(state, a, i, cols));
  const empty = el("tbody", { class: "none" }, role("row", el("tr", {}, role("cell", el("td", { colspan: cols.length + 3, class: "empty-row" }, "No accounts yet. Choose Add an account and it will appear here.")))));
  return role("table", el("table", { class: "board" }, el("caption", {}, "Linked accounts and what the assistant may do with each"), thead, state.accounts.length ? bodies : role("rowgroup", empty)));
}

function legend(cols) {
  return el(
    "ul",
    { class: "legend" },
    cols.map((g) => el("li", {}, el("b", {}, g.label), ` ${g.description}. `)),
    el("li", { class: "key-careful" }, "Amber marks the sensitive ones."),
  );
}

// The services an account of this provider can be asked for when it is added.
function servicesFor(state, provider) {
  return state.services.filter((service) => {
    const area = state.areas.find((entry) => entry.id === service.id);
    return (!service.providers || service.providers.includes(provider)) && (!area || area.providers.includes(provider));
  }).map((service) => ({ ...service, description: serviceDescription(service, provider) }));
}

// Every group except `accounts` gets a switch column. While secrets are missing the setup checklist comes first; once all is set but no account is linked it comes last.
// The board runs the full width. Adding an account is the wizard (renderWizard), which replaces the board while it is open.
function renderSignedIn(setup, state) {
  setLayout("app");
  lastView = { setup, state };
  who.replaceChildren(
    el("span", { class: "data" }, state.owner),
    state.demo ? el("span", { class: "default-tag" }, "Local demo") : el("button", { class: "quiet", type: "button", onclick: () => fetch("/logout", { method: "POST" }).then(() => load()).catch(showLoadError) }, "Sign out"),
  );
  if (wizard && !state.demo) return renderWizard(state);
  titleEl.textContent = "Accounts";
  const n = state.accounts.length;
  const attention = state.accounts.filter((a) => a.status !== "ok").length;
  tally.replaceChildren(n ? `${n} linked` : "None linked yet", attention ? ", " : "", attention ? el("span", { class: "attn" }, `${attention} need${attention === 1 ? "s" : ""} attention`) : "");
  const groups = state.areas.flatMap((area) => area.groups);
  // Account lookup remains available even when the area that owns its group is absent.
  const lookup = state.tools.find(t => t.name === "list_accounts");
  const read = state.groups.find(g => g.id === lookup?.group && !groups.some(group => group.id === g.id));
  const lookupGroup = read && { ...read, description: "Turn on Read and select list_accounts to include this account in lookup, status and person searches." };
  if (lookupGroup) groups.unshift(lookupGroup);
  const cols = groups.filter((g) => !g.hidden);
  const parts = [];
  const secret = state.microsoft?.secretWarning;
  if (secret) parts.push(el("div", { class: `notice ${secret.state === "expired" ? "error" : "warn"}`, id: "ms-secret" }, el("span", { class: "msg" }, secret.text)));
  if (setup.missing.length) parts.push(setupChecklist(setup, n > 0));
  const cards = el("div", { class: "dash-cards" },
    connectSection(state.mcpUrl, state.areas),
    state.demo ? el("section", { class: "section" }, el("h2", {}, "Local demo"), el("p", {}, "Both accounts use sample data. Account sign-in and webhooks are disabled.")) : null,
    state.webhooks?.length ? webhooksSection(state.webhooks) : null,
    installedAreasSection(state.areas),
    state.demo ? null : providerAppsSection(state),
  );
  parts.push(el("div", { class: "dash" }, accountsPanel({ ...state, groups, lookupGroup }, cols), cards));
  if (!state.demo && !setup.missing.length && n === 0) parts.push(setupChecklist(setup, false));
  // Only here, so that a signed-out visitor is not told which version runs.
  parts.push(el("p", { class: "muted version", id: "version" }, `Postie ${state.version}`));
  app.replaceChildren(...parts);
}

// ---- The add-account wizard ----
// Steps: account type, then the provider's one-time app setup when it is not saved yet, then the access to ask for, then sign in.
// It only builds the same /<provider>/start?services= link the account page always used; the server still decides what is allowed.
const PROVIDER_BLURB = {
  google: "Gmail and Google Workspace accounts.",
  microsoft: "Outlook.com, Hotmail and Microsoft 365 work or school accounts.",
  zoho: "Zoho Mail and Zoho Workplace accounts, personal or for an organisation.",
};
const SIGNIN_TIPS = {
  google: [
    "Sign in with the Google account you want to add. It does not have to be the owner account.",
    "Google warns that the app is unverified, because it is your own app. Choose Advanced, then continue.",
    "Tick every box on Google's permission screen, or some tools will not work.",
  ],
  microsoft: [
    "Sign in with the Microsoft account you want to add.",
    "Choose Accept on Microsoft's permission screen.",
    "A work or school organisation may need its administrator to approve the app first.",
  ],
  zoho: [
    "Sign in with the Zoho account you want to add. Zoho signs you in at zoho.com, then sends you to your own region.",
    "Choose Accept on Zoho's permission screen.",
    "Zoho offers only what your plan and region include, so some areas may show as unavailable afterwards.",
  ],
};

const providersOn = (state) => ["google", ...(state.microsoft ? ["microsoft"] : []), ...(state.zoho ? ["zoho"] : [])];
const needsSetup = (state, p) => (p === "microsoft" ? !state.microsoft?.configured : p === "zoho" ? !state.zoho?.configured : false);

function openWizard(provider) {
  wizard = { step: "provider", provider: null, setupIndex: 0, picked: [] };
  if (provider) wizard = { ...wizard, provider, step: "access" };
  say("");
  wizardGo({});
}

function closeWizard() {
  wizard = null;
  if (lastView) renderSignedIn(lastView.setup, lastView.state);
  document.querySelector('[data-fk="add-account"]')?.focus();
}

// Moves the wizard and redraws it from the last loaded state, then puts focus on the new step's heading.
function wizardGo(patch) {
  if (!wizard) return;
  wizard = { ...wizard, ...patch };
  if (!lastView) return;
  renderSignedIn(lastView.setup, lastView.state);
  scrollTo({ top: 0 });
  document.getElementById("wiz-h")?.focus({ preventScroll: true });
}

const wizHeading = (text) => el("h2", { id: "wiz-h", tabindex: "-1" }, text);
const wizNav = (...kids) => el("div", { class: "wiz-nav" }, kids);
const backButton = (onclick) => el("button", { class: "secondary", type: "button", "data-fk": "wiz-back", onclick }, "Back");

function renderWizard(state) {
  const available = providersOn(state);
  if (wizard.provider && !available.includes(wizard.provider)) wizard = { ...wizard, provider: null, step: "provider" };
  const p = wizard.provider;
  // Keep the step honest about the provider app: skip setup once it is saved, and go back to it if it is not.
  if (p && wizard.step === "setup" && !needsSetup(state, p)) wizard = { ...wizard, step: "access" };
  if (p && (wizard.step === "access" || wizard.step === "signin") && needsSetup(state, p)) wizard = { ...wizard, step: "setup", setupIndex: 0 };
  titleEl.textContent = "Add an account";
  tally.textContent = "";
  const labels = [["provider", "Account type"], ...(p && (needsSetup(state, p) || wizard.step === "setup") ? [["setup", "One-time setup"]] : []), ["access", "Access"], ["signin", "Sign in"]];
  const current = labels.findIndex(([id]) => id === wizard.step);
  const progress = el("ol", { class: "wiz-steps", "aria-label": "Progress" }, labels.map(([, label], i) =>
    el("li", { class: i < current ? "done" : i === current ? "current" : "", "aria-current": i === current ? "step" : null },
      el("span", { class: "wiz-num", "aria-hidden": "true" }, i < current ? "✓" : String(i + 1)), label, i < current ? vh(" (done)") : "")));
  const cancel = el("button", { class: "quiet", type: "button", "data-fk": "wiz-cancel", onclick: closeWizard }, "Cancel");
  const body = wizard.step === "setup" ? wizSetup(state) : wizard.step === "access" ? wizAccess(state) : wizard.step === "signin" ? wizSignin(state) : wizProvider(state, available);
  app.replaceChildren(el("section", { class: "wizard", "aria-labelledby": "wiz-h" }, el("div", { class: "wiz-top" }, progress, cancel), el("div", { class: "wiz-body" }, body)));
}

function wizProvider(state, available) {
  const card = (p) => {
    const ready = !needsSetup(state, p);
    return el("button", { class: "choice", type: "button", "data-fk": `wiz-p:${p}`, onclick: () => wizardGo({ provider: p, step: ready ? "access" : "setup", setupIndex: 0, picked: [] }) },
      el("span", { class: "choice-head" }, el("img", { class: "choice-icon", src: `/icons/${p}.svg`, alt: "", width: 28, height: 28 }), providerName(p)),
      el("span", { class: "choice-desc" }, PROVIDER_BLURB[p]),
      el("span", { class: `chip${ready ? " ok" : ""}` }, ready ? "Ready to add" : "Setup first, about 10 min"));
  };
  return [
    wizHeading("Which kind of account?"),
    el("p", { class: "lede" }, "Pick where the mailbox lives. Add as many accounts as you like, one at a time."),
    el("div", { class: "choice-grid" }, available.map(card)),
  ];
}

function wizSetup(state) {
  const p = wizard.provider;
  const ms = p === "microsoft";
  const defs = ms ? microsoftStepDefs(state.microsoft) : zohoStepDefs(state.zoho);
  const total = defs.length + 1;
  const i = Math.min(wizard.setupIndex || 0, defs.length);
  const head = [
    wizHeading(`Set up ${providerName(p)} once`),
    el("p", { class: "lede" }, `${providerName(p)} needs an app registered in ${ms ? "Microsoft Entra" : "the Zoho API Console"} before Postie can add accounts. You do this once, and it covers every ${providerName(p)} account. Keep this page open beside it.`),
    el("div", { class: "wiz-progress" }, el("span", {}, `Part ${i + 1} of ${total}`), el("progress", { max: String(total), value: String(i + 1), "aria-hidden": "true" })),
  ];
  const back = backButton(() => (i === 0 ? wizardGo({ step: "provider", provider: null }) : wizardGo({ setupIndex: i - 1 })));
  if (i < defs.length) {
    const [title, ...rest] = defs[i];
    const next = el("button", { type: "button", "data-fk": "wiz-next", onclick: () => wizardGo({ setupIndex: i + 1 }) }, i === defs.length - 1 ? "Next: paste the details" : "Next");
    return [...head, el("div", { class: "wiz-card" }, el("p", { class: "wiz-step-title" }, title), rest), wizNav(back, next)];
  }
  const form = clientForm(ms ? MS_APP : ZOHO_APP, false, async () => {
    if (wizard) wizard = { ...wizard, step: "access" };
    await load();
    document.getElementById("wiz-h")?.focus();
    announce(`${providerName(p)} app saved.`);
  });
  return [...head, el("div", { class: "wiz-card" }, el("p", { class: "wiz-step-title" }, `Paste the ${ms ? "application (client) ID and secret value" : "client ID and client secret"} you copied.`), form), wizNav(back)];
}

function wizAccess(state) {
  const p = wizard.provider;
  const services = servicesFor(state, p);
  const picked = new Set(wizard.picked || []);
  const keep = () => (wizard = { ...wizard, picked: services.filter((s) => picked.has(s.id)).map((s) => s.id) });
  const boxes = services.map((s) => {
    const id = `wiz-svc-${s.id}`;
    const box = el("input", { type: "checkbox", id, checked: picked.has(s.id), "data-fk": `wiz-svc:${s.id}` });
    box.addEventListener("change", () => {
      if (box.checked) picked.add(s.id);
      else picked.delete(s.id);
      keep();
    });
    return el("label", { class: "opt-card", for: id }, box, el("span", {}, el("span", { class: "opt-name" }, s.label), el("small", {}, s.description)));
  });
  const setAll = (on) => {
    for (const s of services) on ? picked.add(s.id) : picked.delete(s.id);
    keep();
    for (const b of app.querySelectorAll(".opt-card input")) b.checked = on;
  };
  const mail = state.areas.find((a) => a.id === "mail");
  const back = backButton(() => wizardGo({ step: "provider", provider: null }));
  const next = el("button", { type: "button", "data-fk": "wiz-next", onclick: () => wizardGo({ step: "signin" }) }, "Continue");
  const mailCard = mail ? el("div", { class: "opt-card locked" }, el("span", { class: "tick", "aria-hidden": "true" }, "✓"), el("span", {}, el("span", { class: "opt-name" }, "Mail"), el("small", {}, `${mail.description}. Always included.`))) : "";
  // Zoho services depend on the account's region, which is only known once it is linked, so they are allowed afterwards from Areas.
  if (p === "zoho") {
    const later = [...new Set(state.areas.filter((a) => a.id !== "mail" && a.providers.includes("zoho")).map((a) => a.label))];
    return [
      wizHeading("What Postie gets for this Zoho account"),
      el("p", { class: "lede" }, "Zoho is linked with mail first. Which other areas work depends on the account's region and plan, so Postie checks once it is linked."),
      mailCard,
      later.length ? el("div", { class: "opt-card locked later" }, el("span", { class: "tick", "aria-hidden": "true" }, "→"), el("span", {}, el("span", { class: "opt-name" }, "After linking"), el("small", {}, `Open Areas on the account and choose Allow for ${later.join(", ")} where the region offers them.`))) : "",
      wizNav(back, next),
    ];
  }
  return [
    wizHeading(`What may Postie use for this ${providerName(p)} account?`),
    el("p", { class: "lede" }, `Postie asks ${providerName(p)} only for what you tick. Anything left out can be allowed later from the account's Areas.`),
    mailCard,
    services.length
      ? [el("div", { class: "opt-tools" }, el("button", { class: "quiet", type: "button", onclick: () => setAll(true) }, "Select all"), el("button", { class: "quiet", type: "button", onclick: () => setAll(false) }, "Clear")),
        el("div", { class: "opt-grid", role: "group", "aria-label": "Also allow" }, boxes)]
      : el("p", { class: "aside" }, "This server has no other areas for this kind of account."),
    wizNav(back, next),
  ];
}

function wizSignin(state) {
  const p = wizard.provider;
  const services = servicesFor(state, p);
  const chosen = p === "zoho" ? [] : services.filter((s) => (wizard.picked || []).includes(s.id));
  const ids = chosen.map((s) => encodeURIComponent(s.id));
  const href = `/${p}/start${ids.length ? `?services=${ids.join(",")}` : ""}`;
  const access = [...(state.areas.some((a) => a.id === "mail") ? ["Mail"] : []), ...chosen.map((s) => s.label)];
  // The provider redirects back to a fresh page load, which starts with the wizard closed and shows the result notice.
  const go = el("a", { class: "button big", href, "data-fk": "wiz-go" }, brand(p), `Continue to ${providerName(p)} sign-in`);
  return [
    wizHeading("Ready to sign in"),
    el("p", { class: "lede" }, `You go to ${providerName(p)} to sign in and approve access, then come straight back here.`),
    el("dl", { class: "wiz-summary" },
      el("div", {}, el("dt", {}, "Account type"), el("dd", {}, providerName(p))),
      el("div", {}, el("dt", {}, "Access"), el("dd", {}, access.length ? access.join(", ") : "Account lookup only"))),
    el("ol", { class: "wiz-tips" }, SIGNIN_TIPS[p].map((t) => el("li", {}, t))),
    wizNav(backButton(() => wizardGo({ step: "access" })), go),
  ];
}

// ---- Start up ----
// The server redirects back here with ?linked= or ?link_error= after adding an account.
const params = new URLSearchParams(location.search);
// Link errors that get a plain sentence. Any other code is shown as is.
const LINK_ERRORS = {
  invalid_client: "The provider refused the app's client ID or secret (invalid_client), so nothing was changed. Check them under Provider apps, or on the server if they are set there, then try again. For Microsoft, the secret has most likely expired.",
  account_not_found: "That account is no longer here, so nothing was changed. Add it again to use it.",
  wrong_account: "That sign-in was for a different account than the one you were adding a permission to, so nothing was changed. Sign in again with the same address.",
};
// Anyone can craft a link with these parameters, so only short plain tokens are shown.
const plainToken = (v) => (v && /^[\w.-]{1,40}$/.test(v) ? v : null);
const linked = plainToken(params.get("linked"));
const linkError = params.has("link_error") ? plainToken(params.get("link_error")) ?? "failed" : null;
// postie-requested holds the alias of an account the request dialog sent to the provider, so the return says permissions were updated, not that an account was added.
let requested = null;
try { requested = sessionStorage.getItem("postie-requested"); } catch {}
if (linked) say([requested === linked ? "Permissions updated for " : "Account added as ", el("code", {}, linked), "."]);
// Cleared on every load, so a request abandoned at the provider cannot relabel a later add.
try { sessionStorage.removeItem("postie-requested"); } catch {}
if (linkError) say((Object.hasOwn(LINK_ERRORS, linkError) && LINK_ERRORS[linkError]) || ["Could not add the account (", el("code", {}, linkError), ")."], "error");
// ?add opens the add-account wizard, and ?add=google|microsoft|zoho starts it on that kind of account.
if (params.has("add")) {
  const want = params.get("add");
  wizard = { step: "provider", provider: null, setupIndex: 0, picked: [] };
  if (Object.hasOwn(PROVIDER_NAMES, want)) wizard = { ...wizard, provider: want, step: "access" };
}
if (params.has("linked") || params.has("link_error") || params.has("add")) {
  params.delete("linked");
  params.delete("link_error");
  params.delete("add");
  const rest = params.toString();
  // Remove the one-off parameters so a reload does not show the notice again.
  history.replaceState(null, "", location.pathname + (rest ? `?${rest}` : ""));
}
load().catch(showLoadError);
